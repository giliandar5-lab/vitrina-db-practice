"""
import_excel.py — перенос данных из разрозненных Excel-таблиц офиса
в единую базу данных vitrina.db (SQLite).

Что делает скрипт:
  1. создаёт базу по схеме schema.sql (если базы ещё нет);
  2. читает исходные таблицы из папки data_in;
  3. приводит телефоны к формату +7XXXXXXXXXX, цены — к числу в тенге,
     районы — к единому справочнику, ФИО — к единому написанию;
  4. объединяет дубли клиентов по номеру телефона;
  5. разбирает текстовые запросы клиентов («2к Есиль до 45 млн»)
     в структурированные заявки на подбор;
  6. строки с ошибками записывает в import_errors.csv для ручной проверки.

Повторный запуск безопасен: уже загруженные записи не дублируются.

Запуск:  python import_excel.py
"""
import csv
import re
import sqlite3
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
DB_PATH = BASE / "vitrina.db"
DATA_IN = BASE / "data_in"
ERRORS_CSV = BASE / "import_errors.csv"

FILE_STAFF = "Сотрудники.xlsx"
FILE_OBJECTS = "Объекты_офис_2026.xlsx"
FILE_CALLS = "Клиенты_звонки.xlsx"
FILE_INSTA = "Клиенты_Instagram.xlsx"
FILE_DEALS = "Сделки_2026.xlsx"
FILE_TEMPLATE = "Шаблон_ввода.xlsx"

DISTRICT_NAMES = ["Есиль", "Алматы", "Сарыарка", "Байконыр", "Нура"]
# фрагмент написания -> название района в справочнике
DISTRICT_KEYS = {"есил": "Есиль", "алмат": "Алматы", "сары": "Сарыарка",
                 "байк": "Байконыр", "нур": "Нура"}

stats = {"rows_read": 0, "phones_fixed": 0, "client_dups": 0, "object_dups": 0,
         "requests": 0, "errors": 0}
errors = []


# ---------------------------------------------------------------------
#  Нормализация значений
# ---------------------------------------------------------------------
def norm_phone(value):
    """'8 (701) 234-56-78', '+7 701 2345678', '7012345678' -> '+77012345678'."""
    if value is None:
        return None
    raw = str(value).strip()
    digits = re.sub(r"\D", "", raw)
    if len(digits) == 10 and digits.startswith("7"):
        digits = "7" + digits
    elif len(digits) == 11 and digits[0] in "78":
        digits = "7" + digits[1:]
    else:
        return None
    result = "+" + digits
    if result != raw:
        stats["phones_fixed"] += 1
    return result


def norm_price(value):
    """'45 000 000 тг', '45 млн', '45,5млн', '250 тыс', 45000000 -> 45000000."""
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, (int, float)):
        return int(value)
    s = str(value).lower().replace("\xa0", " ").replace(",", ".")
    m = re.search(r"\d[\d .]*", s)
    if not m:
        return None
    num_txt = m.group(0).replace(" ", "")
    if num_txt.count(".") > 1:            # 45.000.000 — точки как разделители
        num_txt = num_txt.replace(".", "")
    num = float(num_txt.rstrip("."))
    tail = s[m.end():]
    if "млн" in tail:
        num *= 1_000_000
    elif "тыс" in tail or re.match(r"\s*т\b", tail):
        num *= 1_000
    return int(round(num))


def norm_district(text):
    s = str(text or "").lower()
    for key, name in DISTRICT_KEYS.items():
        if key in s:
            return name
    return None


def norm_name(text):
    """'  ахметов   ерлан ' -> 'Ахметов Ерлан'."""
    words = str(text or "").replace("@", " ").split()
    return " ".join(w[:1].upper() + w[1:].lower() for w in words)


def norm_date(value):
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    s = str(value or "").strip()
    for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).date().isoformat()
        except ValueError:
            pass
    return None


def norm_deal_type(text):
    s = str(text or "").lower()
    if "аренд" in s or "снять" in s or "сдать" in s:
        return "Аренда"
    if "прод" in s or "куп" in s:
        return "Продажа"
    return None


def norm_source(text):
    """'Крыша', 'krisha', 'insta', '2гис' -> единые названия источников."""
    s = str(text or "").lower()
    for keys, name in ((("krish", "крыш"), "Krisha.kz"), (("insta", "инста"), "Instagram"),
                       (("сайт", "ivitrina"), "Сайт ivitrina.kz"), (("реком",), "Рекомендация"),
                       (("2г", "2gis"), "2ГИС"), (("звон",), "Звонок")):
        if any(k in s for k in keys):
            return name
    return str(text).strip() if text else None


def norm_finish(text):
    s = str(text or "").lower()
    for key, name in (("дизайн", "Дизайнерский ремонт"), ("черн", "Черновая"), ("чист", "Чистовая")):
        if key in s:
            return name
    return None


def norm_status(text):
    s = str(text or "").lower()
    for key, status in (("задат", "Задаток"), ("продан", "Продан"), ("сдан", "Сдан"),
                        ("снят", "Снят")):
        if key in s:
            return status
    return "Активен"


def norm_area(value):
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    m = re.search(r"\d+(?:[.,]\d+)?", str(value))
    return float(m.group(0).replace(",", ".")) if m else None


def parse_floor(value):
    """'5/12', '5 из 12' -> (5, 12)."""
    nums = re.findall(r"\d+", str(value or ""))
    if len(nums) >= 2:
        return int(nums[0]), int(nums[1])
    if len(nums) == 1:
        return int(nums[0]), None
    return None, None


def parse_request(text):
    """Разбор свободного текста запроса клиента.
    '2к Есиль до 45 млн' -> ('Продажа', 2, 'Есиль', 45000000)."""
    s = str(text or "").lower().replace(",", ".")
    deal = "Аренда" if ("аренд" in s or "снять" in s) else "Продажа"
    rooms = None
    m = re.search(r"(\d)\s*-?\s*(?:х\s*)?(?:комн|кк|к\b)", s)
    if m:
        rooms = int(m.group(1))
    elif "студи" in s:
        rooms = 1
    budget = None
    m = re.search(r"(?:до|бюджет|за)\s*(\d[\d .]*)\s*(млн|тыс|т\b)?", s)
    if m:
        budget = norm_price(m.group(1).strip() + " " + (m.group(2) or ""))
        if m.group(2) is None and budget is not None and budget < 1000:
            # «до 45» без единиц: для покупки — млн, для аренды — тыс.
            budget *= 1_000 if deal == "Аренда" else 1_000_000
    return deal, rooms, norm_district(s), budget


# ---------------------------------------------------------------------
#  Работа с базой
# ---------------------------------------------------------------------
def connect():
    new_db = not DB_PATH.exists()
    con = sqlite3.connect(DB_PATH)
    con.execute("PRAGMA foreign_keys = ON")
    if new_db:
        con.executescript((BASE / "schema.sql").read_text(encoding="utf-8"))
        con.executemany("INSERT INTO districts(name) VALUES (?)",
                        [(n,) for n in DISTRICT_NAMES])
    return con


def district_id(con, name):
    if not name:
        return None
    row = con.execute("SELECT district_id FROM districts WHERE name = ?", (name,)).fetchone()
    return row[0] if row else None


def upsert_client(con, name, phone, source, agent_id, created_at):
    """Добавляет клиента или возвращает id уже существующего (дубль по телефону)."""
    row = con.execute("SELECT client_id FROM clients WHERE phone = ?", (phone,)).fetchone()
    if row:
        stats["client_dups"] += 1
        con.execute("UPDATE clients SET agent_id = COALESCE(agent_id, ?) WHERE client_id = ?",
                    (agent_id, row[0]))
        return row[0]
    cur = con.execute(
        "INSERT INTO clients(full_name, phone, source, agent_id, created_at) VALUES (?,?,?,?,?)",
        (name or "Без имени", phone, source, agent_id, created_at))
    return cur.lastrowid


def add_request(con, client_id, deal, rooms, district, budget, created_at):
    did = district_id(con, district)
    exists = con.execute(
        "SELECT 1 FROM requests WHERE client_id = ? AND deal_type = ? AND district_id IS ? "
        "AND rooms IS ? AND budget_max IS ?", (client_id, deal, did, rooms, budget)).fetchone()
    if exists:
        return
    con.execute("INSERT INTO requests(client_id, deal_type, district_id, rooms, budget_max, "
                "created_at) VALUES (?,?,?,?,?,?)", (client_id, deal, did, rooms, budget, created_at))
    stats["requests"] += 1


def error(file, row_no, reason):
    stats["errors"] += 1
    errors.append({"файл": file, "строка": row_no, "причина": reason})


def read_rows(file_name, sheet=None):
    """Возвращает строки листа как словари {заголовок: значение}."""
    path = DATA_IN / file_name
    if not path.exists():
        return []
    wb = load_workbook(path, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h).strip() if h else "" for h in rows[0]]
    result = []
    for i, values in enumerate(rows[1:], start=2):
        if all(v is None or str(v).strip() == "" for v in values):
            continue
        result.append((i, dict(zip(header, values))))
    stats["rows_read"] += len(result)
    return result


# ---------------------------------------------------------------------
#  Загрузка отдельных таблиц
# ---------------------------------------------------------------------
def load_staff(con):
    agents = {}
    for _, r in read_rows(FILE_STAFF):
        name = norm_name(r["ФИО"])
        con.execute("INSERT OR IGNORE INTO agents(full_name, phone, team) VALUES (?,?,?)",
                    (name, norm_phone(r["Телефон"]), r["Отдел"]))
    for agent_id, full_name in con.execute("SELECT agent_id, full_name FROM agents"):
        agents[full_name.split()[0].lower()] = agent_id     # поиск по фамилии
    return agents


def agent_by(agents, text):
    key = str(text or "").strip().split(" ")[0].rstrip(".").lower()
    return agents.get(key)


def load_objects(con, agents, file_name, cols, legacy_map=None, sheet=None):
    for row_no, r in read_rows(file_name, sheet):
        deal = norm_deal_type(r.get(cols["deal"]))
        price = norm_price(r.get(cols["price"]))
        address = str(r.get(cols["address"]) or "").strip()
        phone = norm_phone(r.get(cols["phone"]))
        listed = norm_date(r.get(cols["date"]))
        if not (deal and price and address and listed):
            error(file_name, row_no, "нет типа сделки, цены, адреса или даты")
            continue
        if phone is None:
            error(file_name, row_no, f"некорректный телефон собственника: {r.get(cols['phone'])}")
            continue
        agent_id = agent_by(agents, r.get(cols["agent"]))
        owner_id = upsert_client(con, norm_name(r.get(cols["owner"])), phone,
                                 "Собственник", agent_id, listed)
        floor, floors_total = parse_floor(r.get(cols["floor"]))
        m = re.search(r"\d+", str(r.get(cols["rooms"]) or ""))
        rooms = int(m.group(0)) if m else None
        area = norm_area(r.get(cols["area"]))
        cur = con.execute(
            "INSERT OR IGNORE INTO objects(deal_type, district_id, address, rooms, area, floor, "
            "floors_total, finish, price, owner_id, agent_id, status, listed_at) "
            "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (deal, district_id(con, norm_district(r.get(cols["district"]))), address, rooms, area,
             floor, floors_total, norm_finish(r.get(cols["finish"])),
             price, owner_id, agent_id, norm_status(r.get(cols["status"])), listed))
        if cur.rowcount == 0:                       # такой объект уже есть в базе
            stats["object_dups"] += 1
            object_id = con.execute(
                "SELECT object_id FROM objects WHERE deal_type = ? AND address = ? "
                "AND rooms IS ? AND area IS ?", (deal, address, rooms, area)).fetchone()[0]
        else:
            object_id = cur.lastrowid
        if legacy_map is not None and r.get("№") is not None:
            legacy_map.setdefault(int(r["№"]), object_id)


def load_clients(con, agents, file_name, cols, source_default=None):
    for row_no, r in read_rows(file_name):
        phone = norm_phone(r.get(cols["phone"]))
        created = norm_date(r.get(cols["date"]))
        if phone is None or created is None:
            error(file_name, row_no, f"некорректный телефон или дата: {r.get(cols['phone'])}")
            continue
        source = norm_source(r.get(cols["source"])) if cols.get("source") else source_default
        client_id = upsert_client(con, norm_name(r.get(cols["name"])), phone,
                                  source or source_default, agent_by(agents, r.get(cols["agent"])),
                                  created)
        text = r.get(cols["request"])
        if text:
            deal, rooms, district, budget = parse_request(text)
            if rooms or district or budget:          # «консультация», «цена?» — не заявка
                add_request(con, client_id, deal, rooms, district, budget, created)


def load_deals(con, agents, legacy_map):
    for row_no, r in read_rows(FILE_DEALS):
        object_id = legacy_map.get(int(r["Объект №"])) if r.get("Объект №") else None
        phone = norm_phone(r.get("Телефон"))
        deal_date = norm_date(r.get("Дата сделки"))
        if not (object_id and phone and deal_date):
            error(FILE_DEALS, row_no, "не найден объект, телефон или дата сделки")
            continue
        agent_id = agent_by(agents, r.get("Агент"))
        client_id = upsert_client(con, norm_name(r.get("Покупатель / арендатор")), phone,
                                  "Сделка", agent_id, deal_date)
        con.execute("INSERT OR IGNORE INTO deals(object_id, client_id, agent_id, deal_date, "
                    "price_final, commission) VALUES (?,?,?,?,?,?)",
                    (object_id, client_id, agent_id, deal_date, norm_price(r.get("Цена сделки")),
                     norm_price(r.get("Комиссия"))))
        new_status = "Сдан" if con.execute("SELECT deal_type FROM objects WHERE object_id = ?",
                                           (object_id,)).fetchone()[0] == "Аренда" else "Продан"
        con.execute("UPDATE objects SET status = ? WHERE object_id = ?", (new_status, object_id))


def main():
    print("=== Импорт данных в базу vitrina.db ===")
    con = connect()
    agents = load_staff(con)
    legacy_map = {}

    load_objects(con, agents, FILE_OBJECTS, legacy_map=legacy_map, cols={
        "date": "Дата", "deal": "Сделка", "district": "Район", "address": "Адрес / ЖК",
        "rooms": "Комн", "area": "Площадь", "floor": "Этаж", "finish": "Отделка",
        "price": "Цена", "owner": "Собственник", "phone": "Тел. собственника",
        "agent": "Агент", "status": "Статус"})
    load_clients(con, agents, FILE_CALLS, cols={
        "date": "Дата", "name": "Имя", "phone": "Телефон", "source": "Откуда",
        "request": "Что ищет", "agent": "Агент"})
    load_clients(con, agents, FILE_INSTA, source_default="Instagram", cols={
        "date": "Дата", "name": "Ник / имя", "phone": "Номер", "request": "Запрос",
        "agent": "Кто ведёт"})
    load_deals(con, agents, legacy_map)

    # новые данные, которые офис-менеджер вносит через единый шаблон
    if (DATA_IN / FILE_TEMPLATE).exists():
        load_template(con, agents)

    con.commit()

    with open(ERRORS_CSV, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=["файл", "строка", "причина"], delimiter=";")
        writer.writeheader()
        writer.writerows(errors)

    totals = {t: con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
              for t in ("objects", "clients", "requests", "deals", "agents")}
    con.close()

    print(f"Прочитано строк из Excel ............ {stats['rows_read']}")
    print(f"Исправлено номеров телефонов ........ {stats['phones_fixed']}")
    print(f"Объединено дублей клиентов .......... {stats['client_dups']}")
    print(f"Пропущено повторов объектов ......... {stats['object_dups']}")
    print(f"Сформировано заявок на подбор ....... {stats['requests']}")
    print(f"Строк с ошибками (import_errors.csv)  {stats['errors']}")
    print("--- Итого в базе ---")
    print(f"Объектов: {totals['objects']} | Клиентов: {totals['clients']} | "
          f"Заявок: {totals['requests']} | Сделок: {totals['deals']} | Агентов: {totals['agents']}")


def load_template(con, agents):
    """Шаблон_ввода.xlsx: лист «Объекты» и лист «Клиенты» (значения выбираются
    из выпадающих списков, поэтому сложная нормализация не требуется)."""
    load_objects(con, agents, FILE_TEMPLATE, sheet="Объекты", cols={
        "date": "Дата", "deal": "Тип сделки", "district": "Район", "address": "Адрес",
        "rooms": "Комнат", "area": "Площадь, м²", "floor": "Этаж / этажность",
        "finish": "Отделка", "price": "Цена, ₸", "owner": "Собственник",
        "phone": "Телефон собственника", "agent": "Агент", "status": "Статус"})
    for row_no, r in read_rows(FILE_TEMPLATE, "Клиенты"):
        phone = norm_phone(r.get("Телефон"))
        created = norm_date(r.get("Дата"))
        if phone is None or created is None:
            error(FILE_TEMPLATE, row_no, "некорректный телефон или дата")
            continue
        client_id = upsert_client(con, norm_name(r.get("ФИО клиента")), phone,
                                  r.get("Источник"), agent_by(agents, r.get("Агент")), created)
        if r.get("Ищет"):
            add_request(con, client_id, norm_deal_type(r["Ищет"]),
                        int(r["Комнат"]) if r.get("Комнат") else None, r.get("Район"),
                        norm_price(r.get("Бюджет до, ₸")), created)


if __name__ == "__main__":
    main()
