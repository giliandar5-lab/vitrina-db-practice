"""
make_template.py — создаёт единый шаблон ввода данных «Шаблон_ввода.xlsx»
для офис-менеджера. Значения типа сделки, района, отделки, статуса,
источника и агента выбираются из выпадающих списков, поэтому ошибки
написания («есиль р-н», «Есильский», «ЕСИЛЬ») больше не возникают.

Запуск:  python make_template.py
"""
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

BASE = Path(__file__).resolve().parent
OUT = BASE / "data_in" / "Шаблон_ввода.xlsx"

LISTS = {
    "Тип сделки": ["Продажа", "Аренда"],
    "Ищет": ["Покупка", "Аренда"],
    "Район": ["Есиль", "Алматы", "Сарыарка", "Байконыр", "Нура"],
    "Отделка": ["Черновая", "Чистовая", "Дизайнерский ремонт"],
    "Статус": ["Активен", "Задаток", "Продан", "Сдан", "Снят"],
    "Источник": ["Звонок", "Instagram", "Krisha.kz", "Сайт ivitrina.kz", "Рекомендация", "2ГИС"],
}

OBJECT_COLS = [("Дата", 12), ("Тип сделки", 12), ("Район", 12), ("Адрес", 34), ("Комнат", 8),
               ("Площадь, м²", 12), ("Этаж / этажность", 15), ("Отделка", 20), ("Цена, ₸", 14),
               ("Собственник", 24), ("Телефон собственника", 20), ("Агент", 22), ("Статус", 11)]
CLIENT_COLS = [("Дата", 12), ("ФИО клиента", 26), ("Телефон", 16), ("Источник", 16),
               ("Ищет", 10), ("Район", 12), ("Комнат", 8), ("Бюджет до, ₸", 14), ("Агент", 22)]

HEAD_FILL = PatternFill("solid", fgColor="1F2A2E")
HEAD_FONT = Font(bold=True, color="FFFFFF")
THIN = Side(style="thin", color="B7B7B7")


def agent_names():
    staff = BASE / "data_in" / "Сотрудники.xlsx"
    if not staff.exists():
        return []
    ws = load_workbook(staff).worksheets[0]
    return [row[0] for row in ws.iter_rows(min_row=2, values_only=True) if row[0]]


def build_sheet(ws, columns, lists_ws, rows=300):
    for i, (title, width) in enumerate(columns, start=1):
        cell = ws.cell(row=1, column=i, value=title)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
        ws.column_dimensions[cell.column_letter].width = width
        letter = cell.column_letter
        rng = f"{letter}2:{letter}{rows + 1}"
        if title in lists_ws:                                  # выпадающий список
            dv = DataValidation(type="list", formula1=lists_ws[title], allow_blank=True,
                                showErrorMessage=True, errorTitle="Неверное значение",
                                error="Выберите значение из списка")
            ws.add_data_validation(dv)
            dv.add(rng)
        elif title == "Дата":
            dv = DataValidation(type="date", operator="greaterThan", formula1="DATE(2020,1,1)",
                                showErrorMessage=True, error="Введите дату в формате ДД.ММ.ГГГГ")
            ws.add_data_validation(dv)
            dv.add(rng)
            for r in range(2, rows + 2):
                ws[f"{letter}{r}"].number_format = "DD.MM.YYYY"
        elif title.startswith("Телефон"):
            dv = DataValidation(type="textLength", operator="equal", formula1="12",
                                showInputMessage=True, promptTitle="Формат телефона",
                                prompt="+7XXXXXXXXXX (12 символов)", showErrorMessage=True,
                                error="Номер должен быть в формате +77011234567")
            ws.add_data_validation(dv)
            dv.add(rng)
        elif title.startswith("Цена") or title.startswith("Бюджет"):
            for r in range(2, rows + 2):
                ws[f"{letter}{r}"].number_format = '#,##0" ₸"'
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 32
    ws.auto_filter.ref = f"A1:{ws.cell(row=1, column=len(columns)).column_letter}{rows + 1}"


def main():
    wb = Workbook()
    ws_obj = wb.active
    ws_obj.title = "Объекты"
    ws_cli = wb.create_sheet("Клиенты")
    ws_lists = wb.create_sheet("Списки")

    lists = dict(LISTS)
    lists["Агент"] = agent_names()
    refs = {}
    for col, (name, values) in enumerate(lists.items(), start=1):
        letter = ws_lists.cell(row=1, column=col).column_letter
        ws_lists.cell(row=1, column=col, value=name).font = Font(bold=True)
        for r, value in enumerate(values, start=2):
            ws_lists.cell(row=r, column=col, value=value)
        refs[name] = f"Списки!${letter}$2:${letter}${len(values) + 1}"
    ws_lists.sheet_state = "hidden"

    build_sheet(ws_obj, OBJECT_COLS, refs)
    build_sheet(ws_cli, CLIENT_COLS, refs)
    OUT.parent.mkdir(exist_ok=True)
    wb.save(OUT)
    print(f"Шаблон создан: {OUT.name}")


if __name__ == "__main__":
    main()
