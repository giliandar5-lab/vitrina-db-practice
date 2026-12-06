"""
weekly_report.py — автоматическое формирование еженедельного отчёта офиса
в формате Excel на основе базы vitrina.db.

Листы отчёта:
  «Сводка»  — ключевые показатели недели и средняя цена 1 м² по районам (с диаграммой);
  «Подбор»  — активные заявки клиентов и подходящие под них объекты;
  «Агенты»  — нагрузка и результаты агентов;
  «Объекты» — актуальный список активных объектов.

Телефоны клиентов в отчёте маскируются (+7 701 *** ** 78) —
требование Закона РК «О персональных данных и их защите».

Запуск:
  python weekly_report.py                                  (текущая неделя)
  python weekly_report.py --start 2026-11-30 --end 2026-12-04
"""
import argparse
import sqlite3
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.formatting.rule import DataBarRule

BASE = Path(__file__).resolve().parent
DB_PATH = BASE / "vitrina.db"
OUT_DIR = BASE / "reports"

DARK = "1F2A2E"
ACCENT = "C8462B"
LIGHT = "F2EEE6"
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
MONEY = '#,##0" ₸"'


def mask_phone(phone):
    """+77012345678 -> +7 701 *** ** 78"""
    if not phone or len(phone) != 12:
        return phone
    return f"{phone[:2]} {phone[2:5]} *** ** {phone[-2:]}"


def header_row(ws, row, titles, widths=None):
    for col, title in enumerate(titles, start=1):
        cell = ws.cell(row=row, column=col, value=title)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=DARK)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        if widths:
            ws.column_dimensions[cell.column_letter].width = widths[col - 1]
    ws.row_dimensions[row].height = 30


def data_rows(ws, start_row, rows, formats=None):
    for r, values in enumerate(rows, start=start_row):
        for c, value in enumerate(values, start=1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.border = BORDER
            if formats and formats.get(c):
                cell.number_format = formats[c]
            if r % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=LIGHT)
    return start_row + len(rows) - 1


def title_block(ws, title, period):
    ws["A1"] = "ТОО «ВИТРИНА FAMILY» · офис на пр. Мангилик Ел, 17"
    ws["A1"].font = Font(size=9, color="7F7F7F")
    ws["A2"] = title
    ws["A2"].font = Font(size=15, bold=True, color=DARK)
    ws["A3"] = period
    ws["A3"].font = Font(size=10, italic=True, color=ACCENT)


def sheet_summary(wb, con, d1, d2, period):
    ws = wb.active
    ws.title = "Сводка"
    title_block(ws, "Еженедельный отчёт офиса", period)

    q = lambda sql, *p: con.execute(sql, p).fetchone()[0]
    kpi = [
        ("Новых объектов за неделю", q("SELECT COUNT(*) FROM objects WHERE listed_at BETWEEN ? AND ?", d1, d2)),
        ("Новых клиентов за неделю", q("SELECT COUNT(*) FROM clients WHERE created_at BETWEEN ? AND ? "
                                       "AND source <> 'Собственник'", d1, d2)),
        ("Активных объектов в базе", q("SELECT COUNT(*) FROM objects WHERE status = 'Активен'")),
        ("Активных заявок на подбор", q("SELECT COUNT(*) FROM requests WHERE status = 'Активна'")),
        ("Заявок, под которые есть варианты", q("SELECT COUNT(DISTINCT request_id) FROM v_matches")),
        ("Сделок за неделю", q("SELECT COUNT(*) FROM deals WHERE deal_date BETWEEN ? AND ?", d1, d2)),
        ("Комиссия за неделю, ₸", q("SELECT COALESCE(SUM(commission),0) FROM deals "
                                    "WHERE deal_date BETWEEN ? AND ?", d1, d2)),
    ]
    header_row(ws, 5, ["Показатель", "Значение"], widths=[40, 18, 4, 16, 14, 18])
    last = data_rows(ws, 6, kpi, formats={2: "#,##0"})
    ws.cell(row=last, column=2).number_format = MONEY
    for r in range(6, last + 1):
        ws.cell(row=r, column=2).font = Font(bold=True)
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="right")

    ws["D5"] = None
    header_row_at(ws, 5, 4, ["Район", "Объектов", "Ср. цена 1 м²"])
    rows = con.execute("SELECT district, objects_cnt, avg_price_m2 FROM v_price_per_m2 "
                       "ORDER BY avg_price_m2 DESC").fetchall()
    for i, (name, cnt, price) in enumerate(rows, start=6):
        for j, value in enumerate((name, cnt, price), start=4):
            cell = ws.cell(row=i, column=j, value=value)
            cell.border = BORDER
            if j == 6:
                cell.number_format = MONEY
            if i % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=LIGHT)

    chart = BarChart()
    chart.type = "bar"
    chart.style = 2
    chart.title = "Средняя цена 1 м² (продажа), ₸"
    chart.y_axis.numFmt = "#,##0"
    chart.y_axis.majorGridlines = None
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.legend = None
    data = Reference(ws, min_col=6, min_row=5, max_row=5 + len(rows))
    cats = Reference(ws, min_col=4, min_row=6, max_row=5 + len(rows))
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.series[0].graphicalProperties.solidFill = ACCENT
    chart.series[0].graphicalProperties.line.solidFill = ACCENT
    from openpyxl.chart.label import DataLabelList
    chart.series[0].dLbls = DataLabelList()
    chart.series[0].dLbls.showVal = True
    chart.series[0].dLbls.showSerName = False
    chart.series[0].dLbls.showCatName = False
    chart.series[0].dLbls.showLegendKey = False
    chart.series[0].dLbls.position = "outEnd"
    chart.series[0].dLbls.numFmt = "#,##0"
    chart.height, chart.width = 7.2, 16.5
    ws.add_chart(chart, "A15")
    ws.sheet_view.showGridLines = False


def header_row_at(ws, row, col0, titles):
    for k, title in enumerate(titles):
        cell = ws.cell(row=row, column=col0 + k, value=title)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=DARK)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def sheet_matches(wb, con, period):
    ws = wb.create_sheet("Подбор")
    title_block(ws, "Подбор объектов по активным заявкам", period)
    header_row(ws, 5, ["Заявка №", "Клиент", "Телефон", "Ищет", "Район", "Комнат",
                       "Бюджет до", "Подходит объектов", "Лучшие варианты (№ объекта)"],
               widths=[10, 26, 18, 10, 12, 9, 15, 12, 28])
    sql = """
        SELECT r.request_id, c.full_name, c.phone,
               CASE r.deal_type WHEN 'Продажа' THEN 'Покупка' ELSE 'Аренда' END,
               COALESCE(d.name, 'любой'), r.rooms, r.budget_max,
               (SELECT COUNT(*) FROM v_matches m WHERE m.request_id = r.request_id) AS cnt
        FROM requests r
        JOIN clients c ON c.client_id = r.client_id
        LEFT JOIN districts d ON d.district_id = r.district_id
        WHERE r.status = 'Активна'
        ORDER BY r.created_at DESC, r.request_id DESC"""
    best_sql = """SELECT object_id FROM v_matches WHERE request_id = ?
                  ORDER BY ABS(price - COALESCE(budget_max, price)) LIMIT 3"""
    rows = []
    for req_id, name, phone, want, district, rooms, budget, cnt in con.execute(sql).fetchall():
        best = ", ".join(str(x[0]) for x in con.execute(best_sql, (req_id,)))
        rows.append((req_id, name, mask_phone(phone), want, district, rooms, budget, cnt,
                     best or "—"))
    last = data_rows(ws, 6, rows, formats={7: MONEY})
    ws.conditional_formatting.add(f"H6:H{last}", DataBarRule(start_type="min", end_type="max",
                                                             color=ACCENT))
    ws.freeze_panes = "A6"
    ws.auto_filter.ref = f"A5:I{last}"


def sheet_agents(wb, con, d1, d2, period):
    ws = wb.create_sheet("Агенты")
    title_block(ws, "Нагрузка и результаты агентов", period)
    header_row(ws, 5, ["Агент", "Отдел", "Активных объектов", "Заявок в работе",
                       "Сделок за неделю", "Сделок всего"], widths=[28, 18, 12, 12, 12, 12])
    rows = con.execute("""
        SELECT s.full_name, s.team, s.active_objects, s.active_requests,
               (SELECT COUNT(*) FROM deals x WHERE x.agent_id = s.agent_id
                 AND x.deal_date BETWEEN ? AND ?), s.deals_total
        FROM v_agent_stats s ORDER BY s.deals_total DESC, s.active_objects DESC""",
                       (d1, d2)).fetchall()
    data_rows(ws, 6, rows)
    ws.freeze_panes = "A6"


def sheet_objects(wb, con, period):
    ws = wb.create_sheet("Объекты")
    title_block(ws, "Активные объекты", period)
    header_row(ws, 5, ["№", "Сделка", "Район", "Адрес", "Комн.", "Площадь, м²", "Этаж",
                       "Отделка", "Цена", "Агент", "В базе с"],
               widths=[6, 10, 11, 36, 7, 11, 8, 20, 15, 24, 11])
    rows = con.execute("""
        SELECT o.object_id, o.deal_type, d.name, o.address, o.rooms, o.area,
               o.floor || '/' || COALESCE(o.floors_total, '?'), o.finish, o.price,
               a.full_name, strftime('%d.%m.%Y', o.listed_at)
        FROM objects o
        LEFT JOIN districts d ON d.district_id = o.district_id
        LEFT JOIN agents a ON a.agent_id = o.agent_id
        WHERE o.status = 'Активен'
        ORDER BY o.listed_at DESC""").fetchall()
    last = data_rows(ws, 6, rows, formats={6: "0.0", 9: MONEY})
    ws.freeze_panes = "A6"
    ws.auto_filter.ref = f"A5:K{last}"


def main():
    parser = argparse.ArgumentParser(description="Еженедельный отчёт офиса")
    today = date.today()
    monday = today - timedelta(days=today.weekday())
    parser.add_argument("--start", default=monday.isoformat())
    parser.add_argument("--end", default=(monday + timedelta(days=4)).isoformat())
    args = parser.parse_args()

    d1, d2 = args.start, args.end
    period = (f"Период: {date.fromisoformat(d1):%d.%m.%Y} – {date.fromisoformat(d2):%d.%m.%Y}")
    con = sqlite3.connect(DB_PATH)

    wb = Workbook()
    sheet_summary(wb, con, d1, d2, period)
    sheet_matches(wb, con, period)
    sheet_agents(wb, con, d1, d2, period)
    sheet_objects(wb, con, period)
    con.close()

    OUT_DIR.mkdir(exist_ok=True)
    out = OUT_DIR / f"Отчёт_офиса_{d1}_{d2}.xlsx"
    wb.save(out)
    print(f"Отчёт сформирован: reports/{out.name}")


if __name__ == "__main__":
    main()
