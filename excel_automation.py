import openpyxl
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
import random
from datetime import datetime, timedelta

wb = Workbook()

# ── SHEET 1: RAW DATA ──────────────────────────────────────────────────────────
ws_data = wb.active
ws_data.title = "Dane Sprzedaży"

header_fill = PatternFill("solid", fgColor="1F3864")
header_font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
alt_fill    = PatternFill("solid", fgColor="EAF0FB")
border_thin = Border(
    left=Side(style="thin", color="B0B8C9"),
    right=Side(style="thin", color="B0B8C9"),
    top=Side(style="thin", color="B0B8C9"),
    bottom=Side(style="thin", color="B0B8C9"),
)

headers = ["Data", "Miesiąc", "Produkt", "Kategoria",
           "Sprzedaż (PLN)", "Koszty (PLN)", "Zysk (PLN)", "Marża (%)"]
col_widths = [14, 12, 20, 16, 16, 14, 14, 12]

for col, (h, w) in enumerate(zip(headers, col_widths), 1):
    cell = ws_data.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border_thin
    ws_data.column_dimensions[get_column_letter(col)].width = w

ws_data.row_dimensions[1].height = 28

products = {
    "Laptop Pro X":      ("Elektronika", 4200, 2800),
    "Mysz Bezprzewodowa":("Elektronika",  180,   90),
    "Klawiatura Mech":   ("Elektronika",  350,  180),
    "Monitor 27\"":      ("Elektronika", 1200,  750),
    "Słuchawki BT":      ("Elektronika",  420,  210),
    "Biurko Regulowane": ("Meble",       1800,  900),
    "Krzesło Ergonomiczne":("Meble",     2400, 1400),
    "Lampa Biurkowa":    ("Meble",        280,  140),
    "Organizer":         ("Akcesoria",   120,   55),
    "Podstawka Laptopa": ("Akcesoria",   240,  110),
}

months = ["Styczeń","Luty","Marzec","Kwiecień","Maj","Czerwiec",
          "Lipiec","Sierpień","Wrzesień","Październik","Listopad","Grudzień"]

random.seed(42)
start_date = datetime(2024, 1, 1)
rows = []
for i in range(120):
    date = start_date + timedelta(days=random.randint(0, 364))
    month = months[date.month - 1]
    product = random.choice(list(products.keys()))
    category, base_price, base_cost = products[product]
    qty = random.randint(1, 15)
    sprzedaz = round(base_price * qty * random.uniform(0.9, 1.1), 2)
    koszty   = round(base_cost  * qty * random.uniform(0.9, 1.1), 2)
    rows.append((date.strftime("%d.%m.%Y"), month, product, category,
                 sprzedaz, koszty))

rows.sort(key=lambda x: datetime.strptime(x[0], "%d.%m.%Y"))

for r_idx, (date, month, product, category, sprzedaz, koszty) in enumerate(rows, 2):
    fill = alt_fill if r_idx % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
    values = [date, month, product, category, sprzedaz, koszty,
              f"=E{r_idx}-F{r_idx}", f"=G{r_idx}/E{r_idx}"]
    for c_idx, val in enumerate(values, 1):
        cell = ws_data.cell(row=r_idx, column=c_idx, value=val)
        cell.fill = fill
        cell.border = border_thin
        cell.font = Font(name="Arial", size=10)
        cell.alignment = Alignment(horizontal="center" if c_idx in (1,2,4,8) else "right"
                                   if c_idx in (5,6,7) else "left")
        if c_idx in (5, 6, 7):
            cell.number_format = '#,##0.00 "PLN"'
        if c_idx == 8:
            cell.number_format = '0.0%'

# Conditional formatting – marża
last_row = len(rows) + 1
ws_data.conditional_formatting.add(
    f"H2:H{last_row}",
    ColorScaleRule(start_type="min", start_color="FF6B6B",
                   mid_type="percentile", mid_value=50, mid_color="FFE66D",
                   end_type="max", end_color="6BCB77")
)

ws_data.freeze_panes = "A2"

# ── SHEET 2: DASHBOARD ────────────────────────────────────────────────────────
ws_dash = wb.create_sheet("Dashboard")
ws_dash.sheet_view.showGridLines = False

# Title
ws_dash.merge_cells("A1:L1")
title_cell = ws_dash["A1"]
title_cell.value = "📊 RAPORT SPRZEDAŻY 2024"
title_cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=20)
title_cell.fill = PatternFill("solid", fgColor="1F3864")
title_cell.alignment = Alignment(horizontal="center", vertical="center")
ws_dash.row_dimensions[1].height = 45

ws_dash.merge_cells("A2:L2")
ws_dash["A2"].value = f"Wygenerowano: {datetime.now().strftime('%d.%m.%Y %H:%M')}"
ws_dash["A2"].font = Font(italic=True, color="888888", name="Arial", size=10)
ws_dash["A2"].alignment = Alignment(horizontal="center")
ws_dash["A2"].fill = PatternFill("solid", fgColor="F0F4FF")

# KPI cards
def make_kpi(ws, start_col, label, formula, fmt, color):
    col = get_column_letter(start_col)
    col2 = get_column_letter(start_col + 2)
    ws.merge_cells(f"{col}4:{col2}4")
    ws.merge_cells(f"{col}5:{col2}5")
    ws.merge_cells(f"{col}6:{col2}6")
    label_cell = ws[f"{col}4"]
    label_cell.value = label
    label_cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    label_cell.fill = PatternFill("solid", fgColor=color)
    label_cell.alignment = Alignment(horizontal="center", vertical="center")
    val_cell = ws[f"{col}5"]
    val_cell.value = formula
    val_cell.number_format = fmt
    val_cell.font = Font(bold=True, color="1F3864", name="Arial", size=16)
    val_cell.fill = PatternFill("solid", fgColor="FFFFFF")
    val_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 24
    ws.row_dimensions[5].height = 36
    ws.row_dimensions[6].height = 8
    for r in range(4, 7):
        for c in range(start_col, start_col + 3):
            ws.cell(row=r, column=c).border = border_thin

make_kpi(ws_dash, 1,  "💰 Łączna Sprzedaż",
         f"=SUM('Dane Sprzedaży'!E2:E{last_row})", '#,##0.00 "PLN"', "2E75B6")
make_kpi(ws_dash, 4,  "📦 Liczba Transakcji",
         f"=COUNTA('Dane Sprzedaży'!A2:A{last_row})", "#,##0", "70AD47")
make_kpi(ws_dash, 7,  "💸 Łączny Zysk",
         f"=SUM('Dane Sprzedaży'!G2:G{last_row})", '#,##0.00 "PLN"', "ED7D31")
make_kpi(ws_dash, 10, "📈 Śr. Marża",
         f"=AVERAGE('Dane Sprzedaży'!H2:H{last_row})", "0.0%", "9B59B6")

# ── SHEET 3: PIVOT BY MONTH ───────────────────────────────────────────────────
ws_pivot = wb.create_sheet("Analiza Miesięczna")
ws_pivot.sheet_view.showGridLines = False

ws_pivot.merge_cells("A1:E1")
ws_pivot["A1"].value = "SPRZEDAŻ WEDŁUG MIESIĘCY"
ws_pivot["A1"].font = Font(bold=True, color="FFFFFF", name="Arial", size=14)
ws_pivot["A1"].fill = PatternFill("solid", fgColor="1F3864")
ws_pivot["A1"].alignment = Alignment(horizontal="center", vertical="center")
ws_pivot.row_dimensions[1].height = 32

pivot_headers = ["Miesiąc", "Sprzedaż (PLN)", "Koszty (PLN)", "Zysk (PLN)", "Marża (%)"]
pivot_col_w   = [18, 18, 16, 16, 12]
for c, (h, w) in enumerate(zip(pivot_headers, pivot_col_w), 1):
    cell = ws_pivot.cell(row=2, column=c, value=h)
    cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    cell.fill = PatternFill("solid", fgColor="2E75B6")
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border_thin
    ws_pivot.column_dimensions[get_column_letter(c)].width = w
ws_pivot.row_dimensions[2].height = 24

for r_idx, month in enumerate(months, 3):
    fill = PatternFill("solid", fgColor="EAF0FB" if r_idx % 2 == 0 else "FFFFFF")
    criteriarange = f"'Dane Sprzedaży'!B2:B{last_row}"
    sumrange_e    = f"'Dane Sprzedaży'!E2:E{last_row}"
    sumrange_f    = f"'Dane Sprzedaży'!F2:F{last_row}"
    sumrange_g    = f"'Dane Sprzedaży'!G2:G{last_row}"
    formulas = [
        month,
        f'=SUMIF({criteriarange},A{r_idx},{sumrange_e})',
        f'=SUMIF({criteriarange},A{r_idx},{sumrange_f})',
        f'=SUMIF({criteriarange},A{r_idx},{sumrange_g})',
        f'=IF(B{r_idx}=0,0,D{r_idx}/B{r_idx})',
    ]
    formats = [None, '#,##0.00 "PLN"', '#,##0.00 "PLN"', '#,##0.00 "PLN"', '0.0%']
    for c, (val, fmt) in enumerate(zip(formulas, formats), 1):
        cell = ws_pivot.cell(row=r_idx, column=c, value=val)
        cell.fill = fill
        cell.border = border_thin
        cell.font = Font(name="Arial", size=10)
        cell.alignment = Alignment(horizontal="center" if c in (1,5) else "right")
        if fmt:
            cell.number_format = fmt

# Total row
total_row = len(months) + 3
ws_pivot.cell(row=total_row, column=1, value="RAZEM").font = Font(bold=True, name="Arial", size=11)
for c, (formula, fmt) in enumerate([
    (f"=SUM(B3:B{total_row-1})", '#,##0.00 "PLN"'),
    (f"=SUM(C3:C{total_row-1})", '#,##0.00 "PLN"'),
    (f"=SUM(D3:D{total_row-1})", '#,##0.00 "PLN"'),
    (f"=AVERAGE(E3:E{total_row-1})", '0.0%'),
], start=2):
    cell = ws_pivot.cell(row=total_row, column=c, value=formula)
    cell.font = Font(bold=True, name="Arial", size=11)
    cell.fill = PatternFill("solid", fgColor="1F3864")
    cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    cell.number_format = fmt
    cell.border = border_thin
    cell.alignment = Alignment(horizontal="right")
ws_pivot.cell(row=total_row, column=1).fill = PatternFill("solid", fgColor="1F3864")
ws_pivot.cell(row=total_row, column=1).font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
ws_pivot.cell(row=total_row, column=1).border = border_thin

# Bar chart
chart = BarChart()
chart.type = "col"
chart.title = "Sprzedaż i Zysk według Miesięcy"
chart.style = 10
chart.y_axis.title = "PLN"
chart.x_axis.title = "Miesiąc"
chart.width = 22
chart.height = 14

data_sales  = Reference(ws_pivot, min_col=2, min_row=2, max_row=total_row-1)
data_profit = Reference(ws_pivot, min_col=4, min_row=2, max_row=total_row-1)
cats        = Reference(ws_pivot, min_col=1, min_row=3, max_row=total_row-1)
chart.add_data(data_sales,  titles_from_data=True)
chart.add_data(data_profit, titles_from_data=True)
chart.set_categories(cats)
chart.series[0].graphicalProperties.solidFill = "2E75B6"
chart.series[1].graphicalProperties.solidFill = "70AD47"
ws_pivot.add_chart(chart, "G2")

# ── SHEET 4: CATEGORY ANALYSIS ────────────────────────────────────────────────
ws_cat = wb.create_sheet("Analiza Kategorii")
ws_cat.sheet_view.showGridLines = False

ws_cat.merge_cells("A1:D1")
ws_cat["A1"].value = "SPRZEDAŻ WEDŁUG KATEGORII"
ws_cat["A1"].font = Font(bold=True, color="FFFFFF", name="Arial", size=14)
ws_cat["A1"].fill = PatternFill("solid", fgColor="1F3864")
ws_cat["A1"].alignment = Alignment(horizontal="center", vertical="center")
ws_cat.row_dimensions[1].height = 32

cat_headers = ["Kategoria", "Sprzedaż (PLN)", "Zysk (PLN)", "Udział (%)"]
for c, h in enumerate(cat_headers, 1):
    cell = ws_cat.cell(row=2, column=c, value=h)
    cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    cell.fill = PatternFill("solid", fgColor="ED7D31")
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border_thin
    ws_cat.column_dimensions[get_column_letter(c)].width = 20

categories = list(set(v[0] for v in products.values()))
for r_idx, cat in enumerate(sorted(categories), 3):
    fill = PatternFill("solid", fgColor="FFF3EA" if r_idx % 2 == 0 else "FFFFFF")
    criteriarange = f"'Dane Sprzedaży'!D2:D{last_row}"
    total_sales   = f"SUM('Dane Sprzedaży'!E2:E{last_row})"
    vals = [
        cat,
        f'=SUMIF({criteriarange},A{r_idx},\'Dane Sprzedaży\'!E2:E{last_row})',
        f'=SUMIF({criteriarange},A{r_idx},\'Dane Sprzedaży\'!G2:G{last_row})',
        f'=B{r_idx}/({total_sales})',
    ]
    fmts = [None, '#,##0.00 "PLN"', '#,##0.00 "PLN"', '0.0%']
    for c, (val, fmt) in enumerate(zip(vals, fmts), 1):
        cell = ws_cat.cell(row=r_idx, column=c, value=val)
        cell.fill = fill
        cell.border = border_thin
        cell.font = Font(name="Arial", size=10)
        cell.alignment = Alignment(horizontal="left" if c == 1 else "right")
        if fmt:
            cell.number_format = fmt

wb.save("/home/claude/raport_sprzedazy.xlsx")
print("Plik zapisany!")
