import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()

BRAIDERS = [f"Braider{i}" for i in range(1, 31)]
SERVICES = [
    ("Box Braids", 150),
    ("Knotless Braids", 200),
    ("Cornrows", 80),
    ("Senegalese Twists", 180),
    ("Passion Twists", 160),
    ("Goddess Braids", 220),
    ("Lemonade Braids", 170),
    ("Fulani Braids", 190),
    ("Feed-In Braids", 120),
    ("Micro Braids", 250),
]

thin = Side(style="thin")
brd = Border(left=thin, right=thin, top=thin, bottom=thin)

def fill(c): return PatternFill("solid", fgColor=c)

def style(cell, bg=None, fg="000000", bold=False, h="center", locked=True, fmt=None):
    if bg: cell.fill = fill(bg)
    cell.font = Font(color=fg, bold=bold)
    cell.alignment = Alignment(horizontal=h, vertical="center")
    cell.border = brd
    cell.protection = Protection(locked=locked)
    if fmt: cell.number_format = fmt

DARK  = "2F4F4F"
GREEN = "4A7C59"
GOLD  = "FFD700"
BROWN = "8B4513"
BLUE  = "1C3A5E"
GRAY  = "F2F2F2"

# ══════════════════════════════════════════════════════════════════════
# ЛИСТ 1: Setup
# ══════════════════════════════════════════════════════════════════════
ws_setup = wb.active
ws_setup.title = "Setup"

ws_setup.merge_cells("A1:E1")
ws_setup["A1"] = "SALON SETUP — Braiders & Services"
style(ws_setup["A1"], DARK, "FFFFFF", True)
ws_setup.row_dimensions[1].height = 28

for c, h in enumerate(["#", "Braider Name", "#", "Service", "Base Price ($)"], 1):
    style(ws_setup.cell(row=2, column=c, value=h), GREEN, "FFFFFF", True)

for i in range(30):
    row = i + 3
    ws_setup.cell(row=row, column=1, value=i+1).border = brd
    style(ws_setup.cell(row=row, column=2, value=BRAIDERS[i]), h="left", locked=False)
    if i < len(SERVICES):
        ws_setup.cell(row=row, column=3, value=i+1).border = brd
        style(ws_setup.cell(row=row, column=4, value=SERVICES[i][0]), h="left", locked=False)
        cell = ws_setup.cell(row=row, column=5, value=SERVICES[i][1])
        style(cell, locked=False, fmt='"$"#,##0.00')

# Именованные диапазоны для динамики
# Braiders: Setup!$B$3:$B$1000 — можно добавлять сколько угодно
ws_setup.column_dimensions["A"].width = 5
ws_setup.column_dimensions["B"].width = 20
ws_setup.column_dimensions["C"].width = 5
ws_setup.column_dimensions["D"].width = 25
ws_setup.column_dimensions["E"].width = 16

# Именованные диапазоны
wb.defined_names["BraiderList"] = openpyxl.workbook.defined_name.DefinedName(
    "BraiderList", attr_text="Setup!$B$3:$B$1000"
)
wb.defined_names["ServiceList"] = openpyxl.workbook.defined_name.DefinedName(
    "ServiceList", attr_text="Setup!$D$3:$D$1000"
)

# ══════════════════════════════════════════════════════════════════════
# ЛИСТ 2: Sales
# ══════════════════════════════════════════════════════════════════════
ws_sales = wb.create_sheet("Sales")

ws_sales.merge_cells("A1:F1")
ws_sales["A1"] = "SALES LOG — Enter services here"
style(ws_sales["A1"], DARK, "FFFFFF", True)
ws_sales.row_dimensions[1].height = 28

for c, h in enumerate(["#", "Date (M/D/YYYY)", "Service", "Price ($)", "Braider 1", "Braider 2"], 1):
    style(ws_sales.cell(row=2, column=c, value=h), GREEN, "FFFFFF", True)

# Validation
dv_svc = DataValidation(type="list", formula1="ServiceList",
    showDropDown=False, showErrorMessage=True,
    error="Choose from the list", errorTitle="Invalid Service")
ws_sales.add_data_validation(dv_svc)

dv_br = DataValidation(type="list", formula1="BraiderList",
    showDropDown=False, showErrorMessage=True,
    error="Choose from the list", errorTitle="Invalid Braider")
ws_sales.add_data_validation(dv_br)

dv_price = DataValidation(type="decimal", operator="greaterThan", formula1="0",
    showErrorMessage=True, error="Enter amount > 0", errorTitle="Invalid Price")
ws_sales.add_data_validation(dv_price)

for row in range(3, 503):
    ws_sales.cell(row=row, column=1, value=row-2).border = brd

    # Date
    cell = ws_sales.cell(row=row, column=2)
    cell.border = brd
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.protection = Protection(locked=False)
    cell.number_format = "M/D/YYYY"

    # Service — выпадающий список + XLOOKUP для цены
    cell = ws_sales.cell(row=row, column=3)
    cell.border = brd
    cell.alignment = Alignment(horizontal="left", vertical="center")
    cell.protection = Protection(locked=False)
    dv_svc.add(cell)

    # Price — автоподстановка через XLOOKUP, можно изменить
    cell = ws_sales.cell(row=row, column=4)
    cell.value = f'=IF(C{row}="","",IFERROR(VLOOKUP(C{row},Setup!$D$3:$E$1000,2,0),0))'
    cell.border = brd
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.number_format = '"$"#,##0.00'
    cell.protection = Protection(locked=False)
    dv_price.add(cell)

    # Braider 1
    cell = ws_sales.cell(row=row, column=5)
    cell.border = brd
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.protection = Protection(locked=False)
    dv_br.add(cell)

    # Braider 2
    cell = ws_sales.cell(row=row, column=6)
    cell.border = brd
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.protection = Protection(locked=False)
    dv_br.add(cell)

ws_sales.column_dimensions["A"].width = 5
ws_sales.column_dimensions["B"].width = 16
ws_sales.column_dimensions["C"].width = 25
ws_sales.column_dimensions["D"].width = 14
ws_sales.column_dimensions["E"].width = 16
ws_sales.column_dimensions["F"].width = 16

# ══════════════════════════════════════════════════════════════════════
# ЛИСТ 3: Report
# ══════════════════════════════════════════════════════════════════════
ws_rep = wb.create_sheet("Report")

ws_rep.merge_cells("A1:G1")
ws_rep["A1"] = "SALON REPORT — Daily & Weekly Earnings"
style(ws_rep["A1"], DARK, "FFFFFF", True)
ws_rep.row_dimensions[1].height = 30

# Выбор даты
ws_rep["A3"] = "Select Date:"
style(ws_rep["A3"], GREEN, "FFFFFF", True, h="left")
ws_rep.merge_cells("B3:C3")
cell = ws_rep["B3"]
cell.value = "=TODAY()"
cell.number_format = "M/D/YYYY"
style(cell, GOLD, "000000", True, locked=False)
ws_rep["D3"] = "(change date to filter daily/weekly)"
ws_rep["D3"].font = Font(italic=True, color="888888")

# SALON SUMMARY
ws_rep.merge_cells("A5:G5")
ws_rep["A5"] = "SALON SUMMARY"
style(ws_rep["A5"], BROWN, "FFFFFF", True)

for c, h in enumerate(["", "Total Revenue", "Salon 40%", "Braiders 60%", "Services", "", ""], 1):
    style(ws_rep.cell(row=6, column=c, value=h), GREEN, "FFFFFF", True)

# ALL TIME
ws_rep["A7"] = "ALL TIME"
style(ws_rep["A7"], DARK, "FFFFFF", True, h="left")
ws_rep["B7"] = "=SUM(Sales!D3:D102)"
style(ws_rep["B7"], fmt='"$"#,##0.00')
ws_rep["C7"] = "=B7*0.4"
style(ws_rep["C7"], BROWN, "FFFFFF", fmt='"$"#,##0.00')
ws_rep["D7"] = "=B7*0.6"
style(ws_rep["D7"], BLUE, "FFFFFF", fmt='"$"#,##0.00')
ws_rep["E7"] = "=COUNTA(Sales!C3:C102)"
style(ws_rep["E7"])

# DAILY
ws_rep["A8"] = "DAILY (selected)"
style(ws_rep["A8"], DARK, "FFFFFF", True, h="left")
ws_rep["B8"] = '=SUMPRODUCT((Sales!B3:B102=B3)*IF(Sales!D3:D102="",0,Sales!D3:D102))'
style(ws_rep["B8"], GOLD, "000000", fmt='"$"#,##0.00')
ws_rep["C8"] = "=B8*0.4"
style(ws_rep["C8"], BROWN, "FFFFFF", fmt='"$"#,##0.00')
ws_rep["D8"] = "=B8*0.6"
style(ws_rep["D8"], BLUE, "FFFFFF", fmt='"$"#,##0.00')
ws_rep["E8"] = '=SUMPRODUCT((Sales!B3:B102=B3)*(Sales!C3:C102<>""))'
style(ws_rep["E8"])

# WEEKLY
ws_rep["A9"] = "WEEKLY (this week)"
style(ws_rep["A9"], DARK, "FFFFFF", True, h="left")
ws_rep["B9"] = '=SUMPRODUCT((Sales!B3:B102>=B3-MOD(B3-2,7))*(Sales!B3:B102<=B3-MOD(B3-2,7)+6)*IF(Sales!D3:D102="",0,Sales!D3:D102))'
style(ws_rep["B9"], GOLD, "000000", fmt='"$"#,##0.00')
ws_rep["C9"] = "=B9*0.4"
style(ws_rep["C9"], BROWN, "FFFFFF", fmt='"$"#,##0.00')
ws_rep["D9"] = "=B9*0.6"
style(ws_rep["D9"], BLUE, "FFFFFF", fmt='"$"#,##0.00')
ws_rep["E9"] = '=SUMPRODUCT((Sales!B3:B102>=B3-MOD(B3-2,7))*(Sales!B3:B102<=B3-MOD(B3-2,7)+6)*(Sales!C3:C102<>""))'
style(ws_rep["E9"])

# BRAIDER EARNINGS
ws_rep.merge_cells("A11:G11")
ws_rep["A11"] = "BRAIDER EARNINGS"
style(ws_rep["A11"], BLUE, "FFFFFF", True)

for c, h in enumerate(["#", "Braider", "Daily Svc", "Daily Earn", "Weekly Svc", "Weekly Earn", "Total Earn"], 1):
    style(ws_rep.cell(row=12, column=c, value=h), GREEN, "FFFFFF", True)

for i, name in enumerate(BRAIDERS, 1):
    row = i + 12
    ws_rep.cell(row=row, column=1, value=i).border = brd
    style(ws_rep.cell(row=row, column=2, value=name), h="left", bold=True)

    def earn(cond):
        d = 'IF(Sales!D3:D102="",0,Sales!D3:D102)'
        e = 'IF(Sales!E3:E102="","__",Sales!E3:E102)'
        f_ = 'IF(Sales!F3:F102="","__",Sales!F3:F102)'
        return (
            f'=IFERROR(SUMPRODUCT({cond}*({e}=B{row})*(Sales!F3:F102="")*{d}*0.6),0)'
            f'+IFERROR(SUMPRODUCT({cond}*({e}=B{row})*(Sales!F3:F102<>"")*{d}*0.3),0)'
            f'+IFERROR(SUMPRODUCT({cond}*({f_}=B{row})*(Sales!F3:F102<>"")*{d}*0.3),0)'
        )

    def svc(cond):
        return (
            f'=SUMPRODUCT({cond}*(Sales!E3:E102=B{row}))'
            f'+SUMPRODUCT({cond}*(Sales!F3:F102=B{row}))'
        )

    daily   = '(Sales!B3:B102=Report!$B$3)'
    weekly  = '(Sales!B3:B102>=Report!$B$3-MOD(Report!$B$3-2,7))*(Sales!B3:B102<=Report!$B$3-MOD(Report!$B$3-2,7)+6)'
    alltime = '(Sales!B3:B102>0)'

    style(ws_rep.cell(row=row, column=3, value=svc(daily)))
    cell = ws_rep.cell(row=row, column=4, value=earn(daily))
    cell.number_format = '"$"#,##0.00'
    style(cell, GOLD, "000000")

    style(ws_rep.cell(row=row, column=5, value=svc(weekly)))
    cell = ws_rep.cell(row=row, column=6, value=earn(weekly))
    cell.number_format = '"$"#,##0.00'
    style(cell, BLUE, "FFFFFF")

    cell = ws_rep.cell(row=row, column=7, value=earn(alltime))
    cell.number_format = '"$"#,##0.00'
    style(cell, DARK, "FFFFFF")

# Итого
tot = len(BRAIDERS) + 13
style(ws_rep.cell(row=tot, column=2, value="TOTAL"), DARK, "FFFFFF", True)
for col, rng in [(4, f"D13:D{tot-1}"), (6, f"F13:F{tot-1}"), (7, f"G13:G{tot-1}")]:
    cell = ws_rep.cell(row=tot, column=col, value=f"=SUM({rng})")
    cell.number_format = '"$"#,##0.00'
    style(cell, DARK, "FFFFFF", True)

ws_rep.column_dimensions["A"].width = 5
ws_rep.column_dimensions["B"].width = 20
ws_rep.column_dimensions["C"].width = 12
ws_rep.column_dimensions["D"].width = 14
ws_rep.column_dimensions["E"].width = 13
ws_rep.column_dimensions["F"].width = 14
ws_rep.column_dimensions["G"].width = 14

ws_rep["B3"].protection = Protection(locked=False)

# ══════════════════════════════════════════════════════════════════════
# ЛИСТ 4: Chart — Top 5 Weekly
# ══════════════════════════════════════════════════════════════════════
ws_chart = wb.create_sheet("Top5 Weekly")

ws_chart.merge_cells("A1:C1")
ws_chart["A1"] = "TOP 5 BRAIDERS — Weekly Earnings"
style(ws_chart["A1"], DARK, "FFFFFF", True)

for c, h in enumerate(["Braider", "Weekly Earnings"], 1):
    style(ws_chart.cell(row=2, column=c, value=h), GREEN, "FFFFFF", True)

# Берём топ-5 из Report по Weekly Earn (колонка F, строки 13-42)
for i in range(1, 6):
    row = i + 2
    ws_chart.cell(row=row, column=1,
        value=f'=IFERROR(INDEX(Report!$B$13:$B$42,MATCH(LARGE(Report!$F$13:$F$42,{i}),Report!$F$13:$F$42,0)),"")')
    cell = ws_chart.cell(row=row, column=2,
        value=f'=IFERROR(LARGE(Report!$F$13:$F$42,{i}),0)')
    cell.number_format = '"$"#,##0.00'

ws_chart.column_dimensions["A"].width = 20
ws_chart.column_dimensions["B"].width = 18

# Гистограмма
chart = BarChart()
chart.type = "bar"
chart.title = "Top 5 Braiders — Weekly Earnings"
chart.y_axis.title = "Braider"
chart.x_axis.title = "Earnings ($)"
chart.style = 10
chart.width = 18
chart.height = 10

data = Reference(ws_chart, min_col=2, min_row=2, max_row=7)
cats = Reference(ws_chart, min_col=1, min_row=3, max_row=7)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
ws_chart.add_chart(chart, "D2")

# Сохранить
path = "C:/Projects/mu_project_3_Crol/salon_v11.xlsx"
wb.save(path)
print(f"Done: {path}")
