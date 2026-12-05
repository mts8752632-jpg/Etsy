"""Build listings/01-monthly-budget/01-monthly-budget.xlsx (EasyMoneySheets product 01).

Only live formulas, no hard-coded results. Works in Excel and in Google Sheets
(no macros, no external links, no Excel-only functions).
Run:  python3 tools/build_01_monthly_budget.py
"""
import datetime as dt
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "listings/01-monthly-budget/01-monthly-budget.xlsx"

# ---- brand ----
GREEN, GREEN2, MINT, CREAM, GOLD = "0F5132", "16784A", "34D399", "F7F3E8", "F4B942"
LINE, TEXT, INPUT, RED, SOFT = "D6CEBA", "282828", "FFF6DC", "C0392B", "EAF7F0"
FONT = "Inter"
MONEY = '"$"#,##0.00'
MONEY0 = '"$"#,##0'
PCT = "0%"

thin = Side(style="thin", color=LINE)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
TOPLINE = Border(top=Side(style="medium", color=GREEN))


def f(size=10, bold=False, color=TEXT, italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


def base_sheet(ws, widths, title, subtitle):
    ws.sheet_view.showGridLines = False
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.row_dimensions[1].height = 10
    ws["B2"] = title
    ws["B2"].font = f(20, True, GREEN)
    ws.row_dimensions[2].height = 32
    ws["B3"] = subtitle
    ws["B3"].font = f(9, False, "6B6B6B", italic=True)


def header(ws, row, col0, labels, color=GREEN2):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=col0 + i, value=lab)
        c.font = f(10, True, "FFFFFF")
        c.fill = fill(color)
        c.alignment = Alignment(horizontal="center" if i else "left", vertical="center", indent=0 if i else 1)
        c.border = BOX
    ws.row_dimensions[row].height = 22


def section(ws, ref, text):
    ws[ref] = text
    ws[ref].font = f(12, True, GREEN)


def inp(c, fmt=None, align="left"):
    c.fill = fill(INPUT)
    c.border = BOX
    c.font = f(10)
    c.protection = Protection(locked=False)
    c.alignment = Alignment(horizontal=align, vertical="center", indent=1 if align == "left" else 0)
    if fmt:
        c.number_format = fmt


def calc(c, fmt=None, bold=False, align="right", color=TEXT, bg=None):
    c.border = BOX
    c.font = f(10, bold, color)
    c.alignment = Alignment(horizontal=align, vertical="center")
    if bg:
        c.fill = fill(bg)
    if fmt:
        c.number_format = fmt


def prompt(ws, ref, title, msg):
    dv = DataValidation(allow_blank=True, showInputMessage=True, promptTitle=title[:32], prompt=msg[:255])
    dv.showErrorMessage = False
    ws.add_data_validation(dv)
    dv.add(ref)


def protect(ws):
    ws.protection.sheet = True  # no password: buyer can unprotect it any time
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.protection.formatCells = False


# ---------------- example data ----------------
MONTH = dt.date(2027, 1, 1)
INCOME = [("Paycheck 1", 2450, 2450), ("Paycheck 2", 2450, 2450), ("Side hustle", 300, 380), ("Other income", 0, 45)]
GROUPS = ["Housing", "Transportation", "Food", "Personal", "Savings & Debt", "Giving & Other"]
CATEGORIES = [  # category, group, planned
    ("Rent / Mortgage", "Housing", 1450), ("Utilities", "Housing", 180), ("Internet & Phone", "Housing", 110),
    ("Car Payment", "Transportation", 320), ("Gas", "Transportation", 160), ("Car Insurance", "Transportation", 120),
    ("Groceries", "Food", 520), ("Dining Out", "Food", 180),
    ("Health", "Personal", 80), ("Subscriptions", "Personal", 45), ("Shopping", "Personal", 150),
    ("Entertainment", "Personal", 100), ("Savings", "Savings & Debt", 500), ("Credit Card Payment", "Savings & Debt", 300),
    ("Emergency Fund", "Savings & Debt", 200), ("Gifts & Donations", "Giving & Other", 60), ("Miscellaneous", "Giving & Other", 80),
]
TX = [  # day, description, category, amount
    (1, "January rent", "Rent / Mortgage", 1450), (2, "Supermarket", "Groceries", 96.40), (2, "Netflix", "Subscriptions", 15.49),
    (3, "Gas station", "Gas", 42.10), (4, "Coffee & bagels", "Dining Out", 12.75), (5, "Car loan", "Car Payment", 320),
    (5, "Transfer to savings", "Savings", 500), (6, "Pharmacy", "Health", 23.80), (7, "Electric bill", "Utilities", 96.30),
    (8, "Farmers market", "Groceries", 38.20), (9, "Spotify", "Subscriptions", 11.99), (10, "Pizza night", "Dining Out", 34.50),
    (10, "Movie tickets", "Entertainment", 28.00), (11, "Supermarket", "Groceries", 124.65), (12, "Mobile phone", "Internet & Phone", 45.00),
    (12, "Home internet", "Internet & Phone", 65.00), (13, "Gas station", "Gas", 47.85), (14, "New running shoes", "Shopping", 89.99),
    (15, "Credit card payment", "Credit Card Payment", 300), (15, "Car insurance", "Car Insurance", 118.00),
    (16, "Water bill", "Utilities", 41.20), (17, "Birthday gift", "Gifts & Donations", 35.00), (18, "Supermarket", "Groceries", 108.30),
    (19, "Lunch with friends", "Dining Out", 46.20), (20, "Emergency fund", "Emergency Fund", 200), (21, "Haircut", "Miscellaneous", 30.00),
    (22, "Gas station", "Gas", 44.60), (23, "Concert", "Entertainment", 65.00), (24, "Supermarket", "Groceries", 131.75),
    (25, "Doctor co-pay", "Health", 25.00), (26, "Home supplies", "Shopping", 42.35), (27, "Takeout", "Dining Out", 38.90),
    (28, "Charity donation", "Gifts & Donations", 25.00), (28, "Gas bill", "Utilities", 47.10), (29, "Supermarket", "Groceries", 64.10),
    (30, "Gas station", "Gas", 39.95), (31, "Parking", "Miscellaneous", 18.00),
]

N_INC = 8          # income lines
N_CAT = 25         # category lines
N_TX = 500         # transaction lines

wb = Workbook()

# ================= Settings (lists) =================
# created first in code, positioned last
st = wb.active
st.title = "Settings"

# ================= Budget =================
bd = wb.create_sheet("Budget")
base_sheet(bd, {"A": 2, "B": 26, "C": 18, "D": 15, "E": 15, "F": 15, "G": 11, "H": 14, "I": 3, "J": 26, "K": 16},
           "Monthly Budget Planner", "Cream cells = your input.  White cells = automatic formulas.")

bd["B5"] = "Month"; bd["B5"].font = f(10, True)
inp(bd["C5"], "mmmm yyyy"); bd["C5"] = MONTH
prompt(bd, "C5", "Month", "Type the first day of the month, e.g. 1/1/2027.")
bd["B6"] = "Starting balance"; bd["B6"].font = f(10, True)
inp(bd["C6"], MONEY, "right"); bd["C6"] = 1250
prompt(bd, "C6", "Starting balance", "Money in your account at the start of the month.")

# income
section(bd, "B8", "INCOME")
header(bd, 9, 2, ["Source", "Planned", "Actual", "Difference"])
r0 = 10
for i in range(N_INC):
    r = r0 + i
    inp(bd.cell(r, 2)); inp(bd.cell(r, 3), MONEY, "right"); inp(bd.cell(r, 4), MONEY, "right")
    if i < len(INCOME):
        bd.cell(r, 2, INCOME[i][0]); bd.cell(r, 3, INCOME[i][1]); bd.cell(r, 4, INCOME[i][2])
    bd.cell(r, 5, f'=IF(AND(C{r}="",D{r}=""),"",D{r}-C{r})'); calc(bd.cell(r, 5), MONEY)
INC_END = r0 + N_INC - 1
rt = INC_END + 1
bd.cell(rt, 2, "Total income")
for col, frm in ((3, f"=SUM(C{r0}:C{INC_END})"), (4, f"=SUM(D{r0}:D{INC_END})"), (5, f"=D{rt}-C{rt}")):
    bd.cell(rt, col, frm)
for col in range(2, 6):
    calc(bd.cell(rt, col), MONEY, True, "left" if col == 2 else "right", GREEN, SOFT)
INC_TOT = rt

# expenses
e_sec = INC_TOT + 2
section(bd, f"B{e_sec}", "EXPENSES")
header(bd, e_sec + 1, 2, ["Category", "Group", "Planned", "Actual", "Remaining", "% Used", "Progress"])
c0 = e_sec + 2
CAT_START = c0
CAT_END = c0 + N_CAT - 1
for i in range(N_CAT):
    r = c0 + i
    inp(bd.cell(r, 2)); inp(bd.cell(r, 3)); inp(bd.cell(r, 4), MONEY, "right")
    if i < len(CATEGORIES):
        bd.cell(r, 2, CATEGORIES[i][0]); bd.cell(r, 3, CATEGORIES[i][1]); bd.cell(r, 4, CATEGORIES[i][2])
    calc(bd.cell(r, 5), MONEY)  # Actual: SUMIFS formula set after the Transactions sheet exists
    bd.cell(r, 13, f'=IF(N(E{r})=0,"",E{r}+ROW()/1000000)')  # hidden helper: unique key for Top 5
    bd.cell(r, 6, f'=IF(B{r}="","",D{r}-E{r})'); calc(bd.cell(r, 6), MONEY)
    bd.cell(r, 7, f'=IF(OR(B{r}="",N(D{r})=0),"",E{r}/D{r})'); calc(bd.cell(r, 7), PCT, align="center")
    bd.cell(r, 8, f'=IF(G{r}="","",REPT("█",ROUND(MIN(G{r},1)*10,0))&REPT("░",10-ROUND(MIN(G{r},1)*10,0)))')
    calc(bd.cell(r, 8), align="left", color=GREEN2)
    bd.cell(r, 8).font = f(9, False, GREEN2)
grp_dv = DataValidation(type="list", formula1="=Settings!$B$6:$B$15", allow_blank=True,
                        showErrorMessage=False, showInputMessage=True, promptTitle="Group",
                        prompt="Pick a group from the list (edit groups on the Settings sheet).")
bd.add_data_validation(grp_dv); grp_dv.add(f"C{c0}:C{CAT_END}")
et = CAT_END + 1
bd.cell(et, 2, "Total expenses")
bd.cell(et, 4, f"=SUM(D{c0}:D{CAT_END})")
bd.cell(et, 5, f"=SUM(E{c0}:E{CAT_END})")
bd.cell(et, 6, f"=D{et}-E{et}")
bd.cell(et, 7, f'=IF(D{et}=0,"",E{et}/D{et})')
for col in range(2, 9):
    calc(bd.cell(et, col), PCT if col == 7 else MONEY, True,
         "left" if col == 2 else ("center" if col == 7 else "right"), GREEN, SOFT)
EXP_TOT = et
# over budget -> red
bd.conditional_formatting.add(f"F{c0}:F{et}", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, color=RED, bold=True)))
bd.conditional_formatting.add(f"G{c0}:G{et}", CellIsRule(operator="greaterThan", formula=["1"], font=Font(name=FONT, color=RED, bold=True)))
bd.conditional_formatting.add(f"H{c0}:H{CAT_END}", FormulaRule(formula=[f'AND(ISNUMBER(G{c0}),G{c0}>1)'], font=Font(name=FONT, color=RED)))

# summary box (right)
section(bd, "J5", "SUMMARY")
summary = [
    ("Planned income", f"=C{INC_TOT}"),
    ("Planned expenses", f"=D{EXP_TOT}"),
    ("Left to budget", f"=K6-K7"),
    ("Actual income", f"=D{INC_TOT}"),
    ("Actual expenses", f"=E{EXP_TOT}"),
    ("Left over this month", f"=K9-K10"),
    ("Savings rate", f'=IF(K9=0,"",(SUMIFS(E{c0}:E{CAT_END},C{c0}:C{CAT_END},"Savings & Debt")+K11)/K9)'),
    ("Ending balance", f"=C6+K11"),
]
for i, (lab, frm) in enumerate(summary):
    r = 6 + i
    bd.cell(r, 10, lab); calc(bd.cell(r, 10), align="left")
    bd.cell(r, 11, frm); calc(bd.cell(r, 11), PCT if lab == "Savings rate" else MONEY, True)
for r in (8, 11, 13):
    for col in (10, 11):
        bd.cell(r, col).fill = fill(SOFT); bd.cell(r, col).font = f(10, True, GREEN)
bd.conditional_formatting.add("K8", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, color=RED, bold=True)))
bd.conditional_formatting.add("K11", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, color=RED, bold=True)))
bd["J14"] = "Left to budget = 0 means every dollar has a job."
bd["J14"].font = f(8, False, "6B6B6B", True)
bd["J16"] = "Savings rate = money sent to the \"Savings & Debt\""
bd["J17"] = "group plus what is left over, divided by actual income."
bd["J16"].font = bd["J17"].font = f(8, False, "6B6B6B", True)
bd.freeze_panes = "A5"
bd.column_dimensions["M"].hidden = True

# ================= Transactions =================
tx = wb.create_sheet("Transactions")
base_sheet(tx, {"A": 2, "B": 4, "C": 13, "D": 26, "E": 24, "F": 14, "G": 30},
           "Transactions", "Log every expense here. The Budget sheet adds them up by category automatically.")
tx["B2"].value = None
tx["C2"] = "Transactions"; tx["C2"].font = f(20, True, GREEN); tx["B3"].value = None
tx["C3"] = "Log every expense here. The Budget sheet adds them up by category automatically."
tx["C3"].font = f(9, False, "6B6B6B", True)
tx["C4"] = "Total spent"; tx["C4"].font = f(10, True)
tx["D4"] = f"=SUM(F7:F{6 + N_TX})"; calc(tx["D4"], MONEY, True, color=GREEN, bg=SOFT)
tx["E4"] = "Not matched to a category"; tx["E4"].font = f(10, True)
tx["E4"].alignment = Alignment(horizontal="right", indent=1)
tx["F4"] = (f'=SUMPRODUCT((F7:F{6 + N_TX}<>"")*(COUNTIF(Budget!$B${CAT_START}:$B${CAT_END},E7:E{6 + N_TX})=0))')
calc(tx["F4"], "0", True, "center")
tx.conditional_formatting.add("F4", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name=FONT, color=RED, bold=True), fill=fill("FDECEA")))
header(tx, 6, 3, ["Date", "Description", "Category", "Amount", "Notes"])
# shift: columns C..G => date, desc, cat, amount, notes ; keep formulas above referencing D (desc?) -> fix below
for i in range(N_TX):
    r = 7 + i
    inp(tx.cell(r, 3), "mm/dd/yyyy", "center"); inp(tx.cell(r, 4)); inp(tx.cell(r, 5)); inp(tx.cell(r, 6), MONEY, "right"); inp(tx.cell(r, 7))
    if i < len(TX):
        d, desc, cat, amt = TX[i]
        tx.cell(r, 3, dt.date(MONTH.year, MONTH.month, d)); tx.cell(r, 4, desc); tx.cell(r, 5, cat); tx.cell(r, 6, amt)
cat_dv = DataValidation(type="list", formula1=f"=Budget!$B${CAT_START}:$B${CAT_END}", allow_blank=True,
                        showErrorMessage=False, showInputMessage=True, promptTitle="Category",
                        prompt="Pick a category. Categories come from the Budget sheet.")
tx.add_data_validation(cat_dv); cat_dv.add(f"E7:E{6 + N_TX}")
tx.conditional_formatting.add(
    f"E7:E{6 + N_TX}",
    FormulaRule(formula=[f'AND(E7<>"",COUNTIF(Budget!$B${CAT_START}:$B${CAT_END},E7)=0)'], font=Font(name=FONT, color=RED, bold=True)))
tx.freeze_panes = "A7"
tx.column_dimensions["B"].width = 2

# Budget sums: category in col E, amount in col F
for i in range(N_CAT):
    r = CAT_START + i
    bd.cell(r, 5).value = (f'=IF(B{r}="","",SUMIFS(Transactions!$F$7:$F${6 + N_TX},'
                           f'Transactions!$E$7:$E${6 + N_TX},B{r}))')

# ================= Dashboard =================
db = wb.create_sheet("Dashboard", 0)
base_sheet(db, {"A": 2, "B": 22, "C": 15, "D": 15, "E": 15, "F": 3, "G": 22, "H": 15, "I": 15, "J": 15},
           "Budget Dashboard", "")
db["B3"] = '=TEXT(Budget!C5,"mmmm yyyy")'
db["B3"].font = f(12, True, GREEN2)
# KPI tiles: label row 5, value row 6
tiles = [("B", "C", "INCOME", "=Budget!K9"), ("D", "E", "EXPENSES", "=Budget!K10"),
         ("G", "H", "LEFT OVER", "=Budget!K11"), ("I", "J", "SAVINGS RATE", "=Budget!K12")]
for a, b, lab, frm in tiles:
    db.merge_cells(f"{a}5:{b}5"); db.merge_cells(f"{a}6:{b}6")
    db[f"{a}5"] = lab
    db[f"{a}5"].font = f(9, True, "FFFFFF"); db[f"{a}5"].fill = fill(GREEN)
    db[f"{a}5"].alignment = Alignment(horizontal="center", vertical="center")
    db[f"{a}6"] = frm
    db[f"{a}6"].font = f(20, True, GREEN); db[f"{a}6"].fill = fill(SOFT)
    db[f"{a}6"].alignment = Alignment(horizontal="center", vertical="center")
    db[f"{a}6"].number_format = PCT if "RATE" in lab else MONEY0
    for col in (a, b):
        db[f"{col}5"].fill = fill(GREEN); db[f"{col}6"].fill = fill(SOFT)
db.row_dimensions[5].height = 20
db.row_dimensions[6].height = 40
db.conditional_formatting.add("G6", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, color=RED, bold=True, size=20)))

section(db, "B8", "SPENDING BY GROUP")
header(db, 9, 2, ["Group", "Planned", "Actual", "Remaining"])
g0 = 10
for i in range(10):
    r = g0 + i
    db.cell(r, 2, f'=IF(Settings!B{6 + i}="","",Settings!B{6 + i})'); calc(db.cell(r, 2), align="left")
    db.cell(r, 3, f'=IF(B{r}="","",SUMIFS(Budget!$D${CAT_START}:$D${CAT_END},Budget!$C${CAT_START}:$C${CAT_END},B{r}))')
    db.cell(r, 4, f'=IF(B{r}="","",SUMIFS(Budget!$E${CAT_START}:$E${CAT_END},Budget!$C${CAT_START}:$C${CAT_END},B{r}))')
    db.cell(r, 5, f'=IF(B{r}="","",C{r}-D{r})')
    for col in (3, 4, 5):
        calc(db.cell(r, col), MONEY)
gt = g0 + 10
db.cell(gt, 2, "Total")
db.cell(gt, 3, f"=SUM(C{g0}:C{gt - 1})"); db.cell(gt, 4, f"=SUM(D{g0}:D{gt - 1})"); db.cell(gt, 5, f"=C{gt}-D{gt}")
for col in range(2, 6):
    calc(db.cell(gt, col), MONEY, True, "left" if col == 2 else "right", GREEN, SOFT)
db.conditional_formatting.add(f"E{g0}:E{gt}", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, color=RED, bold=True)))

section(db, "G8", "TOP 5 CATEGORIES (ACTUAL)")
header(db, 9, 7, ["Category", "Actual", "% of spending"])
cats = f"Budget!$B${CAT_START}:$B${CAT_END}"
acts = f"Budget!$E${CAT_START}:$E${CAT_END}"
keys = f"Budget!$M${CAT_START}:$M${CAT_END}"
for k in range(5):
    r = 10 + k
    pos = f"MATCH(LARGE({keys},{k + 1}),{keys},0)"
    db.cell(r, 7, f'=IFERROR(INDEX({cats},{pos}),"")')
    db.cell(r, 8, f'=IFERROR(INDEX({acts},{pos}),"")')
    db.cell(r, 9, f'=IF(H{r}="","",H{r}/Budget!$E${EXP_TOT})')
    calc(db.cell(r, 7), align="left"); calc(db.cell(r, 8), MONEY); calc(db.cell(r, 9), PCT, align="center")
db.column_dimensions["J"].width = 15

# charts
bar = BarChart()
bar.type = "col"; bar.grouping = "clustered"; bar.overlap = -10
bar.title = "Planned vs Actual by Group"
bar.y_axis.numFmt = MONEY0; bar.y_axis.majorGridlines = None
bar.add_data(Reference(db, min_col=3, max_col=4, min_row=9, max_row=g0 + len(GROUPS) - 1), titles_from_data=True)
bar.set_categories(Reference(db, min_col=2, min_row=g0, max_row=g0 + len(GROUPS) - 1))
bar.series[0].graphicalProperties.solidFill = "B9D9C6"; bar.series[0].graphicalProperties.line.noFill = True
bar.series[1].graphicalProperties.solidFill = GREEN2; bar.series[1].graphicalProperties.line.noFill = True
bar.legend.position = "b"
bar.x_axis.delete = False; bar.y_axis.delete = False
bar.height, bar.width = 8.5, 13.4
db.add_chart(bar, "B23")

pie = PieChart()
pie.title = "Where the Money Went"
pie.add_data(Reference(db, min_col=4, min_row=9, max_row=g0 + len(GROUPS) - 1), titles_from_data=True)
pie.set_categories(Reference(db, min_col=2, min_row=g0, max_row=g0 + len(GROUPS) - 1))
for idx, col in enumerate([GREEN, GREEN2, MINT, GOLD, "8FBFA6", "C9B98F"]):
    pt = DataPoint(idx=idx); pt.graphicalProperties.solidFill = col; pt.graphicalProperties.line.solidFill = "FFFFFF"
    pie.series[0].dPt.append(pt)
pie.dataLabels = DataLabelList(); pie.dataLabels.showPercent = True
for k in ("showVal", "showCatName", "showSerName", "showLegendKey"):
    setattr(pie.dataLabels, k, False)
pie.legend.position = "r"
pie.height, pie.width = 8.5, 13.4
db.add_chart(pie, "G23")
db["B21"] = "Charts update automatically from the Budget and Transactions sheets."
db["B21"].font = f(8, False, "6B6B6B", True)

# ================= Settings content =================
base_sheet(st, {"A": 2, "B": 26, "C": 4, "D": 60}, "Settings", "Edit the list of expense groups here.")
header(st, 5, 2, ["Expense groups"])
for i in range(10):
    c = st.cell(6 + i, 2); inp(c)
    if i < len(GROUPS):
        c.value = GROUPS[i]
st["D5"] = "Tips"; st["D5"].font = f(10, True, GREEN)
tips = ["Groups are used on the Budget sheet and the Dashboard chart.",
        "Rename a group here AND on the Budget sheet so totals keep matching.",
        "You can have up to 10 groups; the charts show the first 6."]
for i, t in enumerate(tips):
    st.cell(6 + i, 4, "• " + t).font = f(9)
wb.move_sheet("Settings", offset=10)

# ================= Start Here =================
sh = wb.create_sheet("Start Here", 0)
base_sheet(sh, {"A": 2, "B": 4, "C": 100}, "Monthly Budget Planner", "by EasyMoneySheets")
sh["B2"].value = None; sh["B3"].value = None
sh["C2"] = "Monthly Budget Planner"; sh["C2"].font = f(22, True, GREEN)
sh["C3"] = "by EasyMoneySheets  •  works in Microsoft Excel and Google Sheets"; sh["C3"].font = f(10, True, GREEN2)
blocks = [
    ("HOW TO USE (5 MINUTES)", [
        "1.  Budget sheet: type the month and your starting balance.",
        "2.  Budget sheet: list your income sources with Planned and Actual amounts.",
        "3.  Budget sheet: list your expense categories, pick a Group, enter a Planned amount.",
        "4.  Transactions sheet: log each expense with a date, description, category and amount.",
        "5.  Watch Actual, Remaining, % Used and the Dashboard update automatically.",
    ]),
    ("COLOR CODE", [
        "Cream cells = your input. White cells = formulas (protected so they don't break by accident).",
        "Red numbers = you are over budget in that category.",
    ]),
    ("CLEAR THE EXAMPLE DATA", [
        "The file comes filled with an example month so you can see how it works.",
        "Budget sheet: select the cream cells in the Income and Expenses tables and press Delete.",
        "Transactions sheet: select the cream cells from row 7 down and press Delete.",
        "Keep the categories you like - just change the planned amounts.",
    ]),
    ("A NEW MONTH", [
        "Excel: right-click the file and make a copy for each month (or Save As with a new name).",
        "Google Sheets: File > Make a copy, then clear the Transactions and Actual income.",
    ]),
    ("CHANGE THE CURRENCY", [
        "Select the money cells, then: Excel: Home > Number format > Currency.  "
        "Google Sheets: Format > Number > Custom currency.",
    ]),
    ("PROTECTED CELLS", [
        "Formula cells are protected without a password. To edit them: Excel: Review > Unprotect Sheet. "
        "Google Sheets: protection is not imported, so just be careful with the white cells.",
    ]),
    ("QUESTIONS?", [
        "Send a message through Etsy - we reply within 24 hours. Thank you for your purchase!",
    ]),
]
r = 5
for title, lines in blocks:
    sh.cell(r, 3, title).font = f(11, True, "FFFFFF")
    sh.cell(r, 3).fill = fill(GREEN2)
    sh.cell(r, 3).alignment = Alignment(vertical="center", indent=1)
    sh.row_dimensions[r].height = 20
    r += 1
    for ln in lines:
        c = sh.cell(r, 3, ln); c.font = f(10); c.alignment = Alignment(wrap_text=True, vertical="top", indent=1)
        r += 1
    r += 1
sh["C6"].font = f(10)

# ---- protection & print setup ----
for ws in (sh, bd, tx, db, st):
    protect(ws)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0 if ws.title == "Transactions" else 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_properties.tabColor = {"Start Here": GOLD, "Dashboard": GREEN, "Budget": GREEN2,
                                    "Transactions": MINT, "Settings": LINE}[ws.title]
wb.active = 0
wb.calculation.fullCalcOnLoad = True
OUT.parent.mkdir(parents=True, exist_ok=True)
wb.save(OUT)
print("saved", OUT, [ws.title for ws in wb.worksheets])
