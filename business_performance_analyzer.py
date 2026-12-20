"""
Small Business Performance Analyzer
-----------------------------------
An MIS project that turns raw sales data into the reports a manager uses to
make decisions: a monthly income statement, product profitability, and
statistics (average, standard deviation, correlation, regression, break-even).

Courses used: Python Fundamentals, Spreadsheet Applications, Statistics,
Managerial & Financial Accounting, Intro to MIS.

NOTE: The business and data are SIMULATED (random numbers). Nothing is real.
"""

import math
import random

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

OUTPUT_FILE = "business_performance_report.xlsx"
random.seed(7)  # same "random" data every run, so results repeat

# ---------------------------------------------------------------
# 1. SIMULATE ONE YEAR OF SALES FOR A SMALL CAMPUS CAFE
# ---------------------------------------------------------------
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

# product: (price, cost per unit, typical units sold per month)
PRODUCTS = {
    "Coffee":      (4.50, 1.10, 2400),
    "Pastry":      (3.75, 1.40, 1100),
    "Sandwich":    (8.50, 3.60, 700),
    "Merchandise": (18.00, 9.00, 90),
}

marketing = {m: random.randint(500, 1500) for m in MONTHS}   # $ spent per month

sales_rows = []
for idx, month in enumerate(MONTHS):
    season = 1 + 0.15 * math.sin((idx - 2) / 12 * 2 * math.pi)   # busier in some months
    boost = 1 + 0.0004 * (marketing[month] - 1000)               # marketing helps sales a bit
    for product, (price, cost, base) in PRODUCTS.items():
        units = round(base * season * boost * random.uniform(0.92, 1.08))
        sales_rows.append((month, product, units, price, cost))

# ---------------------------------------------------------------
# 2. STYLES
# ---------------------------------------------------------------
FONT = "Arial"
normal = Font(name=FONT)
bold = Font(name=FONT, bold=True)
blue = Font(name=FONT, color="0000FF")            # blue = typed-in input
head_font = Font(name=FONT, bold=True, color="FFFFFF")
head_fill = PatternFill("solid", start_color="1F3864")
yellow = PatternFill("solid", start_color="FFFF00")  # yellow = assumption you can change
MONEY = '$#,##0;($#,##0);-'
MONEY2 = '$#,##0.00'

def header(ws, row, labels):
    for c, label in enumerate(labels, start=1):
        cell = ws.cell(row, c, label)
        cell.font, cell.fill = head_font, head_fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

def widths(ws, sizes):
    for col, w in zip("ABCDEFGHIJ", sizes):
        ws.column_dimensions[col].width = w

wb = Workbook()

# ---------------------------------------------------------------
# 3. ASSUMPTIONS SHEET (fixed monthly costs)
# ---------------------------------------------------------------
a = wb.active
a.title = "Assumptions"
a["A1"] = "Monthly Fixed Costs (assumptions - change the yellow cells)"
a["A1"].font = Font(name=FONT, bold=True, size=13)
for r, (label, val) in enumerate([("Rent", 3500), ("Wages", 7500), ("Other expenses", 1800)], start=3):
    a.cell(r, 1, label).font = normal
    c = a.cell(r, 2, val)
    c.font, c.fill, c.number_format = blue, yellow, MONEY
a["A6"], a["B6"] = "Total fixed costs", "=SUM(B3:B5)"
a["A6"].font, a["B6"].font, a["B6"].number_format = bold, bold, MONEY
widths(a, (28, 14))

# ---------------------------------------------------------------
# 4. SALES DATA SHEET (raw inputs + formulas)
# ---------------------------------------------------------------
d = wb.create_sheet("SalesData")
header(d, 1, ["Month", "Product", "Units Sold", "Unit Price", "Unit Cost",
              "Revenue", "COGS", "Gross Profit"])
for i, (m, p, u, price, cost) in enumerate(sales_rows, start=2):
    for col, val in enumerate((m, p, u, price, cost), start=1):
        d.cell(i, col, val).font = blue
    d.cell(i, 4).number_format = d.cell(i, 5).number_format = MONEY2
    d.cell(i, 6, f"=C{i}*D{i}").number_format = MONEY      # Revenue = units x price
    d.cell(i, 7, f"=C{i}*E{i}").number_format = MONEY      # COGS = units x cost
    d.cell(i, 8, f"=F{i}-G{i}").number_format = MONEY      # Gross profit
    for col in (6, 7, 8):
        d.cell(i, col).font = normal
last = len(sales_rows) + 1
widths(d, (9, 14, 11, 11, 11, 12, 12, 13))
d.freeze_panes = "A2"
rng = lambda col: f"SalesData!${col}$2:${col}${last}"

# ---------------------------------------------------------------
# 5. MONTHLY INCOME STATEMENT
# ---------------------------------------------------------------
p = wb.create_sheet("MonthlyPL")
header(p, 1, ["Month", "Marketing Spend", "Revenue", "COGS", "Gross Profit",
              "Gross Margin %", "Operating Expenses", "Net Operating Income", "Net Margin %"])
for i, m in enumerate(MONTHS, start=2):
    p.cell(i, 1, m).font = normal
    mk = p.cell(i, 2, marketing[m])
    mk.font, mk.number_format = blue, MONEY
    p.cell(i, 3, f"=SUMIFS({rng('F')},{rng('A')},A{i})")
    p.cell(i, 4, f"=SUMIFS({rng('G')},{rng('A')},A{i})")
    p.cell(i, 5, f"=C{i}-D{i}")
    p.cell(i, 6, f"=E{i}/C{i}").number_format = "0.0%"
    p.cell(i, 7, f"=Assumptions!$B$6+B{i}")                 # fixed costs + marketing
    p.cell(i, 8, f"=E{i}-G{i}")
    p.cell(i, 9, f"=H{i}/C{i}").number_format = "0.0%"
    for col in (3, 4, 5, 7, 8):
        p.cell(i, col).number_format = MONEY
    for col in range(3, 10):
        p.cell(i, col).font = normal
T = 14
p.cell(T, 1, "FULL YEAR")
for col, L in ((2, "B"), (3, "C"), (4, "D"), (5, "E"), (7, "G"), (8, "H")):
    p.cell(T, col, f"=SUM({L}2:{L}13)").number_format = MONEY
p.cell(T, 6, f"=E{T}/C{T}").number_format = "0.0%"
p.cell(T, 9, f"=H{T}/C{T}").number_format = "0.0%"
for col in range(1, 10):
    p.cell(T, col).font = bold
widths(p, (11, 14, 12, 12, 13, 13, 15, 16, 12))

line = LineChart()
line.title = "Monthly Revenue vs. Net Operating Income"
line.y_axis.title, line.x_axis.title = "Dollars", "Month"
line.add_data(Reference(p, min_col=3, min_row=1, max_row=13), titles_from_data=True)
line.add_data(Reference(p, min_col=8, min_row=1, max_row=13), titles_from_data=True)
line.set_categories(Reference(p, min_col=1, min_row=2, max_row=13))
line.roundedCorners = False
line.legend.overlay = False
line.x_axis.delete = line.y_axis.delete = False
line.height, line.width = 8.5, 20
p.add_chart(line, "A17")

# ---------------------------------------------------------------
# 6. PRODUCT PROFITABILITY
# ---------------------------------------------------------------
s = wb.create_sheet("Products")
header(s, 1, ["Product", "Units Sold", "Revenue", "Gross Profit",
              "Gross Margin %", "% of Total Revenue"])
names = list(PRODUCTS)
for i, name in enumerate(names, start=2):
    s.cell(i, 1, name).font = normal
    s.cell(i, 2, f"=SUMIFS({rng('C')},{rng('B')},A{i})").number_format = "#,##0"
    s.cell(i, 3, f"=SUMIFS({rng('F')},{rng('B')},A{i})").number_format = MONEY
    s.cell(i, 4, f"=SUMIFS({rng('H')},{rng('B')},A{i})").number_format = MONEY
    s.cell(i, 5, f"=D{i}/C{i}").number_format = "0.0%"
    s.cell(i, 6, f"=C{i}/$C${len(names) + 2}").number_format = "0.0%"
    for col in range(2, 7):
        s.cell(i, col).font = normal
tr = len(names) + 2
s.cell(tr, 1, "TOTAL")
s.cell(tr, 2, f"=SUM(B2:B{tr-1})").number_format = "#,##0"
s.cell(tr, 3, f"=SUM(C2:C{tr-1})").number_format = MONEY
s.cell(tr, 4, f"=SUM(D2:D{tr-1})").number_format = MONEY
s.cell(tr, 5, f"=D{tr}/C{tr}").number_format = "0.0%"
s.cell(tr, 6, f"=SUM(F2:F{tr-1})").number_format = "0.0%"
for col in range(1, 7):
    s.cell(tr, col).font = bold
widths(s, (16, 12, 14, 14, 14, 18))

bar = BarChart()
bar.type = "col"
bar.title = "Gross Profit by Product"
bar.y_axis.title, bar.x_axis.title = "Dollars", "Product"
bar.add_data(Reference(s, min_col=4, min_row=1, max_row=tr - 1), titles_from_data=True)
bar.set_categories(Reference(s, min_col=1, min_row=2, max_row=tr - 1))
bar.legend = None
bar.roundedCorners = False
bar.x_axis.delete = bar.y_axis.delete = False
bar.height, bar.width = 8, 16
s.add_chart(bar, "A10")

# ---------------------------------------------------------------
# 7. STATISTICS & BREAK-EVEN
# ---------------------------------------------------------------
st = wb.create_sheet("Statistics")
header(st, 1, ["Measure", "Value", "What it tells a manager"])
rev, mk, net = "MonthlyPL!$C$2:$C$13", "MonthlyPL!$B$2:$B$13", "MonthlyPL!$H$2:$H$13"
stats = [
    ("Average monthly revenue", f"=AVERAGE({rev})", MONEY, "Typical month"),
    ("Std. deviation of monthly revenue", f"=STDEV({rev})", MONEY, "How much revenue swings month to month"),
    ("Highest-revenue month", f"=INDEX(MonthlyPL!$A$2:$A$13,MATCH(MAX({rev}),{rev},0))", "@", "Peak month"),
    ("Lowest-revenue month", f"=INDEX(MonthlyPL!$A$2:$A$13,MATCH(MIN({rev}),{rev},0))", "@", "Slowest month"),
    ("Profitable months (of 12)", f'=COUNTIF({net},">0")', "0", "Months with positive net operating income"),
    ("Correlation: marketing vs. revenue", f"=CORREL({mk},{rev})", "0.00", "Close to +1 = revenue rises with marketing"),
    ("R-squared", f"=RSQ({rev},{mk})", "0.00", "Share of revenue variation explained by marketing"),
    ("Slope (revenue per $1 of marketing)", f"=SLOPE({rev},{mk})", MONEY2, "Regression estimate of extra revenue per marketing dollar"),
    ("Intercept", f"=INTERCEPT({rev},{mk})", MONEY, "Predicted revenue with $0 marketing"),
    ("Average gross margin %", "=MonthlyPL!E14/MonthlyPL!C14", "0.0%", "Share of each sales dollar left after product costs"),
    ("Break-even monthly revenue", f"=(Assumptions!B6+AVERAGE({mk}))/B11", MONEY, "Revenue needed to cover fixed costs + average marketing"),
]
for i, (label, formula, fmt, note) in enumerate(stats, start=2):
    st.cell(i, 1, label).font = normal
    c = st.cell(i, 2, formula)
    c.font, c.number_format = normal, fmt
    c.alignment = Alignment(horizontal="right")
    st.cell(i, 3, note).font = Font(name=FONT, italic=True)
widths(st, (38, 16, 58))

# ---------------------------------------------------------------
# 8. NOTES SHEET
# ---------------------------------------------------------------
n = wb.create_sheet("Notes")
lines = [
    "ABOUT THIS PROJECT",
    "Simulated one-year dataset for a fictional campus cafe, generated with Python (random numbers, fixed seed).",
    "Blue text = typed-in inputs.  Black text = formulas.  Yellow cells = assumptions you can change.",
    "Revenue = Units x Price.   COGS = Units x Unit Cost.   Gross Profit = Revenue - COGS.",
    "Net Operating Income = Gross Profit - (Fixed Costs + Marketing).",
    "Break-even revenue = (Fixed Costs + Avg Marketing) / Gross Margin %.",
    "Tools: Python (random, math, openpyxl) and Excel (SUMIFS, COUNTIF, INDEX/MATCH, CORREL, RSQ, SLOPE, charts).",
]
for i, text in enumerate(lines, start=1):
    n.cell(i, 1, text).font = bold if i == 1 else normal
n.column_dimensions["A"].width = 110

wb.save(OUTPUT_FILE)
print(f"Saved {OUTPUT_FILE} ({len(sales_rows)} rows of simulated sales data)")
