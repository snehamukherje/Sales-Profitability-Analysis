"""Builds Sales_Dashboard.xlsx from the three files in data/. Every summary cell is an Excel formula."""
import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
read = lambda n: pd.read_csv(os.path.join(HERE, "data", n))
orders, lines, targets = read("orders.csv"), read("order_details.csv"), read("sales_targets.csv")
orders["Order Date"] = pd.to_datetime(orders["Order Date"])
targets["Month"] = pd.to_datetime(targets["Month"])

NAVY = "1F3A5F"
head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=NAVY)
thin = Side(style="thin", color="D0D7E2")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
INR, PCT = "#,##0;-#,##0", "0.0%"

wb = Workbook()
dash = wb.active
dash.title = "Dashboard"
calc = wb.create_sheet("Summary")
data = wb.create_sheet("Lines")
odr = wb.create_sheet("Orders")
tgt = wb.create_sheet("Targets")

def header(ws, row, col, names):
    for i, n in enumerate(names):
        c = ws.cell(row, col + i, n)
        c.font, c.fill, c.border = head_font, head_fill, box
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def put(ws, row, col, value, fmt=None, bold=False):
    c = ws.cell(row, col, value)
    c.border = box
    if fmt: c.number_format = fmt
    if bold: c.font = Font(bold=True)
    return c

# Source tabs. Lines looks up date and state from Orders, so the merge itself is visible.
header(odr, 1, 1, ["Order ID", "Order Date", "Customer", "State", "City"])
for r, v in enumerate(orders.itertuples(index=False), 2):
    for c, x in enumerate(v, 1): odr.cell(r, c, x)
    odr.cell(r, 2).number_format = "dd-mmm-yy"
NO = len(orders) + 1
header(data, 1, 1, ["Order ID", "Amount", "Profit", "Quantity", "Category", "Sub-Category", "Month", "State"])
for r, v in enumerate(lines.itertuples(index=False), 2):
    for c, x in enumerate(v, 1): data.cell(r, c, x)
    d = f"INDEX(Orders!$B$2:$B${NO},MATCH(A{r},Orders!$A$2:$A${NO},0))"
    data.cell(r, 7, f"=DATE(YEAR({d}),MONTH({d}),1)").number_format = "mmm-yy"
    data.cell(r, 8, f"=INDEX(Orders!$D$2:$D${NO},MATCH(A{r},Orders!$A$2:$A${NO},0))")
NL = len(lines) + 1
header(tgt, 1, 1, ["Month", "Category", "Target"])
for r, v in enumerate(targets.itertuples(index=False), 2):
    for c, x in enumerate(v, 1): tgt.cell(r, c, x)
    tgt.cell(r, 1).number_format = "mmm-yy"
NT = len(targets) + 1

rng = lambda col: f"Lines!${col}$2:${col}${NL}"
AMT, PRO, CAT, SUB, MON, STA = map(rng, "BCEFGH")
T_M, T_C, T_V = (f"Targets!${c}$2:${c}${NT}" for c in "ABC")

# Summary tab
cats = ["Clothing", "Electronics", "Furniture"]
header(calc, 1, 1, ["Category", "Sales", "Target", "Achieved", "Profit", "Margin", "Months on target"])
months = sorted(targets["Month"].unique())
for i, cat in enumerate(cats):
    r = 2 + i
    put(calc, r, 1, cat)
    put(calc, r, 2, f"=SUMIFS({AMT},{CAT},A{r})", INR)
    put(calc, r, 3, f"=SUMIFS({T_V},{T_C},A{r})", INR)
    put(calc, r, 4, f"=B{r}/C{r}", PCT)
    put(calc, r, 5, f"=SUMIFS({PRO},{CAT},A{r})", INR)
    put(calc, r, 6, f"=E{r}/B{r}", PCT)
put(calc, 5, 1, "Total", bold=True)
for c, L, fmt in ((2, "B", INR), (3, "C", INR), (5, "E", INR)):
    put(calc, 5, c, f"=SUM({L}2:{L}4)", fmt, True)
put(calc, 5, 4, "=B5/C5", PCT, True)
put(calc, 5, 6, "=E5/B5", PCT, True)

# monthly actual vs target for all three categories
header(calc, 8, 1, ["Month"] + [f"{c} {k}" for c in cats for k in ("actual", "target", "achieved")])
for i, m in enumerate(months):
    r = 9 + i
    put(calc, r, 1, pd.Timestamp(m).to_pydatetime(), "mmm-yy")
    for j, cat in enumerate(cats):
        c = 2 + 3 * j
        a = put(calc, r, c, f'=SUMIFS({AMT},{CAT},"{cat}",{MON},$A{r})', INR)
        t = put(calc, r, c + 1, f'=SUMIFS({T_V},{T_C},"{cat}",{T_M},$A{r})', INR)
        put(calc, r, c + 2, f"={a.coordinate}/{t.coordinate}", PCT)
for i, cat in enumerate(cats):
    L = calc.cell(8, 4 + 3 * i).column_letter
    put(calc, 2 + i, 7, f'=COUNTIF({L}9:{L}20,">=1")')

subs = lines.groupby("Sub-Category").Profit.sum().sort_values().index.tolist()
header(calc, 23, 1, ["Sub-Category", "Sales", "Profit", "Margin"])
for i, s in enumerate(subs):
    r = 24 + i
    put(calc, r, 1, s)
    put(calc, r, 2, f"=SUMIFS({AMT},{SUB},A{r})", INR)
    put(calc, r, 3, f"=SUMIFS({PRO},{SUB},A{r})", INR)
    put(calc, r, 4, f"=C{r}/B{r}", PCT)
SUB_END = 23 + len(subs)

top = orders.groupby("State")["Order ID"].count().sort_values(ascending=False).index.tolist()
ST = SUB_END + 3
header(calc, ST, 1, ["State", "Orders", "Sales", "Profit", "Margin"])
for i, s in enumerate(top):
    r = ST + 1 + i
    put(calc, r, 1, s)
    put(calc, r, 2, f"=COUNTIF(Orders!$D$2:$D${NO},A{r})", INR)
    put(calc, r, 3, f"=SUMIFS({AMT},{STA},A{r})", INR)
    put(calc, r, 4, f"=SUMIFS({PRO},{STA},A{r})", INR)
    put(calc, r, 5, f"=D{r}/C{r}", PCT)

# Dashboard
dash.sheet_view.showGridLines = False
for col, w in zip("ABCDEFGHIJKLMNOP", [2] + [13] * 15):
    dash.column_dimensions[col].width = w
dash["B1"] = "Sales and Profitability Dashboard, April 2018 to March 2019"
dash["B1"].font = Font(bold=True, size=18, color=NAVY)
cards = [("Sales", "=Summary!B5", INR), ("Profit", "=Summary!E5", INR), ("Profit margin", "=Summary!F5", PCT),
         ("Orders", f"=COUNTA(Orders!$A$2:$A${NO})", INR), ("Target achieved", "=Summary!D5", PCT)]
for i, (label, f, fmt) in enumerate(cards):
    col = 2 + 3 * i
    for row, val, font in ((3, label, Font(size=10, color="FFFFFF")), (4, f, Font(size=20, bold=True, color="FFFFFF"))):
        dash.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)
        c = dash.cell(row, col, val)
        c.font, c.fill, c.number_format = font, head_fill, fmt
        dash.cell(row, col + 1).fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
dash.row_dimensions[4].height = 32

header(dash, 6, 2, ["Category", "Sales", "Target", "Achieved", "Profit", "Margin", "Months on target"])
for r in range(2, 5):
    for c, fmt in enumerate([None, INR, INR, PCT, INR, PCT, "0"], 1):
        put(dash, r + 5, c + 1, f"=Summary!{calc.cell(r, c).coordinate}", fmt)
red = PatternFill("solid", fgColor="F8D0CC")
dash.conditional_formatting.add("E7:E9", CellIsRule(operator="lessThan", formula=["1"], fill=red))

dash["J6"] = "Pick a category:"
dash["J6"].font = Font(bold=True)
dash["L6"] = "Furniture"
dash["L6"].fill = PatternFill("solid", fgColor="FFF2B3")
dash["L6"].font = Font(bold=True)
dash["L6"].border = box
dv = DataValidation(type="list", formula1='"Clothing,Electronics,Furniture"', allow_blank=False)
dash.add_data_validation(dv)
dv.add("L6")
dash["J7"] = "drives the monthly chart below"
dash["J7"].font = Font(italic=True, size=9, color="666666")

# chart feed for the picked category
header(dash, 52, 2, ["Month", "Actual", "Target", "Achieved"])
for i in range(12):
    r, s = 53 + i, 9 + i
    put(dash, r, 2, f'=TEXT(Summary!A{s},"mmm yy")')
    pick = lambda k: f"=INDEX(Summary!$B{s}:$J{s},1,MATCH($L$6&\" {k}\",Summary!$B$8:$J$8,0))"
    put(dash, r, 3, pick("actual"), INR)
    put(dash, r, 4, pick("target"), INR)
    put(dash, r, 5, f"=C{r}/D{r}", PCT)
dash.conditional_formatting.add("E53:E64", CellIsRule(operator="lessThan", formula=["1"], fill=red))

def finish(ch, anchor, w, h):
    ch.width, ch.height = w, h
    ch.x_axis.delete = ch.y_axis.delete = False
    ch.legend.position = "b"
    dash.add_chart(ch, anchor)

bar = BarChart()
bar.title = "Monthly sales vs target (picked category)"
bar.add_data(Reference(dash, min_col=3, min_row=52, max_row=64), titles_from_data=True)
bar.set_categories(Reference(dash, min_col=2, min_row=53, max_row=64))
bar.series[0].graphicalProperties.solidFill = NAVY
line = LineChart()
line.add_data(Reference(dash, min_col=4, min_row=52, max_row=64), titles_from_data=True)
line.series[0].graphicalProperties.line.solidFill = "D9534F"
line.series[0].graphicalProperties.line.width = 28000
line.series[0].smooth = False
bar += line
finish(bar, "B12", 17, 7.5)

def hbar(title, ref_vals, ref_cats, anchor, w, h, fmt):
    ch = BarChart()
    ch.type, ch.title = "bar", title
    ch.add_data(ref_vals, titles_from_data=True)
    ch.set_categories(ref_cats)
    ch.series[0].graphicalProperties.solidFill = NAVY
    ch.series[0].invertIfNegative = False
    ch.dataLabels = DataLabelList()
    ch.dataLabels.showVal, ch.dataLabels.numFmt = True, fmt
    for a in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(ch.dataLabels, a, False)
    ch.x_axis.scaling.orientation = "maxMin"
    ch.x_axis.tickLblPos = "low"
    ch.x_axis.tickLblSkip = 1
    ch.y_axis.majorGridlines = None
    finish(ch, anchor, w, h)
    ch.legend = None

hbar("Profit margin by category", Reference(calc, min_col=6, min_row=1, max_row=4),
     Reference(calc, min_col=1, min_row=2, max_row=4), "J12", 12, 7.5, "0.0%")
hbar("Profit by sub-category (losses first)", Reference(calc, min_col=3, min_row=23, max_row=SUB_END),
     Reference(calc, min_col=1, min_row=24, max_row=SUB_END), "B28", 17, 10.5, "#,##0")
hbar("Profit margin, top 5 states by orders", Reference(calc, min_col=5, min_row=ST, max_row=ST + 5),
     Reference(calc, min_col=1, min_row=ST + 1, max_row=ST + 5), "J28", 12, 10.5, "0.0%")

for ws, widths in ((calc, [18] + [14] * 9), (data, [11, 9, 9, 9, 13, 17, 10, 18]), (odr, [11, 12, 14, 18, 14]), (tgt, [10, 13, 9])):
    for i, w in enumerate(widths):
        ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = w
    ws.freeze_panes = "A2"
dash.page_setup.orientation = "landscape"
dash.sheet_properties.pageSetUpPr.fitToPage = True
dash.page_setup.fitToHeight = 1
dash.print_area = "A1:P48"
wb.save(os.path.join(HERE, "Sales_Dashboard.xlsx"))
