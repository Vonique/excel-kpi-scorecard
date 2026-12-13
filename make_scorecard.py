from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
import sys

PINK = "E8A3B5"
DEEP = "B5506E"
CREAM = "FBF5EE"
SOFT = "F6DDE4"
F = "Franklin Gothic Book"

wb = Workbook()
dash = wb.active
dash.title = "Scorecard"
data = wb.create_sheet("Monthly Data")

months = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
rows = [
    [4200, 5100, 6300, 7400],
    [1650, 1980, 2400, 2810],
    [1300, 1520, 1890, 2150],
    [610, 720, 860, 980],
    [1750, 2100, 2550, 3000],
]
labels = ["Markets", "Online", "Wholesale", "Units sold", "COGS"]

hdr_font = Font(name=F, size=11, bold=True, color="FFFFFF")
body = Font(name=F, size=11, color="000000")
fill_h = PatternFill("solid", fgColor=DEEP)
fill_c = PatternFill("solid", fgColor=CREAM)

data["A1"] = "Metric"
for i, m in enumerate(months):
    data.cell(row=1, column=i + 2, value=m)
for c in range(1, 14):
    data.cell(row=1, column=c).font = hdr_font
    data.cell(row=1, column=c).fill = fill_h
for r, (lab, vals) in enumerate(zip(labels, rows), start=2):
    data.cell(row=r, column=1, value=lab).font = body
    for i, v in enumerate(vals):
        data.cell(row=r, column=i + 2, value=v).font = body
data["A7"] = "Total revenue"
data["A8"] = "Gross margin %"
data["A9"] = "Average price per unit"
for i in range(12):
    col = data.cell(row=1, column=i + 2).column_letter
    data[f"{col}7"] = f'=IF(COUNT({col}2:{col}4)=0,NA(),SUM({col}2:{col}4))'
    data[f"{col}8"] = f'=IF(ISNA({col}7),NA(),({col}7-{col}6)/{col}7)'
    data[f"{col}9"] = f'=IF(ISNA({col}7),NA(),{col}7/{col}5)'
    data[f"{col}8"].number_format = "0.0%"
    data[f"{col}9"].number_format = "$#,##0.00"
    for r in range(2, 8):
        data[f"{col}{r}"].number_format = "#,##0"
for r in range(7, 10):
    data.cell(row=r, column=1).font = Font(name=F, size=11, bold=True)
data.column_dimensions["A"].width = 26
data.sheet_view.showGridLines = False

for r in range(1, 40):
    for c in range(1, 16):
        dash.cell(row=r, column=c).fill = fill_c
dash.sheet_view.showGridLines = False
for c, w in zip("ABCDEFGHIJKLMN", [2, 16, 16, 2, 16, 16, 2, 16, 16, 2, 16, 16, 2, 2]):
    dash.column_dimensions[c].width = w

dash["B2"] = "BUSINESS SCORECARD"
dash["B2"].font = Font(name=F, size=20, color=DEEP)
dash["B3"] = "Sample with fictional data"
dash["B3"].font = Font(name=F, size=10, italic=True, color="000000")
dash["H3"] = "Month"
dash["H3"].font = Font(name=F, size=11, color="000000")
dash["I3"] = "Apr"
dash["I3"].font = Font(name=F, size=12, bold=True, color=DEEP)
dash["I3"].fill = PatternFill("solid", fgColor=SOFT)
dv = DataValidation(type="list", formula1='"' + ",".join(months) + '"', allow_blank=False)
dash.add_data_validation(dv)
dv.add("I3")

idx = "MATCH($I$3,'Monthly Data'!$B$1:$M$1,0)"
cards = [
    ("B", "C", "Total revenue", 7, "$#,##0"),
    ("E", "F", "Units sold", 5, "#,##0"),
    ("H", "I", "Gross margin", 8, "0.0%"),
    ("K", "L", "Avg price / unit", 9, "$#,##0.00"),
]
thin = Side(style="thin", color=PINK)
card_fill = PatternFill("solid", fgColor="FFFFFF")
for c1, c2, title, row, fmt in cards:
    dash.merge_cells(f"{c1}5:{c2}5")
    dash.merge_cells(f"{c1}6:{c2}7")
    dash.merge_cells(f"{c1}8:{c2}8")
    dash[f"{c1}5"] = title.upper()
    dash[f"{c1}5"].font = Font(name=F, size=10, color="FFFFFF")
    dash[f"{c1}5"].fill = PatternFill("solid", fgColor=PINK)
    dash[f"{c2}5"].fill = PatternFill("solid", fgColor=PINK)
    cur = f"INDEX('Monthly Data'!$B${row}:$M${row},{idx})"
    prev = f"INDEX('Monthly Data'!$B${row}:$M${row},{idx}-1)"
    dash[f"{c1}6"] = f'=IFERROR({cur},"")'
    dash[f"{c1}6"].number_format = fmt
    dash[f"{c1}6"].font = Font(name=F, size=22, color=DEEP)
    dash[f"{c1}8"] = f'=IFERROR(IF({idx}=1,"",{cur}/{prev}-1),"")'
    dash[f"{c1}8"].number_format = '"▲ "0.0%" vs last month";"▼ "0.0%" vs last month"'
    dash[f"{c1}8"].font = Font(name=F, size=10, color="000000")
    for r in range(5, 9):
        for cc in (c1, c2):
            cell = dash[f"{cc}{r}"]
            if r > 5:
                cell.fill = card_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    dash.conditional_formatting.add(f"{c1}8", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, color="C00000")))

bar = BarChart()
bar.type = "col"
bar.grouping = "stacked"
bar.overlap = 100
bar.title = "Revenue by channel, 12 months"
bar.add_data(Reference(data, min_col=1, max_col=13, min_row=2, max_row=4), from_rows=True, titles_from_data=True)
bar.set_categories(Reference(data, min_col=2, max_col=13, min_row=1))
for s, col in zip(bar.series, [DEEP, PINK, "D9C2A7"]):
    s.graphicalProperties.solidFill = col
    s.graphicalProperties.line.solidFill = col
bar.height, bar.width = 8, 14
bar.legend.position = "r"
bar.x_axis.delete = False
bar.y_axis.delete = False
bar.y_axis.numFmt = "$#,##0"
bar.y_axis.majorGridlines = None
dash.add_chart(bar, "B10")

line = LineChart()
line.title = "Gross margin trend"
line.add_data(Reference(data, min_col=1, max_col=13, min_row=8, max_row=8), from_rows=True, titles_from_data=True)
line.set_categories(Reference(data, min_col=2, max_col=13, min_row=1))
line.series[0].graphicalProperties.line.solidFill = DEEP
line.series[0].graphicalProperties.line.width = 28000
line.y_axis.numFmt = "0%"
line.legend = None
line.series[0].smooth = False
line.x_axis.delete = False
line.y_axis.delete = False
line.y_axis.scaling.min = 0.5
line.y_axis.scaling.max = 0.9
line.y_axis.majorGridlines = None
line.height, line.width = 8, 12
dash.add_chart(line, "I10")

wb.properties.creator = ""
wb.properties.lastModifiedBy = ""
wb.properties.title = ""
wb.save(sys.argv[1])
