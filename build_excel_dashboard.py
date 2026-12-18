"""
Project 8 - Excel Dashboard (built with openpyxl)
Creates Retail_Sales_Dashboard.xlsx with:
  * 'Data'      - 5,000 raw orders
  * 'Dashboard' - KPI cards, region dropdown filter, tables driven by SUMIFS formulas, 3 charts
Everything on the dashboard is a live FORMULA - change the dropdown in C3 and it all updates.
Run from repo root:  python retail-sales-dashboard/build_excel_dashboard.py
Author: Pavithra Menon
"""
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
df = pd.read_csv(ROOT / "data" / "retail_sales.csv", parse_dates=["order_date"])
N = len(df) + 1                                   # last data row

F = "Arial"
NAVY, PURPLE, LIGHT = "1F2A5C", "4C3FB5", "EDEAFB"
hdr_font = Font(name=F, bold=True, color="FFFFFF")
hdr_fill = PatternFill("solid", fgColor=NAVY)
thin = Side(style="thin", color="CCCCCC")
box = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()
dash = wb.active
dash.title = "Dashboard"
data = wb.create_sheet("Data")

# ---------------- Data sheet ----------------
cols = list(df.columns)
data.append(cols)
for row in df.itertuples(index=False):
    data.append([v.to_pydatetime() if hasattr(v, "to_pydatetime") else v for v in row])
for c in data[1]:
    c.font, c.fill = hdr_font, hdr_fill
col = {name: chr(65 + i) for i, name in enumerate(cols)}          # column letters
for r in range(2, N + 1):
    data[f"{col['order_date']}{r}"].number_format = "yyyy-mm-dd"
for name in ("unit_price", "revenue", "cost", "profit"):
    for r in range(2, N + 1):
        data[f"{col[name]}{r}"].number_format = "#,##0.00"
for i, w in enumerate([10, 12, 12, 9, 13, 16, 11, 9, 9, 11, 11, 11, 13]):
    data.column_dimensions[chr(65 + i)].width = w
data.freeze_panes = "A2"
data.auto_filter.ref = f"A1:{chr(64 + len(cols))}{N}"

def rng(name):                                                    # e.g. Data!$J$2:$J$5001
    return f"Data!${col[name]}$2:${col[name]}${N}"

REV, PRO, REG, CAT, DT, OID = rng("revenue"), rng("profit"), rng("region"), rng("category"), rng("order_date"), rng("order_id")

# ---------------- Dashboard layout ----------------
dash.sheet_view.showGridLines = False
for c, w in zip("ABCDEFGHIJKLMN", [2, 22, 18, 18, 18, 18, 3, 16, 16, 16, 16, 16, 16, 3]):
    dash.column_dimensions[c].width = w

dash.merge_cells("B1:M1")
dash["B1"] = "Retail Sales Dashboard 2024-2025"
dash["B1"].font = Font(name=F, size=20, bold=True, color="FFFFFF")
dash["B1"].fill = PatternFill("solid", fgColor=NAVY)
dash["B1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
dash.row_dimensions[1].height = 38

dash["B3"] = "Select region  >"
dash["B3"].font = Font(name=F, bold=True)
dash["C3"] = "All"
dash["C3"].font = Font(name=F, bold=True, color="0000FF")                 # blue = user input
dash["C3"].fill = PatternFill("solid", fgColor="FFFF99")                  # yellow = fill-in cell
dash["C3"].border = box
dv = DataValidation(type="list", formula1='"All,North,South,East,West"', allow_blank=False)
dash.add_data_validation(dv); dv.add("C3")
dash["D3"] = "(dropdown: affects KPIs, category table and monthly trend)"
dash["D3"].font = Font(name=F, italic=True, size=9, color="666666")

SEL = 'IF($C$3="All","*",$C$3)'                                          # wildcard when "All"

# KPI cards (row 5 label, row 6 value)
kpis = [("B", "Total Revenue", f"=SUMIFS({REV},{REG},{SEL})", '#,##0'),
        ("C", "Total Profit", f"=SUMIFS({PRO},{REG},{SEL})", '#,##0'),
        ("D", "Profit Margin", "=IF(B6=0,0,C6/B6)", '0.0%'),
        ("E", "Orders", f"=COUNTIFS({REG},{SEL})", '#,##0'),
        ("F", "Avg Order Value", "=IF(E6=0,0,B6/E6)", '#,##0')]
for c, label, formula, fmt in kpis:
    dash[f"{c}5"] = label
    dash[f"{c}5"].font = Font(name=F, size=9, bold=True, color="666666")
    dash[f"{c}5"].fill = PatternFill("solid", fgColor=LIGHT)
    dash[f"{c}6"] = formula
    dash[f"{c}6"].font = Font(name=F, size=18, bold=True, color=PURPLE)
    dash[f"{c}6"].fill = PatternFill("solid", fgColor=LIGHT)
    dash[f"{c}6"].number_format = fmt
    for r in (5, 6):
        dash[f"{c}{r}"].alignment = Alignment(horizontal="center", vertical="center")
dash.row_dimensions[6].height = 34

def header(cell_range, labels):
    for cell, text in zip(cell_range, labels):
        cell.value, cell.font, cell.fill = text, hdr_font, hdr_fill
        cell.alignment = Alignment(horizontal="center")

# Table 1: by region (ignores dropdown on purpose)
dash["B8"] = "Revenue by Region (all regions)"; dash["B8"].font = Font(name=F, bold=True, size=12, color=NAVY)
header(dash["B9:D9"][0], ["Region", "Revenue", "Profit"])
for i, r in enumerate(["North", "South", "East", "West"]):
    row = 10 + i
    dash[f"B{row}"] = r
    dash[f"C{row}"] = f"=SUMIFS({REV},{REG},B{row})"
    dash[f"D{row}"] = f"=SUMIFS({PRO},{REG},B{row})"
    dash[f"C{row}"].number_format = dash[f"D{row}"].number_format = "#,##0"

# Table 2: by category (respects dropdown)
dash["B16"] = "Revenue by Category (filtered)"; dash["B16"].font = Font(name=F, bold=True, size=12, color=NAVY)
header(dash["B17:D17"][0], ["Category", "Revenue", "Profit"])
for i, cname in enumerate(["Electronics", "Home & Kitchen", "Sports", "Clothing", "Grocery"]):
    row = 18 + i
    dash[f"B{row}"] = cname
    dash[f"C{row}"] = f"=SUMIFS({REV},{CAT},B{row},{REG},{SEL})"
    dash[f"D{row}"] = f"=SUMIFS({PRO},{CAT},B{row},{REG},{SEL})"
    dash[f"C{row}"].number_format = dash[f"D{row}"].number_format = "#,##0"

# Table 3: monthly trend, 24 months (respects dropdown)
dash["B25"] = "Monthly Revenue (filtered)"; dash["B25"].font = Font(name=F, bold=True, size=12, color=NAVY)
header(dash["B26:C26"][0], ["Month", "Revenue"])
dash["D26"] = "Orders"; dash["D26"].font, dash["D26"].fill = hdr_font, hdr_fill
dash["D26"].alignment = Alignment(horizontal="center")
dash["B27"] = "=DATE(2024,1,1)"
for i in range(24):
    row = 27 + i
    if i:
        dash[f"B{row}"] = f"=EDATE(B{row - 1},1)"
    dash[f"B{row}"].number_format = "mmm-yy"
    dash[f"B{row}"].alignment = Alignment(horizontal="center")
    dash[f"C{row}"] = f'=SUMIFS({REV},{DT},">="&B{row},{DT},"<"&EDATE(B{row},1),{REG},{SEL})'
    dash[f"D{row}"] = f'=COUNTIFS({DT},">="&B{row},{DT},"<"&EDATE(B{row},1),{REG},{SEL})'
    dash[f"C{row}"].number_format = "#,##0"
for row in dash["B9:D13"] + dash["B17:D22"] + dash["B26:D50"]:
    for c in row:
        c.border = box
        if c.font == Font():
            c.font = Font(name=F)
        if c.font.name != F:
            c.font = Font(name=F, bold=c.font.bold, color=c.font.color, size=c.font.size)

# ---------------- Charts ----------------
def finish(ch, title):
    ch.title = title
    ch.roundedCorners = False
    ch.legend = None if not isinstance(ch, PieChart) else ch.legend
    if ch.legend is not None:
        ch.legend.overlay = False
    if ch.title is not None:
        ch.title.overlay = False
    if not isinstance(ch, PieChart):
        ch.x_axis.delete = False
        ch.y_axis.delete = False
    return ch

line = LineChart(); line.height, line.width = 8.5, 17
line.add_data(Reference(dash, min_col=3, min_row=26, max_row=50), titles_from_data=True)
line.set_categories(Reference(dash, min_col=2, min_row=27, max_row=50))
line.x_axis.number_format = "mmm-yy"; line.y_axis.number_format = "#,##0"
line.series[0].graphicalProperties.line.solidFill = PURPLE
line.series[0].graphicalProperties.line.width = 28000
dash.add_chart(finish(line, "Monthly Revenue Trend"), "H5")

bar = BarChart(); bar.type = "bar"; bar.height, bar.width = 7.5, 17
bar.add_data(Reference(dash, min_col=3, min_row=17, max_row=22), titles_from_data=True)
bar.set_categories(Reference(dash, min_col=2, min_row=18, max_row=22))
bar.series[0].graphicalProperties.solidFill = PURPLE
bar.y_axis.number_format = "#,##0"
dash.add_chart(finish(bar, "Revenue by Category"), "H23")

pie = PieChart(); pie.height, pie.width = 7.5, 17
pie.add_data(Reference(dash, min_col=3, min_row=9, max_row=13), titles_from_data=True)
pie.set_categories(Reference(dash, min_col=2, min_row=10, max_row=13))
pie.dataLabels = DataLabelList(); pie.dataLabels.showPercent = True
pie.dataLabels.showVal = pie.dataLabels.showCatName = pie.dataLabels.showSerName = False
dash.add_chart(finish(pie, "Revenue Share by Region"), "H38")

dash["B52"] = ("Notes: all figures are live SUMIFS/COUNTIFS formulas on the 'Data' sheet. Data is synthetic "
               "(see data/generate_data.py). Yellow cell C3 is the only input.")
dash["B52"].font = Font(name=F, italic=True, size=9, color="666666")

out = Path(__file__).with_name("Retail_Sales_Dashboard.xlsx")
wb.save(out)
print("Saved", out)
