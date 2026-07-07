import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

df = pd.read_csv("sales_clean.csv")
df["Order Date"] = pd.to_datetime(df["Order Date"])
df["Month"] = df["Order Date"].dt.strftime("%Y-%m")

wb = Workbook()

NAVY = "0B1220"; PANEL = "111A2E"; TEAL = "2DD4BF"; AMBER = "F5A623"
TEXT = "E7ECF5"; DIM_ROW = "16213A"

header_font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
header_fill = PatternFill("solid", fgColor="0F172A")
title_font = Font(name="Arial", bold=True, size=16, color="0F172A")
label_font = Font(name="Arial", size=10, color="5C6885")
kpi_font = Font(name="Arial", bold=True, size=20, color="0F766E")
thin = Side(style="thin", color="D9DEE8")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

# ============================================================
# SHEET 1: Raw Data  (Power Query output — cleaned, load-ready)
# ============================================================
ws_raw = wb.active
ws_raw.title = "Raw Data"
cols = ["Row ID", "Order ID", "Order Date", "Ship Date", "Ship Mode", "Customer Name",
        "Segment", "City", "State", "Region", "Category", "Sub-Category",
        "Product Name", "Sales", "Quantity", "Discount", "Profit", "Month"]
ws_raw.append(cols + ["First Order Flag"])
for c in ws_raw[1]:
    c.font = header_font
    c.fill = header_fill
for i, (_, row) in enumerate(df[cols].iterrows(), start=2):
    vals = list(row)
    vals[2] = vals[2].date() if hasattr(vals[2], "date") else vals[2]
    ws_raw.append(vals + [f'=IF(COUNTIF($B$2:B{i},B{i})=1,1,0)'])

n_rows = len(df) + 1
tab = Table(displayName="SalesData", ref=f"A1:S{n_rows}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
ws_raw.add_table(tab)
for i, colname in enumerate(cols, start=1):
    width = 14 if colname not in ("Product Name", "Customer Name") else 26
    ws_raw.column_dimensions[get_column_letter(i)].width = width
ws_raw.column_dimensions["S"].width = 12
ws_raw.freeze_panes = "A2"

# ============================================================
# SHEET 2: Summary (aggregation feeding the dashboard/charts)
# ============================================================
ws_sum = wb.create_sheet("Summary")
ws_sum.sheet_view.showGridLines = False

months = sorted(df["Month"].unique())
categories = sorted(df["Category"].unique())
regions = sorted(df["Region"].unique())

ws_sum["A1"] = "Monthly Revenue"
ws_sum["A1"].font = Font(bold=True, size=12)
ws_sum["A2"] = "Month"; ws_sum["B2"] = "Revenue"
ws_sum["A2"].font = ws_sum["B2"].font = header_font
ws_sum["A2"].fill = ws_sum["B2"].fill = header_fill
for i, m in enumerate(months, start=3):
    ws_sum[f"A{i}"] = m
    ws_sum[f"B{i}"] = f'=SUMIFS(SalesData[Sales],SalesData[Month],A{i})'
    ws_sum[f"B{i}"].number_format = '$#,##0'
last_month_row = 2 + len(months)

cat_start = last_month_row + 3
ws_sum[f"A{cat_start}"] = "Category Performance"
ws_sum[f"A{cat_start}"].font = Font(bold=True, size=12)
hdr = cat_start + 1
ws_sum[f"A{hdr}"] = "Category"; ws_sum[f"B{hdr}"] = "Revenue"
ws_sum[f"C{hdr}"] = "Profit"; ws_sum[f"D{hdr}"] = "Margin %"
for col in "ABCD":
    ws_sum[f"{col}{hdr}"].font = header_font
    ws_sum[f"{col}{hdr}"].fill = header_fill
for i, cat in enumerate(categories, start=hdr + 1):
    ws_sum[f"A{i}"] = cat
    ws_sum[f"B{i}"] = f'=SUMIFS(SalesData[Sales],SalesData[Category],A{i})'
    ws_sum[f"C{i}"] = f'=SUMIFS(SalesData[Profit],SalesData[Category],A{i})'
    ws_sum[f"D{i}"] = f'=C{i}/B{i}'
    ws_sum[f"B{i}"].number_format = '$#,##0'
    ws_sum[f"C{i}"].number_format = '$#,##0'
    ws_sum[f"D{i}"].number_format = '0.0%'
cat_end = hdr + len(categories)

reg_start = cat_end + 3
ws_sum[f"A{reg_start}"] = "Regional Performance"
ws_sum[f"A{reg_start}"].font = Font(bold=True, size=12)
hdr2 = reg_start + 1
ws_sum[f"A{hdr2}"] = "Region"; ws_sum[f"B{hdr2}"] = "Revenue"
ws_sum[f"C{hdr2}"] = "% of Total"
for col in "ABC":
    ws_sum[f"{col}{hdr2}"].font = header_font
    ws_sum[f"{col}{hdr2}"].fill = header_fill
for i, reg in enumerate(regions, start=hdr2 + 1):
    ws_sum[f"A{i}"] = reg
    ws_sum[f"B{i}"] = f'=SUMIFS(SalesData[Sales],SalesData[Region],A{i})'
    ws_sum[f"C{i}"] = f'=B{i}/SUM($B${hdr2+1}:$B${hdr2+len(regions)})'
    ws_sum[f"B{i}"].number_format = '$#,##0'
    ws_sum[f"C{i}"].number_format = '0.0%'
reg_end = hdr2 + len(regions)

for col, w in zip("ABCD", [16, 14, 14, 12]):
    ws_sum.column_dimensions[col].width = w

# ============================================================
# SHEET 3: Dashboard (KPI cards + charts + DAX-style measures)
# ============================================================
ws = wb.create_sheet("Dashboard")
ws.sheet_view.showGridLines = False
ws.sheet_properties.tabColor = "2DD4BF"

ws.merge_cells("B2:K2")
ws["B2"] = "Executive Sales Dashboard"
ws["B2"].font = Font(name="Arial", bold=True, size=20, color="0F172A")
ws.merge_cells("B3:K3")
ws["B3"] = "Superstore sales performance — built with Excel formulas over Power-Query-cleaned data"
ws["B3"].font = Font(name="Arial", size=10, color="5C6885")

kpi_defs = [
    ("Total Revenue", "=SUM(SalesData[Sales])", '$#,##0'),
    ("Total Profit", "=SUM(SalesData[Profit])", '$#,##0'),
    ("Profit Margin", "=D6/B6", '0.0%'),
    ("Avg Order Value", "=B6/SUM(SalesData[First Order Flag])", '$#,##0'),
]

kpi_cols = ["B", "E", "H", "K"]
positions = [("B", "C"), ("D", "E"), ("F", "G"), ("H", "I")]
row_top, row_bot = 5, 7
for (c1, c2), (label, formula, fmt) in zip(positions, kpi_defs):
    ws.merge_cells(f"{c1}{row_top}:{c2}{row_top}")
    ws.merge_cells(f"{c1}{row_top+1}:{c2}{row_top+1}")
    ws.merge_cells(f"{c1}{row_top+2}:{c2}{row_top+2}")
    lbl = ws[f"{c1}{row_top}"]; lbl.value = label; lbl.font = label_font
    val = ws[f"{c1}{row_top+1}"]; val.value = formula; val.font = kpi_font; val.number_format = fmt
    for r in range(row_top, row_top + 3):
        for c in (c1, c2):
            ws[f"{c}{r}"].fill = PatternFill("solid", fgColor="F0FDFA")
            ws[f"{c}{r}"].border = border

chart_row = row_top + 5

line = LineChart()
line.title = "Monthly Revenue Trend"
line.style = 10
line.y_axis.title = "Revenue (USD)"
line.height = 8
line.width = 22
data = Reference(ws_sum, min_col=2, min_row=2, max_row=last_month_row)
cats = Reference(ws_sum, min_col=1, min_row=3, max_row=last_month_row)
line.add_data(data, titles_from_data=True)
line.set_categories(cats)
ws.add_chart(line, f"B{chart_row}")

bar = BarChart()
bar.title = "Revenue by Category"
bar.style = 10
bar.height = 8
bar.width = 14
cdata = Reference(ws_sum, min_col=2, min_row=hdr, max_row=cat_end)
ccats = Reference(ws_sum, min_col=1, min_row=hdr + 1, max_row=cat_end)
bar.add_data(cdata, titles_from_data=True)
bar.set_categories(ccats)
ws.add_chart(bar, f"L{chart_row}")

bar2 = BarChart()
bar2.type = "bar"
bar2.title = "Revenue by Region"
bar2.style = 11
bar2.height = 8
bar2.width = 14
rdata = Reference(ws_sum, min_col=2, min_row=hdr2, max_row=reg_end)
rcats = Reference(ws_sum, min_col=1, min_row=hdr2 + 1, max_row=reg_end)
bar2.add_data(rdata, titles_from_data=True)
bar2.set_categories(rcats)
ws.add_chart(bar2, f"L{chart_row + 17}")

for col, w in zip("BCDEFGHIJKL", [13]*11):
    ws.column_dimensions[col].width = w

wb.save("executive_dashboard.xlsx")
print("saved")
