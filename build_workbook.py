"""Build the Week 1 Excel dashboard workbook (formula-driven)."""
import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import Rule, ColorScaleRule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.chart import BarChart, LineChart, Reference

BASE = os.path.dirname(os.path.abspath(__file__))
df = pd.read_csv(os.path.join(BASE, "output", "cleaned_data.csv"),
                 parse_dates=["Order Date", "Ship Date"])
N = len(df)
LAST = N + 1  # last data row in sheet (header is row 1)

NAVY = PatternFill("solid", fgColor="1F3864")
BLUE = PatternFill("solid", fgColor="2563EB")
LIGHT = PatternFill("solid", fgColor="DCE6F1")
GOLD = PatternFill("solid", fgColor="FFF2CC")
WHITE_B = Font(bold=True, color="FFFFFF", size=11)
TITLE = Font(bold=True, color="FFFFFF", size=16)
BOLD = Font(bold=True, size=11)
thin = Border(*[Side(style="thin", color="B0B0B0")] * 4)
MONEY = '#,##0.00'
MONEY0 = '$#,##0'

# Cleaned_Data column letters (24 original + Year, Month)
# A Row ID B Order ID C Order Date D Ship Date E Ship Mode F Customer ID
# G Customer Name H Segment I Postal J City K State L Country M Region
# N Market O Product ID P Category Q Sub-Category R Product Name S Sales
# T Quantity U Discount V Profit W Shipping X Priority Y Year Z Month
CD = "Cleaned_Data"
RNG = lambda col: f"{CD}!${col}$2:${col}${LAST}"

wb = Workbook()

# ---------- README ----------
ws = wb.active
ws.title = "README"
ws.sheet_properties.tabColor = "1F3864"
ws.merge_cells("A1:F1"); c = ws["A1"]
c.value = "Data Analyst Internship — Week 1: Excel & Data Fundamentals"
c.font = TITLE; c.fill = NAVY; c.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 30
lines = [
    ("Project", "Pivot Table Dashboard to Analyze Sales Performance"),
    ("Dataset", "Global Superstore 2016 — Orders sheet (51,290 rows, 2012–2015)"),
    ("Author", "COOL"),
    ("", ""),
    ("HOW TO USE", ""),
    ("1", "Dashboard sheet — KPIs, summary tables and charts (all formula-driven)."),
    ("2", "Cleaned_Data sheet — full cleaned dataset with filters. Do not edit formulas elsewhere."),
    ("3", "Summary_* sheets — pivot-style tables using SUMIF / COUNTIF / AVERAGEIF."),
    ("4", "Statistics sheet — mean, median, mode, variance using Excel formulas."),
    ("5", "Top_10_Sales sheet — highest sales rows, highlighted with conditional formatting."),
    ("", ""),
    ("NOTE ON PIVOT TABLES", "openpyxl cannot create native Excel PivotTables, so summaries are"),
    ("", "formula-driven pivot-style tables that recalculate automatically. To insert a native"),
    ("", "PivotTable yourself: select Cleaned_Data → Insert → PivotTable → drag Category to Rows"),
    ("", "and Sales to Values. You will get the same numbers as Summary_Category."),
    ("", ""),
    ("CLEANING LOG", "Duplicates removed: 0 | Missing Postal Code filled 'Not Available': 41,296 |"),
    ("", "Invalid sales/quantity rows: 0 | Ship-before-order rows: 0 | Rows kept: 51,290"),
]
r = 3
for a, b in lines:
    ws.cell(row=r, column=1, value=a).font = BOLD
    ws.cell(row=r, column=2, value=b)
    r += 1
ws.column_dimensions["A"].width = 24
ws.column_dimensions["B"].width = 95

# ---------- Cleaned_Data ----------
ws = wb.create_sheet(CD)
ws.sheet_properties.tabColor = "10B981"
for j, col in enumerate(df.columns, 1):
    c = ws.cell(row=1, column=j, value=col)
    c.font = WHITE_B; c.fill = NAVY; c.alignment = Alignment(horizontal="center")
for i, row in enumerate(df.itertuples(index=False), 2):
    for j, v in enumerate(row, 1):
        if isinstance(v, pd.Timestamp):
            v = v.to_pydatetime().date()
        ws.cell(row=i, column=j, value=v)
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:{get_column_letter(len(df.columns))}{LAST}"
widths = [9, 24, 12, 12, 14, 14, 20, 13, 14, 18, 18, 16, 18, 13, 15, 16, 15, 42, 12, 9, 9, 12, 12, 13, 8, 8]
for j, w in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(j)].width = w
for col in "SVW":
    for cell in ws[f"{col}2:{col}{LAST}"]:
        cell[0].number_format = MONEY

# ---------- Summary sheet builder ----------
def summary_sheet(title, dim_col, values, tab):
    ws = wb.create_sheet(title)
    ws.sheet_properties.tabColor = tab
    ws.merge_cells("A1:G1"); c = ws["A1"]
    c.value = f"Sales Summary by {title.replace('Summary_', '').replace('_', ' ')} (pivot-style, formula-driven)"
    c.font = Font(bold=True, color="FFFFFF", size=13); c.fill = NAVY
    heads = [title.replace("Summary_", "").replace("_", " "), "Revenue ($)", "Profit ($)",
             "Transactions", "Quantity Sold", "Avg Sale ($)", "Revenue Share %"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(row=2, column=j, value=h)
        c.font = WHITE_B; c.fill = BLUE; c.border = thin
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, v in enumerate(values):
        r = 3 + i
        ws.cell(row=r, column=1, value=v).border = thin
        ws.cell(row=r, column=2, value=f"=SUMIF({RNG(dim_col)},$A{r},{RNG('S')})")
        ws.cell(row=r, column=3, value=f"=SUMIF({RNG(dim_col)},$A{r},{RNG('V')})")
        ws.cell(row=r, column=4, value=f"=COUNTIF({RNG(dim_col)},$A{r})")
        ws.cell(row=r, column=5, value=f"=SUMIF({RNG(dim_col)},$A{r},{RNG('T')})")
        ws.cell(row=r, column=6, value=f"=AVERAGEIF({RNG(dim_col)},$A{r},{RNG('S')})")
        ws.cell(row=r, column=7, value=f"=IFERROR(B{r}/SUM($B$3:$B${2+len(values)}),0)")
        for j in range(2, 8):
            ws.cell(row=r, column=j).border = thin
        for j in (2, 3, 6):
            ws.cell(row=r, column=j).number_format = MONEY
        ws.cell(row=r, column=7).number_format = "0.00%"
    tr = 3 + len(values)
    ws.cell(row=tr, column=1, value="TOTAL").font = BOLD
    for j in (2, 3, 4, 5):
        col = get_column_letter(j)
        c = ws.cell(row=tr, column=j, value=f"=SUM({col}3:{col}{tr-1})")
        c.font = BOLD; c.fill = GOLD; c.border = thin
        if j in (2, 3):
            c.number_format = MONEY
    for j, w in enumerate([24, 16, 16, 14, 14, 14, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    return ws

cat = df.groupby("Category")["Sales"].sum().sort_values(ascending=False).index.tolist()
reg = df.groupby("Region")["Sales"].sum().sort_values(ascending=False).index.tolist()
yrs = sorted(df["Year"].unique().tolist())
seg = df.groupby("Segment")["Sales"].sum().sort_values(ascending=False).index.tolist()
summary_sheet("Summary_Category", "P", cat, "2563EB")
summary_sheet("Summary_Region", "M", reg, "7C3AED")
summary_sheet("Summary_Year", "Y", yrs, "F59E0B")
summary_sheet("Summary_Segment", "H", seg, "EF4444")

# ---------- Dashboard ----------
ws = wb.create_sheet("Dashboard", 1)
ws.sheet_properties.tabColor = "F59E0B"
ws.merge_cells("A1:H1"); c = ws["A1"]
c.value = "SALES PERFORMANCE DASHBOARD — Global Superstore (2012–2015)"
c.font = TITLE; c.fill = NAVY; c.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 32
kpis = [
    ("Total Revenue", f"=SUM({RNG('S')})", MONEY0),
    ("Total Profit", f"=SUM({RNG('V')})", MONEY0),
    ("Profit Margin", f"=SUM({RNG('V')})/SUM({RNG('S')})", "0.00%"),
    ("Transactions", f"=COUNTA({RNG('B')})", "#,##0"),
    ("Quantity Sold", f"=SUM({RNG('T')})", "#,##0"),
    ("Avg Sale Value", f"=AVERAGE({RNG('S')})", MONEY),
]
for i, (label, formula, fmt) in enumerate(kpis):
    col = 1 + i
    a = ws.cell(row=3, column=col, value=label)
    a.font = WHITE_B; a.fill = BLUE; a.alignment = Alignment(horizontal="center", wrap_text=True); a.border = thin
    b = ws.cell(row=4, column=col, value=formula)
    b.font = Font(bold=True, size=14); b.fill = GOLD; b.number_format = fmt
    b.alignment = Alignment(horizontal="center"); b.border = thin
    ws.column_dimensions[get_column_letter(col)].width = 19
ws.row_dimensions[3].height = 28; ws.row_dimensions[4].height = 26

# Mini tables on dashboard referencing summary sheets
def mini(title, sheet, n, start_row, start_col=1):
    ws.cell(row=start_row, column=start_col, value=title).font = Font(bold=True, size=12, color="1F3864")
    for i in range(n):
        ws.cell(row=start_row + 1 + i, column=start_col, value=f"={sheet}!A{3+i}").border = thin
        c = ws.cell(row=start_row + 1 + i, column=start_col + 1, value=f"={sheet}!B{3+i}")
        c.number_format = MONEY0; c.border = thin
    return start_row + 1

r1 = mini("Revenue by Category", "Summary_Category", len(cat), 6)
r2 = mini("Revenue by Segment (Department)", "Summary_Segment", len(seg), 6, 4)
r3 = mini("Yearly Sales Trend", "Summary_Year", len(yrs), 12)
r4 = mini("Top 10 Regions by Revenue", "Summary_Region", 10, 12, 4)

# Charts
ch = BarChart(); ch.title = "Revenue by Category"; ch.style = 10
ch.y_axis.title = "Revenue ($)"; ch.height = 7; ch.width = 13
ch.add_data(Reference(ws, min_col=2, min_row=r1, max_row=r1 + len(cat) - 1))
ch.set_categories(Reference(ws, min_col=1, min_row=r1, max_row=r1 + len(cat) - 1))
ch.legend = None
ws.add_chart(ch, "A24")

ch = LineChart(); ch.title = "Yearly Sales Trend"; ch.style = 10
ch.y_axis.title = "Revenue ($)"; ch.height = 7; ch.width = 13
ch.add_data(Reference(ws, min_col=2, min_row=r3, max_row=r3 + len(yrs) - 1))
ch.set_categories(Reference(ws, min_col=1, min_row=r3, max_row=r3 + len(yrs) - 1))
ch.legend = None
ws.add_chart(ch, "A39")

ch = BarChart(); ch.type = "bar"; ch.title = "Top 10 Regions by Revenue"; ch.style = 10
ch.height = 8; ch.width = 14
ch.add_data(Reference(ws, min_col=5, min_row=r4, max_row=r4 + 9))
ch.set_categories(Reference(ws, min_col=4, min_row=r4, max_row=r4 + 9))
ch.legend = None
ws.add_chart(ch, "A54")
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1

# ---------- Statistics ----------
ws = wb.create_sheet("Statistics")
ws.sheet_properties.tabColor = "10B981"
ws.merge_cells("A1:F1"); c = ws["A1"]
c.value = "Descriptive Statistics (Excel formulas on Cleaned_Data)"
c.font = Font(bold=True, color="FFFFFF", size=13); c.fill = NAVY
heads = ["Measure", "Sales ($)", "Quantity", "Discount", "Profit ($)", "Formula used (Sales column)"]
for j, h in enumerate(heads, 1):
    c = ws.cell(row=2, column=j, value=h)
    c.font = WHITE_B; c.fill = BLUE; c.border = thin; c.alignment = Alignment(horizontal="center")
cols = ["S", "T", "U", "V"]
measures = [("Count", "COUNT"), ("Mean (Average)", "AVERAGE"), ("Median", "MEDIAN"),
            ("Mode", "MODE.SNGL"), ("Variance (sample)", "VAR.S"),
            ("Standard Deviation", "STDEV.S"), ("Minimum", "MIN"), ("Maximum", "MAX")]
for i, (label, fn) in enumerate(measures):
    r = 3 + i
    ws.cell(row=r, column=1, value=label).font = BOLD
    for j, col in enumerate(cols, 2):
        c = ws.cell(row=r, column=j, value=f"={fn}({RNG(col)})")
        c.number_format = "#,##0.0000"; c.border = thin
    ws.cell(row=r, column=6, value=f"={fn}(Cleaned_Data!S2:S{LAST})")
for j, w in enumerate([24, 16, 16, 16, 16, 42], 1):
    ws.column_dimensions[get_column_letter(j)].width = w

# ---------- Top 10 ----------
ws = wb.create_sheet("Top_10_Sales")
ws.sheet_properties.tabColor = "EF4444"
ws.merge_cells("A1:J1"); c = ws["A1"]
c.value = "Top 10 Sales Transactions (conditional formatting highlights the top values)"
c.font = Font(bold=True, color="FFFFFF", size=13); c.fill = NAVY
top = df.nlargest(10, "Sales")[["Order ID", "Order Date", "Customer Name", "Region",
                                "Category", "Sub-Category", "Product Name", "Sales",
                                "Quantity", "Profit"]]
for j, h in enumerate(top.columns, 1):
    c = ws.cell(row=2, column=j, value=h)
    c.font = WHITE_B; c.fill = BLUE; c.border = thin; c.alignment = Alignment(horizontal="center")
for i, row in enumerate(top.itertuples(index=False), 3):
    for j, v in enumerate(row, 1):
        if isinstance(v, pd.Timestamp):
            v = v.to_pydatetime().date()
        c = ws.cell(row=i, column=j, value=v); c.border = thin
        if j in (8, 10):
            c.number_format = MONEY
ws.conditional_formatting.add("H3:H12",
    Rule(type="top10", rank=10,
         dxf=DifferentialStyle(fill=PatternFill("solid", fgColor="FFC7CE"),
                               font=Font(color="9C0006", bold=True))))
ws.conditional_formatting.add("H3:H12",
    ColorScaleRule(start_type="min", start_color="FFF2CC",
                   end_type="max", end_color="F8696B"))
for j, w in enumerate([26, 12, 20, 16, 16, 15, 55, 14, 10, 14], 1):
    ws.column_dimensions[get_column_letter(j)].width = w
ws.freeze_panes = "A3"

out = os.path.join(BASE, "Sales_Performance_Dashboard.xlsx")
wb.active = wb["Dashboard"]
wb.save(out)
print("saved", out, os.path.getsize(out))
