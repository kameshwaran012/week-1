"""Generate Week 1 project report PDF using matplotlib."""
import os
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages

BASE = os.path.dirname(os.path.abspath(__file__))
cat = pd.read_csv(f"{BASE}/output/summary_category.csv")
reg = pd.read_csv(f"{BASE}/output/summary_region.csv")
yr = pd.read_csv(f"{BASE}/output/summary_year.csv").sort_values("Year")
seg = pd.read_csv(f"{BASE}/output/summary_segment.csv")
stats = pd.read_csv(f"{BASE}/output/statistics.csv", index_col=0)
top = pd.read_csv(f"{BASE}/output/top10_sales.csv")

def text_page(pdf, title, body):
    fig = plt.figure(figsize=(8.27, 11.69))
    fig.patch.set_facecolor("white")
    fig.text(0.08, 0.94, title, fontsize=17, fontweight="bold", color="#1F3864", va="top")
    fig.add_artist(plt.Line2D([0.08,0.92],[0.915,0.915],color="#2563EB",lw=2))
    fig.text(0.08, 0.89, body, fontsize=11, va="top", linespacing=1.65, wrap=True)
    fig.text(0.08, 0.04, "Data Analyst Internship — Week 1 | COOL", fontsize=8, color="grey")
    pdf.savefig(fig); plt.close(fig)

def table_page(pdf, title, df, cols, fmt):
    fig, ax = plt.subplots(figsize=(8.27, 11.69))
    ax.axis("off")
    ax.set_title(title, fontsize=15, fontweight="bold", color="#1F3864", pad=24)
    data = [[fmt(c, v) for c, v in zip(cols, row)] for row in df[cols].itertuples(index=False)]
    t = ax.table(cellText=data, colLabels=cols, loc="upper center", cellLoc="center")
    t.auto_set_font_size(False); t.set_fontsize(9); t.scale(1, 1.7)
    for j in range(len(cols)):
        t[0, j].set_facecolor("#1F3864"); t[0, j].set_text_props(color="white", fontweight="bold")
    pdf.savefig(fig); plt.close(fig)

def chart_page(pdf, title, img, caption):
    fig = plt.figure(figsize=(8.27, 11.69))
    fig.text(0.08, 0.94, title, fontsize=15, fontweight="bold", color="#1F3864", va="top")
    ax = fig.add_axes([0.08, 0.45, 0.84, 0.42]); ax.axis("off")
    ax.imshow(plt.imread(os.path.join(BASE, "charts", img)))
    fig.text(0.08, 0.40, caption, fontsize=11, va="top", linespacing=1.65)
    pdf.savefig(fig); plt.close(fig)

money = lambda c, v: f"${v:,.0f}" if c in ("Revenue", "Profit") else (
    f"{v:.1f}%" if "%" in c else (f"{v:,.0f}" if isinstance(v, (int, float)) else str(v)))

with PdfPages(os.path.join(BASE, "Week1_Project_Report.pdf")) as pdf:
    text_page(pdf, "Week 1 Project Report\nPivot Table Dashboard — Sales Performance", f"""
Author: COOL
Internship: Data Analyst — Week 1 (Excel & Data Fundamentals)

OBJECTIVE
Build a pivot-table style dashboard in Excel to analyse sales performance:
total revenue, sales by category, yearly sales trends and department-wise
(segment) revenue, after cleaning the dataset.

DATASET
Global Superstore 2016, Orders sheet: 51,290 transactions,
1 Jan 2012 to 31 Dec 2015, 24 columns (order, customer, product,
sales, quantity, discount, profit, region, category, segment).

KEY RESULTS
• Total revenue      : $12,642,502
• Total profit       : $1,467,457  (11.61% margin)
• Transactions       : 51,290  |  Unique orders: 25,728
• Quantity sold      : 178,312 units
• Average sale value : $246.49  |  Median sale: $85.05

TOOLS USED
Microsoft Excel (formulas, conditional formatting, charts),
Python (pandas, matplotlib, openpyxl) for cleaning and verification.
""")
    text_page(pdf, "Data Cleaning", """
Steps applied (Excel + Python, documented in analysis.py):

1. DUPLICATES — checked all 51,290 rows: 0 exact duplicates found,
   so no rows were removed.

2. MISSING VALUES — Postal Code was missing in 41,296 rows (80.5%),
   mostly non-US orders. Deleting them would lose most of the data,
   so missing values were filled with "Not Available".
   No other column had missing values.

3. DATA TYPES — Order/Ship dates converted to date type;
   Sales, Discount, Profit, Shipping Cost to numbers;
   Quantity to integer; text columns trimmed of extra spaces.

4. VALIDITY CHECKS — Sales <= 0: 0 rows. Quantity <= 0: 0 rows.
   Ship date before order date: 0 rows.

5. NEW COLUMNS — Year and Month extracted from Order Date
   for yearly trend analysis.

Result: 51,290 clean rows kept (100% of data retained).

Note: the Excel summaries are formula-driven pivot-style tables
(SUMIF / COUNTIF / AVERAGEIF) because openpyxl cannot create native
PivotTables. Steps to insert a native PivotTable in Excel are given
in the workbook README sheet; results match exactly.
""")
    table_page(pdf, "Revenue by Category", cat,
               ["Category", "Revenue", "Profit", "Revenue_Share_%", "Profit_Margin_%"], money)
    chart_page(pdf, "Category Insight", "category_revenue.png", """
Technology earns the most revenue ($4.74M, 37.5%) and the most
profit ($0.66M). Furniture earns $4.11M but keeps only a 6.9%
profit margin — less than half of Technology (14.0%) and
Office Supplies (13.7%). Furniture discounting and shipping
costs should be reviewed first.
""")
    chart_page(pdf, "Yearly Sales Trend", "yearly_trend.png", """
Revenue grew every year: $2.26M (2012) → $2.68M (2013) →
$3.41M (2014) → $4.30M (2015). That is +90.3% growth in
four years, about 24% per year on average. Profit margin
stayed stable near 11–12%, so growth is healthy, not
bought with heavy discounting.
""")
    chart_page(pdf, "Revenue by Segment (Department)", "segment_revenue.png", """
Consumer segment brings 51.5% of revenue ($6.51M), Corporate
30.3% ($3.82M) and Home Office 18.3% ($2.31M). Margins are
almost equal (11.5–12.0%), so no segment is unprofitable.
(The dataset has no 'Department' column, so customer Segment
is used as the department-wise breakdown.)
""")
    chart_page(pdf, "Top Regions", "region_revenue.png", """
Western Europe is the largest region ($1.73M, 13.7%),
followed by Central America ($1.22M) and Oceania ($1.10M).
Warning regions: Western Asia, Western Africa and Central Asia
made a LOSS despite sales (negative profit margin), mainly
due to high discounts. Southeastern Asia margin is only 2.0%.
""")
    text_page(pdf, "Descriptive Statistics", f"""
Excel formulas used: AVERAGE, MEDIAN, MODE.SNGL, VAR.S, STDEV.S.

SALES ($):  mean {stats.loc['Sales','mean']:.2f} | median {stats.loc['Sales','median']:.2f} |
mode {stats.loc['Sales','mode']:.2f} | std dev {stats.loc['Sales','std']:.2f} |
variance {stats.loc['Sales','var']:,.0f} | min {stats.loc['Sales','min']:.2f} | max {stats.loc['Sales','max']:,.2f}

Mean ($246.49) is almost 3x the median ($85.05): a few very
large orders pull the average up (right-skewed distribution).
Median is the better 'typical order' value here.

QUANTITY: mean {stats.loc['Quantity','mean']:.2f}, median {stats.loc['Quantity','median']:.0f}, mode {stats.loc['Quantity','mode']:.0f}
DISCOUNT: mean {stats.loc['Discount','mean']:.3f}, median {stats.loc['Discount','median']:.2f}, mode {stats.loc['Discount','mode']:.2f}
PROFIT ($): mean {stats.loc['Profit','mean']:.2f}, median {stats.loc['Profit','median']:.2f},
min {stats.loc['Profit','min']:,.0f} (biggest loss), max {stats.loc['Profit','max']:,.0f}

PRACTICE QUESTIONS COMPLETED
1. Duplicates + missing values handled (cleaning log above).
2. Pivot-style region-wise sales table (Summary_Region sheet).
3. Mean / median / mode with Excel formulas (Statistics sheet).
4. Conditional formatting highlights top 10 sales (Top_10_Sales).
5. Bar chart of category-wise revenue (Dashboard sheet).
""")
    text_page(pdf, "Conclusions & How to Use", """
CONCLUSIONS
1. Business is growing fast: revenue +90% from 2012 to 2015.
2. Technology is the strongest category (revenue + margin).
3. Furniture margin (6.9%) is the main improvement area;
   Tables sub-category actually loses money (-$64k).
4. Consumer segment = half the business; protect it.
5. Western Asia / Western Africa / Central Asia lose money —
   reduce discounts or shipping cost there.

HOW TO OPEN AND USE
1. Open Sales_Performance_Dashboard.xlsx → Dashboard sheet.
2. All KPIs, tables and charts are live Excel formulas linked
   to Cleaned_Data; change data and everything recalculates.
3. Summary_* sheets show each pivot-style breakdown.
4. Run analysis.py in Python to reproduce cleaning, summaries
   and chart images (pip install -r requirements.txt first).

FILES
Sales_Performance_Dashboard.xlsx | Week1_Project_Report.pdf
analysis.py | build_workbook.py | charts/ | output/ summaries
""")
print("report done")
