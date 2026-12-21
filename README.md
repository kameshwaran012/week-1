# Data Analyst Internship — Week 1: Excel & Data Fundamentals

## Project: Pivot Table Dashboard to Analyze Sales Performance

**Author:** COOL

An Excel dashboard analysing sales performance of the Global Superstore
dataset: total revenue, sales by category, yearly sales trends and
department-wise (segment) revenue — built after cleaning the data.

![Category revenue](charts/charts/category_revenue.png)

## Objective

- Clean a real-world dataset (duplicates, missing values, data types)
- Build pivot-style summary tables in Excel
- Create a dashboard with KPIs and charts
- Use descriptive statistics: mean, median, mode, variance

## Dataset

**Global Superstore 2016** — Orders sheet, 51,290 transactions,
1 Jan 2012 – 31 Dec 2015, 24 columns.

Download: https://github.com/hshariq/Global-Superstore-2016-Power-BI/raw/main/global_superstore_2016.xlsx

Save it as `data/global_superstore_2016.xlsx` before running the Python scripts
(the raw dataset is not committed to this repo because of its size).

Suggested tutorial video: https://youtu.be/NMuV2o9yrE4

## Tools Used

- Microsoft Excel — formulas (SUMIF, COUNTIF, AVERAGEIF, AVERAGE, MEDIAN,
  MODE.SNGL, VAR.S), conditional formatting, charts
- Python — pandas, matplotlib, openpyxl

## Data Cleaning Log

| Step | Result |
|---|---|
| Rows loaded | 51,290 |
| Exact duplicates removed | 0 |
| Missing Postal Code filled with "Not Available" | 41,296 |
| Invalid sales/quantity rows removed | 0 |
| Ship date before order date | 0 |
| Rows kept after cleaning | 51,290 |
| New columns added | Year, Month (from Order Date) |

## Key Findings

- **Total revenue: $12,642,502** | Total profit: $1,467,457 (11.61% margin)
- **Technology** is the top category: $4.74M revenue (37.5%), 14.0% margin
- **Furniture** margin is only 6.9% — main improvement area (Tables loses money)
- Revenue grew every year: $2.26M (2012) → $4.30M (2015), **+90% growth**
- **Consumer** segment = 51.5% of revenue; Corporate 30.3%; Home Office 18.3%
- Top region: **Western Europe** ($1.73M). Western Asia, Western Africa and
  Central Asia made a loss despite sales
- Mean sale $246.49 vs median $85.05 — a few large orders pull the average up

![Yearly trend](charts/charts/yearly_trend.png)
![Segment revenue](charts/charts/segment_revenue.png)
![Top regions](charts/charts/region_revenue.png)

## Practice Questions Completed

1. ✅ Removed duplicates and handled missing values
2. ✅ Pivot-style table: region-wise sales (`Summary_Region` sheet)
3. ✅ Mean, median, mode using Excel formulas (`Statistics` sheet)
4. ✅ Conditional formatting highlights top 10 sales (`Top_10_Sales` sheet)
5. ✅ Bar chart: category-wise revenue (`Dashboard` sheet)

## Files

| File | Description |
|---|---|
| `Sales_Performance_Dashboard.xlsx` | Excel workbook: Dashboard, Cleaned_Data, Summary_Category/Region/Year/Segment, Statistics, Top_10_Sales |
| `Week1_Project_Report.pdf` | 9-page project report with findings and charts |
| `analysis.py` | Python: cleaning, summaries, statistics, charts |
| `build_workbook.py` | Python: builds the Excel dashboard |
| `make_report.py` | Python: builds the PDF report |
| `charts/` | Chart images (PNG) |
| `output/` | Summary tables (CSV) |
| `requirements.txt` | Python dependencies |

> Note: summary tables are formula-driven pivot-style tables (SUMIF/COUNTIF/
> AVERAGEIF) because openpyxl cannot create native Excel PivotTables.
> To insert a native PivotTable: select `Cleaned_Data` → Insert → PivotTable →
> drag Category to Rows and Sales to Values. Results match exactly.

## How to Run

```bash
pip install -r requirements.txt
# download dataset into data/global_superstore_2016.xlsx (link above)
python analysis.py        # cleaning + summaries + charts
python build_workbook.py  # Excel dashboard
python make_report.py     # PDF report
```

Or simply open `Sales_Performance_Dashboard.xlsx` in Excel — all KPIs,
tables and charts are live formulas linked to the `Cleaned_Data` sheet.
