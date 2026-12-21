"""
Data Analyst Internship - Week 1: Excel & Data Fundamentals
Project: Pivot Table Dashboard to Analyze Sales Performance
Dataset: Global Superstore 2016 (Orders sheet)

This script reproduces the cleaning, summary tables (pivot-style),
statistics and charts used in the Excel dashboard and PDF report.
Run:  python analysis.py
"""
import os
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data", "global_superstore_2016.xlsx")
OUT = os.path.join(BASE, "output")
CHARTS = os.path.join(BASE, "charts")
os.makedirs(OUT, exist_ok=True)
os.makedirs(CHARTS, exist_ok=True)


def load_and_clean():
    """Load Orders sheet and apply documented cleaning steps."""
    df = pd.read_excel(DATA, sheet_name="Orders")
    log = {"rows_raw": len(df), "cols_raw": df.shape[1]}

    # 1. Remove exact duplicate rows
    log["duplicates_removed"] = int(df.duplicated().sum())
    df = df.drop_duplicates()

    # 2. Trim whitespace in text columns
    for c in df.select_dtypes(include="object").columns:
        df[c] = df[c].astype(str).str.strip().replace({"nan": np.nan, "": np.nan})

    # 3. Missing values: Postal Code is missing for most non-US rows.
    #    Fill with "Not Available" instead of deleting 80% of the data.
    log["missing_postal_code"] = int(df["Postal Code"].isna().sum())
    df["Postal Code"] = df["Postal Code"].apply(
        lambda v: "Not Available" if pd.isna(v) else str(int(v)))
    log["missing_other"] = int(df.isna().sum().sum())

    # 4. Correct data types
    df["Order Date"] = pd.to_datetime(df["Order Date"], errors="coerce")
    df["Ship Date"] = pd.to_datetime(df["Ship Date"], errors="coerce")
    for c in ["Sales", "Discount", "Profit", "Shipping Cost"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce").astype(int)

    # 5. Validity checks (invalid rows would be removed here)
    log["invalid_sales_qty"] = int(((df["Sales"] <= 0) | (df["Quantity"] <= 0)).sum())
    log["ship_before_order"] = int((df["Ship Date"] < df["Order Date"]).sum())
    df = df[(df["Sales"] > 0) & (df["Quantity"] > 0)]

    # 6. Derived columns for pivot analysis
    df["Year"] = df["Order Date"].dt.year
    df["Month"] = df["Order Date"].dt.month
    log["rows_clean"] = len(df)
    return df, log


def summary(df, by):
    """Pivot-style summary: revenue, profit, orders, quantity by a dimension."""
    g = df.groupby(by).agg(
        Revenue=("Sales", "sum"),
        Profit=("Profit", "sum"),
        Orders=("Order ID", "nunique"),
        Quantity=("Quantity", "sum"),
        Avg_Sale=("Sales", "mean"),
    ).reset_index()
    g["Revenue_Share_%"] = 100 * g["Revenue"] / g["Revenue"].sum()
    g["Profit_Margin_%"] = 100 * g["Profit"] / g["Revenue"]
    return g.sort_values("Revenue", ascending=False)


def make_charts(cat, reg, yr, seg):
    plt.rcParams.update({"figure.dpi": 150, "font.size": 10})
    # Category revenue bar chart (practice question 5)
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.bar(cat["Category"], cat["Revenue"] / 1e6, color=["#2563eb", "#f59e0b", "#10b981"])
    ax.set_ylabel("Revenue (million $)"); ax.set_title("Revenue by Category")
    for i, v in enumerate(cat["Revenue"] / 1e6):
        ax.text(i, v + 0.08, f"${v:.2f}M", ha="center", fontweight="bold")
    fig.tight_layout(); fig.savefig(f"{CHARTS}/category_revenue.png"); plt.close(fig)

    # Yearly trend line chart
    y = yr.sort_values("Year")
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.plot(y["Year"], y["Revenue"] / 1e6, marker="o", linewidth=2.5, color="#2563eb")
    ax.fill_between(y["Year"], y["Revenue"] / 1e6, alpha=0.15)
    ax.set_ylabel("Revenue (million $)"); ax.set_title("Yearly Sales Trend")
    ax.set_xticks(y["Year"])
    for x, v in zip(y["Year"], y["Revenue"] / 1e6):
        ax.text(x, v + 0.1, f"${v:.2f}M", ha="center", fontweight="bold")
    fig.tight_layout(); fig.savefig(f"{CHARTS}/yearly_trend.png"); plt.close(fig)

    # Top regions horizontal bar
    r = reg.head(10).iloc[::-1]
    fig, ax = plt.subplots(figsize=(7, 4.5))
    ax.barh(r["Region"], r["Revenue"] / 1e6, color="#7c3aed")
    ax.set_xlabel("Revenue (million $)"); ax.set_title("Top 10 Regions by Revenue")
    fig.tight_layout(); fig.savefig(f"{CHARTS}/region_revenue.png"); plt.close(fig)

    # Segment (department) revenue
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.bar(seg["Segment"], seg["Revenue"] / 1e6, color=["#ef4444", "#2563eb", "#10b981"])
    ax.set_ylabel("Revenue (million $)"); ax.set_title("Revenue by Segment (Department)")
    for i, v in enumerate(seg["Revenue"] / 1e6):
        ax.text(i, v + 0.12, f"${v:.2f}M", ha="center", fontweight="bold")
    fig.tight_layout(); fig.savefig(f"{CHARTS}/segment_revenue.png"); plt.close(fig)


def main():
    df, log = load_and_clean()
    print("Cleaning log:", log)
    print(f"Total revenue: ${df['Sales'].sum():,.2f}")
    print(f"Total profit : ${df['Profit'].sum():,.2f}")
    print(f"Orders       : {df['Order ID'].nunique():,}")

    cat = summary(df, "Category")
    reg = summary(df, "Region")          # practice question 2
    yr = summary(df, "Year")
    seg = summary(df, "Segment")         # department-wise revenue
    sub = summary(df, "Sub-Category")

    df.to_csv(f"{OUT}/cleaned_data.csv", index=False)
    for name, t in [("category", cat), ("region", reg), ("year", yr),
                    ("segment", seg), ("sub_category", sub)]:
        t.to_csv(f"{OUT}/summary_{name}.csv", index=False)
        print(f"\n--- {name} ---\n", t.to_string(index=False))

    # Descriptive statistics (practice question 3)
    stats = df[["Sales", "Quantity", "Discount", "Profit"]].agg(
        ["count", "mean", "median", "std", "var", "min", "max"]).T
    stats["mode"] = [df[c].mode().iloc[0] for c in stats.index]
    stats.to_csv(f"{OUT}/statistics.csv")
    print("\n--- statistics ---\n", stats.to_string())

    # Top 10 sales rows (practice question 4)
    top10 = df.nlargest(10, "Sales")[
        ["Order ID", "Order Date", "Customer Name", "Region", "Category",
         "Sub-Category", "Product Name", "Sales", "Quantity", "Profit"]]
    top10.to_csv(f"{OUT}/top10_sales.csv", index=False)
    print("\n--- top 10 sales ---\n", top10.to_string(index=False))

    make_charts(cat, reg, yr, seg)
    print("\nCharts saved to", CHARTS)


if __name__ == "__main__":
    main()
