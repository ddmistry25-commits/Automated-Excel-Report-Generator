"""
analyze_data.py
---------------
Uses pandas "groupby" to answer business questions about the cleaned data.

groupby = "put rows into groups, then calculate something for each group".
Example: group by Region, then add up Total Sales  ->  sales per region.
"""

import pandas as pd


def get_kpis(df):
    """KPI = Key Performance Indicator: the most important numbers."""
    total_sales = df["Total Sales"].sum()
    total_orders = df["Order ID"].nunique()          # nunique = count of different values

    product_sales = df.groupby("Product")["Total Sales"].sum()
    region_sales = df.groupby("Region")["Total Sales"].sum()
    month_sales = df.groupby(df["Order Date"].dt.strftime("%b %Y"))["Total Sales"].sum()

    kpis = [
        ["Total Sales", total_sales],
        ["Total Orders", total_orders],
        ["Total Quantity Sold", df["Quantity"].sum()],
        ["Average Order Value", total_sales / total_orders],
        ["Unique Customers", df["Customer Name"].nunique()],
        ["Top Product", product_sales.idxmax()],     # idxmax = the name with the biggest value
        ["Top Region", region_sales.idxmax()],
        ["Best Month", month_sales.idxmax()],
    ]
    return pd.DataFrame(kpis, columns=["KPI", "Value"])


def get_monthly_trend(df):
    """Total sales for each month, in calendar order."""
    df = df.copy()
    df["Month"] = df["Order Date"].dt.to_period("M")   # 2024-03-17 -> 2024-03
    monthly = df.groupby("Month").agg(
        Orders=("Order ID", "count"),
        Total_Sales=("Total Sales", "sum"),
    ).reset_index()
    monthly["Month"] = monthly["Month"].dt.strftime("%b %Y")   # 2024-03 -> Mar 2024
    monthly.columns = ["Month", "Orders", "Total Sales"]
    return monthly


def get_top_products(df, how_many=10):
    """The products that earned the most money."""
    top = df.groupby("Product").agg(
        Quantity=("Quantity", "sum"),
        Total_Sales=("Total Sales", "sum"),
    ).reset_index()
    top = top.sort_values("Total_Sales", ascending=False).head(how_many)
    top.columns = ["Product", "Quantity Sold", "Total Sales"]
    return top


def get_sales_by(df, column):
    """Total sales for each value of a column (e.g. each Region or Category)."""
    result = df.groupby(column).agg(
        Orders=("Order ID", "count"),
        Total_Sales=("Total Sales", "sum"),
    ).reset_index()
    result = result.sort_values("Total_Sales", ascending=False)
    # Share % = this group's sales / all sales
    result["Share"] = result["Total_Sales"] / result["Total_Sales"].sum()
    result.columns = [column, "Orders", "Total Sales", "Share %"]
    return result


def analyze(df):
    """Run every analysis and return the results in a dictionary."""
    return {
        "kpis": get_kpis(df),
        "monthly": get_monthly_trend(df),
        "top_products": get_top_products(df),
        "region": get_sales_by(df, "Region"),
        "category": get_sales_by(df, "Category"),
    }
