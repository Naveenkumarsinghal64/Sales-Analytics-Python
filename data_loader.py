import pandas as pd
import os

DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sales_data.xlsx")

def load_raw():
    df = pd.read_excel(DATA_FILE, sheet_name="Raw Data")
    df.columns = [c.strip() for c in df.columns]
    return df

def monthly_summary(df):
    g = df.groupby(["Month#", "Month"]).agg(
        Orders=("Revenue (₹)", "count"),
        Quantity=("Quantity", "sum"),
        Revenue=("Revenue (₹)", "sum"),
        Cost=("Cost (₹)", "sum"),
        Profit=("Profit (₹)", "sum"),
    ).reset_index().sort_values("Month#")
    g["Margin %"] = (g["Profit"] / g["Revenue"].replace(0, 1)) * 100
    g["Avg Order"] = g["Revenue"] / g["Orders"].replace(0, 1)
    g["MoM Growth %"] = g["Revenue"].pct_change().fillna(0) * 100
    return g

def product_summary(df):
    g = df.groupby("Product").agg(
        Units=("Quantity", "sum"),
        Revenue=("Revenue (₹)", "sum"),
        Cost=("Cost (₹)", "sum"),
        Profit=("Profit (₹)", "sum"),
        Orders=("Revenue (₹)", "count"),
    ).reset_index().sort_values("Revenue", ascending=False)
    g["Margin %"] = (g["Profit"] / g["Revenue"].replace(0, 1)) * 100
    g["Revenue Share %"] = (g["Revenue"] / g["Revenue"].sum()) * 100
    return g

def region_summary(df):
    g = df.groupby("Region").agg(
        Orders=("Revenue (₹)", "count"),
        Units=("Quantity", "sum"),
        Revenue=("Revenue (₹)", "sum"),
        Profit=("Profit (₹)", "sum"),
    ).reset_index().sort_values("Revenue", ascending=False)
    g["Margin %"] = (g["Profit"] / g["Revenue"].replace(0, 1)) * 100
    return g

def rep_summary(df):
    g = df.groupby("Sales Rep").agg(
        Orders=("Revenue (₹)", "count"),
        Revenue=("Revenue (₹)", "sum"),
        Profit=("Profit (₹)", "sum"),
    ).reset_index().sort_values("Revenue", ascending=False)
    g["Margin %"] = (g["Profit"] / g["Revenue"].replace(0, 1)) * 100
    g["Rank"] = range(1, len(g) + 1)
    return g

def channel_summary(df):
    g = df.groupby("Channel").agg(
        Orders=("Revenue (₹)", "count"),
        Revenue=("Revenue (₹)", "sum"),
        Profit=("Profit (₹)", "sum"),
    ).reset_index().sort_values("Revenue", ascending=False)
    g["Share %"] = (g["Revenue"] / g["Revenue"].sum()) * 100
    return g

def kpi_summary(df):
    total_revenue = df["Revenue (₹)"].sum()
    total_profit = df["Profit (₹)"].sum()
    return {
        "total_revenue": total_revenue,
        "total_profit": total_profit,
        "total_orders": len(df),
        "total_units": df["Quantity"].sum(),
        "avg_margin": (total_profit / (total_revenue if total_revenue != 0 else 1)) * 100,
        "avg_order": df["Revenue (₹)"].mean(),
        "best_month": df.groupby("Month")["Revenue (₹)"].sum().idxmax(),
        "best_product": df.groupby("Product")["Revenue (₹)"].sum().idxmax(),
        "best_region": df.groupby("Region")["Revenue (₹)"].sum().idxmax(),
        "best_rep": df.groupby("Sales Rep")["Revenue (₹)"].sum().idxmax(),
    }

def filter_df(df, month=None, region=None, product=None, channel=None, rep=None):
    f = df.copy()
    if month and month != "All": f = f[f["Month"] == month]
    if region and region != "All": f = f[f["Region"] == region]
    if product and product != "All": f = f[f["Product"] == product]
    if channel and channel != "All": f = f[f["Channel"] == channel]
    if rep and rep != "All": f = f[f["Sales Rep"] == rep]
    return f