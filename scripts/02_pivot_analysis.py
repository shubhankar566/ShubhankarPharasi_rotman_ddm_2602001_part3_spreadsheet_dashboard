"""
02_pivot_analysis.py
---------------------
This script takes the CLEANED data (not the raw data) and builds all the
pivot tables / summary tables that the assignment asks for.

I am only using rows where order_validity_flag == "Valid" for the money
calculations (revenue, profit), because invalid orders (broken links,
bad quantity, etc.) would make the totals wrong. I still keep one sheet
that looks specifically at the invalid orders, since the assignment asks
for "Invalid orders by issue type".

Each question from the assignment gets its own sheet in pivot_analysis.xlsx.
"""

import pandas as pd

CLEAN_FOLDER = "../cleaned_data/"
ANALYSIS_FOLDER = "../analysis/"

orders = pd.read_excel(CLEAN_FOLDER + "orders_cleaned.xlsx")
products = pd.read_excel(CLEAN_FOLDER + "products_cleaned.xlsx")
customers = pd.read_excel(CLEAN_FOLDER + "customers_cleaned.xlsx")

# Merge orders with product + customer info so we can group by category/region etc.
orders_full = orders.merge(products[["product_id", "category", "product_name"]], on="product_id", how="left")
orders_full = orders_full.merge(customers[["customer_id", "region", "segment", "city"]], on="customer_id", how="left")

# Only "Valid" orders are used for revenue/profit pivot tables.
valid_orders = orders_full[orders_full["order_validity_flag"] == "Valid"].copy()

sheets = {}

# 1. Total revenue by product category
sheets["1_Revenue_by_Category"] = (
    valid_orders.groupby("category")["total_revenue"].sum()
    .sort_values(ascending=False).reset_index()
    .rename(columns={"total_revenue": "Total Revenue"})
)

# 2. Gross profit by product category
sheets["2_Profit_by_Category"] = (
    valid_orders.groupby("category")["gross_profit"].sum()
    .sort_values(ascending=False).reset_index()
    .rename(columns={"gross_profit": "Total Gross Profit"})
)

# 3. Revenue by region
sheets["3_Revenue_by_Region"] = (
    valid_orders.groupby("region")["total_revenue"].sum()
    .sort_values(ascending=False).reset_index()
    .rename(columns={"total_revenue": "Total Revenue"})
)

# 4. Revenue by customer segment
sheets["4_Revenue_by_Segment"] = (
    valid_orders.groupby("segment")["total_revenue"].sum()
    .sort_values(ascending=False).reset_index()
    .rename(columns={"total_revenue": "Total Revenue"})
)

# 5. Average order value by city
sheets["5_AOV_by_City"] = (
    valid_orders.groupby("city")["total_revenue"].mean()
    .sort_values(ascending=False).reset_index()
    .rename(columns={"total_revenue": "Average Order Value"})
)

# 6. Number of orders by payment method
sheets["6_Orders_by_Payment"] = (
    orders_full.groupby("payment_method")["order_id"].count()
    .sort_values(ascending=False).reset_index()
    .rename(columns={"order_id": "Number of Orders"})
)

# 7. Completed vs cancelled orders
sheets["7_Completed_vs_Cancelled"] = (
    orders_full.groupby("order_status")["order_id"].count()
    .reset_index().rename(columns={"order_id": "Number of Orders"})
)

# 8. Monthly revenue trend
sheets["8_Monthly_Revenue_Trend"] = (
    valid_orders.groupby("month")["total_revenue"].sum()
    .reset_index().sort_values("month")
    .rename(columns={"total_revenue": "Total Revenue"})
)

# 9. Top 10 customers by revenue
top_customers = (
    valid_orders.groupby("customer_id")["total_revenue"].sum()
    .sort_values(ascending=False).head(10).reset_index()
)
top_customers = top_customers.merge(customers[["customer_id", "customer_name"]], on="customer_id", how="left")
sheets["9_Top10_Customers"] = top_customers[["customer_id", "customer_name", "total_revenue"]].rename(
    columns={"total_revenue": "Total Revenue"})

# 10. Top 10 products by quantity sold
top_products = (
    valid_orders.groupby("product_id")["quantity"].sum()
    .sort_values(ascending=False).head(10).reset_index()
)
top_products = top_products.merge(products[["product_id", "product_name"]], on="product_id", how="left")
sheets["10_Top10_Products_By_Qty"] = top_products[["product_id", "product_name", "quantity"]].rename(
    columns={"quantity": "Total Quantity Sold"})

# 11. Revenue loss from cancelled orders
# I only use orders that are flagged "Valid" here too, otherwise one bad data
# entry (e.g. a quantity of 1000 caused by a typo) would massively distort
# the "money lost" number and mislead the business team.
cancelled_all = orders_full[orders_full["order_status"] == "Cancelled"]
cancelled_valid = cancelled_all[cancelled_all["order_validity_flag"] == "Valid"]
revenue_loss = cancelled_valid["total_revenue"].sum()
sheets["11_Revenue_Loss_Cancelled"] = pd.DataFrame({
    "Metric": ["Number of Cancelled Orders (all)", "Number of Cancelled Orders (valid only)", "Estimated Revenue Lost (valid orders only)"],
    "Value": [len(cancelled_all), len(cancelled_valid), revenue_loss]
})

# 12. Invalid orders by issue type
issue_rows = []
issue_rows.append(("Invalid order_status", (~orders_full["status_is_valid"]).sum()))
issue_rows.append(("Invalid payment_method", (~orders_full["payment_method_is_valid"]).sum()))
issue_rows.append(("Invalid/blank order_date", (~orders_full["order_date_is_valid"]).sum()))
issue_rows.append(("Invalid quantity", (~orders_full["quantity_is_valid"]).sum()))
issue_rows.append(("Invalid/missing unit_price", (~orders_full["unit_price_is_valid"]).sum()))
issue_rows.append(("Customer not found", (orders_full["customer_validity_flag"] != "Valid").sum()))
issue_rows.append(("Product not found", (orders_full["product_validity_flag"] != "Valid").sum()))
issue_rows.append(("Price mismatch vs product master", orders_full["unit_price_mismatch_flag"].sum()))
sheets["12_Invalid_Orders_By_Issue"] = pd.DataFrame(issue_rows, columns=["Issue Type", "Number of Orders Affected"])

# Save everything into one workbook, one sheet per question
with pd.ExcelWriter(ANALYSIS_FOLDER + "pivot_analysis.xlsx", engine="openpyxl") as writer:
    for sheet_name, df in sheets.items():
        df.to_excel(writer, sheet_name=sheet_name[:31], index=False)  # Excel sheet names max 31 chars

print("pivot_analysis.xlsx saved with", len(sheets), "sheets")
