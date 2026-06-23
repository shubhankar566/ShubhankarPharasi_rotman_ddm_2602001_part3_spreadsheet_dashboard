"""
03_dashboard.py
-----------------
This script builds the final business dashboard (business_dashboard.xlsx).

I used openpyxl because it lets me draw real Excel charts (bar charts, line
charts, pie charts) and also add an Excel "Table" with built-in filter
buttons (this acts as my slicer/filter, since the assignment asks for at
least one).

The dashboard has:
- KPI cards at the top (Total Revenue, Gross Profit, Total Orders, Cancelled Orders)
- 6 charts, each with a title that explains the insight (not just the chart type)
- 1 filterable data table (acts as the slicer)
- 1 insight annotation written directly on the sheet
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

CLEAN_FOLDER = "../cleaned_data/"
DASHBOARD_FOLDER = "../dashboard/"

orders = pd.read_excel(CLEAN_FOLDER + "orders_cleaned.xlsx")
products = pd.read_excel(CLEAN_FOLDER + "products_cleaned.xlsx")
customers = pd.read_excel(CLEAN_FOLDER + "customers_cleaned.xlsx")

orders_full = orders.merge(products[["product_id", "category", "product_name"]], on="product_id", how="left")
orders_full = orders_full.merge(customers[["customer_id", "region", "segment", "city"]], on="customer_id", how="left")
valid_orders = orders_full[orders_full["order_validity_flag"] == "Valid"].copy()

# ---- numbers needed for the KPI cards ----
total_revenue = valid_orders["total_revenue"].sum()
gross_profit = valid_orders["gross_profit"].sum()
total_orders = len(orders_full)
cancelled_orders = (orders_full["order_status"] == "Cancelled").sum()

# ---- pre-calculated tables for the charts ----
rev_by_category = valid_orders.groupby("category")["total_revenue"].sum().sort_values(ascending=False).reset_index()
rev_by_region = valid_orders.groupby("region")["total_revenue"].sum().sort_values(ascending=False).reset_index()
monthly_trend = valid_orders.groupby("month")["total_revenue"].sum().reset_index().sort_values("month")
status_counts = orders_full.groupby("order_status")["order_id"].count().reset_index()
top_products = (valid_orders.groupby("product_id")["quantity"].sum()
                 .sort_values(ascending=False).head(5).reset_index()
                 .merge(products[["product_id", "product_name"]], on="product_id", how="left"))

top_category = rev_by_category.iloc[0]
top_region = rev_by_region.iloc[0]

# -----------------------------------------------------------------
wb = Workbook()
ws = wb.active
ws.title = "Dashboard"

HEADER_FONT = Font(name="Arial", size=18, bold=True, color="FFFFFF")
SUBHEADER_FONT = Font(name="Arial", size=11, italic=True, color="555555")
KPI_LABEL_FONT = Font(name="Arial", size=11, bold=True, color="FFFFFF")
KPI_VALUE_FONT = Font(name="Arial", size=20, bold=True, color="FFFFFF")
DEFAULT_FONT = Font(name="Arial", size=11)
TITLE_FILL = PatternFill("solid", fgColor="2F5597")

# ---- Dashboard title ----
ws.merge_cells("A1:L1")
ws["A1"] = "Business Performance Dashboard - shubhankar pharasi (rotman_ddm_2602001)"
ws["A1"].font = HEADER_FONT
ws["A1"].fill = TITLE_FILL
ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 30

ws.merge_cells("A2:L2")
ws["A2"] = "Built from customers, products and orders data | Only orders flagged as 'Valid' are used for revenue and profit"
ws["A2"].font = SUBHEADER_FONT
ws["A2"].alignment = Alignment(horizontal="center")

# ---- KPI Cards (row 4-6) ----
kpi_cards = [
    ("Total Revenue", f"Rs. {total_revenue:,.0f}", "4C7C3B"),
    ("Gross Profit", f"Rs. {gross_profit:,.0f}", "2F5597"),
    ("Total Orders", f"{total_orders:,}", "B8860B"),
    ("Cancelled Orders", f"{cancelled_orders:,}", "C0392B"),
]

col_start = 1
for label, value, color in kpi_cards:
    c1 = get_column_letter(col_start)
    c2 = get_column_letter(col_start + 2)
    ws.merge_cells(f"{c1}4:{c2}4")
    ws.merge_cells(f"{c1}5:{c2}6")
    cell_label = ws[f"{c1}4"]
    cell_label.value = label
    cell_label.font = KPI_LABEL_FONT
    cell_label.fill = PatternFill("solid", fgColor=color)
    cell_label.alignment = Alignment(horizontal="center")
    cell_value = ws[f"{c1}5"]
    cell_value.value = value
    cell_value.font = KPI_VALUE_FONT
    cell_value.fill = PatternFill("solid", fgColor=color)
    cell_value.alignment = Alignment(horizontal="center", vertical="center")
    col_start += 3

# ---- Insight annotation (row 8) ----
ws.merge_cells("A8:L9")
insight_cell = ws["A8"]
insight_cell.value = (
    f"INSIGHT: '{top_category['category']}' is the highest revenue category, and the '{top_region['region']}' "
    f"region brings in the most revenue overall. {cancelled_orders} orders were cancelled, which is real revenue "
    f"the business is losing every month - reducing cancellations is the fastest way to grow profit without "
    f"finding new customers."
)
insight_cell.font = Font(name="Arial", size=11, bold=True, color="2F5597")
insight_cell.alignment = Alignment(wrap_text=True, vertical="center")
insight_cell.fill = PatternFill("solid", fgColor="EAF1FB")

# -----------------------------------------------------------------
# Hidden "data" area used to feed the charts (placed further down, then chart pictures cover it)
# -----------------------------------------------------------------
DATA_ROW = 40

def write_table(df, start_row, start_col, sheet=ws):
    for j, col_name in enumerate(df.columns):
        sheet.cell(row=start_row, column=start_col + j, value=col_name).font = Font(bold=True)
    for i, row in enumerate(df.itertuples(index=False), start=1):
        for j, val in enumerate(row):
            sheet.cell(row=start_row + i, column=start_col + j, value=val)
    return start_row, start_row + len(df), start_col, start_col + len(df.columns) - 1

r1, r2, c1, c2 = write_table(rev_by_category, DATA_ROW, 1)
chart1 = BarChart()
chart1.title = f"{top_category['category']} contributes the highest revenue among all categories"
chart1.y_axis.title = "Revenue (Rs.)"
chart1.x_axis.title = "Category"
data = Reference(ws, min_col=c2, min_row=r1, max_row=r2)
cats = Reference(ws, min_col=c1, min_row=r1 + 1, max_row=r2)
chart1.add_data(data, titles_from_data=True)
chart1.set_categories(cats)
chart1.width, chart1.height = 16, 9
ws.add_chart(chart1, "A11")

r1, r2, c1, c2 = write_table(rev_by_region, DATA_ROW, 5)
chart2 = BarChart()
chart2.title = f"{top_region['region']} region generates the most revenue across India"
chart2.y_axis.title = "Revenue (Rs.)"
chart2.x_axis.title = "Region"
data = Reference(ws, min_col=c2, min_row=r1, max_row=r2)
cats = Reference(ws, min_col=c1, min_row=r1 + 1, max_row=r2)
chart2.add_data(data, titles_from_data=True)
chart2.set_categories(cats)
chart2.width, chart2.height = 16, 9
ws.add_chart(chart2, "G11")

r1, r2, c1, c2 = write_table(monthly_trend, DATA_ROW, 9)
chart3 = LineChart()
chart3.title = "Revenue has been changing month over month, not flat"
chart3.y_axis.title = "Revenue (Rs.)"
chart3.x_axis.title = "Month"
data = Reference(ws, min_col=c2, min_row=r1, max_row=r2)
cats = Reference(ws, min_col=c1, min_row=r1 + 1, max_row=r2)
chart3.add_data(data, titles_from_data=True)
chart3.set_categories(cats)
chart3.width, chart3.height = 16, 9
ws.add_chart(chart3, "A30")

r1, r2, c1, c2 = write_table(status_counts, DATA_ROW, 13)
chart4 = PieChart()
chart4.title = "Most orders are Completed, but Cancelled + Returned are a meaningful slice"
data = Reference(ws, min_col=c2, min_row=r1, max_row=r2)
cats = Reference(ws, min_col=c1, min_row=r1 + 1, max_row=r2)
chart4.add_data(data, titles_from_data=True)
chart4.set_categories(cats)
chart4.width, chart4.height = 16, 9
ws.add_chart(chart4, "G30")

top5_df = top_products[["product_name", "quantity"]].rename(columns={"quantity": "qty"})
r1, r2, c1, c2 = write_table(top5_df, DATA_ROW, 17)
chart5 = BarChart()
chart5.title = f"'{top5_df.iloc[0]['product_name']}' is the best-selling product by quantity"
chart5.y_axis.title = "Units Sold"
chart5.x_axis.title = "Product"
data = Reference(ws, min_col=c2, min_row=r1, max_row=r2)
cats = Reference(ws, min_col=c1, min_row=r1 + 1, max_row=r2)
chart5.add_data(data, titles_from_data=True)
chart5.set_categories(cats)
chart5.width, chart5.height = 16, 9
ws.add_chart(chart5, "A49")

# 6th chart - revenue by segment
rev_by_segment = valid_orders.groupby("segment")["total_revenue"].sum().sort_values(ascending=False).reset_index()
r1, r2, c1, c2 = write_table(rev_by_segment, DATA_ROW, 21)
chart6 = BarChart()
top_seg = rev_by_segment.iloc[0]
chart6.title = f"'{top_seg['segment']}' customers spend the most, ahead of other segments"
chart6.y_axis.title = "Revenue (Rs.)"
chart6.x_axis.title = "Segment"
data = Reference(ws, min_col=c2, min_row=r1, max_row=r2)
cats = Reference(ws, min_col=c1, min_row=r1 + 1, max_row=r2)
chart6.add_data(data, titles_from_data=True)
chart6.set_categories(cats)
chart6.width, chart6.height = 16, 9
ws.add_chart(chart6, "G49")

# -----------------------------------------------------------------
# Slicer / filter: add a real Excel Table on a separate sheet so the
# business team can filter the order-level data themselves.
# -----------------------------------------------------------------
ws2 = wb.create_sheet("Filterable Order Data")
filter_cols = ["order_id", "customer_id", "product_id", "category", "region",
               "segment", "city", "order_status", "payment_method", "month",
               "total_revenue", "gross_profit", "order_validity_flag"]
filter_df = orders_full[filter_cols].copy()

for j, col_name in enumerate(filter_df.columns, start=1):
    ws2.cell(row=1, column=j, value=col_name).font = Font(bold=True)
for i, row in enumerate(filter_df.itertuples(index=False), start=2):
    for j, val in enumerate(row, start=1):
        ws2.cell(row=i, column=j, value=val)

last_row = len(filter_df) + 1
last_col_letter = get_column_letter(len(filter_cols))
table_ref = f"A1:{last_col_letter}{last_row}"
excel_table = Table(displayName="OrdersFilterTable", ref=table_ref)
excel_table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
ws2.add_table(excel_table)

note_row = last_row + 3
ws2.cell(row=note_row, column=1,
         value="Use the drop-down arrows in the header row above to filter this table by category, region, "
               "segment, city, order_status, payment_method, or month. This acts as the dashboard's slicer.")
ws2.cell(row=note_row, column=1).font = Font(italic=True, color="555555")

for col_idx in range(1, len(filter_cols) + 1):
    ws2.column_dimensions[get_column_letter(col_idx)].width = 16

# Tidy up column widths on the main dashboard sheet
for col_idx in range(1, 25):
    ws.column_dimensions[get_column_letter(col_idx)].width = 14

wb.save(DASHBOARD_FOLDER + "business_dashboard.xlsx")
print("business_dashboard.xlsx saved")
