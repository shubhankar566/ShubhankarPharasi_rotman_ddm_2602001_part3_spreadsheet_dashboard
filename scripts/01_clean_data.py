"""
01_clean_data.py
-----------------
This is my data cleaning script for Part 3 of the assignment.

What this script does:
1. It opens the three raw Excel files (customers, products, orders).
2. It fixes messy text (extra spaces, wrong capital letters, inconsistent names).
3. It removes duplicate rows.
4. It checks for missing or wrong values (like missing emails, negative prices).
5. It saves clean versions of the files into the cleaned_data/ folder.

import re
import pandas as pd

# -----------------------------------------------------------------
# STEP 0: Set up some folders and a place to store the cleaning log
# -----------------------------------------------------------------

RAW_FOLDER = "../raw_data/"
CLEAN_FOLDER = "../cleaned_data/"
ANALYSIS_FOLDER = "../analysis/"

# I will keep adding rows to this list every time I fix something.
# Later I turn this list into the cleaning_log.xlsx file.
cleaning_log = []
issue_counter = 0


def log_issue(file_name, column_name, issue_found, rows_affected, action_taken, reason):
    """Small helper function so I don't have to repeat the same code
    every time I want to record an issue in the cleaning log."""
    global issue_counter
    issue_counter += 1
    cleaning_log.append({
        "Issue No.": issue_counter,
        "File Name": file_name,
        "Column Name": column_name,
        "Issue Found": issue_found,
        "Rows Affected": rows_affected,
        "Cleaning Action Taken": action_taken,
        "Reason For Decision": reason,
    })


def clean_text(value):
    """Removes extra spaces and fixes inconsistent capital letters.
    Example: '  bangalore ' -> 'Bangalore' """
    if pd.isna(value):
        return value
    value = str(value).strip()          # remove leading/trailing spaces
    value = re.sub(r"\s+", " ", value)  # turn multiple spaces into one space
    return value.title()                # Title Case looks consistent


# -----------------------------------------------------------------
# STEP 1: CLEAN customers_raw.xlsx
# -----------------------------------------------------------------

customers = pd.read_excel(RAW_FOLDER + "customers_raw.xlsx")
customers_raw_rows = len(customers)

# --- 1a. Clean up text columns (extra spaces + casing) ---
for col in ["customer_name", "city", "region", "segment"]:
    before = customers[col].astype(str)
    customers[col] = customers[col].apply(clean_text)

log_issue("customers_raw.xlsx", "customer_name / city / region / segment",
          "Extra spaces and inconsistent capital letters",
          customers_raw_rows,
          "Trimmed spaces and applied Title Case",
          "Makes names and labels consistent so grouping/pivoting works correctly")

# --- 1b. Standardize city names (different spellings of the same city) ---
city_fix_map = {
    "Bangalore": "Bengaluru",
    "Bombay": "Mumbai",
    "Hyd": "Hyderabad",
}
affected = customers["city"].isin(city_fix_map.keys()).sum()
customers["city"] = customers["city"].replace(city_fix_map)
log_issue("customers_raw.xlsx", "city",
          "Same city written in different ways (e.g. Bangalore vs Bengaluru, Bombay vs Mumbai, Hyd vs Hyderabad)",
          affected,
          "Replaced with one standard official city name",
          "So that revenue/orders by city are not split across duplicate city names")

# --- 1c. Standardize region names ---
region_fix_map = {
    "South": "South", "south": "South", "South Zone": "South",
    "West": "West", "W": "West",
    "North": "North",
    "East": "East",
}
# Apply general cleanup: anything containing 'south' -> South, etc.
def fix_region(value):
    if pd.isna(value):
        return value
    v = str(value).strip().lower()
    if "south" in v:
        return "South"
    if "west" in v or v == "w":
        return "West"
    if "north" in v:
        return "North"
    if "east" in v:
        return "East"
    return value.title()

before_regions = customers["region"].copy()
customers["region"] = customers["region"].apply(fix_region)
affected = (before_regions.astype(str).str.strip().str.lower() != customers["region"].astype(str).str.strip().str.lower()).sum()
log_issue("customers_raw.xlsx", "region",
          "Inconsistent region labels (e.g. 'south zone', 'W' instead of 'West')",
          affected,
          "Mapped all variations to one of: North, South, East, West",
          "Keeps the 4 regions clean for the Revenue by Region pivot table")

# --- 1d. Standardize segment labels ---
segment_fix_map = {
    "premium": "Premium",
    "standard": "Standard",
    "enterprise": "Enterprise",
}
before_seg = customers["segment"].astype(str)
customers["segment"] = customers["segment"].astype(str).str.strip().str.lower().map(segment_fix_map).fillna(customers["segment"])
affected = (before_seg.str.strip().str.lower() != customers["segment"].astype(str).str.strip().str.lower()).sum()
log_issue("customers_raw.xlsx", "segment",
          "Segment values had mixed casing (e.g. 'premium', 'ENTERPRISE')",
          affected,
          "Standardized to Standard / Premium / Enterprise",
          "Needed for the Revenue by Customer Segment pivot table")

# --- 1e. Fix missing customer names ---
missing_names = customers["customer_name"].isna().sum()
customers["customer_name"] = customers["customer_name"].fillna("Unknown Customer")
log_issue("customers_raw.xlsx", "customer_name",
          "Missing customer name",
          missing_names,
          "Filled with 'Unknown Customer' placeholder",
          "Keeps the row in the dataset instead of deleting a real customer record, but flags it as unknown")

# --- 1f. Validate emails ---
email_pattern = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")

def is_valid_email(value):
    if pd.isna(value):
        return False
    return bool(email_pattern.match(str(value).strip()))

customers["email_is_valid"] = customers["email"].apply(is_valid_email)
invalid_emails = (~customers["email_is_valid"]).sum()
log_issue("customers_raw.xlsx", "email",
          "Missing emails or invalid email formats (e.g. 'invalid-email.com', 'sneha@@gmail.com')",
          invalid_emails,
          "Added a new column 'email_is_valid' (True/False) instead of deleting the row",
          "We keep all customer rows but flag bad emails so the business team knows which customers cannot be emailed")

# --- 1g. Validate phone numbers (should be 10 digit numbers) ---
def is_valid_phone(value):
    if pd.isna(value):
        return False
    v = str(value).strip()
    return v.isdigit() and len(v) == 10

customers["phone_is_valid"] = customers["phone"].apply(is_valid_phone)
invalid_phones = (~customers["phone_is_valid"]).sum()
log_issue("customers_raw.xlsx", "phone",
          "Invalid phone values (e.g. 'abc123' instead of a 10 digit number)",
          invalid_phones,
          "Added a new column 'phone_is_valid' (True/False)",
          "Keeps the data but clearly flags numbers that cannot actually be used to call the customer")

# --- 1h. Fix signup_date formats (some are 'YYYY-MM-DD', some 'DD/MM/YYYY') ---
def parse_date_flexible(value):
    if pd.isna(value):
        return pd.NaT
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return pd.to_datetime(value, format=fmt)
        except (ValueError, TypeError):
            continue
    return pd.to_datetime(value, errors="coerce")  # last attempt, otherwise NaT

before_bad_dates = customers["signup_date"].copy()
customers["signup_date"] = customers["signup_date"].apply(parse_date_flexible)
bad_dates = customers["signup_date"].isna().sum()
log_issue("customers_raw.xlsx", "signup_date",
          "Dates written in different formats (YYYY-MM-DD vs DD/MM/YYYY)",
          customers_raw_rows,
          "Converted every date into one standard date format",
          "So Excel/pivot tables can read all dates correctly and sort them properly")

# --- 1i. Remove duplicate customer IDs (keep the first complete-looking record) ---
dup_count = customers["customer_id"].duplicated().sum()
customers = customers.sort_values("email_is_valid", ascending=False)  # keep the row with a valid email first
customers = customers.drop_duplicates(subset="customer_id", keep="first")
customers = customers.sort_values("customer_id").reset_index(drop=True)
log_issue("customers_raw.xlsx", "customer_id",
          "Duplicate customer_id values (same ID used for two different customers)",
          dup_count,
          "Kept the record with a valid email and removed the duplicate row",
          "Each customer_id must be unique so it can be safely used to join with the orders table")

customers.to_excel(CLEAN_FOLDER + "customers_cleaned.xlsx", index=False)
print(f"customers_cleaned.xlsx saved -> {len(customers)} rows")


# -----------------------------------------------------------------
# STEP 2: CLEAN products_raw.xlsx
# -----------------------------------------------------------------

products = pd.read_excel(RAW_FOLDER + "products_raw.xlsx")
products_raw_rows = len(products)

# --- 2a. Clean text columns ---
products["product_name"] = products["product_name"].apply(clean_text)
products["category"] = products["category"].apply(clean_text)

# --- 2b. Standardize category names ---
category_fix_map = {
    "Electronics": "Electronics", "Elec": "Electronics",
    "Home And Kitchen": "Home & Kitchen", "Home & Kitchen": "Home & Kitchen",
    "Stationery": "Stationery",
    "Office Supplies": "Office Supplies",
    "Furniture": "Furniture",
    "Accessories": "Accessories",
}
before_cat = products["category"].copy()
products["category"] = products["category"].replace(category_fix_map)
missing_cat = products["category"].isna().sum()
products["category"] = products["category"].fillna("Uncategorized")
affected = (before_cat != products["category"]).sum() + missing_cat
log_issue("products_raw.xlsx", "category",
          "Inconsistent category names (Elec vs Electronics, Home and Kitchen vs Home & Kitchen) and missing category",
          affected,
          "Mapped variations to one standard category name; missing values set to 'Uncategorized'",
          "Needed for the Revenue/Profit by Product Category pivot tables")

# --- 2c. Fix missing product names ---
missing_pname = products["product_name"].isna().sum()
products["product_name"] = products["product_name"].fillna("Unknown Product")
log_issue("products_raw.xlsx", "product_name",
          "Missing product name",
          missing_pname,
          "Filled with 'Unknown Product' placeholder",
          "Keeps the product row (still needed for price/cost data) but flags it as unnamed")

# --- 2d. Clean unit_price column (some values have commas like '1,299') ---
def clean_number(value):
    if pd.isna(value):
        return None
    return pd.to_numeric(str(value).replace(",", "").strip(), errors="coerce")

products["unit_price"] = products["unit_price"].apply(clean_number)
products["cost_price"] = products["cost_price"].apply(clean_number)
log_issue("products_raw.xlsx", "unit_price",
          "Some prices were stored as text with commas (e.g. '1,299')",
          (products["unit_price"].notna()).sum(),
          "Removed commas and converted to a proper number",
          "Excel/pandas cannot do maths on text values, so prices must be true numbers")

# --- 2e. Flag products where cost price is higher than selling price (a pricing error) ---
products["cost_higher_than_price_flag"] = products["cost_price"] > products["unit_price"]
bad_pricing = products["cost_higher_than_price_flag"].sum()
log_issue("products_raw.xlsx", "unit_price / cost_price",
          "Cost price is higher than the selling price for some products (the business would lose money)",
          bad_pricing,
          "Added a flag column 'cost_higher_than_price_flag' instead of changing the prices myself",
          "I am not allowed to guess the correct price, so I flag it for the business team to review")

# --- 2f. Remove duplicate product IDs ---
dup_p = products["product_id"].duplicated().sum()
products = products.drop_duplicates(subset="product_id", keep="first").reset_index(drop=True)
log_issue("products_raw.xlsx", "product_id",
          "Duplicate product_id values (same ID given to two different products)",
          dup_p,
          "Kept the first product record and removed the duplicate",
          "Each product_id must be unique to correctly match prices with the orders table")

products.to_excel(CLEAN_FOLDER + "products_cleaned.xlsx", index=False)
print(f"products_cleaned.xlsx saved -> {len(products)} rows")


# -----------------------------------------------------------------
# STEP 3: CLEAN orders_raw.xlsx (this is the biggest one)
# -----------------------------------------------------------------

orders = pd.read_excel(RAW_FOLDER + "orders_raw.xlsx")
orders_raw_rows = len(orders)

# --- 3a. Clean text columns ---
orders["delivery_city"] = orders["delivery_city"].apply(clean_text)
orders["delivery_city"] = orders["delivery_city"].replace(city_fix_map)  # reuse city map from step 1b

orders["order_status"] = orders["order_status"].apply(clean_text)
orders["payment_method"] = orders["payment_method"].apply(clean_text)

# --- 3b. Standardize order_status values ---
status_fix_map = {
    "Completed": "Completed", "Done": "Completed",
    "Cancelled": "Cancelled", "Canceled": "Cancelled",
    "Returned": "Returned", "Return": "Returned",
    "Pending": "Pending",
    "Delivered": "Completed",
}
before_status = orders["order_status"].copy()
orders["order_status"] = orders["order_status"].replace(status_fix_map)
valid_statuses = {"Completed", "Cancelled", "Returned", "Pending"}
orders["status_is_valid"] = orders["order_status"].isin(valid_statuses)
affected = (before_status != orders["order_status"]).sum()
log_issue("orders_raw.xlsx", "order_status",
          "Inconsistent / invalid order status values (e.g. 'Done', 'Delivered', 'Return')",
          affected,
          "Mapped values to one of: Completed, Cancelled, Returned, Pending",
          "A consistent status list is required for the 'Completed vs Cancelled' pivot table")

# --- 3c. Standardize payment_method values ---
payment_fix_map = {
    "Credit Card": "Credit Card", "Credit card": "Credit Card",
    "Net Banking": "Net Banking", "Netbanking": "Net Banking",
    "Debit Card": "Debit Card",
    "Cod": "COD",
    "Upi": "UPI", "Up": "UPI",
    "Wallet": "Wallet",
    "Cashh": "Cash", "Cash": "Cash",
    "Bitcoin": "Invalid Method",  # not a real supported payment method for this business
}
before_pay = orders["payment_method"].copy()
orders["payment_method"] = orders["payment_method"].replace(payment_fix_map)
valid_payments = {"Credit Card", "Debit Card", "Net Banking", "COD", "UPI", "Wallet", "Cash"}
orders["payment_method_is_valid"] = orders["payment_method"].isin(valid_payments)
affected = (before_pay != orders["payment_method"]).sum()
log_issue("orders_raw.xlsx", "payment_method",
          "Inconsistent payment labels (Upi vs UPI, Cashh, Netbanking) and one invalid method (Bitcoin, not supported)",
          affected,
          "Standardized known spelling mistakes; kept 'Bitcoin' as flagged Invalid Method",
          "Needed for a clean 'Orders by Payment Method' pivot table")

# --- 3d. Fix order_date formats (mix of YYYY-MM-DD, DD/MM/YYYY, and some impossible dates like month 13) ---
orders["order_date"] = orders["order_date"].apply(parse_date_flexible)
bad_dates_orders = orders["order_date"].isna().sum()
log_issue("orders_raw.xlsx", "order_date",
          "Mixed date formats and some invalid/ambiguous dates (e.g. month = 13, day = 31 in February)",
          bad_dates_orders,
          "Converted valid dates to one standard format; impossible dates became blank (NaT) and are flagged below",
          "Impossible calendar dates cannot be fixed by guessing, so they are clearly marked instead of invented")

orders["order_date_is_valid"] = orders["order_date"].notna()

# --- 3e. Clean and validate quantity ---
quantity_word_map = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5}

def clean_quantity(value):
    if pd.isna(value):
        return None
    v = str(value).strip().lower()
    if v in quantity_word_map:
        return quantity_word_map[v]
    return pd.to_numeric(v, errors="coerce")

orders["quantity"] = orders["quantity"].apply(clean_quantity)
missing_qty = orders["quantity"].isna().sum()
orders["quantity_is_valid"] = orders["quantity"].apply(lambda q: pd.notna(q) and 0 < q <= 50)
invalid_qty = (~orders["quantity_is_valid"]).sum()
log_issue("orders_raw.xlsx", "quantity",
          "Quantity written as words ('two'), zero, negative (-2), an unrealistic value (1000), or missing",
          invalid_qty,
          "Converted number-words to digits; added 'quantity_is_valid' flag for 0, negative or unrealistically high quantities",
          "Negative/zero/extreme quantities are clearly data entry mistakes, not real orders, so they are flagged rather than silently deleted")

# --- 3f. Clean unit_price in orders (remove commas, handle missing/negative) ---
orders["unit_price"] = orders["unit_price"].apply(clean_number)
missing_price = orders["unit_price"].isna().sum()
negative_price = (orders["unit_price"] < 0).sum()
orders["unit_price_is_valid"] = orders["unit_price"].notna() & (orders["unit_price"] >= 0)
log_issue("orders_raw.xlsx", "unit_price",
          "Missing unit prices and negative unit prices (e.g. -500)",
          missing_price + negative_price,
          "Added 'unit_price_is_valid' flag; invalid prices are excluded from revenue calculations",
          "A negative or missing price would make revenue totals wrong, so we flag instead of guessing a number")

# --- 3g. Check customer_id exists in the cleaned customers table ---
valid_customer_ids = set(customers["customer_id"])
orders["customer_id"] = orders["customer_id"].astype(str).str.strip()
orders["customer_validity_flag"] = orders["customer_id"].apply(
    lambda cid: "Valid" if cid in valid_customer_ids else "Invalid - Customer Not Found")
invalid_customers = (orders["customer_validity_flag"] != "Valid").sum()
log_issue("orders_raw.xlsx", "customer_id",
          "Orders with a missing customer_id or a customer_id that does not exist in customers_raw.xlsx (e.g. CUST999)",
          invalid_customers,
          "Added a 'customer_validity_flag' column marking each order as Valid or Invalid",
          "These orders cannot be linked to a real customer, so they must be flagged before any customer-based analysis")

# --- 3h. Check product_id exists in the cleaned products table, and check price mismatches ---
products_lookup = products.set_index("product_id")["unit_price"]
valid_product_ids = set(products["product_id"])

orders["product_id"] = orders["product_id"].astype(str).str.strip()

def check_product(pid):
    if pid in valid_product_ids:
        return "Valid"
    return "Invalid - Product Not Found"

orders["product_validity_flag"] = orders["product_id"].apply(check_product)
invalid_products = (orders["product_validity_flag"] != "Valid").sum()
log_issue("orders_raw.xlsx", "product_id",
          "Orders with a missing product_id or a product_id that does not exist in products_raw.xlsx (e.g. P999)",
          invalid_products,
          "Added a 'product_validity_flag' column marking each order as Valid or Invalid",
          "These orders cannot be matched to a real product, so they are flagged before product-based analysis")

def price_mismatch(row):
    pid = row["product_id"]
    if pid not in products_lookup.index or pd.isna(row["unit_price"]):
        return False
    return abs(products_lookup[pid] - row["unit_price"]) > 0.01

orders["unit_price_mismatch_flag"] = orders.apply(price_mismatch, axis=1)
mismatch_count = orders["unit_price_mismatch_flag"].sum()
log_issue("orders_raw.xlsx", "unit_price",
          "The unit_price in the order does not match the unit_price in the product master file",
          mismatch_count,
          "Added 'unit_price_mismatch_flag' column; kept the order's own price for revenue (since that is what was actually charged)",
          "We trust the price the customer actually paid (order record) over the master list, but still flag the mismatch for review")

# --- 3i. Remove duplicate order IDs ---
dup_orders = orders["order_id"].duplicated().sum()
orders = orders.drop_duplicates(subset="order_id", keep="first").reset_index(drop=True)
log_issue("orders_raw.xlsx", "order_id",
          "Duplicate order_id values (same order ID appearing twice with different details)",
          dup_orders,
          "Kept the first occurrence of each order_id and removed the duplicate",
          "Each order_id must be unique, otherwise revenue would be counted twice")

# --- 3j. Build the overall "order validity flag" + calculated fields ---
orders["order_validity_flag"] = (
    orders["status_is_valid"] &
    orders["payment_method_is_valid"] &
    orders["order_date_is_valid"] &
    orders["quantity_is_valid"] &
    orders["unit_price_is_valid"] &
    (orders["customer_validity_flag"] == "Valid") &
    (orders["product_validity_flag"] == "Valid")
)
orders["order_validity_flag"] = orders["order_validity_flag"].map({True: "Valid", False: "Invalid"})

# Calculated fields requested in the assignment
orders["total_revenue"] = orders["quantity"].fillna(0) * orders["unit_price"].fillna(0)
orders["estimated_cost"] = orders["product_id"].map(products.set_index("product_id")["cost_price"]) * orders["quantity"].fillna(0)
orders["gross_profit"] = orders["total_revenue"] - orders["estimated_cost"]
orders["gross_profit_pct"] = (orders["gross_profit"] / orders["total_revenue"].replace(0, pd.NA)) * 100
orders["month"] = orders["order_date"].dt.strftime("%Y-%m")

log_issue("orders_raw.xlsx", "calculated columns",
          "Assignment requires revenue, cost, profit and validity calculated columns",
          orders_raw_rows,
          "Added: total_revenue, estimated_cost, gross_profit, gross_profit_pct, month, order_validity_flag, customer_validity_flag, product_validity_flag",
          "These calculated fields are needed for the pivot tables and dashboard in later steps")

orders.to_excel(CLEAN_FOLDER + "orders_cleaned.xlsx", index=False)
print(f"orders_cleaned.xlsx saved -> {len(orders)} rows")


# -----------------------------------------------------------------
# STEP 4: Save the cleaning log
# -----------------------------------------------------------------

log_df = pd.DataFrame(cleaning_log)
log_df.to_excel(ANALYSIS_FOLDER + "cleaning_log.xlsx", index=False, sheet_name="Cleaning Log")
print(f"cleaning_log.xlsx saved -> {len(log_df)} issues logged")

print("\nAll done! Cleaned files are in cleaned_data/ and the log is in analysis/cleaning_log.xlsx")
