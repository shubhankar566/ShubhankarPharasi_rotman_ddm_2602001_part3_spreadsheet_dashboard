# Part 3 — Spreadsheet Cleaning, Analysis & Dashboard

**Assignment:** Business Dataset Cleaning, Analysis and Dashboard (Part 3 — Spreadsheet Dashboard)
**Student Name:** Shubhankar Pharasi
**Student ID:** rotman_ddm_2602001

---

## 1. What this project is about

Given three raw business spreadsheets — customers, products, and
orders — and asked to clean them, analyze them, and build a dashboard out of
them, the way a real business analyst would. This README explains everything
I did.

I did the actual cleaning and chart-building using **Python (pandas +
openpyxl)**

---

## 2. Dataset overview

| File | Rows (raw) | What it contains |
|---|---|---|
| `customers_raw.xlsx` | 45 | One row per customer: name, city, region, segment, signup date, email, phone |
| `products_raw.xlsx` | 18 | One row per product: name, category, selling price, cost price |
| `orders_raw.xlsx` | 140 | One row per order: which customer bought which product, how many, at what price, order status, payment method |

## 3. How the three datasets relate to each other

This is a classic "star schema" type relationship:

- `orders` is the **transaction table** — every row is one sale.
- `orders.customer_id` links to `customers.customer_id` → tells us **who** bought it.
- `orders.product_id` links to `products.product_id` → tells us **what** they bought.

So `orders` is the center of the analysis, and `customers` + `products` are
"lookup tables" that add extra detail (region, segment, category, price) onto
each order. This is exactly why I merge all three tables together in my
analysis scripts before building pivot tables.

---

## 4. Raw data issues I found

I went through all three files row by row and found these problems (the full,
exact list with row counts is in `analysis/cleaning_log.xlsx`):

**Customers**
- Duplicate `customer_id` (CUST009 used twice for two different people)
- Missing customer name (1 row)
- Missing email (1 row), invalid email formats (`invalid-email.com`, `sneha@@gmail.com`)
- Invalid phone number (`abc123` instead of a 10-digit number)
- City names spelled differently for the same city (`Bangalore` vs `Bengaluru`, `Bombay` vs `Mumbai`, `Hyd` vs `Hyderabad`)
- Region values inconsistent (`south`, `South`, `south zone`, `W` instead of `West`)
- Segment values inconsistent casing (`premium`, `ENTERPRISE`)
- Signup dates in two different formats (`2023-10-09` and `03/04/2024`), plus one impossible date (`2024-31-01`)
- Extra spaces and inconsistent capitalization in text fields

**Products**
- Duplicate `product_id` (P011 used for two different products)
- Missing product name (1 row), missing category (1 row)
- Category names inconsistent (`Elec` vs `Electronics`, `Home and Kitchen` vs `Home & Kitchen`, lowercase categories)
- Prices stored as text with commas (`1,299`) instead of numbers
- Products where **cost price is higher than the selling price** — a pricing mistake (e.g. Whiteboard, Marker Set)

**Orders**
- Duplicate `order_id` (ORD0004 and ORD0094 each appear twice)
- Missing `customer_id` and `product_id` on some orders
- Orders linked to a customer that doesn't exist (`CUST999`)
- Orders linked to a product that doesn't exist (`P999`)
- Quantity written as a word (`two`), zero, negative (`-2`), or unrealistically large (`1000` — a clear typo)
- Missing unit price, and one negative unit price (`-500`)
- Unit price in the order not matching the unit price in the product master file
- Inconsistent order status (`Done`, `Delivered`, `Return` instead of standard labels)
- Inconsistent / fake payment methods (`Upi`, `Cashh`, `Netbanking`, and `Bitcoin` which isn't a real supported option)
- Dates in different formats, plus impossible dates (month `13`, day `31` in February)
- Delivery city names with the same inconsistency problem as the customers file

---

## 5. My cleaning approach

My rule of thumb: **never silently delete or invent data.** Instead, for
anything I wasn't 100% sure how to fix correctly, I added a new flag column
(like `email_is_valid`, `customer_validity_flag`, `unit_price_mismatch_flag`)
so the business team can see exactly what's wrong instead of me guessing and
hiding the problem.

What I actually changed automatically (because it's clearly safe to do so):
- Trimmed extra spaces and fixed capitalization
- Standardized city, region, segment, category, status and payment labels using a mapping table
- Converted all dates to one consistent format
- Converted prices stored as text (with commas) into real numbers
- Removed true duplicate rows (kept the first / most complete record)

What I flagged instead of changing:
- Missing/invalid emails and phone numbers
- Orders pointing to a customer or product that doesn't exist
- Negative, zero or extreme quantities and prices
- Price mismatches between the order and the product master file
- Products priced below their own cost

Every single decision is logged with a reason in `analysis/cleaning_log.xlsx`.

---

## 6. Summary of cleaning decisions (numbers)

- Customers: 45 raw rows → 44 cleaned rows (1 duplicate `customer_id` removed)
- Products: 18 raw rows → 17 cleaned rows (1 duplicate `product_id` removed)
- Orders: 140 raw rows → 138 cleaned rows (2 duplicate `order_id`s removed)
- Of the 138 cleaned orders, **119 are flagged "Valid"** and 19 are flagged
  "Invalid" (broken links, bad quantities/prices, bad dates, etc.) — invalid
  orders are excluded from the revenue and profit numbers so the totals
  aren't distorted by bad data.

---

## 7. Pivot questions answered (`analysis/pivot_analysis.xlsx`)

Each of these is its own sheet in the workbook:

1. Total revenue by product category
2. Gross profit by product category
3. Revenue by region
4. Revenue by customer segment
5. Average order value by city
6. Number of orders by payment method
7. Completed vs cancelled orders
8. Monthly revenue trend
9. Top 10 customers by revenue
10. Top 10 products by quantity sold
11. Revenue loss from cancelled orders
12. Invalid orders, broken down by issue type

---

## 8. Dashboard explanation (`dashboard/business_dashboard.xlsx`)

The dashboard sheet has:
- **4 KPI cards** at the top: Total Revenue, Gross Profit, Total Orders, Cancelled Orders
- **6 charts**, each with a title written as an insight, not just a label:
  1. *"Furniture contributes the highest revenue among all categories"*
  2. *"South region generates the most revenue across India"*
  3. *"Revenue has been changing month over month, not flat"*
  4. *"Most orders are Completed, but Cancelled + Returned are a meaningful slice"*
  5. *Best-selling product by quantity*
  6. *Top-spending customer segment*
- **1 insight annotation box** written directly under the KPI cards
- A second sheet, **"Filterable Order Data"**, with a real Excel Table that has
  filter drop-downs on every column (category, region, segment, city, status,
  payment method, month) — this is my slicer/filter, since the business team
  can click the drop-down arrows to slice the data however they want.

---

## 9. Business insights (at least 5)

1. **Furniture is the #1 revenue category** (≈ ₹4.7 lakh of the ≈ ₹7.2 lakh
   total valid revenue) even though it has far fewer units sold than cheaper
   categories like Stationery — high-ticket items are doing the heavy lifting.
2. **The South region brings in the most revenue** (≈ ₹3.5 lakh), almost 1.5×
   the West region and more than 4× the East region — marketing spend is
   probably best justified in the South right now.
3. **Standard segment customers generate the most total revenue**, slightly
   ahead of Enterprise and well ahead of Premium — meaning the "average"
   customer matters just as much as the big spenders.
4. **11 orders were cancelled**, and after excluding one bad data row
   (a quantity typo of 1000 units), the real estimated revenue lost to
   cancellations is still meaningful — cutting the cancellation rate is a
   cheap way to grow profit without acquiring new customers.
5. **19 out of 138 orders (about 14%) are "Invalid"** — meaning broken links to
   customers/products, bad quantities, or bad prices. That's a real data
   quality problem in how orders are being recorded, and the business should
   fix the data entry process, not just the spreadsheet.
6. (Bonus) Several products were being **sold at less than their cost price**
   before this review — these need an urgent price correction.

---

## 10. Assumptions I made

- Where a date was logically impossible (like month 13), I treated it as a
  blank/invalid date rather than guessing what it should have been.
- Where a price didn't match between the order and the product master file,
  I trusted the price recorded on the order itself for revenue calculations,
  since that reflects what the customer actually paid.
- "Bitcoin" was treated as an invalid/unsupported payment method since it
  doesn't appear anywhere else in the dataset and looks like a data entry error.
- Rows with missing customer/product names were kept (not deleted) and labeled
  "Unknown" so the related order/price data isn't lost.
- All revenue and profit totals on the dashboard and in the pivot tables only
  include orders flagged **Valid**, to avoid bad data inflating the numbers.

---

## 11. Folder structure

```
shubhankarpharasi_rotman_ddm_2602001_part3_spreadsheet_dashboard/
├── README.md
├── raw_data/                  -> original files, untouched
├── cleaned_data/               -> cleaned customers/products/orders
├── analysis/                   -> cleaning_log.xlsx + pivot_analysis.xlsx
├── dashboard/                  -> business_dashboard.xlsx
├── scripts/                    -> the python scripts that do all the work
│   ├── 01_clean_data.py
│   ├── 02_pivot_analysis.py
│   └── 03_dashboard.py
└── outputs/screenshots/        -> screenshots of every stage
```

## 12. How to re-run this project yourself

```bash
cd scripts
pip install pandas openpyxl
python 01_clean_data.py
python 02_pivot_analysis.py
python 03_dashboard.py
```
