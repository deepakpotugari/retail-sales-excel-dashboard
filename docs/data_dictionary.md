# Data Dictionary & Cleaning Log

## Dataset Overview
- **Source File:** `data/Sample - Superstore.csv` (US Retail Superstore Orders, 2014–2017)
- **Cleaned Output:** `data/Superstore_Cleaned.csv` and `Cleaned_Data` tab in `excel/Superstore_Sales_Dashboard.xlsx`
- **Row Grain:** 1 row = 1 product line item within an order (`9,994` rows across `5,009` unique orders, `793` customers, `1,862` products)
- **Power Query:** the same cleaning is rebuilt in the query `PQ_Superstore` (21 source columns + `Order Year`), which feeds the PivotTable, PivotChart and slicers on the `Pivot_Analysis` sheet

---

## Data Cleaning & Normalization Log

| Issue Identified in Raw CSV | Impact | Resolution Applied |
|---|---|---|
| **Latin-1 Character Encoding** | UTF-8 readers fail on byte `0xf6` (`ö`) in product names | Decoded source as `latin1` and re-exported as clean UTF-8 |
| **Mixed Date Strings** | `Order Date` & `Ship Date` mixed zero-padded (`11/08/2016`) and unpadded (`6/16/2016`) `MM/DD/YYYY` strings | Parsed cleanly into true Excel Date serials (`yyyy-mm-dd`) |
| **Truncated Leading Zeros in ZIP Codes** | `449` East Coast rows had 4-digit integers (e.g., `5401` instead of `05401`) | Cast and zero-padded to 5-character text strings |
| **Trailing Whitespace & Audit Checks** | Potential join mismatches in `SUMIFS` / PivotTables | Trimmed all string columns; verified `0` null values and `0` duplicate rows |

---

## Column Definitions (`Cleaned_Data`)

### Source Columns (21)
| # | Column | Type | Description |
|---|---|---|---|
| 1 | `Row ID` | Integer | Sequential line-item ID (`1` to `9,994`) |
| 2 | `Order ID` | Text | Order identifier (`5,009` unique orders; repeats across multi-item orders) |
| 3 | `Order Date` | Date | Order placement date (`2014-01-03` to `2017-12-30`) |
| 4 | `Ship Date` | Date | Order shipment date |
| 5 | `Ship Mode` | Text | `Standard Class`, `Second Class`, `First Class`, `Same Day` |
| 6 | `Customer ID` | Text | Unique customer ID (`793` customers) |
| 7 | `Customer Name` | Text | Customer full name |
| 8 | `Segment` | Text | `Consumer`, `Corporate`, or `Home Office` |
| 9 | `Country` | Text | `United States` |
| 10 | `City` | Text | Customer city (`531` cities) |
| 11 | `State` | Text | US state (`49` states / DC) |
| 12 | `Postal Code` | Text (5-char) | Standardized 5-digit US ZIP code |
| 13 | `Region` | Text | `West`, `East`, `Central`, or `South` |
| 14 | `Product ID` | Text | Product SKU identifier (`1,862` unique SKUs) |
| 15 | `Category` | Text | `Technology`, `Furniture`, or `Office Supplies` |
| 16 | `Sub-Category` | Text | `17` product sub-categories |
| 17 | `Product Name` | Text | Product name (UTF-8 normalized) |
| 18 | `Sales` | Currency | Net sales revenue for the line item (`$`) |
| 19 | `Quantity` | Integer | Units sold on the line item |
| 20 | `Discount` | Percentage | Discount rate applied (`0%` to `80%`) |
| 21 | `Profit` | Currency | Net profit or loss (`$`) |

### Formula-Engineered Columns (8)
| # | Column | Excel Formula | Business Purpose |
|---|---|---|---|
| 22 | `Order Year` | `=YEAR(C2)` | Annual trend & YoY growth aggregation |
| 23 | `Order Month` | `=MONTH(C2)` | Numeric month sorting (`1–12`) |
| 24 | `Month Name` | `=TEXT(C2,"mmm")` | Readable chart axis labels (`Jan–Dec`) |
| 25 | `Order Quarter` | `="Q"&ROUNDUP(MONTH(C2)/3,0)` | Quarterly seasonality (`Q1–Q4`) |
| 26 | `Ship Days` | `=D2-C2` | Fulfillment speed / SLA tracking (`days`) |
| 27 | `Discount Tier` | `=IF(T2=0,"0% (No Discount)",...)` | Buckets discounts into `0%`, `1-15%`, `16-25%`, `26-45%`, `46%+` |
| 28 | `Profit Margin %` | `=IF(R2=0,0,U2/R2)` | Line-level profitability ratio |
| 29 | `Profit Status` | `=IF(U2<0,"Loss","Profit")` | Flags unprofitable line items for loss-rate KPIs |
