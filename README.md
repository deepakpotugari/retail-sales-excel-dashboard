# Superstore Sales & Profitability Dashboard (Excel)

Excel dashboard built on 9,994 order lines from the US Superstore dataset (2014–2017): $2.30M sales, $286K profit, 12.5% margin.

## Dashboard preview
![Excel dashboard](assets/excel_dashboard_live.png)

## Excel skills demonstrated
| # | Skill | Where to see it |
|---|---|---|
| 1 | **Power Query** | Query `PQ_Superstore`: text encoding, date types, ZIP code padding, trim, remove duplicates, `Order Year` |
| 2 | **XLOOKUP** | Customer 360° lookup box on the Dashboard sheet |
| 3 | **SUMIFS / COUNTIFS** | KPI cards and the interactive filter explorer |
| 4 | **PivotTable** | `Pivot_Analysis`: profit by Region × Category |
| 5 | **Conditional formatting** | Profit and loss indicators |
| 6 | **PivotChart** | `Pivot_Analysis`: profit by region and category |
| 7 | **Slicers** | Region and Order Year slicers on `Pivot_Analysis` |
| 8 | **Dashboard** | 6 KPI cards and 6 charts on the Dashboard sheet |

## PivotTable, PivotChart and slicers
![Pivot analysis](assets/pivot_analysis_live.png)
![Slicers filtering Central + 2016](assets/pivot_analysis_filtered.png)

## Key findings
- **Discounts above 25% turn profit negative:** the 26–45% tier lost $38K and the 46%+ tier lost $97K, while orders with no discount earned a 29.5% margin.
- **Furniture earns a 2.5% margin** versus 17.4% for Technology. Tables (−$17.7K) and Bookcases (−$3.5K) lose money.
- **Central is the weakest region** at 7.9% margin, driven by heavy discounting in Texas and Illinois.
- **Q4 produces 38.2% of annual revenue**, peaking in November and December.
- **The #1 customer by sales (SM-20320) produced a net loss** of $1,981.

## Project structure
- `excel/Superstore_Sales_Dashboard.xlsx`: final workbook
- `assets/`: screenshots
- `data/`: source CSV
- `docs/`: data dictionary, business questions, key findings
- `scripts/build_excel_dashboard.py`: generates the base workbook

## Notes
- The base workbook (data, formulas, dashboard and charts) was generated with Python for repeatability. The Power Query, PivotTable, PivotChart and slicers were then built manually in Excel.
- The Power Query source points to a local CSV path, so edit the path in the query (Data → Queries & Connections) to refresh it on another computer.
- Tools: Excel (Power Query, PivotTables, slicers, XLOOKUP, SUMIFS), Python (xlsxwriter) for the base file.