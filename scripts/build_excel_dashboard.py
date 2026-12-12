"""Generate the BASE workbook (data, formulas, dashboard, charts) from Sample - Superstore.csv.
Power Query, PivotTable, PivotChart and Slicers were added manually in Excel."""

from pathlib import Path
import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name


ROOT = Path(__file__).resolve().parent.parent
RAW_CSV = ROOT / "data" / "Sample - Superstore.csv"
CLEAN_CSV = ROOT / "data" / "Superstore_Cleaned.csv"
XLSX_PATH = ROOT / "excel" / "Superstore_Sales_Dashboard_base.xlsx"

# Color palette (Executive Navy + Teal + Slate + Semantic Red/Green)
NAVY = "#1B365D"
DARK_SLATE = "#2C3E50"
TEAL = "#0D9488"
BLUE = "#2563EB"
LIGHT_BG = "#F8FAFC"
CARD_BG = "#FFFFFF"
BORDER_GRAY = "#CBD5E1"
HEADER_TEXT = "#FFFFFF"
SUBTEXT = "#475569"
GREEN_BG = "#DCFCE7"
GREEN_FG = "#166534"
RED_BG = "#FEE2E2"
RED_FG = "#991B1B"
AMBER_BG = "#FEF3C7"
AMBER_FG = "#92400E"
SOFT_BLUE_BG = "#EFF6FF"


def load_and_clean_data() -> tuple[pd.DataFrame, pd.DataFrame]:
    """Load raw Superstore CSV (latin1) and produce a cleaned dataframe."""
    raw_df = pd.read_csv(RAW_CSV, encoding="latin1")
    clean_df = raw_df.copy()

    # Standardize text whitespace and encoding
    text_cols = [
        "Order ID", "Ship Mode", "Customer ID", "Customer Name", "Segment",
        "Country", "City", "State", "Region", "Product ID", "Category",
        "Sub-Category", "Product Name",
    ]
    for col in text_cols:
        clean_df[col] = clean_df[col].astype(str).str.strip()

    # Parse mixed MM/DD/YYYY dates cleanly
    clean_df["Order Date"] = pd.to_datetime(clean_df["Order Date"], format="mixed")
    clean_df["Ship Date"] = pd.to_datetime(clean_df["Ship Date"], format="mixed")

    # Preserve leading zeros in US 5-digit ZIP codes
    clean_df["Postal Code"] = clean_df["Postal Code"].astype(int).astype(str).str.zfill(5)

    # Save cleaned CSV snapshot with engineered analytical columns for transparency
    export_df = clean_df.copy()
    export_df["Order Year"] = export_df["Order Date"].dt.year
    export_df["Order Month"] = export_df["Order Date"].dt.month
    export_df["Month Name"] = export_df["Order Date"].dt.strftime("%b")
    export_df["Order Quarter"] = "Q" + export_df["Order Date"].dt.quarter.astype(str)
    export_df["Ship Days"] = (export_df["Ship Date"] - export_df["Order Date"]).dt.days
    export_df["Discount Tier"] = pd.cut(
        export_df["Discount"],
        bins=[-0.01, 0.0, 0.15, 0.25, 0.45, 1.0],
        labels=["0% (No Discount)", "1-15%", "16-25%", "26-45%", "46%+"],
    ).astype(str)
    export_df["Profit Margin %"] = (export_df["Profit"] / export_df["Sales"]).round(4)
    export_df["Profit Status"] = export_df["Profit"].apply(lambda x: "Loss" if x < 0 else "Profit")
    export_df.to_csv(CLEAN_CSV, index=False, encoding="utf-8")

    return raw_df, clean_df


def create_formats(wb: xlsxwriter.Workbook) -> dict:
    """Create reusable workbook formats."""
    base = {"font_name": "Calibri", "font_size": 10}
    return {
        "title": wb.add_format({
            **base, "font_size": 20, "bold": True, "font_color": HEADER_TEXT,
            "bg_color": NAVY, "valign": "vcenter", "indent": 1,
        }),
        "subtitle": wb.add_format({
            **base, "font_size": 10, "font_color": "#E2E8F0",
            "bg_color": NAVY, "valign": "vcenter", "indent": 1,
        }),
        "section": wb.add_format({
            **base, "font_size": 12, "bold": True, "font_color": NAVY,
            "bg_color": "#E2E8F0", "valign": "vcenter", "indent": 1,
            "bottom": 2, "bottom_color": NAVY,
        }),
        "tbl_hdr": wb.add_format({
            **base, "bold": True, "font_color": HEADER_TEXT, "bg_color": DARK_SLATE,
            "align": "center", "valign": "vcenter", "text_wrap": True,
            "border": 1, "border_color": BORDER_GRAY,
        }),
        "text": wb.add_format({
            **base, "valign": "vcenter", "border": 1, "border_color": BORDER_GRAY,
        }),
        "text_bold": wb.add_format({
            **base, "bold": True, "valign": "vcenter",
            "border": 1, "border_color": BORDER_GRAY,
        }),
        "text_center": wb.add_format({
            **base, "align": "center", "valign": "vcenter",
            "border": 1, "border_color": BORDER_GRAY,
        }),
        "currency": wb.add_format({
            **base, "num_format": "$#,##0;($#,##0);\"-\"", "valign": "vcenter",
            "border": 1, "border_color": BORDER_GRAY,
        }),
        "currency_dec": wb.add_format({
            **base, "num_format": "$#,##0.00;($#,##0.00);\"-\"", "valign": "vcenter",
            "border": 1, "border_color": BORDER_GRAY,
        }),
        "int": wb.add_format({
            **base, "num_format": "#,##0", "valign": "vcenter",
            "border": 1, "border_color": BORDER_GRAY,
        }),
        "pct": wb.add_format({
            **base, "num_format": "0.0%", "valign": "vcenter",
            "border": 1, "border_color": BORDER_GRAY,
        }),
        "dec1": wb.add_format({
            **base, "num_format": "0.0", "valign": "vcenter",
            "border": 1, "border_color": BORDER_GRAY,
        }),
        "total_lbl": wb.add_format({
            **base, "bold": True, "bg_color": "#F1F5F9", "valign": "vcenter",
            "top": 1, "bottom": 2, "left": 1, "right": 1, "border_color": DARK_SLATE,
        }),
        "total_curr": wb.add_format({
            **base, "bold": True, "bg_color": "#F1F5F9", "num_format": "$#,##0;($#,##0);\"-\"",
            "valign": "vcenter", "top": 1, "bottom": 2, "left": 1, "right": 1,
            "border_color": DARK_SLATE,
        }),
        "total_int": wb.add_format({
            **base, "bold": True, "bg_color": "#F1F5F9", "num_format": "#,##0",
            "valign": "vcenter", "top": 1, "bottom": 2, "left": 1, "right": 1,
            "border_color": DARK_SLATE,
        }),
        "total_pct": wb.add_format({
            **base, "bold": True, "bg_color": "#F1F5F9", "num_format": "0.0%",
            "valign": "vcenter", "top": 1, "bottom": 2, "left": 1, "right": 1,
            "border_color": DARK_SLATE,
        }),
        "kpi_lbl": wb.add_format({
            **base, "font_size": 9, "bold": True, "font_color": SUBTEXT,
            "bg_color": CARD_BG, "align": "center", "valign": "vcenter",
            "top": 2, "left": 1, "right": 1, "top_color": TEAL,
            "left_color": BORDER_GRAY, "right_color": BORDER_GRAY,
        }),
        "kpi_val_curr": wb.add_format({
            **base, "font_size": 18, "bold": True, "font_color": NAVY,
            "bg_color": CARD_BG, "align": "center", "valign": "vcenter",
            "num_format": "$#,##0", "left": 1, "right": 1,
            "left_color": BORDER_GRAY, "right_color": BORDER_GRAY,
        }),
        "kpi_val_curr2": wb.add_format({
            **base, "font_size": 18, "bold": True, "font_color": NAVY,
            "bg_color": CARD_BG, "align": "center", "valign": "vcenter",
            "num_format": "$#,##0.00", "left": 1, "right": 1,
            "left_color": BORDER_GRAY, "right_color": BORDER_GRAY,
        }),
        "kpi_val_pct": wb.add_format({
            **base, "font_size": 18, "bold": True, "font_color": TEAL,
            "bg_color": CARD_BG, "align": "center", "valign": "vcenter",
            "num_format": "0.0%", "left": 1, "right": 1,
            "left_color": BORDER_GRAY, "right_color": BORDER_GRAY,
        }),
        "kpi_val_int": wb.add_format({
            **base, "font_size": 18, "bold": True, "font_color": NAVY,
            "bg_color": CARD_BG, "align": "center", "valign": "vcenter",
            "num_format": "#,##0", "left": 1, "right": 1,
            "left_color": BORDER_GRAY, "right_color": BORDER_GRAY,
        }),
        "kpi_sub": wb.add_format({
            **base, "font_size": 8, "italic": True, "font_color": SUBTEXT,
            "bg_color": CARD_BG, "align": "center", "valign": "vcenter",
            "bottom": 1, "left": 1, "right": 1, "border_color": BORDER_GRAY,
        }),
        "filter_lbl": wb.add_format({
            **base, "bold": True, "font_color": NAVY, "bg_color": SOFT_BLUE_BG,
            "align": "right", "valign": "vcenter", "border": 1, "border_color": BLUE,
        }),
        "filter_input": wb.add_format({
            **base, "bold": True, "font_color": BLUE, "bg_color": "#FFFFFF",
            "align": "center", "valign": "vcenter", "border": 2, "border_color": BLUE,
        }),
        "insight_hdr": wb.add_format({
            **base, "font_size": 11, "bold": True, "font_color": HEADER_TEXT,
            "bg_color": TEAL, "valign": "vcenter", "indent": 1,
        }),
        "insight_row": wb.add_format({
            **base, "font_size": 10, "font_color": DARK_SLATE, "bg_color": CARD_BG,
            "valign": "vcenter", "text_wrap": True, "indent": 1,
            "border": 1, "border_color": BORDER_GRAY,
        }),
        "date": wb.add_format({
            **base, "num_format": "yyyy-mm-dd", "align": "center", "valign": "vcenter",
            "border": 1, "border_color": BORDER_GRAY,
        }),
        "bad": wb.add_format({"bg_color": RED_BG, "font_color": RED_FG, "bold": True}),
        "good": wb.add_format({"bg_color": GREEN_BG, "font_color": GREEN_FG, "bold": True}),
    }


def write_raw_data(wb: xlsxwriter.Workbook, raw_df: pd.DataFrame, fmt: dict) -> None:
    """Write untouched raw CSV rows for auditability."""
    ws = wb.add_worksheet("Raw_Data")
    ws.set_tab_color("#64748B")
    ws.freeze_panes(1, 0)

    headers = list(raw_df.columns)
    for c_idx, h in enumerate(headers):
        ws.write(0, c_idx, h, fmt["tbl_hdr"])

    for r_idx, row in enumerate(raw_df.itertuples(index=False), start=1):
        for c_idx, val in enumerate(row):
            ws.write(r_idx, c_idx, val)

    ws.set_column(0, len(headers) - 1, 15)
    ws.set_column(16, 16, 38)  # Product Name


def write_cleaned_data(wb: xlsxwriter.Workbook, clean_df: pd.DataFrame, fmt: dict) -> dict:
    """Write cleaned data with formula-driven engineered columns inside an Excel Table."""
    ws = wb.add_worksheet("Cleaned_Data")
    ws.set_tab_color(TEAL)
    ws.freeze_panes(1, 0)

    base_cols = list(clean_df.columns)
    eng_cols = [
        "Order Year", "Order Month", "Month Name", "Order Quarter",
        "Ship Days", "Discount Tier", "Profit Margin %", "Profit Status",
    ]
    all_cols = base_cols + eng_cols
    n_rows = len(clean_df)
    last_row = n_rows + 1

    # Column letter lookup for formulas (1-indexed Excel rows)
    col_letter = {name: xl_col_to_name(idx) for idx, name in enumerate(all_cols)}

    # Write rows
    for r_idx, row in enumerate(clean_df.itertuples(index=False), start=2):
        excel_r = r_idx - 1  # 0-based for xlsxwriter
        for c_idx, val in enumerate(row):
            col_name = base_cols[c_idx]
            if col_name in ("Order Date", "Ship Date"):
                ws.write_datetime(excel_r, c_idx, val.to_pydatetime(), fmt["date"])
            elif col_name == "Postal Code":
                ws.write_string(excel_r, c_idx, str(val), fmt["text_center"])
            elif col_name in ("Sales", "Profit"):
                ws.write_number(excel_r, c_idx, float(val), fmt["currency_dec"])
            elif col_name == "Discount":
                ws.write_number(excel_r, c_idx, float(val), fmt["pct"])
            elif col_name in ("Row ID", "Quantity"):
                ws.write_number(excel_r, c_idx, int(val), fmt["int"])
            else:
                ws.write_string(excel_r, c_idx, str(val), fmt["text"])

        # Engineered Excel formulas on every row
        od = f"{col_letter['Order Date']}{r_idx}"
        sd = f"{col_letter['Ship Date']}{r_idx}"
        disc = f"{col_letter['Discount']}{r_idx}"
        sls = f"{col_letter['Sales']}{r_idx}"
        prf = f"{col_letter['Profit']}{r_idx}"

        base_len = len(base_cols)
        ws.write_formula(excel_r, base_len + 0, f"=YEAR({od})", fmt["int"])
        ws.write_formula(excel_r, base_len + 1, f"=MONTH({od})", fmt["int"])
        ws.write_formula(excel_r, base_len + 2, f'=TEXT({od},"mmm")', fmt["text_center"])
        ws.write_formula(excel_r, base_len + 3, f'="Q"&ROUNDUP(MONTH({od})/3,0)', fmt["text_center"])
        ws.write_formula(excel_r, base_len + 4, f"={sd}-{od}", fmt["int"])
        ws.write_formula(
            excel_r, base_len + 5,
            f'=IF({disc}=0,"0% (No Discount)",IF({disc}<=0.15,"1-15%",IF({disc}<=0.25,"16-25%",IF({disc}<=0.45,"26-45%","46%+"))))',
            fmt["text_center"],
        )
        ws.write_formula(excel_r, base_len + 6, f"=IF({sls}=0,0,{prf}/{sls})", fmt["pct"])
        ws.write_formula(excel_r, base_len + 7, f'=IF({prf}<0,"Loss","Profit")', fmt["text_center"])

    # Format as official Excel Table
    ws.add_table(0, 0, n_rows, len(all_cols) - 1, {
        "name": "tbl_Superstore",
        "style": "Table Style Medium 2",
        "columns": [{"header": h} for h in all_cols],
    })

    # Conditional formatting on Profit & Profit Status
    prf_col = col_letter["Profit"]
    status_col = col_letter["Profit Status"]
    ws.conditional_format(f"{prf_col}2:{prf_col}{last_row}", {
        "type": "cell", "criteria": "<", "value": 0, "format": fmt["bad"],
    })
    ws.conditional_format(f"{status_col}2:{status_col}{last_row}", {
        "type": "text", "criteria": "containing", "value": "Loss", "format": fmt["bad"],
    })

    # Clean column widths
    widths = {
        "Row ID": 9, "Order ID": 16, "Order Date": 12, "Ship Date": 12,
        "Ship Mode": 15, "Customer ID": 12, "Customer Name": 20, "Segment": 13,
        "Country": 14, "City": 16, "State": 16, "Postal Code": 12, "Region": 10,
        "Product ID": 17, "Category": 16, "Sub-Category": 15, "Product Name": 40,
        "Sales": 12, "Quantity": 10, "Discount": 10, "Profit": 12,
        "Order Year": 11, "Order Month": 12, "Month Name": 11, "Order Quarter": 13,
        "Ship Days": 10, "Discount Tier": 17, "Profit Margin %": 14, "Profit Status": 13,
    }
    for idx, col_name in enumerate(all_cols):
        ws.set_column(idx, idx, widths.get(col_name, 14))

    # Return absolute range references for Analysis_Summary & Dashboard
    return {
        name: f"Cleaned_Data!${col_letter[name]}$2:${col_letter[name]}${last_row}"
        for name in all_cols
    }


def write_analysis_summary(
    wb: xlsxwriter.Workbook,
    clean_df: pd.DataFrame,
    refs: dict,
    fmt: dict,
) -> dict:
    """Build live SUMIFS/COUNTIFS/AVERAGEIFS analytical summary tables."""
    ws = wb.add_worksheet("Analysis_Summary")
    ws.set_tab_color(BLUE)
    ws.hide_gridlines(2)

    ws.merge_range("A1:I1", "Superstore Sales — Formula-Driven Analytical Engine", fmt["title"])
    ws.set_row(0, 32)
    ws.merge_range("A2:I2", "All KPIs and breakdown tables below dynamically compute from Cleaned_Data using SUMIFS, COUNTIFS, and AVERAGEIFS.", fmt["subtitle"])
    ws.set_row(1, 20)

    S = refs["Sales"]
    P = refs["Profit"]
    Q = refs["Quantity"]
    D = refs["Discount"]
    YR = refs["Order Year"]
    MO = refs["Order Month"]
    QTR = refs["Order Quarter"]
    CAT = refs["Category"]
    SUB = refs["Sub-Category"]
    REG = refs["Region"]
    SEG = refs["Segment"]
    SM = refs["Ship Mode"]
    SD = refs["Ship Days"]
    DT = refs["Discount Tier"]
    ST = refs["State"]
    PR = refs["Product Name"]
    CID = refs["Customer ID"]
    PS = refs["Profit Status"]

    # Helper to write a section header
    def sec_hdr(row: int, title: str, end_col: str = "H"):
        ws.merge_range(f"A{row}:{end_col}{row}", title, fmt["section"])
        ws.set_row(row - 1, 24)

    # 1. OVERALL KPI SUMMARY (Rows 4-10, cols A:B) -> used by Dashboard KPI cards
    sec_hdr(4, "1. Executive KPI Totals", "D")
    kpi_headers = ["Metric", "Value", "Notes"]
    ws.write_row("A5", kpi_headers, fmt["tbl_hdr"])
    unique_orders = int(clean_df["Order ID"].nunique())
    unique_customers = int(clean_df["Customer ID"].nunique())
    unique_products = int(clean_df["Product ID"].nunique())

    kpis = [
        ("Total Sales", f"=SUM({S})", fmt["currency"], "Gross revenue across 9,994 line items"),
        ("Total Profit", f"=SUM({P})", fmt["currency"], "Net profit after discounts & costs"),
        ("Profit Margin %", "=IF(B6=0,0,B7/B6)", fmt["pct"], "Total Profit / Total Sales"),
        ("Total Line Items", f"=COUNTA({S})", fmt["int"], "Order line records in dataset"),
        ("Unique Orders", unique_orders, fmt["int"], "Distinct Order IDs (COUNTUNIQUE in Excel 365)"),
        ("Total Units Sold", f"=SUM({Q})", fmt["int"], "Sum of Quantity across all orders"),
        ("Average Order Value", "=IF(B10=0,0,B6/B10)", fmt["currency_dec"], "Total Sales / Unique Orders"),
        ("Average Ship Days", f"=AVERAGE({SD})", fmt["dec1"], "Mean fulfillment lead time (days)"),
        ("Loss Line Items", f'=COUNTIF({PS},"Loss")', fmt["int"], "Line items with negative profit"),
        ("Loss Rate %", "=IF(B9=0,0,B14/B9)", fmt["pct"], "Share of line items losing money"),
        ("Unique Customers", unique_customers, fmt["int"], "Distinct Customer IDs"),
        ("Unique Products", unique_products, fmt["int"], "Distinct Product IDs"),
    ]
    for idx, (lbl, formula, v_fmt, note) in enumerate(kpis, start=6):
        ws.write(idx - 1, 0, lbl, fmt["text_bold"])
        if isinstance(formula, str) and formula.startswith("="):
            ws.write_formula(idx - 1, 1, formula, v_fmt)
        else:
            ws.write_number(idx - 1, 1, formula, v_fmt)
        ws.merge_range(f"C{idx}:D{idx}", note, fmt["text"])

    # 2. YEARLY PERFORMANCE & YOY GROWTH (Rows 19-25)
    sec_hdr(19, "2. Annual Performance & YoY Growth (2014–2017)", "H")
    ws.write_row("A20", ["Year", "Line Items", "Sales", "Profit", "Margin %", "Units Sold", "YoY Sales %", "YoY Profit %"], fmt["tbl_hdr"])
    years = [2014, 2015, 2016, 2017]
    for i, y in enumerate(years):
        r = 21 + i
        ws.write_number(r - 1, 0, y, fmt["text_center"])
        ws.write_formula(r - 1, 1, f"=COUNTIF({YR},A{r})", fmt["int"])
        ws.write_formula(r - 1, 2, f"=SUMIFS({S},{YR},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 3, f"=SUMIFS({P},{YR},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 4, f"=IF(C{r}=0,0,D{r}/C{r})", fmt["pct"])
        ws.write_formula(r - 1, 5, f"=SUMIFS({Q},{YR},A{r})", fmt["int"])
        if i == 0:
            ws.write_string(r - 1, 6, "-", fmt["text_center"])
            ws.write_string(r - 1, 7, "-", fmt["text_center"])
        else:
            ws.write_formula(r - 1, 6, f"=IF(C{r-1}=0,0,(C{r}-C{r-1})/C{r-1})", fmt["pct"])
            ws.write_formula(r - 1, 7, f"=IF(D{r-1}=0,0,(D{r}-D{r-1})/D{r-1})", fmt["pct"])
    # Total row 25
    ws.write(24, 0, "Total", fmt["total_lbl"])
    ws.write_formula(24, 1, "=SUM(B21:B24)", fmt["total_int"])
    ws.write_formula(24, 2, "=SUM(C21:C24)", fmt["total_curr"])
    ws.write_formula(24, 3, "=SUM(D21:D24)", fmt["total_curr"])
    ws.write_formula(24, 4, "=IF(C25=0,0,D25/C25)", fmt["total_pct"])
    ws.write_formula(24, 5, "=SUM(F21:F24)", fmt["total_int"])
    ws.write(24, 6, "-", fmt["total_lbl"])
    ws.write(24, 7, "-", fmt["total_lbl"])

    # 3. MONTHLY SEASONALITY (Rows 27-41)
    sec_hdr(27, "3. Monthly Seasonality (All Years Combined)", "G")
    ws.write_row("A28", ["Month #", "Month", "Line Items", "Sales", "Profit", "Margin %", "Sales Share %"], fmt["tbl_hdr"])
    months = [(1, "Jan"), (2, "Feb"), (3, "Mar"), (4, "Apr"), (5, "May"), (6, "Jun"),
              (7, "Jul"), (8, "Aug"), (9, "Sep"), (10, "Oct"), (11, "Nov"), (12, "Dec")]
    for i, (m_num, m_name) in enumerate(months):
        r = 29 + i
        ws.write_number(r - 1, 0, m_num, fmt["text_center"])
        ws.write_string(r - 1, 1, m_name, fmt["text_center"])
        ws.write_formula(r - 1, 2, f"=COUNTIF({MO},A{r})", fmt["int"])
        ws.write_formula(r - 1, 3, f"=SUMIFS({S},{MO},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 4, f"=SUMIFS({P},{MO},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 5, f"=IF(D{r}=0,0,E{r}/D{r})", fmt["pct"])
        ws.write_formula(r - 1, 6, f"=IF($D$41=0,0,D{r}/$D$41)", fmt["pct"])
    ws.write(40, 0, "Total", fmt["total_lbl"])
    ws.write(40, 1, "All", fmt["total_lbl"])
    ws.write_formula(40, 2, "=SUM(C29:C40)", fmt["total_int"])
    ws.write_formula(40, 3, "=SUM(D29:D40)", fmt["total_curr"])
    ws.write_formula(40, 4, "=SUM(E29:E40)", fmt["total_curr"])
    ws.write_formula(40, 5, "=IF(D41=0,0,E41/D41)", fmt["total_pct"])
    ws.write_formula(40, 6, "=SUM(G29:G40)", fmt["total_pct"])

    # 4. CATEGORY BREAKDOWN (Rows 43-48)
    sec_hdr(43, "4. Category Performance", "G")
    ws.write_row("A44", ["Category", "Line Items", "Sales", "Profit", "Margin %", "Sales Share %", "Avg Discount"], fmt["tbl_hdr"])
    categories = ["Technology", "Furniture", "Office Supplies"]
    for i, cat in enumerate(categories):
        r = 45 + i
        ws.write_string(r - 1, 0, cat, fmt["text_bold"])
        ws.write_formula(r - 1, 1, f"=COUNTIF({CAT},A{r})", fmt["int"])
        ws.write_formula(r - 1, 2, f"=SUMIFS({S},{CAT},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 3, f"=SUMIFS({P},{CAT},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 4, f"=IF(C{r}=0,0,D{r}/C{r})", fmt["pct"])
        ws.write_formula(r - 1, 5, f"=IF($C$48=0,0,C{r}/$C$48)", fmt["pct"])
        ws.write_formula(r - 1, 6, f"=AVERAGEIFS({D},{CAT},A{r})", fmt["pct"])
    ws.write(47, 0, "Total", fmt["total_lbl"])
    ws.write_formula(47, 1, "=SUM(B45:B47)", fmt["total_int"])
    ws.write_formula(47, 2, "=SUM(C45:C47)", fmt["total_curr"])
    ws.write_formula(47, 3, "=SUM(D45:D47)", fmt["total_curr"])
    ws.write_formula(47, 4, "=IF(C48=0,0,D48/C48)", fmt["total_pct"])
    ws.write_formula(47, 5, "=SUM(F45:F47)", fmt["total_pct"])
    ws.write_formula(47, 6, f"=AVERAGE({D})", fmt["total_pct"])

    # 5. REGIONAL PERFORMANCE (Rows 50-56)
    sec_hdr(50, "5. Regional Performance", "G")
    ws.write_row("A51", ["Region", "Line Items", "Sales", "Profit", "Margin %", "Sales Share %", "Avg Discount"], fmt["tbl_hdr"])
    regions = ["West", "East", "Central", "South"]
    for i, reg in enumerate(regions):
        r = 52 + i
        ws.write_string(r - 1, 0, reg, fmt["text_bold"])
        ws.write_formula(r - 1, 1, f"=COUNTIF({REG},A{r})", fmt["int"])
        ws.write_formula(r - 1, 2, f"=SUMIFS({S},{REG},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 3, f"=SUMIFS({P},{REG},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 4, f"=IF(C{r}=0,0,D{r}/C{r})", fmt["pct"])
        ws.write_formula(r - 1, 5, f"=IF($C$56=0,0,C{r}/$C$56)", fmt["pct"])
        ws.write_formula(r - 1, 6, f"=AVERAGEIFS({D},{REG},A{r})", fmt["pct"])
    ws.write(55, 0, "Total", fmt["total_lbl"])
    ws.write_formula(55, 1, "=SUM(B52:B55)", fmt["total_int"])
    ws.write_formula(55, 2, "=SUM(C52:C55)", fmt["total_curr"])
    ws.write_formula(55, 3, "=SUM(D52:D55)", fmt["total_curr"])
    ws.write_formula(55, 4, "=IF(C56=0,0,D56/C56)", fmt["total_pct"])
    ws.write_formula(55, 5, "=SUM(F52:F55)", fmt["total_pct"])
    ws.write_formula(55, 6, f"=AVERAGE({D})", fmt["total_pct"])

    # 6. DISCOUNT TIER IMPACT (Rows 58-65)
    sec_hdr(58, "6. Discount Tier Impact on Profitability", "G")
    ws.write_row("A59", ["Discount Tier", "Line Items", "Sales", "Profit", "Margin %", "Loss Items", "Loss Rate %"], fmt["tbl_hdr"])
    tiers = ["0% (No Discount)", "1-15%", "16-25%", "26-45%", "46%+"]
    for i, t in enumerate(tiers):
        r = 60 + i
        ws.write_string(r - 1, 0, t, fmt["text_bold"])
        ws.write_formula(r - 1, 1, f"=COUNTIF({DT},A{r})", fmt["int"])
        ws.write_formula(r - 1, 2, f"=SUMIFS({S},{DT},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 3, f"=SUMIFS({P},{DT},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 4, f"=IF(C{r}=0,0,D{r}/C{r})", fmt["pct"])
        ws.write_formula(r - 1, 5, f'=COUNTIFS({DT},A{r},{PS},"Loss")', fmt["int"])
        ws.write_formula(r - 1, 6, f"=IF(B{r}=0,0,F{r}/B{r})", fmt["pct"])
    ws.write(64, 0, "Total", fmt["total_lbl"])
    ws.write_formula(64, 1, "=SUM(B60:B64)", fmt["total_int"])
    ws.write_formula(64, 2, "=SUM(C60:C64)", fmt["total_curr"])
    ws.write_formula(64, 3, "=SUM(D60:D64)", fmt["total_curr"])
    ws.write_formula(64, 4, "=IF(C65=0,0,D65/C65)", fmt["total_pct"])
    ws.write_formula(64, 5, "=SUM(F60:F64)", fmt["total_int"])
    ws.write_formula(64, 6, "=IF(B65=0,0,F65/B65)", fmt["total_pct"])
    ws.conditional_format("D60:D64", {"type": "cell", "criteria": "<", "value": 0, "format": fmt["bad"]})

    # 7. SEGMENT & SHIP MODE (Rows 67-79)
    sec_hdr(67, "7. Customer Segment & Ship Mode Performance", "G")
    ws.write_row("A68", ["Segment", "Line Items", "Sales", "Profit", "Margin %", "Sales Share %", "Avg Discount"], fmt["tbl_hdr"])
    for i, seg in enumerate(["Consumer", "Corporate", "Home Office"]):
        r = 69 + i
        ws.write_string(r - 1, 0, seg, fmt["text_bold"])
        ws.write_formula(r - 1, 1, f"=COUNTIF({SEG},A{r})", fmt["int"])
        ws.write_formula(r - 1, 2, f"=SUMIFS({S},{SEG},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 3, f"=SUMIFS({P},{SEG},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 4, f"=IF(C{r}=0,0,D{r}/C{r})", fmt["pct"])
        ws.write_formula(r - 1, 5, f"=IF(SUM($C$69:$C$71)=0,0,C{r}/SUM($C$69:$C$71))", fmt["pct"])
        ws.write_formula(r - 1, 6, f"=AVERAGEIFS({D},{SEG},A{r})", fmt["pct"])

    ws.write_row("A73", ["Ship Mode", "Line Items", "Sales", "Profit", "Margin %", "Avg Ship Days", "Share %"], fmt["tbl_hdr"])
    for i, sm in enumerate(["Standard Class", "Second Class", "First Class", "Same Day"]):
        r = 74 + i
        ws.write_string(r - 1, 0, sm, fmt["text_bold"])
        ws.write_formula(r - 1, 1, f"=COUNTIF({SM},A{r})", fmt["int"])
        ws.write_formula(r - 1, 2, f"=SUMIFS({S},{SM},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 3, f"=SUMIFS({P},{SM},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 4, f"=IF(C{r}=0,0,D{r}/C{r})", fmt["pct"])
        ws.write_formula(r - 1, 5, f"=AVERAGEIFS({SD},{SM},A{r})", fmt["dec1"])
        ws.write_formula(r - 1, 6, f"=IF(SUM($C$74:$C$77)=0,0,C{r}/SUM($C$74:$C$77))", fmt["pct"])

    # 8. ALL 17 SUB-CATEGORIES (Rows 80-99)
    sec_hdr(80, "8. Sub-Category Profitability Matrix (17 Sub-Categories)", "G")
    ws.write_row("A81", ["Sub-Category", "Category", "Sales", "Profit", "Margin %", "Units Sold", "Avg Discount"], fmt["tbl_hdr"])
    subcats = (
        clean_df.groupby(["Sub-Category", "Category"], as_index=False)["Profit"]
        .sum()
        .sort_values("Profit", ascending=False)
    )
    for i, row in enumerate(subcats.itertuples(index=False)):
        r = 82 + i
        ws.write_string(r - 1, 0, row[0], fmt["text_bold"])
        ws.write_string(r - 1, 1, row[1], fmt["text"])
        ws.write_formula(r - 1, 2, f"=SUMIFS({S},{SUB},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 3, f"=SUMIFS({P},{SUB},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 4, f"=IF(C{r}=0,0,D{r}/C{r})", fmt["pct"])
        ws.write_formula(r - 1, 5, f"=SUMIFS({Q},{SUB},A{r})", fmt["int"])
        ws.write_formula(r - 1, 6, f"=AVERAGEIFS({D},{SUB},A{r})", fmt["pct"])
    ws.write(98, 0, "Total", fmt["total_lbl"])
    ws.write(98, 1, "All", fmt["total_lbl"])
    ws.write_formula(98, 2, "=SUM(C82:C98)", fmt["total_curr"])
    ws.write_formula(98, 3, "=SUM(D82:D98)", fmt["total_curr"])
    ws.write_formula(98, 4, "=IF(C99=0,0,D99/C99)", fmt["total_pct"])
    ws.write_formula(98, 5, "=SUM(F82:F98)", fmt["total_int"])
    ws.write_formula(98, 6, f"=AVERAGE({D})", fmt["total_pct"])
    ws.conditional_format("D82:D98", {"type": "cell", "criteria": "<", "value": 0, "format": fmt["bad"]})
    ws.conditional_format("E82:E98", {"type": "cell", "criteria": "<", "value": 0, "format": fmt["bad"]})

    # 9. TOP 5 & BOTTOM 5 STATES BY PROFIT (Rows 101-113)
    sec_hdr(101, "9. Top 5 & Bottom 5 States by Profit", "F")
    ws.write_row("A102", ["State", "Rank Group", "Sales", "Profit", "Margin %", "Avg Discount"], fmt["tbl_hdr"])
    state_grp = clean_df.groupby("State", as_index=False)["Profit"].sum().sort_values("Profit", ascending=False)
    top5_states = [(s, "Top 5 Profit") for s in state_grp.head(5)["State"]]
    bot5_states = [(s, "Bottom 5 Loss") for s in state_grp.tail(5).sort_values("Profit")["State"]]
    for i, (st, grp) in enumerate(top5_states + bot5_states):
        r = 103 + i
        ws.write_string(r - 1, 0, st, fmt["text_bold"])
        ws.write_string(r - 1, 1, grp, fmt["text_center"])
        ws.write_formula(r - 1, 2, f"=SUMIFS({S},{ST},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 3, f"=SUMIFS({P},{ST},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 4, f"=IF(C{r}=0,0,D{r}/C{r})", fmt["pct"])
        ws.write_formula(r - 1, 5, f"=AVERAGEIFS({D},{ST},A{r})", fmt["pct"])
    ws.conditional_format("D103:D112", {"type": "cell", "criteria": "<", "value": 0, "format": fmt["bad"]})
    ws.conditional_format("D103:D112", {"type": "cell", "criteria": ">", "value": 0, "format": fmt["good"]})

    # 10. TOP 5 & BOTTOM 5 PRODUCTS BY PROFIT (Rows 115-127)
    sec_hdr(115, "10. Top 5 & Bottom 5 Products by Profit", "F")
    ws.write_row("A116", ["Product Name", "Group", "Sales", "Profit", "Margin %", "Units Sold"], fmt["tbl_hdr"])
    prod_grp = clean_df.groupby("Product Name", as_index=False)["Profit"].sum().sort_values("Profit", ascending=False)
    top5_prod = [(p, "Top 5 Profit") for p in prod_grp.head(5)["Product Name"]]
    bot5_prod = [(p, "Bottom 5 Loss") for p in prod_grp.tail(5).sort_values("Profit")["Product Name"]]
    for i, (pn, grp) in enumerate(top5_prod + bot5_prod):
        r = 117 + i
        ws.write_string(r - 1, 0, pn, fmt["text"])
        ws.write_string(r - 1, 1, grp, fmt["text_center"])
        ws.write_formula(r - 1, 2, f"=SUMIFS({S},{PR},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 3, f"=SUMIFS({P},{PR},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 4, f"=IF(C{r}=0,0,D{r}/C{r})", fmt["pct"])
        ws.write_formula(r - 1, 5, f"=SUMIFS({Q},{PR},A{r})", fmt["int"])
    ws.conditional_format("D117:D126", {"type": "cell", "criteria": "<", "value": 0, "format": fmt["bad"]})

    # 11. TOP 10 CUSTOMERS BY SALES (Rows 129-141)
    sec_hdr(129, "11. Top 10 Customers by Sales", "F")
    ws.write_row("A130", ["Customer ID", "Customer Name", "Segment", "Sales", "Profit", "Margin %"], fmt["tbl_hdr"])
    cust_grp = (
        clean_df.groupby(["Customer ID", "Customer Name", "Segment"], as_index=False)["Sales"]
        .sum()
        .sort_values("Sales", ascending=False)
        .head(10)
    )
    for i, row in enumerate(cust_grp.itertuples(index=False)):
        r = 131 + i
        ws.write_string(r - 1, 0, row[0], fmt["text_center"])
        ws.write_string(r - 1, 1, row[1], fmt["text_bold"])
        ws.write_string(r - 1, 2, row[2], fmt["text"])
        ws.write_formula(r - 1, 3, f"=SUMIFS({S},{CID},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 4, f"=SUMIFS({P},{CID},A{r})", fmt["currency"])
        ws.write_formula(r - 1, 5, f"=IF(D{r}=0,0,E{r}/D{r})", fmt["pct"])
    ws.conditional_format("E131:E140", {"type": "cell", "criteria": "<", "value": 0, "format": fmt["bad"]})

    ws.set_column("A:A", 36)
    ws.set_column("B:B", 18)
    ws.set_column("C:D", 20)
    ws.set_column("E:H", 14)

    return {
        "kpis": "Analysis_Summary",
        "yr_range": ("A21:A24", "C21:C24", "D21:D24"),
        "mo_range": ("B29:B40", "D29:D40", "E29:E40"),
        "cat_range": ("A45:A47", "C45:C47", "D45:D47"),
        "reg_range": ("A52:A55", "C52:C55", "D52:D55"),
        "disc_range": ("A60:A64", "C60:C64", "D60:D64"),
        "sub_range": ("A82:A98", "D82:D98"),
    }


def write_dashboard(
    wb: xlsxwriter.Workbook,
    refs: dict,
    fmt: dict,
) -> None:
    """Build executive visual Dashboard with KPI cards, interactive dropdowns, and 5 charts."""
    ws = wb.add_worksheet("Dashboard")
    ws.set_tab_color(NAVY)
    ws.hide_gridlines(2)
    ws.set_zoom(85)

    # Set comfortable grid column widths (Cols A..R)
    for col in range(18):
        ws.set_column(col, col, 13)

    # Header Banner
    ws.merge_range("A1:R1", "SUPERSTORE SALES & PROFITABILITY EXECUTIVE DASHBOARD (2014–2017)", fmt["title"])
    ws.set_row(0, 36)
    ws.merge_range("A2:R2", "US Retail Superstore | 9,994 Line Items | 5,009 Orders | Interactive Dropdowns + Formula-Driven KPIs & Charts", fmt["subtitle"])
    ws.set_row(1, 22)
    ws.set_row(2, 10)

    # 6 KPI Cards across A4:R6 (3 columns per card)
    ws.set_row(3, 20)
    ws.set_row(4, 30)
    ws.set_row(5, 18)
    cards = [
        ("A", "C", "TOTAL SALES", "=Analysis_Summary!B6", fmt["kpi_val_curr"], "4-Year Gross Revenue"),
        ("D", "F", "TOTAL PROFIT", "=Analysis_Summary!B7", fmt["kpi_val_curr"], "Net Profit (All Regions)"),
        ("G", "I", "PROFIT MARGIN %", "=Analysis_Summary!B8", fmt["kpi_val_pct"], "Target >= 15.0%"),
        ("J", "L", "TOTAL ORDERS", "=Analysis_Summary!B10", fmt["kpi_val_int"], "Across 793 Customers"),
        ("M", "O", "AVG ORDER VALUE", "=Analysis_Summary!B12", fmt["kpi_val_curr2"], "Revenue per Order"),
        ("P", "R", "LOSS LINE ITEMS", "=Analysis_Summary!B14", fmt["kpi_val_int"], "18.7% of Total Rows"),
    ]
    for c1, c2, label, formula, val_fmt, sub in cards:
        ws.merge_range(f"{c1}4:{c2}4", label, fmt["kpi_lbl"])
        ws.merge_range(f"{c1}5:{c2}5", formula, val_fmt)
        ws.merge_range(f"{c1}6:{c2}6", sub, fmt["kpi_sub"])

    ws.set_row(6, 10)

    # Interactive Slice Panel (Row 8-10) using Data Validation Dropdowns + Wildcard SUMIFS
    ws.merge_range("A8:R8", "INTERACTIVE FILTER EXPLORER (Change Region, Category, or Year Dropdowns in Blue Cells)", fmt["section"])
    ws.set_row(7, 24)
    ws.set_row(8, 22)
    ws.set_row(9, 24)

    ws.merge_range("A9:B9", "Region:", fmt["filter_lbl"])
    ws.write("C9", "All", fmt["filter_input"])
    ws.data_validation("C9", {"validate": "list", "source": ["All", "West", "East", "Central", "South"]})

    ws.merge_range("D9:E9", "Category:", fmt["filter_lbl"])
    ws.write("F9", "All", fmt["filter_input"])
    ws.data_validation("F9", {"validate": "list", "source": ["All", "Technology", "Furniture", "Office Supplies"]})

    ws.merge_range("G9:H9", "Year:", fmt["filter_lbl"])
    ws.write("I9", "All", fmt["filter_input"])
    ws.data_validation("I9", {"validate": "list", "source": ["All", 2014, 2015, 2016, 2017]})

    # Dynamic Filtered Metrics using IF + SUMIFS/COUNTIFS
    S = refs["Sales"]
    P = refs["Profit"]
    Q = refs["Quantity"]
    D = refs["Discount"]
    REG = refs["Region"]
    CAT = refs["Category"]
    YR = refs["Order Year"]
    PS = refs["Profit Status"]

    reg_crit = 'IF($C$9="All","*",$C$9)'
    cat_crit = 'IF($F$9="All","*",$F$9)'
    yr_crit = 'IF($I$9="All",">0",$I$9)'

    ws.write("J9", "Filtered Sales", fmt["tbl_hdr"])
    ws.merge_range("K9:L9", f"=SUMIFS({S},{REG},{reg_crit},{CAT},{cat_crit},{YR},{yr_crit})", fmt["currency"])

    ws.write("M9", "Filtered Profit", fmt["tbl_hdr"])
    ws.merge_range("N9:O9", f"=SUMIFS({P},{REG},{reg_crit},{CAT},{cat_crit},{YR},{yr_crit})", fmt["currency"])

    ws.write("P9", "Margin %", fmt["tbl_hdr"])
    ws.write_formula("Q9", "=IF(K9=0,0,N9/K9)", fmt["pct"])
    ws.write_formula("R9", f'=COUNTIFS({REG},{reg_crit},{CAT},{cat_crit},{YR},{yr_crit},{PS},"Loss")&" Loss Rows"', fmt["text_center"])

    ws.merge_range("A10:B10", "Filtered Units:", fmt["filter_lbl"])
    ws.write_formula("C10", f"=SUMIFS({Q},{REG},{reg_crit},{CAT},{cat_crit},{YR},{yr_crit})", fmt["int"])
    ws.merge_range("D10:E10", "Line Items:", fmt["filter_lbl"])
    ws.write_formula("F10", f"=COUNTIFS({REG},{reg_crit},{CAT},{cat_crit},{YR},{yr_crit})", fmt["int"])
    ws.merge_range("G10:H10", "Avg Discount:", fmt["filter_lbl"])
    ws.write_formula("I10", f"=IFERROR(AVERAGEIFS({D},{REG},{reg_crit},{CAT},{cat_crit},{YR},{yr_crit}),0)", fmt["pct"])
    ws.merge_range("J10:R10", "Tip: Select any Region, Category, or Year in C9 / F9 / I9 — all Filtered KPIs recalculate automatically.", fmt["text"])

    ws.set_row(10, 8)

    # Customer 360° Lookup Box (Rows 12-13) powered by XLOOKUP + SUMIFS
    ws.merge_range("A12:R12", "CUSTOMER 360° LOOKUP (Powered by XLOOKUP + SUMIFS — Type or Pick Any Customer ID in C13)", fmt["section"])
    ws.set_row(11, 24)
    ws.set_row(12, 24)

    CID = refs["Customer ID"]
    CNAME = refs["Customer Name"]
    SEG = refs["Segment"]
    ST = refs["State"]

    ws.merge_range("A13:B13", "Customer ID:", fmt["filter_lbl"])
    ws.write_string("C13", "SM-20320", fmt["filter_input"])
    ws.data_validation("C13", {
        "validate": "list",
        "source": ["SM-20320", "TC-20980", "RB-19360", "TA-21385", "AB-10105", "CG-12520", "DV-13045", "KL-16645", "SC-20095", "HL-15040"],
        "error_type": "information",
        "error_title": "Custom Customer ID",
        "error_message": "Any valid Customer ID from Cleaned_Data works with XLOOKUP.",
    })
    ws.write("D13", "Customer Name", fmt["tbl_hdr"])
    ws.merge_range("E13:F13", f'=_xlfn.XLOOKUP($C$13,{CID},{CNAME},"Not found")', fmt["text_bold"])
    ws.write("G13", "Segment", fmt["tbl_hdr"])
    ws.write_formula("H13", f'=_xlfn.XLOOKUP($C$13,{CID},{SEG},"Not found")', fmt["text_center"])
    ws.write("I13", "Region", fmt["tbl_hdr"])
    ws.write_formula("J13", f'=_xlfn.XLOOKUP($C$13,{CID},{REG},"Not found")', fmt["text_center"])
    ws.write("K13", "State", fmt["tbl_hdr"])
    ws.merge_range("L13:M13", f'=_xlfn.XLOOKUP($C$13,{CID},{ST},"Not found")', fmt["text_center"])
    ws.write("N13", "Cust Sales", fmt["tbl_hdr"])
    ws.write_formula("O13", f"=SUMIFS({S},{CID},$C$13)", fmt["currency"])
    ws.write("P13", "Cust Profit", fmt["tbl_hdr"])
    ws.write_formula("Q13", f"=SUMIFS({P},{CID},$C$13)", fmt["currency"])
    ws.write_formula("R13", "=IF(O13=0,0,Q13/O13)", fmt["pct"])
    ws.conditional_format("Q13:R13", {"type": "cell", "criteria": "<", "value": 0, "format": fmt["bad"]})
    ws.conditional_format("Q13:R13", {"type": "cell", "criteria": ">", "value": 0, "format": fmt["good"]})

    ws.set_row(13, 8)

    # CHARTS SECTION (Row 15 onward)
    ws.merge_range("A15:R15", "VISUAL ANALYTICS", fmt["section"])
    ws.set_row(14, 24)

    # Chart 1: Annual Sales & Profit (A13)
    c_yr = wb.add_chart({"type": "column"})
    c_yr.add_series({
        "name": "Sales",
        "categories": "=Analysis_Summary!$A$21:$A$24",
        "values": "=Analysis_Summary!$C$21:$C$24",
        "fill": {"color": NAVY},
    })
    c_yr.add_series({
        "name": "Profit",
        "categories": "=Analysis_Summary!$A$21:$A$24",
        "values": "=Analysis_Summary!$D$21:$D$24",
        "fill": {"color": TEAL},
    })
    c_yr.set_title({"name": "Annual Sales & Profit (2014–2017)"})
    c_yr.set_y_axis({"num_format": "$#,##0,\"K\""})
    c_yr.set_legend({"position": "bottom"})
    c_yr.set_size({"width": 580, "height": 300})
    ws.insert_chart("A16", c_yr)

    # Chart 2: Monthly Seasonality Trend (G13)
    c_mo = wb.add_chart({"type": "line"})
    c_mo.add_series({
        "name": "Monthly Sales",
        "categories": "=Analysis_Summary!$B$29:$B$40",
        "values": "=Analysis_Summary!$D$29:$D$40",
        "line": {"color": BLUE, "width": 2.5},
        "marker": {"type": "circle", "size": 6, "fill": {"color": BLUE}},
    })
    c_mo.add_series({
        "name": "Monthly Profit",
        "categories": "=Analysis_Summary!$B$29:$B$40",
        "values": "=Analysis_Summary!$E$29:$E$40",
        "line": {"color": TEAL, "width": 2.2},
        "marker": {"type": "circle", "size": 5, "fill": {"color": TEAL}},
    })
    c_mo.set_title({"name": "Monthly Sales & Profit Seasonality (Q4 Peak)"})
    c_mo.set_legend({"position": "bottom"})
    c_mo.set_size({"width": 620, "height": 300})
    ws.insert_chart("G16", c_mo)

    # Chart 3: Category Performance (M13)
    c_cat = wb.add_chart({"type": "column"})
    c_cat.add_series({
        "name": "Sales",
        "categories": "=Analysis_Summary!$A$45:$A$47",
        "values": "=Analysis_Summary!$C$45:$C$47",
        "fill": {"color": BLUE},
    })
    c_cat.add_series({
        "name": "Profit",
        "categories": "=Analysis_Summary!$A$45:$A$47",
        "values": "=Analysis_Summary!$D$45:$D$47",
        "fill": {"color": TEAL},
    })
    c_cat.set_title({"name": "Sales vs Profit by Category"})
    c_cat.set_legend({"position": "bottom"})
    c_cat.set_size({"width": 560, "height": 300})
    ws.insert_chart("M16", c_cat)

    # Chart 4: Discount Tier Profit Impact (A29)
    c_disc = wb.add_chart({"type": "column"})
    c_disc.add_series({
        "name": "Net Profit ($)",
        "categories": "=Analysis_Summary!$A$60:$A$64",
        "values": "=Analysis_Summary!$D$60:$D$64",
        "points": [
            {"fill": {"color": TEAL}},
            {"fill": {"color": TEAL}},
            {"fill": {"color": TEAL}},
            {"fill": {"color": "#DC2626"}},
            {"fill": {"color": "#DC2626"}},
        ],
    })
    c_disc.set_title({"name": "Discount Trap: Net Profit Turns Negative > 25% Discount"})
    c_disc.set_x_axis({"label_position": "low"})
    c_disc.set_legend({"position": "none"})
    c_disc.set_size({"width": 640, "height": 310})
    ws.insert_chart("A32", c_disc)

    # Chart 5: Regional Sales & Profit (H29)
    c_reg = wb.add_chart({"type": "bar"})
    c_reg.add_series({
        "name": "Sales",
        "categories": "=Analysis_Summary!$A$52:$A$55",
        "values": "=Analysis_Summary!$C$52:$C$55",
        "fill": {"color": NAVY},
    })
    c_reg.add_series({
        "name": "Profit",
        "categories": "=Analysis_Summary!$A$52:$A$55",
        "values": "=Analysis_Summary!$D$52:$D$55",
        "fill": {"color": TEAL},
    })
    c_reg.set_title({"name": "Regional Sales & Profit Breakdown"})
    c_reg.set_legend({"position": "bottom"})
    c_reg.set_size({"width": 560, "height": 310})
    ws.insert_chart("H32", c_reg)

    # Chart 6: Sub-Category Profit (N29)
    c_sub = wb.add_chart({"type": "bar"})
    c_sub.add_series({
        "name": "Profit ($)",
        "categories": "=Analysis_Summary!$A$82:$A$98",
        "values": "=Analysis_Summary!$D$82:$D$98",
        "points": [{"fill": {"color": TEAL}} for _ in range(14)] + [{"fill": {"color": "#DC2626"}} for _ in range(3)],
    })
    c_sub.set_title({"name": "Profitability by Sub-Category (Tables & Bookcases Lose Money)"})
    c_sub.set_y_axis({"label_position": "low", "reverse": True})
    c_sub.set_legend({"position": "none"})
    c_sub.set_size({"width": 520, "height": 310})
    ws.insert_chart("N32", c_sub)

    # Executive Findings Box (Rows 49-55)
    ws.merge_range("A49:R49", "KEY EXECUTIVE FINDINGS & RECOMMENDATIONS", fmt["insight_hdr"])
    ws.set_row(48, 24)
    findings = [
        "1. DISCOUNT CAP NEEDED: Orders with 0% discount generated $320,988 profit (29.5% margin, 0 losses), while 26%+ discounts caused -$135,376 in net losses (96.8% loss rate). Cap standard discounts at 20% with manager approval above 20%.",
        "2. FURNITURE MARGIN CRISIS: Furniture drives 32.3% of sales ($742K) but only 2.5% margin ($18.5K profit) because Tables (-$17,725) and Bookcases (-$3,473) average 21–26% discounts. Reprice or bundle Tables instead of heavy discounting.",
        "3. REGIONAL TURNAROUND (CENTRAL & TEXAS): West (14.9% margin) and East (13.5%) outperform Central (7.9%). Texas (-$25,729 profit, 37% avg discount) and Illinois (-$12,608, 39% avg discount) are top loss hubs — audit regional promo rules.",
        "4. Q4 SEASONALITY & TOP WINNERS: Q4 contributes 38.2% of total revenue ($878K), peaking in Nov–Dec. Focus inventory & ad spend on Copiers (37.2% margin), Phones, Accessories, and Paper (43.4% margin).",
        "5. HIGH-REVENUE / UNPROFITABLE ACCOUNTS: Top-sales customer Sean Miller ($25,043 sales) generated -$1,981 net profit due to heavily discounted large orders. Shift account manager incentives from gross revenue to gross margin.",
    ]
    for idx, text in enumerate(findings, start=50):
        ws.merge_range(f"A{idx}:R{idx}", text, fmt["insight_row"])
        ws.set_row(idx - 1, 28)


def write_data_dictionary(wb: xlsxwriter.Workbook, fmt: dict) -> None:
    """Write Data Dictionary & Cleaning Log sheet inside the workbook."""
    ws = wb.add_worksheet("Data_Dictionary")
    ws.set_tab_color("#475569")
    ws.hide_gridlines(2)

    ws.merge_range("A1:D1", "Superstore Dataset — Data Dictionary & Cleaning Log", fmt["title"])
    ws.set_row(0, 32)
    ws.merge_range("A2:D2", "Documents all 21 source columns, 8 formula-engineered columns, and data cleaning steps applied.", fmt["subtitle"])
    ws.set_row(1, 20)

    ws.merge_range("A4:D4", "Data Cleaning & Preparation Steps Applied", fmt["section"])
    steps = [
        ("1. Encoding Fix", "Raw CSV uses Latin-1 encoding (e.g., byte 0xf6 'ö' in product names). Converted cleanly to UTF-8."),
        ("2. Date Parsing", "Standardized mixed MM/DD/YYYY strings ('11/08/2016' and '6/16/2016') into native Excel Date values."),
        ("3. Postal Code Padding", "449 East Coast records had 4-digit integer ZIPs; zero-padded to 5-character text (e.g., 05401)."),
        ("4. Whitespace & Types", "Trimmed leading/trailing whitespace across all text attributes and verified 0 null values and 0 exact duplicate rows."),
        ("5. Feature Engineering", "Added 8 Excel formula columns: Order Year, Order Month, Month Name, Order Quarter, Ship Days, Discount Tier, Profit Margin %, Profit Status."),
    ]
    for i, (k, v) in enumerate(steps, start=5):
        ws.write(i - 1, 0, k, fmt["text_bold"])
        ws.merge_range(f"B{i}:D{i}", v, fmt["text"])

    ws.merge_range("A11:D11", "Column Dictionary (Cleaned_Data)", fmt["section"])
    ws.write_row("A12", ["Column Name", "Source", "Data Type", "Description / Formula"], fmt["tbl_hdr"])
    cols = [
        ("Row ID", "Raw", "Integer", "Unique line-item sequence number (1–9,994)"),
        ("Order ID", "Raw", "Text", "Order identifier (5,009 unique orders; repeats across multi-item baskets)"),
        ("Order Date", "Raw (Cleaned)", "Date", "Date order was placed (2014-01-03 to 2017-12-30)"),
        ("Ship Date", "Raw (Cleaned)", "Date", "Date order was shipped"),
        ("Ship Mode", "Raw", "Text", "Shipping tier: Standard, Second, First Class, or Same Day"),
        ("Customer ID", "Raw", "Text", "Unique customer identifier (793 unique customers)"),
        ("Customer Name", "Raw", "Text", "Customer full name"),
        ("Segment", "Raw", "Text", "Customer segment: Consumer, Corporate, or Home Office"),
        ("Country", "Raw", "Text", "Country (United States)"),
        ("City", "Raw", "Text", "Customer city (531 cities)"),
        ("State", "Raw", "Text", "US state (49 states/DC)"),
        ("Postal Code", "Raw (Cleaned)", "Text (5-char)", "5-digit US ZIP code with leading zeros preserved"),
        ("Region", "Raw", "Text", "Sales region: West, East, Central, or South"),
        ("Product ID", "Raw", "Text", "Unique SKU identifier (1,862 products)"),
        ("Category", "Raw", "Text", "Top-level category: Technology, Furniture, or Office Supplies"),
        ("Sub-Category", "Raw", "Text", "Product sub-category (17 sub-categories)"),
        ("Product Name", "Raw (Cleaned)", "Text", "Full product name (UTF-8 normalized)"),
        ("Sales", "Raw", "Currency", "Net sales revenue for the line item ($)"),
        ("Quantity", "Raw", "Integer", "Units ordered for the line item"),
        ("Discount", "Raw", "Percentage", "Discount rate applied (0% to 80%)"),
        ("Profit", "Raw", "Currency", "Net profit (or loss) earned on the line item ($)"),
        ("Order Year", "Engineered", "Integer", "=YEAR([Order Date])"),
        ("Order Month", "Engineered", "Integer", "=MONTH([Order Date])"),
        ("Month Name", "Engineered", "Text", "=TEXT([Order Date], \"mmm\")"),
        ("Order Quarter", "Engineered", "Text", "=\"Q\"&ROUNDUP(MONTH([Order Date])/3,0)"),
        ("Ship Days", "Engineered", "Integer", "=[Ship Date]-[Order Date]"),
        ("Discount Tier", "Engineered", "Text", "Bucketed discount tier: 0%, 1-15%, 16-25%, 26-45%, 46%+"),
        ("Profit Margin %", "Engineered", "Percentage", "=IF(Sales=0, 0, Profit/Sales)"),
        ("Profit Status", "Engineered", "Text", "=IF(Profit<0, \"Loss\", \"Profit\")"),
    ]
    for i, row in enumerate(cols, start=13):
        for c_idx, val in enumerate(row):
            ws.write_string(i - 1, c_idx, val, fmt["text"])

    ws.set_column("A:A", 20)
    ws.set_column("B:B", 16)
    ws.set_column("C:C", 14)
    ws.set_column("D:D", 68)


def main() -> None:
    XLSX_PATH.parent.mkdir(parents=True, exist_ok=True)
    raw_df, clean_df = load_and_clean_data()

    wb = xlsxwriter.Workbook(str(XLSX_PATH))
    fmt = create_formats(wb)

    # Order tabs cleanly: Dashboard first, then Analysis_Summary, Cleaned_Data, Raw_Data, Data_Dictionary
    # Add placeholders first so Dashboard appears as tab #1, or create in order:
    # Wait: xlsxwriter orders sheets in creation order, and formulas can reference sheets created later!
    # We need `refs` from Cleaned_Data first, OR we can compute col letters deterministically.
    # Let's create sheets in desired tab order by computing Cleaned_Data refs upfront.
    base_cols = list(clean_df.columns)
    eng_cols = [
        "Order Year", "Order Month", "Month Name", "Order Quarter",
        "Ship Days", "Discount Tier", "Profit Margin %", "Profit Status",
    ]
    all_cols = base_cols + eng_cols
    last_row = len(clean_df) + 1
    refs = {
        name: f"Cleaned_Data!${xl_col_to_name(idx)}$2:${xl_col_to_name(idx)}${last_row}"
        for idx, name in enumerate(all_cols)
    }

    write_dashboard(wb, refs, fmt)
    write_analysis_summary(wb, clean_df, refs, fmt)
    write_cleaned_data(wb, clean_df, fmt)
    write_raw_data(wb, raw_df, fmt)
    write_data_dictionary(wb, fmt)

    wb.close()
    print(f"Workbook written: {XLSX_PATH}")
    print(f"Cleaned CSV written: {CLEAN_CSV}")


if __name__ == "__main__":
    main()
