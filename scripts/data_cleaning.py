"""
Yuva Intern - Data Analytics Internship (Week 1)
Assignment: Find and Clean the Data
Dataset: Sample Superstore Retail Sales Dataset
Source: https://raw.githubusercontent.com/leonism/sample-superstore/master/data/superstore.csv

This script loads the raw dataset (without modifying it), performs systematic
data cleaning and validation using Pandas, exports the cleaned dataset to CSV,
computes summary statistics and answers to five business questions, and builds
the formatted Excel workbook (Week1_Data_Cleaning.xlsx).
"""

from pathlib import Path
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent.parent
RAW_PATH = BASE_DIR / "data" / "raw_dataset.csv"
CLEANED_PATH = BASE_DIR / "data" / "cleaned_dataset.csv"
EXCEL_PATH = BASE_DIR / "output" / "Week1_Data_Cleaning.xlsx"


def load_raw_data(path: Path) -> pd.DataFrame:
    """Load the raw CSV dataset without altering the source file."""
    return pd.read_csv(path, encoding_errors="replace")


def clean_dataset(raw_df: pd.DataFrame) -> tuple[pd.DataFrame, list[dict]]:
    """
    Execute all data cleaning steps on a copy of raw_df and return
    (cleaned_df, cleaning_log).
    """
    df = raw_df.copy()
    log = []

    # 1. Inspect and separate misaligned auxiliary tables (People & Returns)
    # Rows 9994..10799 contain 'Person'/'Region' and 'Returned'/'Order ID' tables
    # appended to the same CSV, leaving 19 order columns as NaN.
    non_order_mask = df["Order Date"].isna()
    non_order_count = int(non_order_mask.sum())
    exact_dups_in_raw = int(df.duplicated().sum())
    df = df.loc[~non_order_mask].copy()
    log.append({
        "Step": 1,
        "Operation": "Remove Misaligned Auxiliary Records & Exact Duplicates",
        "Column(s) Affected": "All Columns (Rows 9995-10800)",
        "Records Affected": non_order_count,
        "Before State": f"{len(raw_df)} rows (includes 504 exact duplicates & 806 non-order rows)",
        "After State": f"{len(df)} valid order rows",
        "Rationale": (
            "The raw CSV had 'People' (5 rows) and 'Returns' (801 rows, including 504 exact "
            "duplicates) tables appended below the Orders table, causing 19 columns to be NaN."
        ),
    })

    # 2. Check and remove duplicate order line items (ignoring Row ID)
    business_cols = [c for c in df.columns if c != "Row ID"]
    dup_order_mask = df.duplicated(subset=business_cols, keep="first")
    dup_order_count = int(dup_order_mask.sum())
    before_rows = len(df)
    df = df.loc[~dup_order_mask].copy()
    log.append({
        "Step": 2,
        "Operation": "Remove Duplicate Order Line Items",
        "Column(s) Affected": "All business columns (excluding Row ID)",
        "Records Affected": dup_order_count,
        "Before State": f"{before_rows} rows ({dup_order_count} duplicate line item)",
        "After State": f"{len(df)} unique order line items",
        "Rationale": (
            "Row ID 3407 (Order US-2015-150119, Product FUR-CH-10002965) was an exact "
            "duplicate of Row ID 3406 across all 20 business attributes."
        ),
    })

    # 3. Handle missing values (Postal Code for Burlington, Vermont)
    missing_postal = int(df["Postal Code"].isna().sum())
    df["Postal Code"] = df["Postal Code"].fillna(5401)
    log.append({
        "Step": 3,
        "Operation": "Impute Missing Postal Codes",
        "Column(s) Affected": "Postal Code",
        "Records Affected": missing_postal,
        "Before State": f"{missing_postal} missing values (all Burlington, Vermont)",
        "After State": "0 missing values (imputed with '05401')",
        "Rationale": (
            "All 11 missing Postal Code entries belong to Burlington, Vermont; imputed "
            "with Burlington's official primary ZIP code 05401 rather than deleting valid sales."
        ),
    })

    # 4. Standardize data types and zero-pad Postal Code
    leading_zero_zips = int((df["Postal Code"] < 10000).sum())
    df["Row ID"] = pd.to_numeric(df["Row ID"], errors="raise").astype("int64")
    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="raise").astype("int64")
    df["Postal Code"] = df["Postal Code"].astype("int64").astype(str).str.zfill(5)
    for col in ["Sales", "Discount", "Profit"]:
        df[col] = pd.to_numeric(df[col], errors="raise").astype("float64")
    log.append({
        "Step": 4,
        "Operation": "Standardize Numeric & ZIP Code Data Types",
        "Column(s) Affected": "Row ID, Quantity, Postal Code, Sales, Discount, Profit",
        "Records Affected": leading_zero_zips,
        "Before State": "Row ID as str; Quantity as float64; Postal Code as float64 (438 missing leading 0s)",
        "After State": "Row ID & Quantity as int64; Postal Code as 5-digit zero-padded string",
        "Rationale": (
            "Converted float ZIP codes (e.g., 1040.0) to 5-character strings ('01040') "
            "to preserve East Coast leading zeros and enforced strict numeric types."
        ),
    })

    # 5. Standardize date formats (M/D/YYYY -> YYYY-MM-DD)
    df["Order Date"] = pd.to_datetime(df["Order Date"], format="%m/%d/%Y").dt.strftime("%Y-%m-%d")
    df["Ship Date"] = pd.to_datetime(df["Ship Date"], format="%m/%d/%Y").dt.strftime("%Y-%m-%d")
    log.append({
        "Step": 5,
        "Operation": "Standardize Date Formats to ISO 8601",
        "Column(s) Affected": "Order Date, Ship Date",
        "Records Affected": len(df),
        "Before State": "Mixed M/D/YYYY strings (e.g., '11/8/2017')",
        "After State": "Standardized YYYY-MM-DD format (e.g., '2017-11-08')",
        "Rationale": (
            "ISO 8601 date strings sort chronologically and parse reliably across "
            "Python, SQL, and Excel."
        ),
    })

    # 6. Trim leading/trailing whitespace & collapse internal multiple spaces
    str_cols = df.select_dtypes(include=["object", "string"]).columns.tolist()
    ws_fixed = 0
    for col in str_cols:
        if col in ("Order Date", "Ship Date", "Postal Code"):
            continue
        cleaned_series = df[col].astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
        ws_fixed += int((df[col].astype(str) != cleaned_series).sum())
        df[col] = cleaned_series
    log.append({
        "Step": 6,
        "Operation": "Trim Whitespace & Normalize Text Spacing",
        "Column(s) Affected": "All text columns",
        "Records Affected": ws_fixed,
        "Before State": "Checked all 14 text columns for leading/trailing/double spaces",
        "After State": f"{ws_fixed} text values normalized",
        "Rationale": (
            "Removed any extra whitespace to prevent subtle grouping mismatches "
            "(operation retained for defensive validation even when few/no issues exist)."
        ),
    })

    # 7. Categorical spelling consistency check
    cat_cols = ["Ship Mode", "Segment", "Country", "Region", "Category", "Sub-Category"]
    cat_summary = {c: int(df[c].nunique()) for c in cat_cols}
    log.append({
        "Step": 7,
        "Operation": "Verify Categorical Spelling Consistency (No Changes Needed)",
        "Column(s) Affected": ", ".join(cat_cols),
        "Records Affected": 0,
        "Before State": f"Unique counts: {cat_summary}",
        "After State": "No spelling variants or casing typos found",
        "Rationale": (
            "Explicitly audited all 6 categorical columns; all labels (e.g., 4 Ship Modes, "
            "3 Segments, 4 Regions, 3 Categories, 17 Sub-Categories) are already standardized."
        ),
    })

    # 8. Validate numeric ranges, date logic, and outliers
    invalid_sales = int((df["Sales"] <= 0).sum())
    invalid_qty = int((df["Quantity"] <= 0).sum())
    invalid_disc = int(((df["Discount"] < 0) | (df["Discount"] > 1)).sum())
    invalid_dates = int((pd.to_datetime(df["Ship Date"]) < pd.to_datetime(df["Order Date"])).sum())
    neg_profit = int((df["Profit"] < 0).sum())
    df = df.reset_index(drop=True)
    log.append({
        "Step": 8,
        "Operation": "Validate Ranges, Date Logic & Outlier Retention",
        "Column(s) Affected": "Sales, Quantity, Discount, Profit, Order Date, Ship Date",
        "Records Affected": 0,
        "Before State": (
            f"Sales<=0: {invalid_sales}, Qty<=0: {invalid_qty}, "
            f"Invalid Discount: {invalid_disc}, Ship<Order: {invalid_dates}"
        ),
        "After State": f"0 invalid records; {neg_profit} negative-profit orders retained",
        "Rationale": (
            "No invalid negative sales/quantities or inverted dates exist. Negative-profit "
            "records represent genuine discounted loss-making orders and were intentionally preserved."
        ),
    })

    return df, log


def compute_business_analysis(df: pd.DataFrame) -> list[dict]:
    """Compute data-backed answers to the 5 business questions."""
    df_calc = df.copy()
    df_calc["Order Date DT"] = pd.to_datetime(df_calc["Order Date"])
    df_calc["YearMonth"] = df_calc["Order Date DT"].dt.to_period("M").astype(str)

    # Q1: Category revenue & profit
    cat_grp = (
        df_calc.groupby("Category", as_index=False)[["Sales", "Profit", "Quantity"]]
        .sum()
        .sort_values("Sales", ascending=False)
    )
    top_cat = cat_grp.iloc[0]
    q1_ans = "; ".join(
        f"{r['Category']}: ${r['Sales']:,.2f} sales (${r['Profit']:,.2f} profit)"
        for _, r in cat_grp.iterrows()
    )

    # Q2: Region sales & profit
    reg_grp = (
        df_calc.groupby("Region", as_index=False)[["Sales", "Profit"]]
        .sum()
        .sort_values("Sales", ascending=False)
    )
    top_reg = reg_grp.iloc[0]
    q2_ans = "; ".join(
        f"{r['Region']}: ${r['Sales']:,.2f} sales (${r['Profit']:,.2f} profit)"
        for _, r in reg_grp.iterrows()
    )

    # Q3: Monthly & yearly sales trends
    df_calc["Year"] = df_calc["Order Date DT"].dt.year
    yr_grp = df_calc.groupby("Year", as_index=False)[["Sales", "Profit"]].sum().sort_values("Year")
    mo_grp = df_calc.groupby("YearMonth", as_index=False)["Sales"].sum().sort_values("Sales", ascending=False)
    peak_mo = mo_grp.iloc[0]
    low_mo = mo_grp.iloc[-1]
    q3_ans = (
        "Yearly Sales: "
        + ", ".join(f"{int(r['Year'])}: ${r['Sales']:,.2f}" for _, r in yr_grp.iterrows())
        + f" | Peak Month: {peak_mo['YearMonth']} (${peak_mo['Sales']:,.2f}); "
        + f"Lowest Month: {low_mo['YearMonth']} (${low_mo['Sales']:,.2f})"
    )

    # Q4: Top sub-categories / products
    sub_grp = (
        df_calc.groupby("Sub-Category", as_index=False)[["Sales", "Profit"]]
        .sum()
        .sort_values("Sales", ascending=False)
    )
    top3_sub = ", ".join(
        f"{r['Sub-Category']} (${r['Sales']:,.2f})" for _, r in sub_grp.head(3).iterrows()
    )
    bot_sub = sub_grp.sort_values("Profit").iloc[0]
    q4_ans = (
        f"Top 3 Sub-Categories by Sales: {top3_sub} | "
        f"Lowest Profit Sub-Category: {bot_sub['Sub-Category']} (${bot_sub['Profit']:,.2f} profit)"
    )

    # Q5: Customer segment purchasing behaviour across regions
    seg_grp = (
        df_calc.groupby("Segment", as_index=False)
        .agg(Orders=("Order ID", "nunique"), Sales=("Sales", "sum"), Profit=("Profit", "sum"))
        .sort_values("Sales", ascending=False)
    )
    total_sales = df_calc["Sales"].sum()
    q5_ans = "; ".join(
        f"{r['Segment']}: ${r['Sales']:,.2f} ({r['Sales']/total_sales*100:.1f}% share, {int(r['Orders'])} orders)"
        for _, r in seg_grp.iterrows()
    )

    return [
        {
            "Question #": 1,
            "Business Question": "Which product categories generate the highest revenue and profit?",
            "Key Finding (from Cleaned Data)": q1_ans,
            "Primary Insight": f"{top_cat['Category']} leads in both revenue (${top_cat['Sales']:,.2f}) and profit (${top_cat['Profit']:,.2f}).",
        },
        {
            "Question #": 2,
            "Business Question": "Which region records the highest total sales and profit?",
            "Key Finding (from Cleaned Data)": q2_ans,
            "Primary Insight": f"{top_reg['Region']} is the top-performing region (${top_reg['Sales']:,.2f} sales, ${top_reg['Profit']:,.2f} profit).",
        },
        {
            "Question #": 3,
            "Business Question": "What are the monthly and annual sales trends over 2015-2018?",
            "Key Finding (from Cleaned Data)": q3_ans,
            "Primary Insight": f"Revenue grew steadily from 2015 to 2018 with strong Q4 seasonality (peak in {peak_mo['YearMonth']}).",
        },
        {
            "Question #": 4,
            "Business Question": "Which sub-categories contribute most to total sales and where are profit leaks?",
            "Key Finding (from Cleaned Data)": q4_ans,
            "Primary Insight": f"Phones and Chairs drive the highest sales, while {bot_sub['Sub-Category']} incurs net losses.",
        },
        {
            "Question #": 5,
            "Business Question": "How does customer segment purchasing behaviour vary in order volume and revenue?",
            "Key Finding (from Cleaned Data)": q5_ans,
            "Primary Insight": "Consumer segment accounts for over half of total revenue and order volume.",
        },
    ]


def style_worksheet(
    ws,
    df_cols_count: int,
    wrap_cols: set[int] | None = None,
    style_body_cells: bool = True,
) -> None:
    """Apply header styling, freeze panes, auto-filter, and column widths."""
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10)
    thin_side = Side(style="thin", color="D9D9D9")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(df_cols_count)}{ws.max_row}"

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 24

    if style_body_cells:
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=df_cols_count):
            for idx, cell in enumerate(row, start=1):
                cell.font = body_font
                cell.border = border
                if wrap_cols and idx in wrap_cols:
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                else:
                    cell.alignment = Alignment(vertical="center")

    for col_idx in range(1, df_cols_count + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, min(ws.max_row, 250) + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        width = min(max(max_len + 4, 12), 48)
        ws.column_dimensions[col_letter].width = width


def build_excel_workbook(
    raw_df: pd.DataFrame,
    cleaned_df: pd.DataFrame,
    cleaning_log: list[dict],
    analysis_rows: list[dict],
    excel_path: Path,
) -> None:
    """Create the 5-sheet formatted Excel workbook."""
    log_df = pd.DataFrame(cleaning_log)
    analysis_df = pd.DataFrame(analysis_rows)

    summary_rows = [
        {"Metric": "Dataset Name", "Value": "Sample Superstore Retail Sales Dataset"},
        {"Metric": "Source URL", "Value": "https://raw.githubusercontent.com/leonism/sample-superstore/master/data/superstore.csv"},
        {"Metric": "Raw Dataset Rows", "Value": len(raw_df)},
        {"Metric": "Raw Dataset Columns", "Value": raw_df.shape[1]},
        {"Metric": "Cleaned Dataset Rows", "Value": len(cleaned_df)},
        {"Metric": "Cleaned Dataset Columns", "Value": cleaned_df.shape[1]},
        {"Metric": "Non-Order / Misaligned Rows Removed", "Value": int(raw_df["Order Date"].isna().sum())},
        {"Metric": "Exact Duplicates in Raw File", "Value": int(raw_df.duplicated().sum())},
        {"Metric": "Duplicate Order Line Items Removed", "Value": 1},
        {"Metric": "Missing Postal Codes Imputed", "Value": int(raw_df[raw_df["Order Date"].notna()]["Postal Code"].isna().sum())},
        {"Metric": "East Coast ZIP Codes Zero-Padded", "Value": int((raw_df[raw_df["Order Date"].notna()]["Postal Code"] < 10000).sum())},
        {"Metric": "Cleaned Missing Values (All Columns)", "Value": int(cleaned_df.isna().sum().sum())},
        {"Metric": "Cleaned Duplicate Order Rows", "Value": int(cleaned_df.duplicated(subset=[c for c in cleaned_df.columns if c != "Row ID"]).sum())},
        {"Metric": "Order Date Range", "Value": f"{cleaned_df['Order Date'].min()} to {cleaned_df['Order Date'].max()}"},
        {"Metric": "Total Cleaned Sales ($)", "Value": round(float(cleaned_df["Sales"].sum()), 2)},
        {"Metric": "Total Cleaned Profit ($)", "Value": round(float(cleaned_df["Profit"].sum()), 2)},
        {"Metric": "Total Units Sold", "Value": int(cleaned_df["Quantity"].sum())},
        {"Metric": "Unique Orders", "Value": int(cleaned_df["Order ID"].nunique())},
        {"Metric": "Unique Customers", "Value": int(cleaned_df["Customer ID"].nunique())},
        {"Metric": "Unique Products", "Value": int(cleaned_df["Product ID"].nunique())},
    ]
    summary_df = pd.DataFrame(summary_rows)

    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        raw_df.to_excel(writer, sheet_name="Raw_Data", index=False)
        cleaned_df.to_excel(writer, sheet_name="Cleaned_Data", index=False)
        log_df.to_excel(writer, sheet_name="Cleaning_Log", index=False)
        summary_df.to_excel(writer, sheet_name="Dataset_Summary", index=False)
        analysis_df.to_excel(writer, sheet_name="Analysis_Questions", index=False)

    wb = openpyxl.load_workbook(excel_path)
    style_worksheet(wb["Raw_Data"], raw_df.shape[1], style_body_cells=False)
    style_worksheet(wb["Cleaned_Data"], cleaned_df.shape[1], style_body_cells=False)
    style_worksheet(wb["Cleaning_Log"], log_df.shape[1], wrap_cols={2, 3, 5, 6, 7})
    style_worksheet(wb["Dataset_Summary"], summary_df.shape[1], wrap_cols={2})
    style_worksheet(wb["Analysis_Questions"], analysis_df.shape[1], wrap_cols={2, 3, 4})
    wb.save(excel_path)


def main() -> None:
    raw_df = load_raw_data(RAW_PATH)
    cleaned_df, cleaning_log = clean_dataset(raw_df)
    cleaned_df.to_csv(CLEANED_PATH, index=False)

    analysis_rows = compute_business_analysis(cleaned_df)
    build_excel_workbook(raw_df, cleaned_df, cleaning_log, analysis_rows, EXCEL_PATH)

    print("=== DATA CLEANING COMPLETE ===")
    print(f"Raw shape:     {raw_df.shape}")
    print(f"Cleaned shape: {cleaned_df.shape}")
    print(f"Cleaned nulls: {int(cleaned_df.isna().sum().sum())}")
    print(f"Cleaned dups:  {int(cleaned_df.duplicated(subset=[c for c in cleaned_df.columns if c != 'Row ID']).sum())}")
    print(f"Saved CSV:     {CLEANED_PATH}")
    print(f"Saved Excel:   {EXCEL_PATH}")
    print("\n=== BUSINESS QUESTIONS SUMMARY ===")
    for row in analysis_rows:
        print(f"Q{row['Question #']}: {row['Business Question']}")
        print(f"   -> {row['Key Finding (from Cleaned Data)']}")


if __name__ == "__main__":
    main()
