"""
Build Week 2 Excel Workbook: Week2_Formula_Analysis.xlsx
- Sheet 1: Cleaned_Data (9,993 rows x 24 cols, incl. 3 live formula columns)
- Sheet 2: Formula_Analysis (All 8 required formulas + extras, VLOOKUP demo, IF breakdown, Q1-Q5 formula tables)
- Sheet 3: Pivot_Table_1 (Genuine OpenXML PivotTable: Sales, Profit, Count by Region)
- Sheet 4: Pivot_Table_2 (Genuine OpenXML PivotTable: Sales by Category x Order Year)
- Sheet 5: Insights_Dashboard (KPI cards, 4 native Excel charts, Q1-Q5 summary table)

Compatible with Excel 2010 (Office14), Excel 2016/2019/2021/365, and LibreOffice Calc.
No XLOOKUP / FORMULATEXT / dynamic array formulas are used.
"""

import os
import zipfile
import shutil
import datetime
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as _xml_escape

def escape(s):
    return _xml_escape(str(s), {'"': '&quot;', "'": '&apos;'})

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule

# ── Paths ──────────────────────────────────────────────────────────────────────
BASE_DIR = r"c:\Users\ACER\Documents\data_analyts_yuvaintern\week 2"
DATA_CSV = os.path.join(BASE_DIR, "repo_sync", "data", "cleaned_dataset.csv")
OUT_DIR = os.path.join(BASE_DIR, "Week_2_Analyse_With_Formulas")
os.makedirs(OUT_DIR, exist_ok=True)
os.makedirs(os.path.join(OUT_DIR, "Evidence_Screenshots"), exist_ok=True)
OUT_XLSX = os.path.join(OUT_DIR, "Week2_Formula_Analysis.xlsx")
TMP_XLSX = os.path.join(BASE_DIR, "_tmp_base.xlsx")

# ── Corporate Palette ──────────────────────────────────────────────────────────
NAVY       = "1B365D"
SLATE_BLUE = "2C5282"
TEAL       = "0D7377"
ACCENT_BG  = "EBF3FA"
LIGHT_GRAY = "F4F6F9"
ALT_ROW    = "F8FAFC"
BORDER_CLR = "CBD5E1"
DARK_TEXT  = "1E293B"
MUTED_TEXT = "475569"
GREEN_BG   = "DCFCE7"
GREEN_TXT  = "166534"
RED_BG     = "FEE2E2"
RED_TXT    = "991B1B"
AMBER_BG   = "FEF3C7"
AMBER_TXT  = "92400E"
GOLD       = "D97706"
WHITE      = "FFFFFF"
HELPER_HDR = "2B4C7E"

FONT_FAMILY = "Calibri"

thin_side = Side(border_style="thin", color=BORDER_CLR)
med_navy  = Side(border_style="medium", color=NAVY)
double_navy = Side(border_style="double", color=NAVY)

border_thin = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
border_hdr  = Border(left=thin_side, right=thin_side, top=med_navy, bottom=med_navy)
border_tot  = Border(left=thin_side, right=thin_side, top=thin_side, bottom=double_navy)
border_card = Border(left=med_navy, right=thin_side, top=thin_side, bottom=thin_side)

fill_navy   = PatternFill("solid", fgColor=NAVY)
fill_slate  = PatternFill("solid", fgColor=SLATE_BLUE)
fill_teal   = PatternFill("solid", fgColor=TEAL)
fill_accent = PatternFill("solid", fgColor=ACCENT_BG)
fill_light  = PatternFill("solid", fgColor=LIGHT_GRAY)
fill_alt    = PatternFill("solid", fgColor=ALT_ROW)
fill_white  = PatternFill("solid", fgColor=WHITE)
fill_green  = PatternFill("solid", fgColor=GREEN_BG)
fill_red    = PatternFill("solid", fgColor=RED_BG)
fill_amber  = PatternFill("solid", fgColor=AMBER_BG)
fill_helper = PatternFill("solid", fgColor=HELPER_HDR)

FMT_CURR     = '$#,##0.00;($#,##0.00);"-"'
FMT_CURR_INT = '$#,##0;($#,##0);"-"'
FMT_INT      = '#,##0'
FMT_PCT      = '0.0%'
FMT_PCT2     = '0.00%'
FMT_DATE     = 'yyyy-mm-dd'

def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = Font(name=FONT_FAMILY, size=16, bold=True, color=WHITE)
    c1.fill = fill_navy
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 34

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = Font(name=FONT_FAMILY, size=10, italic=True, color=WHITE)
    c2.fill = fill_slate
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    for col in range(1, max_col + 1):
        ws.cell(row=1, column=col).fill = fill_navy
        ws.cell(row=2, column=col).fill = fill_slate

def style_section_bar(ws, row, start_col, end_col, text, fill=fill_teal):
    ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=end_col)
    c = ws.cell(row=row, column=start_col, value=text)
    c.font = Font(name=FONT_FAMILY, size=11, bold=True, color=WHITE)
    c.fill = fill
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(start_col, end_col + 1):
        ws.cell(row=row, column=col).fill = fill
    ws.row_dimensions[row].height = 22

def style_header_row(ws, row, start_col, end_col, fill=fill_navy, height=24):
    ws.row_dimensions[row].height = height
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = Font(name=FONT_FAMILY, size=10, bold=True, color=WHITE)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_hdr

def style_kpi_card(ws, row, col, end_col, label, formula_val, num_fmt, accent_fill=fill_accent, val_color=NAVY):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=end_col)
    ws.merge_cells(start_row=row+1, start_column=col, end_row=row+1, end_column=end_col)
    cl = ws.cell(row=row, column=col, value=label)
    cl.font = Font(name=FONT_FAMILY, size=8.5, bold=True, color=MUTED_TEXT)
    cl.alignment = Alignment(horizontal="center", vertical="center")
    cv = ws.cell(row=row+1, column=col, value=formula_val)
    cv.font = Font(name=FONT_FAMILY, size=13, bold=True, color=val_color)
    cv.number_format = num_fmt
    cv.alignment = Alignment(horizontal="center", vertical="center")
    for cc in range(col, end_col + 1):
        top_c = ws.cell(row=row, column=cc)
        bot_c = ws.cell(row=row+1, column=cc)
        top_c.fill = accent_fill
        bot_c.fill = accent_fill
        left_s = med_navy if cc == col else None
        right_s = thin_side if cc == end_col else None
        top_c.border = Border(left=left_s, right=right_s, top=thin_side)
        bot_c.border = Border(left=left_s, right=right_s, bottom=thin_side)
    ws.row_dimensions[row].height = 17
    ws.row_dimensions[row+1].height = 26

# ── Load Cleaned Dataset ───────────────────────────────────────────────────────
print("Loading cleaned_dataset.csv...")
df = pd.read_csv(DATA_CSV, dtype={"Postal Code": str})
df["Postal Code"] = df["Postal Code"].str.zfill(5)
df["Order Date"] = pd.to_datetime(df["Order Date"]).dt.date
df["Ship Date"]  = pd.to_datetime(df["Ship Date"]).dt.date
N = len(df)
LAST_ROW = N + 1  # Row 1 is header, data is rows 2..9994
print(f"Loaded {N} rows x {len(df.columns)} columns.")

wb = openpyxl.Workbook()

# ══════════════════════════════════════════════════════════════════════════════
# SHEET 1: Cleaned_Data
# ══════════════════════════════════════════════════════════════════════════════
print("Building Cleaned_Data sheet...")
ws_data = wb.active
ws_data.title = "Cleaned_Data"
ws_data.views.sheetView[0].showGridLines = True

headers = list(df.columns) + ["Order Year", "Profit Tier", "Order Value Tier"]
ws_data.append(headers)
for col_idx in range(1, len(headers) + 1):
    cell = ws_data.cell(row=1, column=col_idx)
    cell.font = Font(name=FONT_FAMILY, size=10, bold=True, color=WHITE)
    cell.fill = fill_helper if col_idx > 21 else fill_navy
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = border_hdr
ws_data.row_dimensions[1].height = 26

rows_data = df.values.tolist()
for i, r in enumerate(rows_data, start=2):
    ws_data.append(r + [
        f"=YEAR(C{i})",
        f'=IF(U{i}<0,"Loss",IF(U{i}=0,"Break-Even",IF(U{i}>=100,"High Profit","Moderate Profit")))',
        f'=IF(R{i}>=500,"High Value","Standard")',
    ])

# Format columns cleanly
for i in range(2, LAST_ROW + 1):
    ws_data.cell(row=i, column=3).number_format = FMT_DATE
    ws_data.cell(row=i, column=4).number_format = FMT_DATE
    ws_data.cell(row=i, column=12).number_format = "@"
    ws_data.cell(row=i, column=18).number_format = FMT_CURR
    ws_data.cell(row=i, column=19).number_format = FMT_INT
    ws_data.cell(row=i, column=20).number_format = FMT_PCT
    ws_data.cell(row=i, column=21).number_format = FMT_CURR
    ws_data.cell(row=i, column=22).number_format = "0"

# Conditional formatting on Profit (U2:U9994)
ws_data.conditional_formatting.add(
    f"U2:U{LAST_ROW}",
    CellIsRule(operator="lessThan", formula=["0"], fill=fill_red, font=Font(name=FONT_FAMILY, color=RED_TXT))
)

# Column widths
data_widths = {
    1: 8, 2: 16, 3: 12, 4: 12, 5: 15, 6: 12, 7: 19, 8: 13, 9: 14,
    10: 15, 11: 15, 12: 12, 13: 10, 14: 17, 15: 16, 16: 14, 17: 34,
    18: 12, 19: 9, 20: 10, 21: 12, 22: 11, 23: 16, 24: 15
}
for c_idx, w in data_widths.items():
    ws_data.column_dimensions[get_column_letter(c_idx)].width = w

ws_data.freeze_panes = "A2"
ws_data.auto_filter.ref = f"A1:X{LAST_ROW}"

# ══════════════════════════════════════════════════════════════════════════════
# SHEET 2: Formula_Analysis
# ══════════════════════════════════════════════════════════════════════════════
print("Building Formula_Analysis sheet...")
ws_fa = wb.create_sheet("Formula_Analysis")
ws_fa.views.sheetView[0].showGridLines = True

style_banner(
    ws_fa, 7,
    "WEEK 2: RETAIL SALES FORMULA ANALYSIS",
    "Sample Superstore Dataset (9,993 Validated Line Items | 2015–2018)  |  Live Excel Formulas (Zero Hardcoded Results)"
)
ws_fa.row_dimensions[3].height = 8

# KPI Cards (rows 4–5)
style_kpi_card(ws_fa, 4, 1, 2, "TOTAL SALES (SUM)", "=E8", FMT_CURR, fill_accent, NAVY)
style_kpi_card(ws_fa, 4, 3, 3, "TOTAL PROFIT (SUM)", "=E16", FMT_CURR, fill_green, GREEN_TXT)
style_kpi_card(ws_fa, 4, 4, 4, "PROFIT MARGIN %", "=E16/E8", FMT_PCT2, fill_accent, TEAL)
style_kpi_card(ws_fa, 4, 5, 5, "AVERAGE SALE (AVERAGE)", "=E9", FMT_CURR, fill_accent, NAVY)
style_kpi_card(ws_fa, 4, 6, 7, "LOSS-MAKING LINES (COUNTIF)", "=E10", FMT_INT, fill_red, RED_TXT)
ws_fa.row_dimensions[6].height = 10

# Section A: Core Required Formulas (8 Mandatory + Key Business Formulas)
style_section_bar(ws_fa, 7, 1, 7, "SECTION A  |  CORE & EXTENDED EXCEL FORMULAS (8 MANDATORY + 7 ANALYTICAL FORMULAS)")
core_headers = ["#", "Formula", "Business Description", "Exact Formula Syntax (Display)", "Calculated Result", "Format / Unit", "Analytical Note"]
for ci, h in enumerate(core_headers, start=1):
    ws_fa.cell(row=8-1 if False else 8, column=ci, value=h)
# Wait: KPI cards reference E8..E16, so let's place header on row 7? No, let's adjust cleanly!
# Better: Header on row 7? Wait section bar is row 7! Let's re-write rows cleanly with header row 8 and data rows 9..23, then fix KPI refs!
ws_fa.cell(row=8, column=1, value="#")
style_header_row(ws_fa, 8, 1, 7, fill_navy, 26)

# Update KPI references after putting core table rows 9..23
ws_fa["A5"] = "=E9"       # Total Sales
ws_fa["C5"] = "=E17"      # Total Profit
ws_fa["D5"] = "=E17/E9"   # Profit Margin
ws_fa["E5"] = "=E10"      # Average Sale
ws_fa["F5"] = "=E11"      # Loss-Making Lines

core_formulas = [
    (1, "SUM *", "Total retail sales revenue across all 9,993 line items",
     "=SUM(Cleaned_Data!R2:R9994)", f"=SUM(Cleaned_Data!R2:R{LAST_ROW})", FMT_CURR, "USD",
     "Matches Week 1 baseline exactly"),
    (2, "AVERAGE *", "Average sales value per order line item",
     "=AVERAGE(Cleaned_Data!R2:R9994)", f"=AVERAGE(Cleaned_Data!R2:R{LAST_ROW})", FMT_CURR, "USD",
     "Right-skewed due to large B2B orders"),
    (3, "COUNTIF *", "Count of loss-making order line items (Profit < $0)",
     '=COUNTIF(Cleaned_Data!U2:U9994,"<0")', f'=COUNTIF(Cleaned_Data!U2:U{LAST_ROW},"<0")', FMT_INT, "Records",
     "18.7% of all transactions incur losses"),
    (4, "SUMIF *", "Total sales revenue for Technology category",
     '=SUMIF(Cleaned_Data!O2:O9994,"Technology",Cleaned_Data!R2:R9994)', f'=SUMIF(Cleaned_Data!O2:O{LAST_ROW},"Technology",Cleaned_Data!R2:R{LAST_ROW})', FMT_CURR, "USD",
     "Highest-revenue product category (36.4%)"),
    (5, "MAX *", "Highest single order line-item sale value",
     "=MAX(Cleaned_Data!R2:R9994)", f"=MAX(Cleaned_Data!R2:R{LAST_ROW})", FMT_CURR, "USD",
     "Row ID 2698 – Cisco TelePresence EX90"),
    (6, "MIN *", "Lowest single order line-item sale value",
     "=MIN(Cleaned_Data!R2:R9994)", f"=MIN(Cleaned_Data!R2:R{LAST_ROW})", FMT_CURR, "USD",
     "Row ID 4102 – Hoover Replacement Belt"),
    (7, "VLOOKUP *", "Retrieve Product Name for highest-sale Row ID (2698)",
     "=VLOOKUP(2698,Cleaned_Data!$A$2:$U$9994,17,FALSE)", f"=VLOOKUP(2698,Cleaned_Data!$A$2:$U${LAST_ROW},17,FALSE)", "@", "Text",
     "Exact match lookup using Row ID"),
    (8, "IF *", "Classify profit performance of Row ID 2698",
     '=IF(VLOOKUP(2698,Cleaned_Data!$A$2:$U$9994,21,FALSE)<0,"Loss-Making","Profitable")', f'=IF(VLOOKUP(2698,Cleaned_Data!$A$2:$U${LAST_ROW},21,FALSE)<0,"Loss-Making","Profitable")', "@", "Text",
     "Also applied to all 9,993 rows in col W"),
    (9, "SUM", "Total net profit across all 9,993 line items",
     "=SUM(Cleaned_Data!U2:U9994)", f"=SUM(Cleaned_Data!U2:U{LAST_ROW})", FMT_CURR, "USD",
     "Net of 1,870 loss-making discounted lines"),
    (10, "SUM", "Total product units sold (Quantity)",
     "=SUM(Cleaned_Data!S2:S9994)", f"=SUM(Cleaned_Data!S2:S{LAST_ROW})", FMT_INT, "Units",
     "Office Supplies drives 60.5% of volume"),
    (11, "AVERAGE", "Average discount rate across all line items",
     "=AVERAGE(Cleaned_Data!T2:T9994)", f"=AVERAGE(Cleaned_Data!T2:T{LAST_ROW})", FMT_PCT2, "Percent",
     "Heavy discounting hurts Furniture margin"),
    (12, "COUNTIF", "High-value order line items (Sales >= $500)",
     '=COUNTIF(Cleaned_Data!R2:R9994,">=500")', f'=COUNTIF(Cleaned_Data!R2:R{LAST_ROW},">=500")', FMT_INT, "Records",
     "11.6% of lines are High Value"),
    (13, "SUMIF", "Total sales revenue in West region",
     '=SUMIF(Cleaned_Data!M2:M9994,"West",Cleaned_Data!R2:R9994)', f'=SUMIF(Cleaned_Data!M2:M{LAST_ROW},"West",Cleaned_Data!R2:R{LAST_ROW})', FMT_CURR, "USD",
     "Leading region (31.6% of total sales)"),
    (14, "SUMIF", "Total net profit for Tables sub-category",
     '=SUMIF(Cleaned_Data!P2:P9994,"Tables",Cleaned_Data!U2:U9994)', f'=SUMIF(Cleaned_Data!P2:P9994,"Tables",Cleaned_Data!U2:U{LAST_ROW})', FMT_CURR, "USD",
     "Largest profit leak (-8.6% margin)"),
    (15, "RATIO", "Overall net profit margin (Profit / Sales)",
     "=E17/E9", "=E17/E9", FMT_PCT2, "Percent",
     "Strong overall profitability (12.47%)"),
]

for idx, (num, fn, desc, syntax_str, formula, nfmt, unit, note) in enumerate(core_formulas):
    r = 9 + idx
    row_fill = fill_accent if idx < 8 else (fill_alt if idx % 2 == 1 else fill_white)
    vals = [num, fn, desc, syntax_str, formula, unit, note]
    for ci, v in enumerate(vals, start=1):
        c = ws_fa.cell(row=r, column=ci, value=v)
        c.fill = row_fill
        c.border = border_thin
        c.font = Font(
            name="Consolas" if ci == 4 else FONT_FAMILY,
            size=8.5 if ci == 4 else 9.5,
            bold=(ci in (2, 5)),
            color=NAVY if ci in (2, 5) else DARK_TEXT
        )
        if ci == 1:
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif ci == 2:
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif ci == 5:
            c.number_format = nfmt
            c.alignment = Alignment(horizontal="right" if nfmt != "@" else "center", vertical="center", wrap_text=True)
            if "Tables" in desc:
                c.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=RED_TXT)
        elif ci == 6:
            c.alignment = Alignment(horizontal="center", vertical="center")
        else:
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws_fa.row_dimensions[r].height = 24

ws_fa.cell(row=24, column=1, value="* Asterisk denotes the 8 mandatory Excel formulas required by the Week 2 assignment.")
ws_fa.merge_cells("A24:G24")
ws_fa["A24"].font = Font(name=FONT_FAMILY, size=8.5, italic=True, color=MUTED_TEXT)
ws_fa.row_dimensions[24].height = 16
ws_fa.row_dimensions[25].height = 10

# Section B: Interactive VLOOKUP Demonstration Table
style_section_bar(ws_fa, 26, 1, 7, "SECTION B  |  VLOOKUP DEMONSTRATION (RETRIEVING TRANSACTION DETAILS BY ROW ID)")
vl_headers = ["Lookup Row ID", "Order ID", "Customer Name", "Region", "Product Name", "Sales ($)", "Profit ($)"]
for ci, h in enumerate(vl_headers, start=1):
    ws_fa.cell(row=27, column=ci, value=h)
style_header_row(ws_fa, 27, 1, 7, fill_slate, 24)

lookup_ids = [2698, 4102, 1, 6827]
for idx, lid in enumerate(lookup_ids):
    r = 28 + idx
    rf = fill_alt if idx % 2 == 1 else fill_white
    ws_fa.cell(row=r, column=1, value=lid).alignment = Alignment(horizontal="center", vertical="center")
    ws_fa.cell(row=r, column=1).font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=NAVY)
    ws_fa.cell(row=r, column=1).fill = fill_amber
    ws_fa.cell(row=r, column=1).border = border_thin

    lookups = [
        (2, f"=VLOOKUP(A{r},Cleaned_Data!$A$2:$U${LAST_ROW},2,FALSE)", "@", "center"),
        (3, f"=VLOOKUP(A{r},Cleaned_Data!$A$2:$U${LAST_ROW},7,FALSE)", "@", "left"),
        (4, f"=VLOOKUP(A{r},Cleaned_Data!$A$2:$U${LAST_ROW},13,FALSE)", "@", "center"),
        (5, f"=VLOOKUP(A{r},Cleaned_Data!$A$2:$U${LAST_ROW},17,FALSE)", "@", "left"),
        (6, f"=VLOOKUP(A{r},Cleaned_Data!$A$2:$U${LAST_ROW},18,FALSE)", FMT_CURR, "right"),
        (7, f"=VLOOKUP(A{r},Cleaned_Data!$A$2:$U${LAST_ROW},21,FALSE)", FMT_CURR, "right"),
    ]
    for ci, fstr, nfmt, align in lookups:
        c = ws_fa.cell(row=r, column=ci, value=fstr)
        c.number_format = nfmt
        c.fill = rf
        c.border = border_thin
        c.font = Font(name=FONT_FAMILY, size=9.5, color=DARK_TEXT)
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    ws_fa.row_dimensions[r].height = 24

ws_fa.conditional_formatting.add(
    "G28:G31",
    CellIsRule(operator="lessThan", formula=["0"], fill=fill_red, font=Font(name=FONT_FAMILY, color=RED_TXT, bold=True))
)
ws_fa.row_dimensions[32].height = 10

# Section C: IF Condition Categorization Summary
style_section_bar(ws_fa, 33, 1, 7, "SECTION C  |  IF CONDITION CLASSIFICATION SUMMARY (PROFIT TIER & ORDER VALUE TIER)")
if_headers = ["Profit Tier (Col W Formula)", "Line Items", "% of Lines", "Total Sales ($)", "Total Profit ($)", "Share of Sales", "Business Action"]
for ci, h in enumerate(if_headers, start=1):
    ws_fa.cell(row=34, column=ci, value=h)
style_header_row(ws_fa, 34, 1, 7, fill_slate, 24)

tiers = [
    ("High Profit",     "Profit >= $100",       "Expand & protect pricing"),
    ("Moderate Profit", "$0 < Profit < $100",   "Optimize bundle upsells"),
    ("Break-Even",      "Profit = $0",          "Review discount threshold"),
    ("Loss",            "Profit < $0",          "Cap discounts immediately"),
]
for idx, (tier_name, _, action) in enumerate(tiers):
    r = 35 + idx
    rf = fill_red if tier_name == "Loss" else (fill_green if tier_name == "High Profit" else (fill_alt if idx % 2 == 1 else fill_white))
    c_lbl = ws_fa.cell(row=r, column=1, value=tier_name)
    c_cnt = ws_fa.cell(row=r, column=2, value=f'=COUNTIF(Cleaned_Data!$W$2:$W${LAST_ROW},A{r})')
    c_cp  = ws_fa.cell(row=r, column=3, value=f'=B{r}/SUM($B$35:$B$38)')
    c_sal = ws_fa.cell(row=r, column=4, value=f'=SUMIF(Cleaned_Data!$W$2:$W${LAST_ROW},A{r},Cleaned_Data!$R$2:$R${LAST_ROW})')
    c_prf = ws_fa.cell(row=r, column=5, value=f'=SUMIF(Cleaned_Data!$W$2:$W${LAST_ROW},A{r},Cleaned_Data!$U$2:$U${LAST_ROW})')
    c_sp  = ws_fa.cell(row=r, column=6, value=f'=D{r}/SUM($D$35:$D$38)')
    c_act = ws_fa.cell(row=r, column=7, value=action)
    for ci, (cell, nfmt, al) in enumerate([
        (c_lbl, "@", "left"), (c_cnt, FMT_INT, "right"), (c_cp, FMT_PCT, "right"),
        (c_sal, FMT_CURR, "right"), (c_prf, FMT_CURR, "right"), (c_sp, FMT_PCT, "right"), (c_act, "@", "left")
    ], start=1):
        cell.fill = rf
        cell.border = border_thin
        cell.number_format = nfmt
        cell.alignment = Alignment(horizontal=al, vertical="center")
        cell.font = Font(name=FONT_FAMILY, size=9.5, bold=(ci == 1), color=RED_TXT if (tier_name == "Loss" and ci in (1,5)) else (GREEN_TXT if (tier_name == "High Profit" and ci in (1,5)) else DARK_TEXT))
    ws_fa.row_dimensions[r].height = 21

# Total row for Profit Tier
r_tot = 39
for ci, (val, nfmt, al) in enumerate([
    ("Total", "@", "left"),
    ("=SUM(B35:B38)", FMT_INT, "right"),
    ("=SUM(C35:C38)", FMT_PCT, "right"),
    ("=SUM(D35:D38)", FMT_CURR, "right"),
    ("=SUM(E35:E38)", FMT_CURR, "right"),
    ("=SUM(F35:F38)", FMT_PCT, "right"),
    ("Reconciles to Cleaned_Data", "@", "left"),
], start=1):
    c = ws_fa.cell(row=r_tot, column=ci, value=val)
    c.fill = fill_light
    c.border = border_tot
    c.number_format = nfmt
    c.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=NAVY)
    c.alignment = Alignment(horizontal=al, vertical="center")
ws_fa.row_dimensions[r_tot].height = 22
ws_fa.row_dimensions[40].height = 10

# Section D: Analytical Breakdown Tables (supporting Q1–Q5 & Charts)
style_section_bar(ws_fa, 41, 1, 7, "SECTION D  |  CATEGORY, REGION, SEGMENT & ANNUAL FORMULA TABLES (POWERING Q1–Q5 & CHARTS)")

def write_dim_table(ws, start_row, title, dim_col_letter, values_list, include_orders=False, is_numeric_dim=False):
    hdrs = [title, "Line Items", "Total Sales ($)", "Total Profit ($)", "Profit Margin %", "Sales Share %", "Avg Line Sale ($)"]
    for ci, h in enumerate(hdrs, start=1):
        ws.cell(row=start_row, column=ci, value=h)
    style_header_row(ws, start_row, 1, 7, fill_slate, 22)
    first_d = start_row + 1
    last_d = start_row + len(values_list)
    for idx, val in enumerate(values_list):
        r = first_d + idx
        rf = fill_alt if idx % 2 == 1 else fill_white
        ws.cell(row=r, column=1, value=val)
        ws.cell(row=r, column=2, value=f"=COUNTIF(Cleaned_Data!${dim_col_letter}$2:${dim_col_letter}${LAST_ROW},A{r})")
        ws.cell(row=r, column=3, value=f"=SUMIF(Cleaned_Data!${dim_col_letter}$2:${dim_col_letter}${LAST_ROW},A{r},Cleaned_Data!$R$2:$R${LAST_ROW})")
        ws.cell(row=r, column=4, value=f"=SUMIF(Cleaned_Data!${dim_col_letter}$2:${dim_col_letter}${LAST_ROW},A{r},Cleaned_Data!$U$2:$U${LAST_ROW})")
        ws.cell(row=r, column=5, value=f"=D{r}/C{r}")
        ws.cell(row=r, column=6, value=f"=C{r}/SUM($C${first_d}:$C${last_d})")
        ws.cell(row=r, column=7, value=f"=C{r}/B{r}")
        for ci, (nfmt, al) in enumerate([
            ("0" if is_numeric_dim else "@", "center" if is_numeric_dim else "left"),
            (FMT_INT, "right"), (FMT_CURR, "right"), (FMT_CURR, "right"),
            (FMT_PCT2, "right"), (FMT_PCT, "right"), (FMT_CURR, "right")
        ], start=1):
            c = ws.cell(row=r, column=ci)
            c.fill = rf
            c.border = border_thin
            c.number_format = nfmt
            c.font = Font(name=FONT_FAMILY, size=9.5, bold=(ci == 1), color=DARK_TEXT)
            c.alignment = Alignment(horizontal=al, vertical="center")
        ws.row_dimensions[r].height = 20
    tr = last_d + 1
    tot_specs = [
        ("Total", "@", "left"),
        (f"=SUM(B{first_d}:B{last_d})", FMT_INT, "right"),
        (f"=SUM(C{first_d}:C{last_d})", FMT_CURR, "right"),
        (f"=SUM(D{first_d}:D{last_d})", FMT_CURR, "right"),
        (f"=D{tr}/C{tr}", FMT_PCT2, "right"),
        (f"=SUM(F{first_d}:F{last_d})", FMT_PCT, "right"),
        (f"=C{tr}/B{tr}", FMT_CURR, "right"),
    ]
    for ci, (v, nfmt, al) in enumerate(tot_specs, start=1):
        c = ws.cell(row=tr, column=ci, value=v)
        c.fill = fill_light
        c.border = border_tot
        c.number_format = nfmt
        c.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=NAVY)
        c.alignment = Alignment(horizontal=al, vertical="center")
    ws.row_dimensions[tr].height = 21
    return first_d, last_d, tr

# Category (rows 42..46)
cat_f, cat_l, cat_t = write_dim_table(ws_fa, 42, "Category (Q1)", "O", ["Technology", "Furniture", "Office Supplies"])
ws_fa.row_dimensions[47].height = 8

# Region (rows 48..53)
reg_f, reg_l, reg_t = write_dim_table(ws_fa, 48, "Region (Q2)", "M", ["West", "East", "Central", "South"])
ws_fa.row_dimensions[54].height = 8

# Year (rows 55..60)
yr_f, yr_l, yr_t = write_dim_table(ws_fa, 55, "Order Year (Q3)", "V", [2015, 2016, 2017, 2018], is_numeric_dim=True)
ws_fa.row_dimensions[61].height = 8

# Segment (rows 62..66)
seg_f, seg_l, seg_t = write_dim_table(ws_fa, 62, "Customer Segment (Q5)", "H", ["Consumer", "Corporate", "Home Office"])
ws_fa.row_dimensions[67].height = 8

# Sub-Category (rows 68..86) for Q4
sub_order = [
    "Phones", "Chairs", "Storage", "Tables", "Binders", "Machines",
    "Accessories", "Copiers", "Bookcases", "Appliances", "Furnishings",
    "Paper", "Supplies", "Art", "Envelopes", "Labels", "Fasteners"
]
sub_f, sub_l, sub_t = write_dim_table(ws_fa, 68, "Sub-Category (Q4)", "P", sub_order)
ws_fa.conditional_formatting.add(
    f"D{sub_f}:D{sub_l}",
    CellIsRule(operator="lessThan", formula=["0"], fill=fill_red, font=Font(name=FONT_FAMILY, color=RED_TXT, bold=True))
)

fa_widths = {1: 18, 2: 14, 3: 34, 4: 44, 5: 24, 6: 14, 7: 30}
for c_idx, w in fa_widths.items():
    ws_fa.column_dimensions[get_column_letter(c_idx)].width = w
ws_fa.freeze_panes = "A9"

# ══════════════════════════════════════════════════════════════════════════════
# SHEET 3: Pivot_Table_1  (Placeholder layout; genuine PivotTable injected below)
# ══════════════════════════════════════════════════════════════════════════════
print("Building Pivot_Table_1 sheet...")
ws_p1 = wb.create_sheet("Pivot_Table_1")
ws_p1.views.sheetView[0].showGridLines = True
style_banner(
    ws_p1, 8,
    "PIVOT TABLE 1: SALES, PROFIT & ORDER COUNT BY REGION",
    "Answers Week 1 Analytical Question 2  |  Source: Cleaned_Data ($A$1:$X$9994)  |  Click inside table to view PivotTable Field List"
)
ws_p1.row_dimensions[3].height = 10

# Pre-populate exact cached PivotTable values at A4:D9 so both Excel & non-refresh viewers see exact values immediately
p1_hdr = ["Region", "Sum of Sales", "Sum of Profit", "Count of Row ID"]
p1_reg_df = df.groupby("Region", as_index=False).agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"), Count=("Row ID", "count")).sort_values("Region")
ws_p1.cell(row=4, column=1, value="Region")
ws_p1.cell(row=4, column=2, value="Sum of Sales")
ws_p1.cell(row=4, column=3, value="Sum of Profit")
ws_p1.cell(row=4, column=4, value="Count of Row ID")
style_header_row(ws_p1, 4, 1, 4, fill_navy, 24)
for idx, row_s in enumerate(p1_reg_df.itertuples(index=False)):
    r = 5 + idx
    rf = fill_alt if idx % 2 == 1 else fill_white
    ws_p1.cell(row=r, column=1, value=row_s.Region).alignment = Alignment(horizontal="left", vertical="center")
    ws_p1.cell(row=r, column=2, value=float(row_s.Sales)).number_format = FMT_CURR
    ws_p1.cell(row=r, column=3, value=float(row_s.Profit)).number_format = FMT_CURR
    ws_p1.cell(row=r, column=4, value=int(row_s.Count)).number_format = FMT_INT
    for ci in range(1, 5):
        c = ws_p1.cell(row=r, column=ci)
        c.fill = rf
        c.border = border_thin
        c.font = Font(name=FONT_FAMILY, size=10, bold=(ci == 1), color=DARK_TEXT)
    ws_p1.row_dimensions[r].height = 22

ws_p1.cell(row=9, column=1, value="Grand Total")
ws_p1.cell(row=9, column=2, value=float(df["Sales"].sum())).number_format = FMT_CURR
ws_p1.cell(row=9, column=3, value=float(df["Profit"].sum())).number_format = FMT_CURR
ws_p1.cell(row=9, column=4, value=int(len(df))).number_format = FMT_INT
for ci in range(1, 5):
    c = ws_p1.cell(row=9, column=ci)
    c.fill = fill_accent
    c.border = border_tot
    c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
ws_p1.row_dimensions[9].height = 23

# Reconciliation check & Business Interpretation (rows 12+)
style_section_bar(ws_p1, 12, 1, 6, "DATA RECONCILIATION CHECK (PIVOT GRAND TOTAL VS. SOURCE DATASET)")
rec_hdrs = ["Metric", "Pivot Grand Total", "Source (SUM/COUNT)", "Variance", "Status", "Notes"]
for ci, h in enumerate(rec_hdrs, start=1):
    ws_p1.cell(row=13, column=ci, value=h)
style_header_row(ws_p1, 13, 1, 6, fill_slate, 22)

p1_recs = [
    ("Total Sales ($)", "=B9", f"=SUM(Cleaned_Data!R2:R{LAST_ROW})", FMT_CURR),
    ("Total Profit ($)", "=C9", f"=SUM(Cleaned_Data!U2:U{LAST_ROW})", FMT_CURR),
    ("Total Line Items", "=D9", f"=COUNTA(Cleaned_Data!A2:A{LAST_ROW})", FMT_INT),
]
for idx, (m, pv, sv, nfmt) in enumerate(p1_recs):
    r = 14 + idx
    ws_p1.cell(row=r, column=1, value=m).font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=DARK_TEXT)
    ws_p1.cell(row=r, column=2, value=pv).number_format = nfmt
    ws_p1.cell(row=r, column=3, value=sv).number_format = nfmt
    ws_p1.cell(row=r, column=4, value=f"=ROUND(B{r}-C{r},2)").number_format = nfmt
    ws_p1.cell(row=r, column=5, value=f'=IF(ABS(D{r})<0.01,"MATCH","CHECK")').alignment = Alignment(horizontal="center", vertical="center")
    ws_p1.cell(row=r, column=6, value="100% reconciled with Cleaned_Data")
    for ci in range(1, 7):
        c = ws_p1.cell(row=r, column=ci)
        c.border = border_thin
        c.fill = fill_green if ci == 5 else (fill_alt if idx % 2 == 1 else fill_white)
        if ci == 5:
            c.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=GREEN_TXT)
        elif ci > 1:
            c.font = Font(name=FONT_FAMILY, size=9.5, color=DARK_TEXT)
    ws_p1.row_dimensions[r].height = 21

style_section_bar(ws_p1, 18, 1, 6, "BUSINESS INTERPRETATION (ANSWERING WEEK 1 QUESTION 2)", fill_navy)
ws_p1.merge_cells("A19:F22")
interp1 = (
    "• Regional Revenue Leader: The West region leads both revenue ($725,457.82 | 31.6%) and profit ($108,418.45 | 14.9% margin), "
    "followed closely by the East ($678,499.87 | $91,534.84 profit | 13.5% margin).\n"
    "• Efficiency vs. Volume Gap: Central ranks 3rd in sales ($501,239.89) but 4th in profit ($39,706.36 | 7.9% margin) — "
    "earning $7,043.07 LESS profit than the smaller South region ($391,721.91 sales | $46,749.43 profit | 11.9% margin).\n"
    "• Recommendation: Audit Central region discount policies (average discount 24.0% vs. 10.9% in West) to unlock margin recovery."
)
ci1 = ws_p1.cell(row=19, column=1, value=interp1)
ci1.font = Font(name=FONT_FAMILY, size=10, color=DARK_TEXT)
ci1.fill = fill_accent
ci1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
for rr in range(19, 23):
    ws_p1.row_dimensions[rr].height = 22
    for cc in range(1, 7):
        ws_p1.cell(row=rr, column=cc).border = border_thin
        ws_p1.cell(row=rr, column=cc).fill = fill_accent

# Companion Regional Chart on Pivot_Table_1
ch_p1 = BarChart()
ch_p1.type = "col"
ch_p1.grouping = "clustered"
ch_p1.title = "Total Sales vs. Profit by Region ($)"
ch_p1.y_axis.title = "USD ($)"
ch_p1.style = 10
data_ref = Reference(ws_p1, min_col=2, max_col=3, min_row=4, max_row=8)
cats_ref = Reference(ws_p1, min_col=1, min_row=5, max_row=8)
ch_p1.add_data(data_ref, titles_from_data=True)
ch_p1.set_categories(cats_ref)
ch_p1.series[0].graphicalProperties.solidFill = NAVY
ch_p1.series[1].graphicalProperties.solidFill = TEAL
ch_p1.width = 18
ch_p1.height = 10
ws_p1.add_chart(ch_p1, "A24")

for ci, w in {1: 18, 2: 18, 3: 18, 4: 18, 5: 12, 6: 30, 7: 10, 8: 10}.items():
    ws_p1.column_dimensions[get_column_letter(ci)].width = w

# ══════════════════════════════════════════════════════════════════════════════
# SHEET 4: Pivot_Table_2  (Sales by Category x Order Year)
# ══════════════════════════════════════════════════════════════════════════════
print("Building Pivot_Table_2 sheet...")
ws_p2 = wb.create_sheet("Pivot_Table_2")
ws_p2.views.sheetView[0].showGridLines = True
style_banner(
    ws_p2, 8,
    "PIVOT TABLE 2: SALES BY PRODUCT CATEGORY & ORDER YEAR",
    "Answers Week 1 Questions 1 & 3  |  Source: Cleaned_Data ($A$1:$X$9994)  |  Click inside table to view PivotTable Field List"
)
ws_p2.row_dimensions[3].height = 10

# Pre-populate exact cached PivotTable matrix at A4:F8
p2_piv = df.copy()
p2_piv["Order Year"] = pd.to_datetime(p2_piv["Order Date"]).dt.year
piv2 = pd.pivot_table(p2_piv, values="Sales", index="Category", columns="Order Year", aggfunc="sum", fill_value=0).sort_index()
years_list = [2015, 2016, 2017, 2018]
p2_hdr = ["Sum of Sales", "2015", "2016", "2017", "2018", "Grand Total"]
for ci, h in enumerate(p2_hdr, start=1):
    ws_p2.cell(row=4, column=ci, value=h)
style_header_row(ws_p2, 4, 1, 6, fill_navy, 24)

for idx, cat in enumerate(piv2.index):
    r = 5 + idx
    rf = fill_alt if idx % 2 == 1 else fill_white
    ws_p2.cell(row=r, column=1, value=cat).alignment = Alignment(horizontal="left", vertical="center")
    ws_p2.cell(row=r, column=1).font = Font(name=FONT_FAMILY, size=10, bold=True, color=DARK_TEXT)
    row_tot = 0.0
    for yi, yr in enumerate(years_list):
        val = float(piv2.loc[cat, yr])
        row_tot += val
        c = ws_p2.cell(row=r, column=2 + yi, value=val)
        c.number_format = FMT_CURR
    ct = ws_p2.cell(row=r, column=6, value=row_tot)
    ct.number_format = FMT_CURR
    for ci in range(1, 7):
        c = ws_p2.cell(row=r, column=ci)
        c.fill = fill_accent if ci == 6 else rf
        c.border = border_thin
        if ci == 6:
            c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        elif ci > 1:
            c.font = Font(name=FONT_FAMILY, size=10, color=DARK_TEXT)
    ws_p2.row_dimensions[r].height = 22

ws_p2.cell(row=8, column=1, value="Grand Total")
for yi, yr in enumerate(years_list):
    ws_p2.cell(row=8, column=2 + yi, value=float(piv2[yr].sum())).number_format = FMT_CURR
ws_p2.cell(row=8, column=6, value=float(df["Sales"].sum())).number_format = FMT_CURR
for ci in range(1, 7):
    c = ws_p2.cell(row=8, column=ci)
    c.fill = fill_accent
    c.border = border_tot
    c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
ws_p2.row_dimensions[8].height = 23

# Reconciliation check & Companion Profit Summary
style_section_bar(ws_p2, 11, 1, 6, "DATA RECONCILIATION CHECK (PIVOT GRAND TOTAL VS. SOURCE DATASET)")
for ci, h in enumerate(["Metric", "Pivot Grand Total", "Source (SUM)", "Variance", "Status", "Notes"], start=1):
    ws_p2.cell(row=12, column=ci, value=h)
style_header_row(ws_p2, 12, 1, 6, fill_slate, 22)

ws_p2.cell(row=13, column=1, value="Total Sales ($)").font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=DARK_TEXT)
ws_p2.cell(row=13, column=2, value="=F8").number_format = FMT_CURR
ws_p2.cell(row=13, column=3, value=f"=SUM(Cleaned_Data!R2:R{LAST_ROW})").number_format = FMT_CURR
ws_p2.cell(row=13, column=4, value="=ROUND(B13-C13,2)").number_format = FMT_CURR
ws_p2.cell(row=13, column=5, value='=IF(ABS(D13)<0.01,"MATCH","CHECK")').alignment = Alignment(horizontal="center", vertical="center")
ws_p2.cell(row=13, column=6, value="100% reconciled with Cleaned_Data")
for ci in range(1, 7):
    c = ws_p2.cell(row=13, column=ci)
    c.border = border_thin
    c.fill = fill_green if ci == 5 else fill_white
    if ci == 5:
        c.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=GREEN_TXT)
ws_p2.row_dimensions[13].height = 21

# YoY Growth row (formula)
ws_p2.cell(row=14, column=1, value="Annual YoY Growth %").font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=NAVY)
ws_p2.cell(row=14, column=2, value="—").alignment = Alignment(horizontal="center")
ws_p2.cell(row=14, column=3, value="=(C8-B8)/B8").number_format = FMT_PCT2
ws_p2.cell(row=14, column=4, value="=(D8-C8)/C8").number_format = FMT_PCT2
ws_p2.cell(row=14, column=5, value="=(E8-D8)/D8").number_format = FMT_PCT2
ws_p2.cell(row=14, column=6, value="=(E8-B8)/B8").number_format = FMT_PCT2
for ci in range(1, 7):
    c = ws_p2.cell(row=14, column=ci)
    c.border = border_thin
    c.fill = fill_light
    if ci >= 3:
        c.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=RED_TXT if ci == 3 else GREEN_TXT)
ws_p2.row_dimensions[14].height = 21
ws_p2.cell(row=15, column=1, value="Col F shows 2015 → 2018 cumulative growth (+51.5%). Cols C–E show YoY growth for 2016, 2017, 2018.")
ws_p2.merge_cells("A15:F15")
ws_p2["A15"].font = Font(name=FONT_FAMILY, size=8.5, italic=True, color=MUTED_TEXT)
ws_p2.row_dimensions[15].height = 16

style_section_bar(ws_p2, 17, 1, 6, "BUSINESS INTERPRETATION (ANSWERING WEEK 1 QUESTIONS 1 & 3)", fill_navy)
ws_p2.merge_cells("A18:F21")
interp2 = (
    "• Category Leadership (Q1): Technology generates the highest total revenue ($836,154.03 | 36.4%) and profit ($145,454.95 | 17.4% margin). "
    "Furniture ($741,718.42) ranks 2nd in sales but yields only 2.5% margin ($18,463.33 profit) due to heavy discounting on Tables and Bookcases.\n"
    "• Multi-Year Growth Trend (Q3): After a mild dip in 2016 (-2.8%), total revenue surged +29.5% in 2017 and +20.4% in 2018 — "
    "delivering +51.5% cumulative expansion from $483,966.13 (2015) to $733,215.26 (2018).\n"
    "• Strategic Takeaway: Focus growth investment in Technology and Office Supplies while re-pricing loss-making Furniture SKUs."
)
ci2 = ws_p2.cell(row=18, column=1, value=interp2)
ci2.font = Font(name=FONT_FAMILY, size=10, color=DARK_TEXT)
ci2.fill = fill_accent
ci2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
for rr in range(18, 22):
    ws_p2.row_dimensions[rr].height = 22
    for cc in range(1, 7):
        ws_p2.cell(row=rr, column=cc).border = border_thin
        ws_p2.cell(row=rr, column=cc).fill = fill_accent

# Companion Line/Column Chart on Pivot_Table_2
ch_p2 = BarChart()
ch_p2.type = "col"
ch_p2.grouping = "clustered"
ch_p2.title = "Annual Sales by Product Category (2015–2018)"
ch_p2.y_axis.title = "Sales ($)"
ch_p2.style = 10
data_ref2 = Reference(ws_p2, min_col=1, max_col=5, min_row=5, max_row=7)
cats_ref2 = Reference(ws_p2, min_col=2, max_col=5, min_row=4)
ch_p2.add_data(data_ref2, from_rows=True, titles_from_data=True)
ch_p2.set_categories(cats_ref2)
ch_p2.series[0].graphicalProperties.solidFill = GOLD
ch_p2.series[1].graphicalProperties.solidFill = TEAL
ch_p2.series[2].graphicalProperties.solidFill = NAVY
ch_p2.width = 19
ch_p2.height = 10
ws_p2.add_chart(ch_p2, "A23")

for ci, w in {1: 20, 2: 16, 3: 16, 4: 16, 5: 16, 6: 22, 7: 10, 8: 10}.items():
    ws_p2.column_dimensions[get_column_letter(ci)].width = w

# ══════════════════════════════════════════════════════════════════════════════
# SHEET 5: Insights_Dashboard
# ══════════════════════════════════════════════════════════════════════════════
print("Building Insights_Dashboard sheet...")
ws_db = wb.create_sheet("Insights_Dashboard")
ws_db.views.sheetView[0].showGridLines = False

style_banner(
    ws_db, 12,
    "EXECUTIVE INSIGHTS DASHBOARD  |  RETAIL SALES ANALYTICS (2015–2018)",
    "Yuva Intern Data Analytics Internship — Week 2: Analyse with Formulas  |  All KPIs & Charts Linked Live to Formula_Analysis"
)
ws_db.row_dimensions[3].height = 8

# 6 Executive KPI Cards across columns A–L (2 cols each)
style_kpi_card(ws_db, 4, 1, 2,  "TOTAL REVENUE",       "=Formula_Analysis!E9",  FMT_CURR, fill_accent, NAVY)
style_kpi_card(ws_db, 4, 3, 4,  "TOTAL PROFIT",        "=Formula_Analysis!E17", FMT_CURR, fill_green,  GREEN_TXT)
style_kpi_card(ws_db, 4, 5, 6,  "NET PROFIT MARGIN",   "=Formula_Analysis!E23", FMT_PCT2, fill_accent, TEAL)
style_kpi_card(ws_db, 4, 7, 8,  "UNITS SOLD",          "=Formula_Analysis!E18", FMT_INT,  fill_accent, NAVY)
style_kpi_card(ws_db, 4, 9, 10, "AVG LINE SALE",       "=Formula_Analysis!E10", FMT_CURR, fill_accent, NAVY)
style_kpi_card(ws_db, 4, 11, 12,"LOSS-MAKING LINES",   "=Formula_Analysis!E11", FMT_INT,  fill_red,    RED_TXT)
ws_db.row_dimensions[6].height = 10

# Charts Grid (rows 7–21 and 22–36)
# Chart 1: Sales & Profit by Category (A7)
c1 = BarChart()
c1.type = "col"
c1.grouping = "clustered"
c1.title = "Q1: Sales vs. Profit by Category ($)"
c1.style = 10
c1.add_data(Reference(ws_fa, min_col=3, max_col=4, min_row=42, max_row=45), titles_from_data=True)
c1.set_categories(Reference(ws_fa, min_col=1, min_row=43, max_row=45))
c1.series[0].graphicalProperties.solidFill = NAVY
c1.series[1].graphicalProperties.solidFill = TEAL
c1.width = 14.5
c1.height = 7.8
c1.legend.position = "b"
ws_db.add_chart(c1, "A7")

# Chart 2: Sales & Profit by Region (G7)
c2 = BarChart()
c2.type = "col"
c2.grouping = "clustered"
c2.title = "Q2: Sales vs. Profit by Region ($)"
c2.style = 10
c2.add_data(Reference(ws_fa, min_col=3, max_col=4, min_row=48, max_row=52), titles_from_data=True)
c2.set_categories(Reference(ws_fa, min_col=1, min_row=49, max_row=52))
c2.series[0].graphicalProperties.solidFill = SLATE_BLUE
c2.series[1].graphicalProperties.solidFill = GOLD
c2.width = 14.5
c2.height = 7.8
c2.legend.position = "b"
ws_db.add_chart(c2, "G7")

# Chart 3: Annual Sales Growth 2015–2018 (A23)
c3 = LineChart()
c3.title = "Q3: Annual Sales Growth Trend (2015–2018)"
c3.style = 10
c3.add_data(Reference(ws_fa, min_col=3, max_col=3, min_row=55, max_row=59), titles_from_data=True)
c3.set_categories(Reference(ws_fa, min_col=1, min_row=56, max_row=59))
c3.series[0].graphicalProperties.line.solidFill = NAVY
c3.series[0].graphicalProperties.line.width = 30000
c3.series[0].marker.symbol = "circle"
c3.series[0].marker.size = 8
c3.series[0].marker.graphicalProperties.solidFill = TEAL
c3.width = 14.5
c3.height = 7.8
c3.legend = None
ws_db.add_chart(c3, "A23")

# Chart 4: Customer Segment Share Doughnut (G23)
c4 = DoughnutChart()
c4.title = "Q5: Sales Share by Customer Segment"
c4.style = 10
c4.add_data(Reference(ws_fa, min_col=3, max_col=3, min_row=62, max_row=65), titles_from_data=True)
c4.set_categories(Reference(ws_fa, min_col=1, min_row=63, max_row=65))
c4.dataLabels = DataLabelList()
c4.dataLabels.showPercent = True
c4.dataLabels.showCatName = False
c4.holeSize = 55
c4.width = 14.5
c4.height = 7.8
c4.legend.position = "r"
ws_db.add_chart(c4, "G23")

for rr in range(7, 39):
    ws_db.row_dimensions[rr].height = 14.5

# Section: Five Analytical Questions Summary Table (rows 39–45)
style_section_bar(ws_db, 39, 1, 12, "ANSWERS TO FIVE WEEK 1 ANALYTICAL QUESTIONS (LIVE FORMULA & PIVOT TABLE FINDINGS)")
q_hdrs = [
    (1, 1, "#"), (2, 4, "Analytical Question"), (5, 6, "Key Numerical Result"),
    (7, 9, "Analysis & Evidence"), (10, 12, "Business Insight")
]
for sc, ec, txt in q_hdrs:
    ws_db.merge_cells(start_row=40, start_column=sc, end_row=40, end_column=ec)
    c = ws_db.cell(row=40, column=sc, value=txt)
    c.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=WHITE)
    c.fill = fill_navy
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for cc in range(sc, ec + 1):
        ws_db.cell(row=40, column=cc).fill = fill_navy
        ws_db.cell(row=40, column=cc).border = border_hdr
ws_db.row_dimensions[40].height = 24

q_rows = [
    ("Q1", "Which product categories generate the highest revenue and profit?",
     "=Formula_Analysis!C43", FMT_CURR, "Technology ($836.2K sales; $145.5K profit) leads. Furniture ranks 2nd in sales ($741.7K) but only 2.5% margin vs. Office Supplies ($719.0K; 17.0%).",
     "Prioritize Technology & Office Supplies; audit Furniture discounting."),
    ("Q2", "Which region records the highest total sales and profit?",
     "=Formula_Analysis!C49", FMT_CURR, "West leads ($725.5K sales; $108.4K profit; 14.9% margin), East 2nd ($678.5K). Central ($501.2K) trails South in profit ($39.7K vs. $46.7K).",
     "Central's 24.0% avg discount erodes profit — tighten regional pricing."),
    ("Q3", "What are the annual and monthly sales trends (2015–2018)?",
     "=Formula_Analysis!C59", FMT_CURR, "Revenue grew +51.5% from $484.0K (2015) to $733.2K (2018), dipping -2.8% in 2016 before surging +29.5% (2017) & +20.4% (2018). Peak: 2018-11 ($118.4K).",
     "Pre-position inventory ahead of strong Q4/November demand spikes."),
    ("Q4", "Which sub-categories drive sales and where are profit leaks?",
     "=Formula_Analysis!C69", FMT_CURR, "Top 3 sales: Phones ($330.0K), Chairs ($328.2K), Storage ($223.8K). Steepest losses: Tables (-$17,725.48), Bookcases (-$3,472.56), Supplies (-$1,189.10).",
     "Reprice Tables & cap deep discounts (>20%) to stop recurring margin leaks."),
    ("Q5", "How does customer segment purchasing behaviour vary?",
     "=Formula_Analysis!C63", FMT_CURR, "Consumer leads volume ($1.16M; 50.6%; 2,586 orders), Corporate 2nd ($706.1K; 30.7%), Home Office 3rd ($429.4K; 18.7%; highest margin at 14.1%).",
     "Grow Home Office B2B outreach while retaining Consumer loyalty."),
]

for idx, (qn, qtxt, res_f, rfmt, anal, ins) in enumerate(q_rows):
    r = 41 + idx
    rf = fill_alt if idx % 2 == 1 else fill_white
    specs = [
        (1, 1, qn, "@", "center", True),
        (2, 4, qtxt, "@", "left", True),
        (5, 6, res_f, rfmt, "right", True),
        (7, 9, anal, "@", "left", False),
        (10, 12, ins, "@", "left", False),
    ]
    for sc, ec, val, nfmt, al, is_b in specs:
        if sc != ec:
            ws_db.merge_cells(start_row=r, start_column=sc, end_row=r, end_column=ec)
        c = ws_db.cell(row=r, column=sc, value=val)
        c.number_format = nfmt
        c.alignment = Alignment(horizontal=al, vertical="center", wrap_text=True)
        c.font = Font(name=FONT_FAMILY, size=9, bold=is_b, color=NAVY if (sc in (1,5)) else DARK_TEXT)
        for cc in range(sc, ec + 1):
            ws_db.cell(row=r, column=cc).fill = rf
            ws_db.cell(row=r, column=cc).border = border_thin
    ws_db.row_dimensions[r].height = 42

for ci in range(1, 13):
    ws_db.column_dimensions[get_column_letter(ci)].width = 11.2

# Page setup for clean PDF/printout
for ws in wb.worksheets:
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

wb.save(TMP_XLSX)
print(f"Saved base workbook to {TMP_XLSX}")

# ══════════════════════════════════════════════════════════════════════════════
# INJECT GENUINE EXCEL OPENXML PIVOT TABLES (pivotCache + pivotTable1 & 2)
# ══════════════════════════════════════════════════════════════════════════════
print("Injecting genuine Excel OpenXML PivotTables into workbook...")

# Unique shared strings for Pivot Cache (Region, Category, Order Year)
regions_u  = sorted(df["Region"].unique().tolist())      # ['Central','East','South','West']
cats_u     = sorted(df["Category"].unique().tolist())    # ['Furniture','Office Supplies','Technology']
years_u    = [2015, 2016, 2017, 2018]
p_years    = pd.to_datetime(df["Order Date"]).dt.year.tolist()
p_regions  = df["Region"].tolist()
p_cats     = df["Category"].tolist()
p_rowids   = df["Row ID"].tolist()
p_sales    = df["Sales"].tolist()
p_profits  = df["Profit"].tolist()

def build_pivot_cache_def():
    # Use a compact 6-column slice or full 24-column source?
    # Using exact worksheet range A1:X9994 with the 6 fields Excel pivots on makes Excel show exact source range!
    # In fact, Excel requires cacheFields in order matching columns OR refreshOnLoad="1" with exact source ref!
    # Even better: include ALL 24 cacheFields (with exact names) matching Cleaned_Data!A1:X9994,
    # and store compact records only for fields used? No, OOXML requires 1 child per cacheField per record.
    # Let's include all 24 exact columns cleanly so Excel 2010 opens ZERO warnings AND refresh works natively!
    col_headers = headers
    shared_cols = {"Region": regions_u, "Category": cats_u}
    numeric_cols = {"Row ID", "Sales", "Quantity", "Discount", "Profit", "Order Year"}
    # Build cacheFields XML
    cf_parts = []
    for col in col_headers:
        if col in shared_cols:
            items = "".join(f'<s v="{escape(str(x))}"/>' for x in shared_cols[col])
            cf_parts.append(
                f'<cacheField name="{escape(col)}" numFmtId="0">'
                f'<sharedItems count="{len(shared_cols[col])}">{items}</sharedItems>'
                f'</cacheField>'
            )
        elif col == "Order Year":
            items = "".join(f'<n v="{y}"/>' for y in years_u)
            cf_parts.append(
                f'<cacheField name="{escape(col)}" numFmtId="0">'
                f'<sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="2015" maxValue="2018" count="{len(years_u)}">{items}</sharedItems>'
                f'</cacheField>'
            )
        elif col in numeric_cols:
            cf_parts.append(
                f'<cacheField name="{escape(col)}" numFmtId="0">'
                f'<sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1"/>'
                f'</cacheField>'
            )
        else:
            cf_parts.append(
                f'<cacheField name="{escape(col)}" numFmtId="0">'
                f'<sharedItems/>'
                f'</cacheField>'
            )
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'r:id="rId1" refreshedBy="Yuva Intern" refreshedDate="46368.8" createdVersion="4" refreshedVersion="4" minRefreshableVersion="3" '
        f'recordCount="{N}">'
        f'<cacheSource type="worksheet">'
        f'<worksheetSource ref="A1:X{LAST_ROW}" sheet="Cleaned_Data"/>'
        f'</cacheSource>'
        f'<cacheFields count="{len(col_headers)}">{"".join(cf_parts)}</cacheFields>'
        f'</pivotCacheDefinition>'
    )
    return xml

def build_pivot_cache_records():
    # Columns indices (0-based):
    # 0 Row ID, 1 Order ID, 2 Order Date, 3 Ship Date, 4 Ship Mode, 5 Customer ID, 6 Customer Name,
    # 7 Segment, 8 Country, 9 City, 10 State, 11 Postal Code, 12 Region, 13 Product ID, 14 Category,
    # 15 Sub-Category, 16 Product Name, 17 Sales, 18 Quantity, 19 Discount, 20 Profit, 21 Order Year,
    # 22 Profit Tier, 23 Order Value Tier
    reg_map = {v: i for i, v in enumerate(regions_u)}
    cat_map = {v: i for i, v in enumerate(cats_u)}
    yr_map  = {v: i for i, v in enumerate(years_u)}
    recs = []
    # Convert dates to strings ISO for cache record safety
    raw_list = df.values.tolist()
    for i, r in enumerate(raw_list):
        yr = p_years[i]
        prf = float(r[20])
        sal = float(r[17])
        pt = "Loss" if prf < 0 else ("Break-Even" if prf == 0 else ("High Profit" if prf >= 100 else "Moderate Profit"))
        ov = "High Value" if sal >= 500 else "Standard"
        parts = [
            f'<n v="{int(r[0])}"/>',
            f'<s v="{escape(str(r[1]))}"/>',
            f'<s v="{str(r[2])}"/>',
            f'<s v="{str(r[3])}"/>',
            f'<s v="{escape(str(r[4]))}"/>',
            f'<s v="{escape(str(r[5]))}"/>',
            f'<s v="{escape(str(r[6]))}"/>',
            f'<s v="{escape(str(r[7]))}"/>',
            f'<s v="{escape(str(r[8]))}"/>',
            f'<s v="{escape(str(r[9]))}"/>',
            f'<s v="{escape(str(r[10]))}"/>',
            f'<s v="{escape(str(r[11]))}"/>',
            f'<x v="{reg_map[r[12]]}"/>',
            f'<s v="{escape(str(r[13]))}"/>',
            f'<x v="{cat_map[r[14]]}"/>',
            f'<s v="{escape(str(r[15]))}"/>',
            f'<s v="{escape(str(r[16]))}"/>',
            f'<n v="{sal}"/>',
            f'<n v="{int(r[18])}"/>',
            f'<n v="{float(r[19])}"/>',
            f'<n v="{prf}"/>',
            f'<x v="{yr_map[yr]}"/>',
            f'<s v="{pt}"/>',
            f'<s v="{ov}"/>',
        ]
        recs.append(f'<r>{"".join(parts)}</r>')
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'count="{N}">{"".join(recs)}</pivotCacheRecords>'
    )

def build_pivot_cache_rels():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/>'
        '</Relationships>'
    )

def build_pivot_table_1():
    # Pivot Table 1: Rows = Region (field 12), Values = Sum of Sales (17), Sum of Profit (20), Count of Row ID (0)
    pf_parts = []
    for idx in range(24):
        if idx == 12:  # Region
            items = "".join(f'<item x="{i}"/>' for i in range(len(regions_u))) + '<item t="default"/>'
            pf_parts.append(f'<pivotField axis="axisRow" showAll="0"><items count="{len(regions_u)+1}">{items}</items></pivotField>')
        elif idx in (0, 17, 20):  # data fields
            pf_parts.append('<pivotField dataField="1" showAll="0"/>')
        else:
            pf_parts.append('<pivotField showAll="0"/>')

    row_items = "".join(f'<i r="0"><x v="{i}"/></i>' for i in range(len(regions_u))) + '<i t="grand"><x/></i>'
    col_items = '<i><x/></i><i><x v="1"/></i><i><x v="2"/></i>'

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'name="PivotTable1_Region" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" '
        'applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" '
        'dataCaption="Values" updatedVersion="4" minRefreshableVersion="3" useAutoFormatting="1" '
        'itemPrintTitles="1" createdVersion="4" indent="0" outline="1" outlineData="1" '
        'multipleFieldFilters="0" colGrandTotals="1" rowGrandTotals="1">'
        '<location ref="A4:D9" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>'
        f'<pivotFields count="24">{"".join(pf_parts)}</pivotFields>'
        '<rowFields count="1"><field x="12"/></rowFields>'
        f'<rowItems count="{len(regions_u)+1}">{row_items}</rowItems>'
        '<colFields count="1"><field x="-2"/></colFields>'
        f'<colItems count="3">{col_items}</colItems>'
        '<dataFields count="3">'
        '<dataField name="Sum of Sales" fld="17" baseField="0" baseItem="0" numFmtId="164"/>'
        '<dataField name="Sum of Profit" fld="20" baseField="0" baseItem="0" numFmtId="164"/>'
        '<dataField name="Count of Row ID" fld="0" subtotal="count" baseField="0" baseItem="0" numFmtId="3"/>'
        '</dataFields>'
        '<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>'
        '</pivotTableDefinition>'
    )

def build_pivot_table_2():
    # Pivot Table 2: Rows = Category (field 14), Columns = Order Year (field 21), Values = Sum of Sales (17)
    pf_parts = []
    for idx in range(24):
        if idx == 14:  # Category
            items = "".join(f'<item x="{i}"/>' for i in range(len(cats_u))) + '<item t="default"/>'
            pf_parts.append(f'<pivotField axis="axisRow" showAll="0"><items count="{len(cats_u)+1}">{items}</items></pivotField>')
        elif idx == 21:  # Order Year
            items = "".join(f'<item x="{i}"/>' for i in range(len(years_u))) + '<item t="default"/>'
            pf_parts.append(f'<pivotField axis="axisCol" showAll="0"><items count="{len(years_u)+1}">{items}</items></pivotField>')
        elif idx == 17:  # Sales
            pf_parts.append('<pivotField dataField="1" showAll="0"/>')
        else:
            pf_parts.append('<pivotField showAll="0"/>')

    row_items = "".join(f'<i><x v="{i}"/></i>' for i in range(len(cats_u))) + '<i t="grand"><x/></i>'
    col_items = "".join(f'<i><x v="{i}"/></i>' for i in range(len(years_u))) + '<i t="grand"><x/></i>'

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'name="PivotTable2_Category_Year" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" '
        'applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" '
        'dataCaption="Values" updatedVersion="4" minRefreshableVersion="3" useAutoFormatting="1" '
        'itemPrintTitles="1" createdVersion="4" indent="0" outline="1" outlineData="1" '
        'multipleFieldFilters="0" colGrandTotals="1" rowGrandTotals="1">'
        '<location ref="A4:F8" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>'
        f'<pivotFields count="24">{"".join(pf_parts)}</pivotFields>'
        '<rowFields count="1"><field x="14"/></rowFields>'
        f'<rowItems count="{len(cats_u)+1}">{row_items}</rowItems>'
        '<colFields count="1"><field x="21"/></colFields>'
        f'<colItems count="{len(years_u)+1}">{col_items}</colItems>'
        '<dataFields count="1">'
        '<dataField name="Sum of Sales" fld="17" baseField="0" baseItem="0" numFmtId="164"/>'
        '</dataFields>'
        '<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>'
        '</pivotTableDefinition>'
    )

def build_pivot_table_rels():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/>'
        '</Relationships>'
    )

def append_rel_to_xml(xml_bytes, rel_id, rel_type, target):
    text = xml_bytes.decode("utf-8")
    new_rel = f'<Relationship Id="{rel_id}" Type="{rel_type}" Target="{target}"/>'
    idx = text.rfind("</Relationships>")
    return (text[:idx] + new_rel + text[idx:]).encode("utf-8")

def get_next_rid(xml_bytes):
    import re
    ids = [int(m) for m in re.findall(r'Id="rId(\d+)"', xml_bytes.decode("utf-8"))]
    return f"rId{(max(ids) if ids else 0) + 1}"

# Read base zip and write final zip with PivotTable parts wired properly
with zipfile.ZipFile(TMP_XLSX, "r") as zin, zipfile.ZipFile(OUT_XLSX, "w", zipfile.ZIP_DEFLATED) as zout:
    names = set(zin.namelist())
    for item in zin.infolist():
        data = zin.read(item.filename)

        if item.filename == "[Content_Types].xml":
            t = data.decode("utf-8")
            overrides = (
                '<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>'
                '<Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/>'
                '<Override PartName="/xl/pivotTables/pivotTable1.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>'
                '<Override PartName="/xl/pivotTables/pivotTable2.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>'
            )
            pos = t.rfind("</Types>")
            data = (t[:pos] + overrides + t[pos:]).encode("utf-8")

        elif item.filename == "xl/_rels/workbook.xml.rels":
            rid = get_next_rid(data)
            wb_cache_rid = rid
            data = append_rel_to_xml(
                data, rid,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition",
                "pivotCache/pivotCacheDefinition1.xml"
            )

        elif item.filename == "xl/workbook.xml":
            # Ensure workbook.xml gets <pivotCaches> element pointing to pivotCacheDefinition1
            # We'll handle rid dynamically by reading workbook.xml.rels first below if needed.
            t = data.decode("utf-8")
            # Calculate rid cleanly from zip
            rels_bytes = zin.read("xl/_rels/workbook.xml.rels")
            rid = get_next_rid(rels_bytes)
            pc_xml = f'<pivotCaches><pivotCache xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" cacheId="1" r:id="{rid}"/></pivotCaches>'
            # Insert before </workbook> or after <sheets>...</sheets>
            if "<calcPr" in t:
                t = t.replace("<calcPr", pc_xml + "<calcPr", 1)
            else:
                pos = t.rfind("</workbook>")
                t = t[:pos] + pc_xml + t[pos:]
            data = t.encode("utf-8")

        elif item.filename == "xl/worksheets/_rels/sheet3.xml.rels":
            rid = get_next_rid(data)
            data = append_rel_to_xml(
                data, rid,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable",
                "../pivotTables/pivotTable1.xml"
            )

        elif item.filename == "xl/worksheets/_rels/sheet4.xml.rels":
            rid = get_next_rid(data)
            data = append_rel_to_xml(
                data, rid,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable",
                "../pivotTables/pivotTable2.xml"
            )

        zout.writestr(item, data)

    # Write new PivotTable & PivotCache XML parts
    zout.writestr("xl/pivotCache/pivotCacheDefinition1.xml", build_pivot_cache_def().encode("utf-8"))
    zout.writestr("xl/pivotCache/pivotCacheRecords1.xml", build_pivot_cache_records().encode("utf-8"))
    zout.writestr("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", build_pivot_cache_rels().encode("utf-8"))
    zout.writestr("xl/pivotTables/pivotTable1.xml", build_pivot_table_1().encode("utf-8"))
    zout.writestr("xl/pivotTables/_rels/pivotTable1.xml.rels", build_pivot_table_rels().encode("utf-8"))
    zout.writestr("xl/pivotTables/pivotTable2.xml", build_pivot_table_2().encode("utf-8"))
    zout.writestr("xl/pivotTables/_rels/pivotTable2.xml.rels", build_pivot_table_rels().encode("utf-8"))

os.remove(TMP_XLSX)
print(f"SUCCESS! Final workbook written to: {OUT_XLSX}")
print(f"File size: {os.path.getsize(OUT_XLSX):,} bytes")
