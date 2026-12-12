# Yuva Intern – Data Analytics Internship (Week 2)

**Assignment:** Analyse with Formulas  
**Domain:** Retail Sales / E-Commerce Analytics  
**Dataset:** Sample Superstore Retail Sales Dataset (`cleaned_dataset.csv` from Week 1 — 9,993 validated line items, 2015–2018)

---

## Deliverables Included (`Week_2_Analyse_With_Formulas/`)

| File / Folder | Description |
| --- | --- |
| `Week2_Formula_Analysis.xlsx` | 5-sheet corporate Excel workbook (`Cleaned_Data`, `Formula_Analysis`, `Pivot_Table_1`, `Pivot_Table_2`, `Insights_Dashboard`) with **30,310 live Excel formulas**, **4 native Excel charts**, and **2 genuine OpenXML PivotTables** reconciled to `$0.00` variance. |
| `Week2_Internship_Report.docx` | Polished **3-page** Word report containing project overview, formula summary, all 7 evidence visuals with captions, Pivot Table interpretations, answers to all 5 Week 1 analytical questions, insights, conclusion, and deliverable links. |
| `Evidence_Screenshots/` | 7 high-resolution workbook evidence exports (`01` through `07`) rendered directly from `Week2_Formula_Analysis.xlsx`. |
| `README.md` | Project documentation, formula results, Pivot Table findings, and validation summary. |

---

## Formula Analysis Results (`Formula_Analysis` Sheet)

All 8 mandatory Excel formulas (`*`) plus 7 extended analytical formulas are implemented dynamically with real cell references and **Excel 2010–365 compatibility** (`VLOOKUP` is used instead of `XLOOKUP` to prevent `#NAME?` errors on older Excel versions):

| # | Formula | Business Purpose | Excel Formula | Result |
| --- | --- | --- | --- | --- |
| 1 | `SUM` * | Total retail sales revenue | `=SUM(Cleaned_Data!R2:R9994)` | `$2,296,919.49` |
| 2 | `AVERAGE` * | Average line-item sales | `=AVERAGE(Cleaned_Data!R2:R9994)` | `$229.85` |
| 3 | `COUNTIF` * | Loss-making line items (`Profit < 0`) | `=COUNTIF(Cleaned_Data!U2:U9994,"<0")` | `1,870` |
| 4 | `SUMIF` * | Total sales for `Technology` | `=SUMIF(Cleaned_Data!O2:O9994,"Technology",Cleaned_Data!R2:R9994)` | `$836,154.03` |
| 5 | `MAX` * | Highest single line-item sale | `=MAX(Cleaned_Data!R2:R9994)` | `$22,638.48` |
| 6 | `MIN` * | Lowest single line-item sale | `=MIN(Cleaned_Data!R2:R9994)` | `$0.44` |
| 7 | `VLOOKUP` * | Product Name for Row ID `2698` | `=VLOOKUP(2698,Cleaned_Data!$A$2:$U$9994,17,FALSE)` | `Cisco TelePresence System EX90 Videoconferencing Unit` |
| 8 | `IF` * | Profitability of Row ID `2698` | `=IF(VLOOKUP(2698,Cleaned_Data!$A$2:$U$9994,21,FALSE)<0,"Loss-Making","Profitable")` | `Loss-Making` (`-$1,811.08` profit) |
| 9 | `SUM` | Total net profit | `=SUM(Cleaned_Data!U2:U9994)` | `$286,409.08` |
| 10 | `SUM` | Total units sold (`Quantity`) | `=SUM(Cleaned_Data!S2:S9994)` | `37,871` |
| 11 | `AVERAGE` | Average discount rate | `=AVERAGE(Cleaned_Data!T2:T9994)` | `15.62%` |
| 12 | `COUNTIF` | High-value lines (`Sales >= $500`) | `=COUNTIF(Cleaned_Data!R2:R9994,">=500")` | `1,162` |
| 13 | `SUMIF` | Total sales for `West` region | `=SUMIF(Cleaned_Data!M2:M9994,"West",Cleaned_Data!R2:R9994)` | `$725,457.82` |
| 14 | `SUMIF` | Total net profit for `Tables` | `=SUMIF(Cleaned_Data!P2:P9994,"Tables",Cleaned_Data!U2:U9994)` | `-$17,725.48` |
| 15 | `RATIO` | Net profit margin (`Profit / Sales`) | `=E17/E9` | `12.47%` |

---

## Two Genuine OpenXML PivotTables

### Pivot Table 1: Sales, Profit & Line-Item Count by Region (`Pivot_Table_1`, answers Q2)
| Region | Sum of Sales | Sum of Profit | Count of Row ID | Margin % |
| --- | ---: | ---: | ---: | ---: |
| Central | `$501,239.89` | `$39,706.36` | `2,323` | `7.9%` |
| East | `$678,499.87` | `$91,534.84` | `2,847` | `13.5%` |
| South | `$391,721.91` | `$46,749.43` | `1,620` | `11.9%` |
| West | `$725,457.82` | `$108,418.45` | `3,203` | `14.9%` |
| **Grand Total** | **`$2,296,919.49`** | **`$286,409.08`** | **`9,993`** | **`12.5%`** |

### Pivot Table 2: Sales by Product Category & Order Year (`Pivot_Table_2`, answers Q1 & Q3)
| Category | 2015 | 2016 | 2017 | 2018 | Grand Total |
| --- | ---: | ---: | ---: | ---: | ---: |
| Furniture | `$156,931.49` | `$170,518.24` | `$198,901.44` | `$215,367.26` | `$741,718.42` |
| Office Supplies | `$151,776.41` | `$137,233.46` | `$183,939.98` | `$246,097.18` | `$719,047.03` |
| Technology | `$175,258.23` | `$162,780.81` | `$226,364.18` | `$271,750.82` | `$836,154.03` |
| **Grand Total** | **`$483,966.13`** | **`$470,532.51`** | **`$609,205.60`** | **`$733,215.26`** | **`$2,296,919.49`** |

---

## Evidence Screenshots (`Evidence_Screenshots/`)

1. `01_cleaned_data_sample.png` — `Cleaned_Data` sheet sample with headers and live formula columns (`V:X`)
2. `02_formula_analysis_core.png` — `Formula_Analysis` Section A with KPI cards, 8 mandatory + 7 extended formulas
3. `03_formula_bar_audit.png` — Cell-by-cell formula audit extracted directly from `Week2_Formula_Analysis.xlsx`
4. `04_vlookup_and_if_examples.png` — `VLOOKUP` lookup table & `IF` Profit Tier classification breakdown
5. `05_pivot_table_1_region.png` — Pivot Table 1 with reconciliation check and clustered column chart
6. `06_pivot_table_2_category_year.png` — Pivot Table 2 with YoY growth, reconciliation check, and chart
7. `07_insights_dashboard.png` — Executive Insights Dashboard (6 KPIs, 4 charts, Q1–Q5 summary)

> **Note:** Due to headless Windows desktop capture limitations (`CopyFromScreen` handle error) and an Excel 2010 COM TypeLib registration mismatch (`TYPE_E_LIBNOTREGISTERED`), the visual evidence files above are high-resolution programmatic exports generated directly from `Week2_Formula_Analysis.xlsx` rather than live Excel ribbon captures. All formulas, OpenXML PivotTables, and cell references were verified programmatically with zero errors.

---

## Validation Summary

- [x] All 8 mandatory formulas implemented as real Excel formulas (`30,310` total live formulas)
- [x] Zero formula error tokens (`#REF!`, `#VALUE!`, `#NAME?`, `#N/A`, `#DIV/0!`)
- [x] Both PivotTables are genuine OpenXML PivotTables sharing a valid `pivotCacheDefinition`
- [x] Both PivotTable grand totals reconcile to `Cleaned_Data` with `$0.00` variance
- [x] All 5 Week 1 analytical questions answered with verified numerical results
- [x] All 7 evidence visuals included and embedded with captions in the 3-page Word report
- [x] Week 1 files preserved untouched in the repository root
