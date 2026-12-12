# Yuva Intern – Data Analytics Internship (Week 1)

**Assignment:** Find and Clean the Data  
**Domain:** Retail Sales / E-Commerce Analytics  

---

## Dataset Source

- **Dataset Name:** Sample Superstore Retail Sales Dataset
- **Source Portal:** GitHub (`leonism/sample-superstore`)
- **Direct CSV URL:** https://raw.githubusercontent.com/leonism/sample-superstore/master/data/superstore.csv
- **Date Range:** `2015-01-03` to `2018-12-30`

### Dataset Description
The Sample Superstore dataset contains US retail transaction line items across four regions (`West`, `East`, `Central`, `South`), three customer segments (`Consumer`, `Corporate`, `Home Office`), and three product categories (`Technology`, `Furniture`, `Office Supplies`). Each record tracks order and shipping dates, shipping mode, customer and geographic attributes, product hierarchy, and financial metrics (`Sales`, `Quantity`, `Discount`, `Profit`). In the raw CSV export, two unrelated auxiliary tables (`People` and `Returns`) were appended below the 9,994 order records, creating 806 misaligned rows with 19 `NaN` columns and 504 exact duplicate rows.

---

## Project Structure

```text
Yuva_Intern_Week1/
├── data/
│   ├── raw_dataset.csv              # Untouched original dataset (10,800 rows x 21 cols)
│   └── cleaned_dataset.csv          # Cleaned & validated dataset (9,993 rows x 21 cols)
├── output/
│   └── Week1_Data_Cleaning.xlsx     # 5-sheet formatted Excel workbook
├── screenshots/
│   ├── before_cleaning.png          # Raw data issues snapshot
│   ├── after_cleaning.png           # Cleaned data snapshot
│   └── cleaning_summary.png         # Before vs. After comparison chart & metrics
├── scripts/
│   └── data_cleaning.py             # Reproducible Python (Pandas) cleaning & Excel pipeline
├── report/
│   └── Week1_Internship_Report.docx # 3-page professional internship report
└── README.md
```

---

## Data Cleaning Summary (Before vs. After)

| Metric | Before Cleaning (`raw_dataset.csv`) | After Cleaning (`cleaned_dataset.csv`) |
| --- | --- | --- |
| **Total Rows** | 10,800 | 9,993 |
| **Total Columns** | 21 | 21 |
| **Misaligned Non-Order Rows** | 806 (`People` & `Returns` blocks) | 0 |
| **Exact Duplicate Rows (Raw)** | 504 | 0 |
| **Duplicate Order Line Items** | 1 (`Row ID 3407`) | 0 |
| **Missing Values (Order Rows)** | 11 (`Postal Code` for Burlington, VT) | 0 (imputed with `05401`) |
| **Date Format** | `M/D/YYYY` strings | ISO 8601 `YYYY-MM-DD` |
| **Postal Code Format** | `float64` (438 missing leading `0`) | 5-character zero-padded string |
| **Categorical Spelling & Whitespace** | Audited (already consistent) | 0 issues |
| **Negative-Profit Orders** | 1,871 (valid discounted losses) | 1,871 retained |

---

## Five Business Questions Answered

1. **Which product categories generate the highest revenue and profit?**  
   `Technology` leads with `$836,154.03` in sales and `$145,454.95` in profit, followed by `Furniture` (`$741,718.42` sales, `$18,463.33` profit) and `Office Supplies` (`$719,047.03` sales, `$122,490.80` profit).
2. **Which region records the highest total sales and profit?**  
   `West` leads (`$725,457.82` sales, `$108,418.45` profit), followed by `East` (`$678,499.87`), `Central` (`$501,239.89`), and `South` (`$391,721.91`).
3. **What are the monthly and annual sales trends over 2015–2018?**  
   Annual sales grew from `$483,966.13` (2015) and `$470,532.51` (2016) to `$609,205.60` (2017) and `$733,215.26` (2018), peaking in `2018-11` (`$118,447.82`).
4. **Which sub-categories contribute most to total sales and where are profit leaks?**  
   `Phones` (`$330,007.05`), `Chairs` (`$328,167.73`), and `Storage` (`$223,843.61`) lead revenue, while `Tables` incurred `-$17,725.48` in net losses.
5. **How does customer segment purchasing behaviour vary?**  
   `Consumer` accounts for `50.6%` of sales (`$1,161,401.34`, `2,586` orders), `Corporate` `30.7%` (`$706,146.37`, `1,514` orders), and `Home Office` `18.7%` (`$429,371.78`, `909` orders).

---

## How to Reproduce

```bash
python scripts/data_cleaning.py
```
