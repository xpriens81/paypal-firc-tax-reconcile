# AGENT.md — PayPal & eFIRC Reconciliation (`consolidate_monthly_efirc.py`)

This document is for coding agents modifying, debugging, or extending `consolidate_monthly_efirc.py`.

---

## Project Overview

`consolidate_monthly_efirc.py` is a single-file Python ETL and reconciliation script that ingests monthly folders of PayPal CSV transaction exports and bank-issued `FIRC-*.pdf` remittance advices, reconciles INR bank withdrawals against FIRC amounts 1-to-1, calculates PayPal FX/fee differences, and writes a 5-sheet Excel workbook.

**Core Dependencies:** `pandas`, `pdfplumber`, `python-dotenv`, `openpyxl`.

---

## High-Level Flow

```mermaid
flowchart TD
    A["Load .env config (PAYPAL_REPORTS_DIR, OUTPUT_DIR, OUTPUT_EXCEL_NAME)"] --> B["Iterate sorted month subfolders"]
    B --> C["read_month_csvs(month_dir): Read all .csv files, clean Gross/Fee/Net, classify rows"]
    B --> D["read_month_pdfs(month_dir): Filter FIRC-*.pdf only, call parse_fira_pdf"]
    D --> E["extract_firc_numbers_from_line: Detect USD * FX_Rate ~= INR triplet"]
    C --> F["Concatenate master_df"]
    E --> G["Concatenate raw_firc_df"]
    F --> H["pair_fx_conversions: Pair 2_FX_Conversion_Out with 3_FX_Conversion_In_INR"]
    F --> I["Filter 1_Export_Revenue + merge FX -> currency_breakdown"]
    F --> J["Filter 4_Bank_Withdrawal_INR -> match_withdrawals_to_firc(withdrawals, raw_firc_df)"]
    G --> J
    J --> K["1-to-1 left join on (Month_Folder, abs(INR), _occ)"]
    I --> L["Build Monthly_Summary (PayPal USD vs FIRC USD, INR_Diff, Avg_FIRC_FX_Rate)"]
    K --> L
    L --> M["Write 5 sheets to Excel + auto_fit_columns"]
```

---

## Module & Function Reference

| Function | Responsibility | Key Inputs / Outputs |
| :--- | :--- | :--- |
| `clean_amount(series)` | Strips commas, quotes, `--`, and accounting parentheses `(45.20)` -> `-45.20`; coerces to `float`. | `pd.Series` -> numeric `pd.Series` |
| `classify_transaction(row)` | Assigns `Accounting_Category` based on `Type`, `Currency`, and `Gross` sign. | Row `pd.Series` -> category string (`1_Export_Revenue`, `2_FX_Conversion_Out`, `3_FX_Conversion_In_INR`, `4_Bank_Withdrawal_INR`, `5_Other_FX`, `5_Other_Or_Refund`) |
| `read_month_csvs(month_dir)` | Reads all `.csv` files (case-insensitive) in `month_dir`, normalizes IDs (`Transaction ID`, `Reference Txn ID`), sets `Fee_Expense = abs(Fee)`, tags `Month_Folder` and `Source_CSV`. | `Path` -> `pd.DataFrame` |
| `extract_firc_numbers_from_line(line)` | Extracts decimal numbers from a line/row and searches for a triplet `(a, b, c)` where `abs(a*b - c)/c <= 0.01` and `50 <= b <= 150`. Falls back to `max(nums)` as INR and `50..150` as FX rate. | `str` -> `(usd_val, fx_rate, inr_val)` |
| `parse_fira_pdf(pdf_path, month_name)` | Extracts document-level `FIRA_Number` and `UTR` via regex, then scans `page.extract_tables()` first and falls back to `full_text.splitlines()` if no table rows matched. | `(Path, str)` -> `list[dict]` |
| `read_month_pdfs(month_dir)` | Filters strictly for files where `name.upper().startswith("FIRC-")` and `suffix.lower() == ".pdf"`. | `Path` -> `pd.DataFrame` |
| `match_withdrawals_to_firc(withdrawals_df, firc_df)` | Computes `INR_Bank_Payout = abs(Gross).round(2)` and performs a 1-to-1 left merge on `["Month_Folder", "INR_Key", "_occ"]`. Sets `Match_Status`. | `(pd.DataFrame, pd.DataFrame)` -> `pd.DataFrame` |
| `pair_fx_conversions(master_df)` | Pairs `2_FX_Conversion_Out` with `3_FX_Conversion_In_INR` via `Reference Txn ID` (primary) or `(Month_Folder, Date, Time)` (fallback) to compute `Effective_FX_Rate`. | `pd.DataFrame` -> `pd.DataFrame` |
| `auto_fit_columns(writer)` | Adjusts Excel column widths up to `EXCEL_MAX_COL_WIDTH`. | `pd.ExcelWriter` -> `None` |
| `consolidate_all_months()` | Orchestrates folder traversal, aggregation, reconciliation, and Excel export. | Reads `.env`, writes `.xlsx` |

---

## Critical Business Rules & Invariants

1. **Strict PDF Filename Filter:** `read_month_pdfs` MUST only read `FIRC-*.pdf` (case-insensitive). Never broaden this to `*.pdf`, as month folders may contain non-FIRC statements or invoices.
2. **1-to-1 INR Matching (No Transaction ID Join):** FIRC PDFs often group remittances by bank payout/UTR rather than PayPal's client payment `Transaction ID`. Matching MUST use `(Month_Folder, abs(INR) rounded to 2 decimals, _occ)` where `_occ = cumcount()` prevents Cartesian duplication when two identical INR payouts occur in the same month.
3. **FX Triplet Heuristic (`50 <= FX_Rate <= 150`):** `extract_firc_numbers_from_line` assumes USD/INR rates fall between `50` and `150` and `USD * FX_Rate` matches `INR` within `1%`. Update this range if supporting non-INR currencies or extreme FX shifts.
4. **PayPal Fee Calculation:** In `Monthly_Summary`, `FIRC_Minus_PayPal_Fee_USD = FIRC_USD_Total - PayPal_USD_Net`. Do not confuse `PayPal_CSV_Fee` (per-transaction CSV fee) with `FIRC_Minus_PayPal_Fee_USD` (difference between FIRC-reported USD and PayPal net USD).

---

## Common Modification Patterns

- **Supporting a new bank's FIRC PDF layout:**
  1. Run `pdfplumber` on a sample `FIRC-*.pdf` to inspect `page.extract_text()` and `page.extract_tables()`.
  2. Update regexes in `parse_fira_pdf` (`fira_match`, `utr_match`) or adjust `extract_firc_numbers_from_line` without breaking the `(usd_val, fx_rate, inr_val)` return contract.
  3. Verify `eFIRC_Extracted_Raw` in the output workbook contains clean `Raw_PDF_Line` values.
- **Adding new PayPal `Type` classifications:**
  - Update `classify_transaction(row)` and ensure any new category is handled in `consolidate_all_months()` if it should appear in `Monthly_Summary` or `Currency_Breakdown`.
- **Adding Excel formatting / formulas:**
  - Apply `openpyxl` styles or formulas inside `consolidate_all_months()` after `to_excel(...)` and before `auto_fit_columns(writer)` (or adjust `auto_fit_columns` if formatted numbers require extra padding).
