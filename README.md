# PayPal & eFIRC Monthly Reconciliation Tool

A Python utility that consolidates monthly PayPal transaction CSV exports and bank-issued `FIRC-*.pdf` remittance advices into a single multi-sheet Excel reconciliation report (`consolidated_paypal_efirc_report.xlsx`).

---

## What It Does

- Scans month-by-month folders for PayPal `.csv` exports and `FIRC-*.pdf` files.
- Categorizes every PayPal transaction (export revenue, FX conversions, bank withdrawals, and other items).
- Extracts the **FIRA/FIRC Number**, **UTR**, **USD amount**, **FX conversion rate**, and **INR amount** from each `FIRC-*.pdf`.
- Matches PayPal INR bank withdrawals **1-to-1** against `FIRC-*.pdf` entries using the absolute INR amount within each month.
- Calculates the effective PayPal fee (`FIRC_USD_Total - PayPal_USD_Net`) and highlights any unmatched payouts or INR discrepancies.

---

## Prerequisites

Install Python 3.10+ and the required packages:

```bash
pip install pandas pdfplumber python-dotenv openpyxl
```

---

## Folder Structure

Organize your reports directory with **one subfolder per month** (for example, `2026-01`, `2026-02`, or `Jan-2026`). Place each month's PayPal CSV export(s) and `FIRC-*.pdf` file(s) inside that month's folder:

```text
paypal_reports/
├── 2026-01/
│   ├── PayPal_Jan_2026.csv
│   ├── FIRC-001.pdf
│   └── FIRC-002.pdf
├── 2026-02/
│   ├── PayPal_Feb_2026.csv
│   └── FIRC-003.pdf
└── consolidated_paypal_efirc_report.xlsx   # Generated output
```

> **Note:** Only PDFs whose filenames start with `FIRC-` and end with `.pdf` (case-insensitive) are processed. Other PDFs in the same folder (such as invoices or general bank statements) are ignored.

---

## Configuration (`.env`)

Create a `.env` file in the same directory where you run `consolidate_monthly_efirc.py`:

| Variable | Required | Default | Description |
| :--- | :--- | :--- | :--- |
| `PAYPAL_REPORTS_DIR` | Yes | — | Path to the root folder containing monthly subfolders |
| `OUTPUT_DIR` | No | Same as `PAYPAL_REPORTS_DIR` | Folder where the Excel report will be saved |
| `OUTPUT_EXCEL_NAME` | No | `consolidated_paypal_efirc_report.xlsx` | Filename for the generated Excel workbook |
| `EXCEL_MAX_COL_WIDTH` | No | `45` | Maximum auto-fitted column width in Excel |

Example `.env`:

```env
PAYPAL_REPORTS_DIR=/path/to/paypal_reports
OUTPUT_DIR=/path/to/paypal_reports
OUTPUT_EXCEL_NAME=consolidated_paypal_efirc_report.xlsx
EXCEL_MAX_COL_WIDTH=45
```

---

## How to Run

```bash
python consolidate_monthly_efirc.py
```

When finished, the script prints the path to the generated Excel workbook:

```text
Processing 2026-01...
Processing 2026-02...
Done! Consolidated report saved to: /path/to/paypal_reports/consolidated_paypal_efirc_report.xlsx
```

---

## Output Workbook Sheets

| Sheet Name | Purpose |
| :--- | :--- |
| `Monthly_Summary` | Month-level totals: PayPal USD Gross/Fee/Net, Bank Payout Count, Total INR Withdrawn, FIRC Matched INR, `FIRC_USD_Total`, `Avg_FIRC_FX_Rate`, `FIRA_Numbers`, `FIRC_Minus_PayPal_Fee_USD`, and `INR_Diff` |
| `Currency_Breakdown` | Monthly export revenue grouped by original currency, paired with PayPal FX conversion totals and `Effective_FX_Rate` |
| `Bank_Reconciliation_INR` | Row-by-row matching of every PayPal `4_Bank_Withdrawal_INR` transaction against `FIRC-*.pdf` records, with `Match_Status` |
| `All_Transactions` | All normalized PayPal CSV rows across every month with their `Accounting_Category` |
| `eFIRC_Extracted_Raw` | Raw extracted fields and source lines (`Raw_PDF_Line`) from each `FIRC-*.pdf` for auditing (included when at least one FIRC PDF is parsed) |

---

## Troubleshooting

- **`PAYPAL_REPORTS_DIR is not set in your .env file.`**: Ensure `.env` exists in your working directory and defines `PAYPAL_REPORTS_DIR`.
- **`Unmatched Payout - Check FIRC` in `Bank_Reconciliation_INR`**:
  - Verify the PDF filename starts with `FIRC-` and ends with `.pdf`.
  - Check `eFIRC_Extracted_Raw` to confirm the INR amount, USD amount, and FX rate were extracted cleanly from the PDF.
- **Missing `eFIRC_Extracted_Raw` sheet**: No `FIRC-*.pdf` files were found or no valid `(USD, FX_Rate, INR)` rows were extracted.
