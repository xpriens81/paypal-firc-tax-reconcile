import os
import re
from pathlib import Path

import pandas as pd
import pdfplumber
from dotenv import load_dotenv
from openpyxl.utils import get_column_letter

load_dotenv()

PAYPAL_REPORTS_DIR = os.getenv("PAYPAL_REPORTS_DIR", "./paypal_reports")
if not PAYPAL_REPORTS_DIR:
    raise EnvironmentError("PAYPAL_REPORTS_DIR is not set in your .env file.")

OUTPUT_DIR = Path(os.getenv("OUTPUT_DIR") or PAYPAL_REPORTS_DIR)
OUTPUT_EXCEL_NAME = os.getenv("OUTPUT_EXCEL_NAME", "consolidated_paypal_efirc_report.xlsx")
EXCEL_MAX_COL_WIDTH = int(os.getenv("EXCEL_MAX_COL_WIDTH", "45"))

FIRC_COLUMNS = [
    "FIRC Advice No",
    "Bank Name",
    "Account number",
    "Trans Ref No.",
    "Citi UTR Ref",
    "Customer Ref",
    "Txn Date",
    "INR Value",
    "USD Value",
    "Rate",
    "Pcode",
]


def clean_amount(series: pd.Series) -> pd.Series:
    """Safely convert PayPal CSV numeric strings ('1,250.00', '(45.20)', '--') to floats."""
    s = (
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace('"', "", regex=False)
        .str.replace(r"^\((.+)\)$", r"-\1", regex=True)
        .str.strip()
        .replace({"": "0", "--": "0", "nan": "0", "None": "0", "N/A": "0"})
    )
    return pd.to_numeric(s, errors="coerce").fillna(0.0)


def parse_float(val: str | float | int | None) -> float | None:
    """Parse a numeric string from a FIRC PDF cell into a float."""
    if val is None or isinstance(val, (int, float)):
        return float(val) if val is not None and pd.notna(val) else None
    cleaned = re.sub(r"[^\d.\-]", "", str(val).replace(",", ""))
    if not cleaned or cleaned in {"-", "."}:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def parse_paypal_datetime(df: pd.DataFrame) -> pd.Series:
    """Combine PayPal Date and Time columns using explicit formats (DD/MM/YYYY first) with zero warnings."""
    date_col = df["Date"].astype(str).str.strip() if "Date" in df.columns else pd.Series("", index=df.index)
    time_col = df["Time"].astype(str).str.strip() if "Time" in df.columns else pd.Series("", index=df.index)
    combined = (date_col + " " + time_col).str.strip()

    result = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")
    for fmt in (
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y %H:%M",
        "%d-%m-%Y %H:%M:%S",
        "%Y-%m-%d %H:%M:%S",
        "%m/%d/%Y %H:%M:%S",
    ):
        missing = result.isna() & (combined != "")
        if not missing.any():
            break
        result.loc[missing] = pd.to_datetime(combined.loc[missing], errors="coerce", format=fmt)
    return result


def generate_invoice_number(txn_dt: pd.Timestamp) -> str:
    """Generate an internal InvoiceNumber in INVYYMMDD-HHMM format from the inward remittance timestamp."""
    if pd.isna(txn_dt):
        return ""
    return txn_dt.strftime("INV%y%m%d-%H%M")


def resolve_invoice_id(row: pd.Series) -> str:
    """Use CSV 'Invoice Number' if present; otherwise generate INVYYMMDD-HHMM."""
    csv_inv = str(row.get("Invoice Number", "")).strip()
    if csv_inv:
        return csv_inv
    return generate_invoice_number(row.get("_Txn_DT"))


def classify_transaction(row: pd.Series) -> str:
    """Classify each PayPal row into its accounting role."""
    txn_type = str(row.get("Type", "")).lower()
    currency = str(row.get("Currency", "")).strip().upper()
    gross = float(row.get("Gross", 0.0))

    if "currency conversion" in txn_type:
        if currency == "INR" and gross > 0:
            return "3_FX_Conversion_In_INR"
        if currency != "INR" and gross < 0:
            return "2_FX_Conversion_Out"
        return "5_Other_FX"

    if "withdrawal" in txn_type or "auto-sweep" in txn_type:
        return "4_Bank_Withdrawal_INR"

    if currency != "INR" and gross > 0 and (
        "payment" in txn_type or "checkout" in txn_type or "invoice" in txn_type
    ):
        return "1_Export_Revenue"

    return "5_Other_Or_Refund"


def read_month_csvs(month_dir: Path) -> pd.DataFrame:
    """Read and normalize all PayPal CSVs (.csv / .CSV) inside a month folder."""
    csv_files = sorted(
        p for p in month_dir.iterdir()
        if p.is_file() and p.suffix.lower() == ".csv"
    )
    if not csv_files:
        return pd.DataFrame()

    frames = []
    for csv_path in csv_files:
        df = pd.read_csv(csv_path, dtype=str, encoding="utf-8-sig").fillna("")
        df.columns = [c.strip().strip('"') for c in df.columns]

        for col in ("Gross", "Fee", "Net"):
            df[col] = clean_amount(df[col]) if col in df.columns else 0.0

        df["Fee_Expense"] = df["Fee"].abs()
        df["Month_Folder"] = month_dir.name
        df["Source_CSV"] = csv_path.name
        frames.append(df)

    combined = pd.concat(frames, ignore_index=True)

    for id_col in ("Transaction ID", "Reference Txn ID"):
        if id_col in combined.columns:
            combined[id_col] = combined[id_col].str.strip().str.upper()
        else:
            combined[id_col] = ""

    combined["_Txn_DT"] = parse_paypal_datetime(combined)
    combined["Accounting_Category"] = combined.apply(classify_transaction, axis=1)
    combined["InvoiceId"] = combined.apply(
        lambda r: resolve_invoice_id(r)
        if r["Accounting_Category"] == "1_Export_Revenue"
        else "",
        axis=1,
    )
    return combined


def map_table_headers(header_row: list[str | None]) -> dict[int, str]:
    """Map PDF table column indices to the 11 standard FIRC columns."""
    col_map: dict[int, str] = {}
    for idx, cell in enumerate(header_row):
        h = re.sub(r"\s+", " ", cell or "").strip().lower()
        if not h:
            continue
        if "advice" in h or "firc" in h:
            col_map[idx] = "FIRC Advice No"
        elif "bank" in h:
            col_map[idx] = "Bank Name"
        elif "account" in h or "acct" in h:
            col_map[idx] = "Account number"
        elif "trans" in h and "ref" in h:
            col_map[idx] = "Trans Ref No."
        elif "utr" in h:
            col_map[idx] = "Citi UTR Ref"
        elif "customer" in h or "cust" in h:
            col_map[idx] = "Customer Ref"
        elif "date" in h:
            col_map[idx] = "Txn Date"
        elif "inr" in h:
            col_map[idx] = "INR Value"
        elif "usd" in h:
            col_map[idx] = "USD Value"
        elif "rate" in h or "fx" in h:
            col_map[idx] = "Rate"
        elif "pcode" in h or "purpose" in h:
            col_map[idx] = "Pcode"
    return col_map


def extract_records_from_tables(tables: list[list[list[str | None]]], month_name: str, pdf_name: str) -> list[dict]:
    """Extract structured FIRC rows using detected column headers."""
    records = []
    for table in tables:
        if not table:
            continue
        col_map: dict[int, str] = {}
        header_idx = -1

        for r_idx, row in enumerate(table):
            candidate = map_table_headers(row)
            if len(candidate) >= 4:
                col_map = candidate
                header_idx = r_idx
                break

        if header_idx == -1:
            continue

        for row in table[header_idx + 1:]:
            cells = [re.sub(r"\s+", " ", c or "").strip() for c in row]
            if not any(cells) or len(map_table_headers(cells)) >= 4:
                continue

            rec = {col: "" for col in FIRC_COLUMNS}
            for idx, target_col in col_map.items():
                if idx < len(cells):
                    rec[target_col] = cells[idx]

            inr_val = parse_float(rec["INR Value"])
            usd_val = parse_float(rec["USD Value"])
            rate_val = parse_float(rec["Rate"])

            if (inr_val is None or inr_val <= 0) and (usd_val is None or usd_val <= 0):
                continue

            rec["INR Value"] = abs(round(inr_val, 2)) if inr_val is not None else None
            rec["USD Value"] = abs(round(usd_val, 2)) if usd_val is not None else None
            rec["Rate"] = round(rate_val, 6) if rate_val is not None else None
            if rec["Rate"] is None and rec["INR Value"] and rec["USD Value"]:
                implied = round(rec["INR Value"] / rec["USD Value"], 4)
                if 50 <= implied <= 150:
                    rec["Rate"] = implied

            records.append(
                {
                    "Month_Folder": month_name,
                    "Source_PDF": pdf_name,
                    **rec,
                    "Raw_PDF_Line": " | ".join(cells),
                }
            )
    return records


def extract_fallback_from_text(full_text: str, month_name: str, pdf_name: str) -> list[dict]:
    """Fallback regex parser when pdfplumber cannot detect a table structure."""
    def find_field(pattern: str) -> str:
        m = re.search(pattern, full_text, re.IGNORECASE)
        return m.group(1).strip() if m else ""

    advice_no = find_field(r"FIRC\s*Advice\s*No\.?\s*[:\-]?\s*([A-Z0-9\/\-]+)") or Path(pdf_name).stem
    bank_name = find_field(r"Bank\s*Name\s*[:\-]?\s*([A-Za-z0-9 &.,\-]+)")
    acct_no = find_field(r"Account\s*(?:Number|No\.?)\s*[:\-]?\s*([A-Z0-9X\*]+)")
    trans_ref = find_field(r"Trans(?:action)?\s*Ref\s*No\.?\s*[:\-]?\s*([A-Z0-9\-]+)")
    utr_ref = find_field(r"(?:Citi\s*)?UTR\s*(?:Ref|No\.?)?\s*[:\-]?\s*([A-Z0-9]{10,25})")
    cust_ref = find_field(r"Customer\s*Ref\s*[:\-]?\s*([A-Z0-9\-]+)")
    pcode = find_field(r"\b(?:Pcode|Purpose\s*Code)\s*[:\-]?\s*(P\d{4})\b")
    txn_date = find_field(
        r"Txn\s*Date\s*[:\-]?\s*(\d{1,2}[-/][A-Za-z0-9]{2,3}[-/]\d{2,4}|\d{4}[-/]\d{2}[-/]\d{2})"
    )

    inr_val = parse_float(find_field(r"INR\s*(?:Value|Amount)\s*[:\-]?\s*([\d,]+\.\d{2})"))
    usd_val = parse_float(find_field(r"USD\s*(?:Value|Amount)\s*[:\-]?\s*([\d,]+\.\d{2})"))
    rate_val = parse_float(find_field(r"(?:FX\s*|Exchange\s*|Conversion\s*)?Rate\s*[:\-]?\s*(\d{2,3}\.\d{1,6})"))

    if inr_val is None and usd_val is None:
        return []

    return [
        {
            "Month_Folder": month_name,
            "Source_PDF": pdf_name,
            "FIRC Advice No": advice_no,
            "Bank Name": bank_name,
            "Account number": acct_no,
            "Trans Ref No.": trans_ref,
            "Citi UTR Ref": utr_ref,
            "Customer Ref": cust_ref,
            "Txn Date": txn_date,
            "INR Value": abs(round(inr_val, 2)) if inr_val is not None else None,
            "USD Value": abs(round(usd_val, 2)) if usd_val is not None else None,
            "Rate": round(rate_val, 6) if rate_val is not None else None,
            "Pcode": pcode,
            "Raw_PDF_Line": "REGEX_FALLBACK",
        }
    ]


def parse_fira_pdf(pdf_path: Path, month_name: str) -> list[dict]:
    """Extract the 11 FIRC columns from FIRC-*.pdf."""
    records = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables() or []
            records.extend(extract_records_from_tables(tables, month_name, pdf_path.name))

        if not records:
            for page in pdf.pages:
                tables = page.extract_tables(
                    {"vertical_strategy": "text", "horizontal_strategy": "text"}
                ) or []
                records.extend(extract_records_from_tables(tables, month_name, pdf_path.name))

        if not records:
            full_text = "\n".join(page.extract_text() or "" for page in pdf.pages)
            records.extend(extract_fallback_from_text(full_text, month_name, pdf_path.name))

    return records


def read_month_pdfs(month_dir: Path) -> pd.DataFrame:
    """Only read PDFs named FIRC-*.pdf (case-insensitive) in a month folder."""
    pdf_files = sorted(
        p for p in month_dir.iterdir()
        if p.is_file() and p.name.upper().startswith("FIRC-") and p.suffix.lower() == ".pdf"
    )
    all_records = []
    for pdf_path in pdf_files:
        all_records.extend(parse_fira_pdf(pdf_path, month_dir.name))
    return pd.DataFrame(all_records)


def match_withdrawals_to_firc(withdrawals_df: pd.DataFrame, firc_df: pd.DataFrame) -> pd.DataFrame:
    """Match PayPal INR withdrawals to FIRC-*.pdf rows by (Month_Folder, abs(INR), occurrence)."""
    w_df = withdrawals_df.copy()
    w_df["INR_Bank_Payout"] = w_df["Gross"].abs().round(2)

    if firc_df.empty:
        for col in FIRC_COLUMNS + ["Source_PDF"]:
            w_df[col] = None
        w_df["Match_Status"] = "No FIRC PDF Found"
        return w_df

    w_df["_occ"] = w_df.groupby(["Month_Folder", "INR_Bank_Payout"]).cumcount()

    f_df = firc_df.copy()
    f_df["INR_Key"] = pd.to_numeric(f_df["INR Value"], errors="coerce").abs().round(2)
    f_df["_occ"] = f_df.groupby(["Month_Folder", "INR_Key"]).cumcount()

    merge_cols = ["Month_Folder", "INR_Key", "_occ", "Source_PDF"] + FIRC_COLUMNS
    merged = w_df.merge(
        f_df[merge_cols],
        left_on=["Month_Folder", "INR_Bank_Payout", "_occ"],
        right_on=["Month_Folder", "INR_Key", "_occ"],
        how="left",
    ).drop(columns=["INR_Key", "_occ"], errors="ignore")

    merged["Match_Status"] = merged["INR Value"].apply(
        lambda x: "Matched" if pd.notna(x) else "Unmatched Payout - Check FIRC"
    )
    return merged


def build_remittance_traceability(
    rev_df: pd.DataFrame, bank_reconciliation: pd.DataFrame
) -> pd.DataFrame:
    """
    Build a single-line tax traceability table tying each Primary USD Export Receipt
    to its generated InvoiceId, INR Payout Transaction ID, and FIRC Advice / UTR reference.
    """
    if rev_df.empty:
        return pd.DataFrame()

    withdrawals_by_month: dict[str, pd.DataFrame] = {
        m: grp.sort_values("_Txn_DT").reset_index(drop=True)
        for m, grp in bank_reconciliation.groupby("Month_Folder")
    }
    withdrawal_by_ref = {
        str(r.get("Reference Txn ID", "")).strip(): r
        for _, r in bank_reconciliation.iterrows()
        if str(r.get("Reference Txn ID", "")).strip()
    }

    rows = []
    for _, r in rev_df.sort_values(["Month_Folder", "_Txn_DT"]).iterrows():
        month = r["Month_Folder"]
        txn_id = r.get("Transaction ID", "")
        ref_id = r.get("Reference Txn ID", "")
        txn_dt = r.get("_Txn_DT")
        date_str = f"{r.get('Date', '')} {r.get('Time', '')}".strip()

        matched_w = None
        link_method = "Unmatched"

        if txn_id and txn_id in withdrawal_by_ref:
            matched_w = withdrawal_by_ref[txn_id]
            link_method = "Reference Txn ID"
        elif ref_id and ref_id in withdrawal_by_ref:
            matched_w = withdrawal_by_ref[ref_id]
            link_method = "Reference Txn ID"
        else:
            m_withdrawals = withdrawals_by_month.get(month)
            if m_withdrawals is not None and not m_withdrawals.empty:
                if pd.notna(txn_dt):
                    after = m_withdrawals[m_withdrawals["_Txn_DT"] >= txn_dt]
                    matched_w = after.iloc[0] if not after.empty else m_withdrawals.iloc[-1]
                else:
                    matched_w = m_withdrawals.iloc[0]
                link_method = "Auto-Sweep Date Match"

        firc_usd = matched_w.get("USD Value") if matched_w is not None else None
        paypal_net = float(r.get("Net", 0.0))

        rows.append(
            {
                "Month_Folder": month,
                "InvoiceId": r.get("InvoiceId") or resolve_invoice_id(r),
                # Primary (Inward USD)
                "Primary_Transaction_ID": txn_id,
                "CSV_Invoice_Number": r.get("Invoice Number", ""),
                "Custom_Number": r.get("Custom Number", ""),
                "Company_Name": r.get("Name", ""),
                "Email_ID": r.get("From Email Address", ""),
                "Primary_Date_Time": date_str,
                "Currency": r.get("Currency", ""),
                "Gross_USD": float(r.get("Gross", 0.0)),
                "PayPal_CSV_Fee": float(r.get("Fee_Expense", 0.0)),
                "PayPal_Net_USD": paypal_net,
                # Secondary / FIRA (Outward INR + FIRC)
                "FIRC_Advice_No": matched_w.get("FIRC Advice No") if matched_w is not None else "",
                "INR_Payout_Txn_ID": matched_w.get("Transaction ID") if matched_w is not None else "",
                "INR_Payout_Date_Time": (
                    f"{matched_w.get('Date', '')} {matched_w.get('Time', '')}".strip()
                    if matched_w is not None
                    else ""
                ),
                "Trans_Ref_No": matched_w.get("Trans Ref No.") if matched_w is not None else "",
                "Citi_UTR_Ref": matched_w.get("Citi UTR Ref") if matched_w is not None else "",
                "FIRC_Txn_Date": matched_w.get("Txn Date") if matched_w is not None else "",
                "FIRC_INR_Value": matched_w.get("INR Value") if matched_w is not None else None,
                "FIRC_USD_Value": firc_usd,
                "FIRC_Rate": matched_w.get("Rate") if matched_w is not None else None,
                "Pcode": matched_w.get("Pcode") if matched_w is not None else "",
                "Source_PDF": matched_w.get("Source_PDF") if matched_w is not None else "",
                "Link_Method": link_method,
            }
        )

    trace_df = pd.DataFrame(rows)

    batch_counts = (
        trace_df[trace_df["INR_Payout_Txn_ID"] != ""]
        .groupby("INR_Payout_Txn_ID")["Primary_Transaction_ID"]
        .transform("count")
    )
    trace_df["Batch_Payment_Count"] = 1
    trace_df.loc[trace_df["INR_Payout_Txn_ID"] != "", "Batch_Payment_Count"] = batch_counts

    batch_net_sums = (
        trace_df[trace_df["INR_Payout_Txn_ID"] != ""]
        .groupby("INR_Payout_Txn_ID")["PayPal_Net_USD"]
        .transform("sum")
    )
    trace_df["PayPal_Charged_Fee_USD"] = None
    has_firc_usd = trace_df["FIRC_USD_Value"].notna() & (trace_df["INR_Payout_Txn_ID"] != "")
    trace_df.loc[has_firc_usd, "PayPal_Charged_Fee_USD"] = (
        pd.to_numeric(trace_df.loc[has_firc_usd, "FIRC_USD_Value"], errors="coerce")
        - batch_net_sums.loc[has_firc_usd]
    ).round(2)

    return trace_df


def pair_fx_conversions(master_df: pd.DataFrame) -> pd.DataFrame:
    """Pair '2_FX_Conversion_Out' (foreign) with '3_FX_Conversion_In_INR' (INR)."""
    fx_out = master_df[master_df["Accounting_Category"] == "2_FX_Conversion_Out"].copy()
    fx_in = master_df[master_df["Accounting_Category"] == "3_FX_Conversion_In_INR"].copy()

    if fx_out.empty or fx_in.empty:
        return pd.DataFrame(columns=["Month_Folder", "Currency", "Foreign_Converted", "INR_Generated", "Effective_FX_Rate"])

    fx_in_by_ref = fx_in[fx_in["Reference Txn ID"] != ""].set_index("Reference Txn ID")["Gross"].to_dict()
    fx_in_by_dt = (
        fx_in.groupby(["Month_Folder", "Date", "Time"])["Gross"].sum().to_dict()
        if {"Date", "Time"}.issubset(fx_in.columns)
        else {}
    )

    paired_rows = []
    for _, row in fx_out.iterrows():
        foreign_amt = abs(float(row["Gross"]))
        txn_id = row.get("Transaction ID", "")
        ref_id = row.get("Reference Txn ID", "")

        inr_amt = fx_in_by_ref.get(txn_id) or fx_in_by_ref.get(ref_id)
        if inr_amt is None and {"Date", "Time"}.issubset(row.index):
            inr_amt = fx_in_by_dt.get((row["Month_Folder"], row["Date"], row["Time"]))

        paired_rows.append(
            {
                "Month_Folder": row["Month_Folder"],
                "Currency": row["Currency"],
                "Foreign_Converted": foreign_amt,
                "INR_Generated": float(inr_amt) if inr_amt is not None else 0.0,
            }
        )

    fx_summary = (
        pd.DataFrame(paired_rows)
        .groupby(["Month_Folder", "Currency"], as_index=False)
        .agg(Foreign_Converted=("Foreign_Converted", "sum"), INR_Generated=("INR_Generated", "sum"))
    )
    fx_summary["Effective_FX_Rate"] = fx_summary.apply(
        lambda r: round(r["INR_Generated"] / r["Foreign_Converted"], 4) if r["Foreign_Converted"] > 0 else 0.0,
        axis=1,
    )
    return fx_summary


def auto_fit_columns(writer: pd.ExcelWriter) -> None:
    for ws in writer.sheets.values():
        for col_idx, col in enumerate(ws.columns, start=1):
            max_len = max((len(str(cell.value or "")) for cell in col), default=10)
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 3, EXCEL_MAX_COL_WIDTH)


def consolidate_all_months() -> None:
    root = Path(PAYPAL_REPORTS_DIR)
    if not root.exists():
        raise FileNotFoundError(f"Configured PAYPAL_REPORTS_DIR does not exist: {root}")

    month_dirs = sorted(p for p in root.iterdir() if p.is_dir())
    if not month_dirs:
        raise FileNotFoundError(f"No month subfolders found inside: {root}")

    all_csvs = []
    all_pdfs = []

    for month_dir in month_dirs:
        print(f"Processing {month_dir.name}...")
        csv_df = read_month_csvs(month_dir)
        pdf_df = read_month_pdfs(month_dir)
        if not csv_df.empty:
            all_csvs.append(csv_df)
        if not pdf_df.empty:
            all_pdfs.append(pdf_df)

    if not all_csvs:
        raise ValueError("No PayPal CSV data found in any month folder.")

    master_df = pd.concat(all_csvs, ignore_index=True)
    raw_firc_df = pd.concat(all_pdfs, ignore_index=True) if all_pdfs else pd.DataFrame()

    # 1. Export Revenue rows
    rev_df = master_df[master_df["Accounting_Category"] == "1_Export_Revenue"]

    # 2. FX Conversion summary (Currency Breakdown)
    fx_summary = pair_fx_conversions(master_df)
    currency_rev = (
        rev_df.groupby(["Month_Folder", "Currency"], as_index=False)
        .agg(
            Revenue_Txn_Count=("Transaction ID", "count"),
            Gross_Export_Revenue=("Gross", "sum"),
            PayPal_CSV_Fee=("Fee_Expense", "sum"),
            Net_Foreign_Received=("Net", "sum"),
        )
    )
    currency_breakdown = currency_rev.merge(fx_summary, on=["Month_Folder", "Currency"], how="left").fillna(0.0)
    currency_breakdown["Est_INR_Value_Net"] = (
        currency_breakdown["Net_Foreign_Received"] * currency_breakdown["Effective_FX_Rate"]
    ).round(2)

    # 3. Bank Withdrawals matched 1-to-1 by abs(INR) against FIRC-*.pdf
    withdrawals_raw = master_df[master_df["Accounting_Category"] == "4_Bank_Withdrawal_INR"]
    bank_reconciliation = match_withdrawals_to_firc(withdrawals_raw, raw_firc_df)

    # 4. Single-line Tax Traceability (Primary USD -> InvoiceId -> INR Payout -> FIRC)
    remittance_traceability = build_remittance_traceability(rev_df, bank_reconciliation)

    # 5. Monthly Summary with InvoiceId right after Month_Folder
    join_ids = lambda s: ", ".join(sorted({str(x) for x in s.dropna() if str(x).strip()}))

    monthly_rev = (
        rev_df.groupby("Month_Folder", as_index=False)
        .agg(
            InvoiceId=("InvoiceId", join_ids),
            Primary_Transaction_IDs=("Transaction ID", join_ids),
            PayPal_USD_Gross=("Gross", "sum"),
            PayPal_CSV_Fee=("Fee_Expense", "sum"),
            PayPal_USD_Net=("Net", "sum"),
        )
    )
    monthly_bank = (
        bank_reconciliation.groupby("Month_Folder", as_index=False)
        .agg(
            Bank_Payout_Count=("Transaction ID", "count"),
            INR_Payout_Txn_IDs=("Transaction ID", join_ids),
            FIRC_Advice_Nos=("FIRC Advice No", join_ids),
            Citi_UTR_Refs=("Citi UTR Ref", join_ids),
            Total_INR_Withdrawn=("INR_Bank_Payout", "sum"),
            FIRC_Matched_INR=("INR Value", "sum"),
            FIRC_USD_Total=("USD Value", "sum"),
            Avg_FIRC_Rate=("Rate", "mean"),
        )
    )
    monthly_summary = monthly_rev.merge(monthly_bank, on="Month_Folder", how="outer").fillna(0)
    monthly_summary["PayPal_Charged_Fee_USD"] = (
        monthly_summary["FIRC_USD_Total"] - monthly_summary["PayPal_USD_Net"]
    ).round(2)
    monthly_summary["INR_Diff"] = (
        monthly_summary["Total_INR_Withdrawn"] - monthly_summary["FIRC_Matched_INR"]
    ).round(2)
    monthly_summary["Avg_FIRC_Rate"] = monthly_summary["Avg_FIRC_Rate"].round(4)

    master_out = master_df.drop(columns=["_Txn_DT"], errors="ignore")
    bank_out = bank_reconciliation.drop(columns=["_Txn_DT"], errors="ignore")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    output_path = OUTPUT_DIR / OUTPUT_EXCEL_NAME

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        monthly_summary.to_excel(writer, sheet_name="Monthly_Summary", index=False)
        if not remittance_traceability.empty:
            remittance_traceability.to_excel(writer, sheet_name="Remittance_Traceability", index=False)
        currency_breakdown.to_excel(writer, sheet_name="Currency_Breakdown", index=False)
        bank_out.to_excel(writer, sheet_name="Bank_Reconciliation_INR", index=False)
        master_out.to_excel(writer, sheet_name="All_Transactions", index=False)
        if not raw_firc_df.empty:
            raw_firc_df.to_excel(writer, sheet_name="eFIRC_Extracted_Raw", index=False)
        auto_fit_columns(writer)

    print(f"Done! Consolidated report saved to: {output_path}")


if __name__ == "__main__":
    consolidate_all_months()