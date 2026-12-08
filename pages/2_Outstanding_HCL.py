import io
import re
from datetime import datetime
import pandas as pd
import pdfplumber
import streamlit as st

st.set_page_config(
    page_title="4-Way Party Outstanding & Mismatch Auditor",
    page_icon="📊",
    layout="wide",
)

st.title("📊 4-Way Party Outstanding & Mismatch Reconciliation")
st.caption(
    "Source of Truth: Bank Statement + List of Sales | Audits: Tally Ledger & Party Payment Vouchers"
)

# ---------------------------------------------------------
# HELPER FUNCTIONS
# ---------------------------------------------------------
def clean_num(val):
    if pd.isna(val):
        return 0.0
    s = str(val).replace(",", "").replace("CR", "").replace("DR", "").replace("Dr", "").replace("Cr", "").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else 0.0


def normalize_inv_no(inv):
    """Invoice number normalise karta hai aur O/0 typo comparison ke liye clean key deta hai."""
    if pd.isna(inv):
        return ""
    return re.sub(r"\s+", "", str(inv)).upper()


def loose_inv_key(inv):
    """Letter O ko digit 0 se replace karke typo detect karne ke liye."""
    return normalize_inv_no(inv).replace("O", "0")


def parse_date_safe(val):
    if pd.isna(val):
        return pd.NaT
    if isinstance(val, (datetime, pd.Timestamp)):
        return pd.Timestamp(val).normalize()
    s = str(val).strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d-%b-%y", "%d-%b-%Y", "%b %d %Y", "%Y-%m-%d"):
        try:
            return pd.Timestamp(datetime.strptime(s, fmt)).normalize()
        except Exception:
            continue
    return pd.to_datetime(s, dayfirst=True, errors="coerce")


# ---------------------------------------------------------
# 1. PARSE BANK STATEMENT (TJSB PDF)
# ---------------------------------------------------------
def parse_bank_pdf(file_bytes, party_keyword="HAWKINS"):
    rows = []
    date_pattern = re.compile(r"^\d{2}/\d{2}/\d{4}$")

    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()
            for table in tables:
                for row in table:
                    if not row or len(row) < 5:
                        continue
                    c0 = str(row[0] or "").strip()
                    # Multi-row merged cells handle karne ke liye split by newline
                    dates = [d.strip() for d in c0.split("\n") if date_pattern.match(d.strip())]
                    if not dates:
                        continue

                    desc_col = str(row[1] or "").strip()
                    chq_col = str(row[2] or "").strip() if len(row) > 2 else ""
                    debit_col = str(row[3] or "").strip() if len(row) > 3 else ""
                    credit_col = str(row[4] or "").strip() if len(row) > 4 else ""

                    debits = [x.strip() for x in debit_col.split("\n") if x.strip()]
                    credits = [x.strip() for x in credit_col.split("\n") if x.strip()]
                    chqs = [x.strip() for x in chq_col.split("\n") if x.strip()]

                    if len(dates) == 1:
                        rows.append({
                            "Bank_Date": parse_date_safe(dates[0]),
                            "Description": " ".join(desc_col.split()),
                            "Cheque_No": chqs[0] if chqs else "",
                            "Debit": clean_num(debits[0]) if debits else 0.0,
                            "Credit": clean_num(credits[0]) if credits else 0.0,
                        })
                    else:
                        # Agar ek cell mein multiple dates merge ho gayi hon
                        # Description ko NEFT/RTGS/IMPS/IBNEFT/IBTJSB/UPI/CSHWDL markers par split karein
                        desc_flat = " ".join(desc_col.split())
                        split_parts = re.split(
                            r"(?=(?:IBNEFT|IBTJSB|MBTJSB|NEFT|RTGS|IMPS|UPI|CSHWDL|FNDTRF|FNDDR)/?)",
                            desc_flat,
                        )
                        split_parts = [p.strip() for p in split_parts if p.strip()]
                        for i, dt in enumerate(dates):
                            rows.append({
                                "Bank_Date": parse_date_safe(dt),
                                "Description": split_parts[i] if i < len(split_parts) else desc_flat,
                                "Cheque_No": chqs[i] if i < len(chqs) else "",
                                "Debit": clean_num(debits[i]) if i < len(debits) else 0.0,
                                "Credit": clean_num(credits[i]) if i < len(credits) else 0.0,
                            })

    df_bank = pd.DataFrame(rows)
    if df_bank.empty:
        return df_bank, df_bank

    df_bank = df_bank.dropna(subset=["Bank_Date"]).reset_index(drop=True)
    # Party Credits filter
    mask = (
        df_bank["Description"].str.contains(party_keyword, case=False, na=False)
        & (df_bank["Credit"] > 0)
    )
    df_party_credits = df_bank[mask].copy().reset_index(drop=True)
    df_party_credits["Bank_Row_ID"] = df_party_credits.index + 1
    return df_bank, df_party_credits


# ---------------------------------------------------------
# 2. PARSE LIST OF SALES VOUCHERS (EXCEL)
# ---------------------------------------------------------
def get_sales_parties(file_bytes):
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    sheet = "Sheet1" if "Sheet1" in xls.sheet_names else xls.sheet_names[0]
    df_raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet, header=None)

    header_idx = 0
    for i in range(min(15, len(df_raw))):
        row_str = " ".join(df_raw.iloc[i].dropna().astype(str)).lower()
        if "vch/bill no" in row_str or "particulars" in row_str:
            header_idx = i
            break

    parties = (
        df_raw.iloc[header_idx + 1 :, 2]
        .dropna()
        .astype(str)
        .str.strip()
    )
    parties = [p for p in parties.unique() if p != "" and p.lower() != "totals"]
    return parties, sheet, header_idx


def parse_sales_excel(file_bytes, selected_parties, gst_rate=18.0):
    parties, sheet, header_idx = get_sales_parties(file_bytes)
    df_raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet, header=None)

    data = df_raw.iloc[header_idx + 1 :, :9].copy()
    data.columns = ["Date", "Inv_No", "Particulars", "GSTIN", "Item", "Qty", "Unit", "Price", "Amount"]

    # Party aur Date forward-fill karein
    data["Party_Clean"] = data["Particulars"].apply(
        lambda x: str(x).strip() if pd.notna(x) and str(x).strip() != "" else None
    )
    data["Party_Clean"] = data["Party_Clean"].ffill()
    data["Date_Clean"] = data["Date"].apply(parse_date_safe).ffill()

    # Selected parties filter
    data = data[data["Party_Clean"].isin(selected_parties)].copy()

    # Sirf valid invoice rows rakhein
    data = data[data["Inv_No"].notna() & (data["Inv_No"].astype(str).str.strip() != "")].copy()
    data["Inv_No_Raw"] = data["Inv_No"].astype(str).str.strip()
    data["Inv_Key"] = data["Inv_No_Raw"].apply(normalize_inv_no)
    data["Inv_Loose_Key"] = data["Inv_No_Raw"].apply(loose_inv_key)
    data["Amount"] = pd.to_numeric(data["Amount"], errors="coerce").fillna(0.0)

    # Group by Invoice No
    inv_df = (
        data.groupby(["Inv_No_Raw", "Inv_Key", "Inv_Loose_Key", "Party_Clean"], as_index=False)
        .agg(
            Sales_Date=("Date_Clean", "first"),
            Taxable_Amount=("Amount", "sum"),
            Item_Count=("Item", "count"),
        )
    )
    inv_df["GST_Amount"] = (inv_df["Taxable_Amount"] * (gst_rate / 100.0)).round(2)
    inv_df["Sales_Gross_Amount"] = (inv_df["Taxable_Amount"] + inv_df["GST_Amount"]).round(2)
    inv_df = inv_df.sort_values(["Sales_Date", "Inv_No_Raw"]).reset_index(drop=True)
    return inv_df


# ---------------------------------------------------------
# 3. PARSE TALLY LEDGER (EXCEL)
# ---------------------------------------------------------
def parse_tally_excel(file_bytes):
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    sheet = xls.sheet_names[0]
    df_raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet, header=None)

    header_idx = 0
    for i in range(min(15, len(df_raw))):
        row_str = " ".join(df_raw.iloc[i].dropna().astype(str)).lower()
        if "vch type" in row_str and "debit" in row_str:
            header_idx = i
            break

    df = df_raw.iloc[header_idx + 1 :, :7].copy()
    df.columns = ["Date", "DrCr", "Particulars", "Vch_Type", "Vch_No", "Debit", "Credit"]

    df["Date_Clean"] = df["Date"].apply(parse_date_safe)
    df["Particulars_Clean"] = df["Particulars"].astype(str).str.strip()
    df["Vch_Type_Clean"] = df["Vch_Type"].astype(str).str.strip()
    df["Vch_No_Clean"] = df["Vch_No"].apply(lambda x: "" if pd.isna(x) else str(x).strip())
    df["Debit_Num"] = df["Debit"].apply(clean_num)
    df["Credit_Num"] = df["Credit"].apply(clean_num)

    # Opening & Closing Balance extract karein
    ob_rows = df[df["Particulars_Clean"].str.contains("Opening Balance", case=False, na=False)]
    opening_bal = 0.0
    if not ob_rows.empty:
        opening_bal = float(ob_rows.iloc[0]["Debit_Num"] - ob_rows.iloc[0]["Credit_Num"])

    cb_rows = df[df["Particulars_Clean"].str.contains("Closing Balance", case=False, na=False)]
    tally_closing = 0.0
    if not cb_rows.empty:
        # Tally ledger mein Closing Balance opposite side par likha hota hai
        tally_closing = float(cb_rows.iloc[0]["Credit_Num"] - cb_rows.iloc[0]["Debit_Num"])

    # Sales entries
    tally_sales = df[df["Vch_Type_Clean"].str.lower() == "sales"].copy()
    tally_sales["Inv_Key"] = tally_sales["Vch_No_Clean"].apply(normalize_inv_no)
    tally_sales["Inv_Loose_Key"] = tally_sales["Vch_No_Clean"].apply(loose_inv_key)
    tally_sales = tally_sales.rename(
        columns={"Date_Clean": "Tally_Date", "Vch_No_Clean": "Tally_Inv_No", "Debit_Num": "Tally_Sales_Amount"}
    )[["Tally_Date", "Tally_Inv_No", "Inv_Key", "Inv_Loose_Key", "Tally_Sales_Amount"]].reset_index(drop=True)

    # Receipt entries
    tally_receipts = df[df["Vch_Type_Clean"].str.lower() == "receipt"].copy()
    tally_receipts = tally_receipts.rename(
        columns={"Date_Clean": "Tally_Date", "Vch_No_Clean": "Tally_Vch_No", "Credit_Num": "Tally_Receipt_Amount"}
    )[["Tally_Date", "Tally_Vch_No", "Particulars_Clean", "Tally_Receipt_Amount"]].reset_index(drop=True)
    tally_receipts["Tally_Row_ID"] = tally_receipts.index + 1

    # Other entries (Payment / Journal / Credit Note etc.)
    other_mask = (
        ~df["Vch_Type_Clean"].str.lower().isin(["sales", "receipt", "nan", ""])
        & ~df["Particulars_Clean"].str.contains("Opening Balance|Closing Balance", case=False, na=False)
        & ((df["Debit_Num"] > 0) | (df["Credit_Num"] > 0))
    )
    tally_others = df[other_mask][
        ["Date_Clean", "Particulars_Clean", "Vch_Type_Clean", "Vch_No_Clean", "Debit_Num", "Credit_Num"]
    ].reset_index(drop=True)

    return opening_bal, tally_closing, tally_sales, tally_receipts, tally_others


# ---------------------------------------------------------
# 4. PARSE PARTY PAYMENT VOUCHER PDFs (MULTIPLE FILES)
# ---------------------------------------------------------
def parse_payment_voucher_pdfs(uploaded_pdfs):
    voucher_headers = []
    voucher_lines = []

    for f in uploaded_pdfs:
        f_bytes = f.read()
        full_text = ""
        with pdfplumber.open(io.BytesIO(f_bytes)) as pdf:
            for page in pdf.pages:
                full_text += "\n" + (page.extract_text() or "")

        # Voucher No
        v_no_m = re.search(r"(WT/PAYV/[A-Z0-9/]+)", full_text)
        voucher_no = v_no_m.group(1) if v_no_m else f.name

        # Voucher Date (e.g. Apr 2 2026)
        date_m = re.search(
            r"Cheque/DD/RTGS\s*No\s*&\s*Date\s*:\s*\S*\s*([A-Za-z]{3}\s+\d{1,2}\s+\d{4})",
            full_text,
            re.IGNORECASE,
        )
        if not date_m:
            date_m = re.search(r"\b([A-Za-z]{3}\s+\d{1,2}\s+\d{4})\b", full_text)
        pay_date = parse_date_safe(date_m.group(1)) if date_m else pd.NaT

        # Total Payment Voucher Amount
        tot_m = re.search(r"Total\s+Payment\s+Voucher\s+Amount\s+Rs\s*:\s*([\d,]+\.\d+)", full_text, re.IGNORECASE)
        total_amt = clean_num(tot_m.group(1)) if tot_m else 0.0

        voucher_headers.append({
            "File_Name": f.name,
            "Voucher_No": voucher_no,
            "Voucher_Date": pay_date,
            "Voucher_Total_Amount": total_amt,
        })

        # Line items: e.g. "1 25-26/735 [Mar 18 2026] IGNIS CUT 3112.00 Dr"
        line_pattern = re.compile(
            r"(?P<inv>\d{2}-\d{2}/[A-Za-z0-9]+)\s*\[(?P<inv_dt>[^\]]+)\].*?(?P<amt>[\d,]+\.\d{2})\s*(?P<drcr>Dr|Cr)",
            re.IGNORECASE,
        )
        found_any = False
        for m in line_pattern.finditer(full_text):
            found_any = True
            amt_val = clean_num(m.group("amt"))
            drcr = m.group("drcr").strip().upper()
            # Cr entry inside payment voucher usually means TDS / Deduction
            signed_amt = amt_val if drcr == "DR" else -amt_val
            inv_raw = m.group("inv").strip()
            voucher_lines.append({
                "File_Name": f.name,
                "Voucher_No": voucher_no,
                "Voucher_Date": pay_date,
                "Inv_No_Voucher": inv_raw,
                "Inv_Key": normalize_inv_no(inv_raw),
                "Inv_Loose_Key": loose_inv_key(inv_raw),
                "Inv_Date_Voucher": parse_date_safe(m.group("inv_dt").strip()),
                "Dr_Cr": drcr,
                "Line_Amount": signed_amt,
            })

        if not found_any:
            voucher_lines.append({
                "File_Name": f.name,
                "Voucher_No": voucher_no,
                "Voucher_Date": pay_date,
                "Inv_No_Voucher": "UNPARSED_CHECK_PDF",
                "Inv_Key": "",
                "Inv_Loose_Key": "",
                "Inv_Date_Voucher": pd.NaT,
                "Dr_Cr": "DR",
                "Line_Amount": total_amt,
            })

    return pd.DataFrame(voucher_headers), pd.DataFrame(voucher_lines)


# ---------------------------------------------------------
# 5. RECONCILIATION ENGINES
# ---------------------------------------------------------
def reconcile_sales_vs_tally(sales_df, tally_sales_df, amt_tol=1.0):
    # First check duplicates inside Tally
    tally_grp = tally_sales_df.groupby("Inv_Loose_Key", as_index=False).agg(
        Tally_Inv_No=("Tally_Inv_No", lambda x: ", ".join(x)),
        Tally_Date=("Tally_Date", "first"),
        Tally_Sales_Amount=("Tally_Sales_Amount", "sum"),
        Tally_Entry_Count=("Tally_Inv_No", "count"),
    )
    sales_grp = sales_df.groupby("Inv_Loose_Key", as_index=False).agg(
        Sales_Inv_No=("Inv_No_Raw", lambda x: ", ".join(x)),
        Sales_Date=("Sales_Date", "first"),
        Taxable_Amount=("Taxable_Amount", "sum"),
        Sales_Gross_Amount=("Sales_Gross_Amount", "sum"),
    )

    merged = pd.merge(sales_grp, tally_grp, on="Inv_Loose_Key", how="outer")
    merged["Sales_Gross_Amount"] = merged["Sales_Gross_Amount"].fillna(0.0)
    merged["Tally_Sales_Amount"] = merged["Tally_Sales_Amount"].fillna(0.0)
    merged["Diff_Amount"] = (merged["Sales_Gross_Amount"] - merged["Tally_Sales_Amount"]).round(2)

    def classify(r):
        issues = []
        if pd.isna(r["Sales_Inv_No"]):
            return "Extra in Tally (Not in Sales Sheet)"
        if pd.isna(r["Tally_Inv_No"]):
            return "Missing in Tally"
        if r["Tally_Entry_Count"] > 1:
            issues.append("Duplicate in Tally")
        if normalize_inv_no(r["Sales_Inv_No"]) != normalize_inv_no(r["Tally_Inv_No"]):
            issues.append(f"Inv No Typo ({r['Sales_Inv_No']} vs {r['Tally_Inv_No']})")
        if abs(r["Diff_Amount"]) > amt_tol:
            issues.append("Amount Mismatch")
        if pd.notna(r["Sales_Date"]) and pd.notna(r["Tally_Date"]) and r["Sales_Date"] != r["Tally_Date"]:
            issues.append("Date Mismatch")
        return " | ".join(issues) if issues else "Matched"

    merged["Status"] = merged.apply(classify, axis=1)
    merged["Source_Sheet_Issue"] = merged["Status"].apply(
        lambda s: "OK" if s == "Matched" else "Tally Sheet (vs Sales Sheet)"
    )
    return merged


def reconcile_bank_vs_tally(bank_df, tally_rcpt_df, amt_tol=1.0, date_tol_days=3):
    b = bank_df.copy().reset_index(drop=True)
    t = tally_rcpt_df.copy().reset_index(drop=True)
    b["Matched"] = False
    t["Matched"] = False

    results = []

    # Pass 1: Exact Date + Exact Amount
    for bi, brow in b.iterrows():
        cand = t[
            (~t["Matched"])
            & (t["Tally_Date"] == brow["Bank_Date"])
            & ((t["Tally_Receipt_Amount"] - brow["Credit"]).abs() <= amt_tol)
        ]
        if not cand.empty:
            ti = cand.index[0]
            b.at[bi, "Matched"] = True
            t.at[ti, "Matched"] = True
            results.append({
                "Bank_Date": brow["Bank_Date"],
                "Bank_Credit": brow["Credit"],
                "Bank_Description": brow["Description"],
                "Tally_Date": t.at[ti, "Tally_Date"],
                "Tally_Vch_No": t.at[ti, "Tally_Vch_No"],
                "Tally_Credit": t.at[ti, "Tally_Receipt_Amount"],
                "Diff_Amount": round(brow["Credit"] - t.at[ti, "Tally_Receipt_Amount"], 2),
                "Status": "Matched",
                "Source_Sheet_Issue": "OK",
            })

    # Pass 2: Same Amount within +/- date_tol_days (Date Mismatch)
    for bi, brow in b[~b["Matched"]].iterrows():
        cand = t[
            (~t["Matched"])
            & ((t["Tally_Receipt_Amount"] - brow["Credit"]).abs() <= amt_tol)
            & ((t["Tally_Date"] - brow["Bank_Date"]).abs() <= pd.Timedelta(days=date_tol_days))
        ]
        if not cand.empty:
            ti = cand.index[0]
            b.at[bi, "Matched"] = True
            t.at[ti, "Matched"] = True
            results.append({
                "Bank_Date": brow["Bank_Date"],
                "Bank_Credit": brow["Credit"],
                "Bank_Description": brow["Description"],
                "Tally_Date": t.at[ti, "Tally_Date"],
                "Tally_Vch_No": t.at[ti, "Tally_Vch_No"],
                "Tally_Credit": t.at[ti, "Tally_Receipt_Amount"],
                "Diff_Amount": round(brow["Credit"] - t.at[ti, "Tally_Receipt_Amount"], 2),
                "Status": "Date Mismatch in Tally",
                "Source_Sheet_Issue": "Tally Sheet (vs Bank Statement)",
            })

    # Pass 3: Unmatched Bank Credits (Missing in Tally)
    for bi, brow in b[~b["Matched"]].iterrows():
        results.append({
            "Bank_Date": brow["Bank_Date"],
            "Bank_Credit": brow["Credit"],
            "Bank_Description": brow["Description"],
            "Tally_Date": pd.NaT,
            "Tally_Vch_No": "",
            "Tally_Credit": 0.0,
            "Diff_Amount": round(brow["Credit"], 2),
            "Status": "Missing in Tally (Received in Bank)",
            "Source_Sheet_Issue": "Tally Sheet (Missing Receipt)",
        })

    # Pass 4: Unmatched Tally Receipts (Extra / Wrong in Tally)
    for ti, trow in t[~t["Matched"]].iterrows():
        results.append({
            "Bank_Date": pd.NaT,
            "Bank_Credit": 0.0,
            "Bank_Description": "",
            "Tally_Date": trow["Tally_Date"],
            "Tally_Vch_No": trow["Tally_Vch_No"],
            "Tally_Credit": trow["Tally_Receipt_Amount"],
            "Diff_Amount": round(-trow["Tally_Receipt_Amount"], 2),
            "Status": "Extra / Wrong Entry in Tally (Not in Bank)",
            "Source_Sheet_Issue": "Tally Sheet (Extra Receipt)",
        })

    res_df = pd.DataFrame(results)
    if not res_df.empty:
        res_df["Sort_Date"] = res_df["Bank_Date"].fillna(res_df["Tally_Date"])
        res_df = res_df.sort_values("Sort_Date").drop(columns=["Sort_Date"]).reset_index(drop=True)
    return res_df


def reconcile_vouchers_vs_bank(v_headers, bank_df, amt_tol=1.0, date_tol_days=3):
    if v_headers.empty:
        return pd.DataFrame()
    b = bank_df.copy().reset_index(drop=True)
    b["Used"] = False
    rows = []

    for _, vr in v_headers.iterrows():
        v_dt = vr["Voucher_Date"]
        v_amt = vr["Voucher_Total_Amount"]

        # Exact match
        cand = b[
            (~b["Used"])
            & (b["Bank_Date"] == v_dt)
            & ((b["Credit"] - v_amt).abs() <= amt_tol)
        ]
        status = ""
        if not cand.empty:
            bi = cand.index[0]
            b.at[bi, "Used"] = True
            status = "Matched with Bank"
            b_dt, b_amt = b.at[bi, "Bank_Date"], b.at[bi, "Credit"]
        else:
            # Date tolerance match
            cand2 = b[
                (~b["Used"])
                & ((b["Credit"] - v_amt).abs() <= amt_tol)
                & ((b["Bank_Date"] - v_dt).abs() <= pd.Timedelta(days=date_tol_days))
            ]
            if not cand2.empty:
                bi = cand2.index[0]
                b.at[bi, "Used"] = True
                status = "Date Mismatch (Voucher vs Bank)"
                b_dt, b_amt = b.at[bi, "Bank_Date"], b.at[bi, "Credit"]
            else:
                status = "Not Found in Bank / Amount Mismatch"
                b_dt, b_amt = pd.NaT, 0.0

        rows.append({
            "File_Name": vr["File_Name"],
            "Voucher_No": vr["Voucher_No"],
            "Voucher_Date": v_dt,
            "Voucher_Amount": v_amt,
            "Bank_Date": b_dt,
            "Bank_Amount": b_amt,
            "Diff": round(v_amt - b_amt, 2),
            "Status": status,
            "Source_Sheet_Issue": "OK" if status == "Matched with Bank" else "Party Payment Voucher (vs Bank)",
        })
    return pd.DataFrame(rows)


def build_invoice_outstanding(sales_df, voucher_lines_df):
    out = sales_df[
        ["Sales_Date", "Inv_No_Raw", "Inv_Loose_Key", "Party_Clean", "Taxable_Amount", "GST_Amount", "Sales_Gross_Amount"]
    ].copy()

    if voucher_lines_df is not None and not voucher_lines_df.empty:
        v_grp = voucher_lines_df.groupby("Inv_Loose_Key", as_index=False).agg(
            Paid_Per_Voucher=("Line_Amount", "sum"),
            Voucher_Nos=("Voucher_No", lambda x: ", ".join(sorted(set(x)))),
            Last_Payment_Date=("Voucher_Date", "max"),
        )
        out = pd.merge(out, v_grp, on="Inv_Loose_Key", how="left")
        out["Paid_Per_Voucher"] = out["Paid_Per_Voucher"].fillna(0.0)
        out["Voucher_Nos"] = out["Voucher_Nos"].fillna("")
    else:
        out["Paid_Per_Voucher"] = 0.0
        out["Voucher_Nos"] = ""
        out["Last_Payment_Date"] = pd.NaT

    out["Pending_Amount"] = (out["Sales_Gross_Amount"] - out["Paid_Per_Voucher"]).round(2)

    def inv_status(r):
        if r["Paid_Per_Voucher"] == 0:
            return "Unpaid"
        if abs(r["Pending_Amount"]) <= 1.0:
            return "Paid"
        if r["Pending_Amount"] > 1.0:
            return "Short Paid / Partial (Check TDS)"
        return "Overpaid / Excess"

    out["Payment_Status"] = out.apply(inv_status, axis=1)
    out = out.drop(columns=["Inv_Loose_Key"]).rename(columns={"Inv_No_Raw": "Invoice_No", "Party_Clean": "Party"})
    return out


# ---------------------------------------------------------
# EXCEL EXPORT WITH CLEAN FORMATTING
# ---------------------------------------------------------
def export_to_excel(sheets_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        wb = writer.book
        hdr_fmt = wb.add_format({
            "bold": True, "bg_color": "#1F4E78", "font_color": "white",
            "border": 1, "align": "center", "valign": "vcenter"
        })
        num_fmt = wb.add_format({"num_format": "#,##0.00", "border": 1, "align": "right"})
        date_fmt = wb.add_format({"num_format": "dd-mmm-yyyy", "border": 1, "align": "center"})
        txt_fmt = wb.add_format({"border": 1, "align": "left"})

        for name, df in sheets_dict.items():
            safe_name = name[:31]
            if df is None or df.empty:
                pd.DataFrame({"Info": ["No records / No mismatches found"]}).to_excel(
                    writer, sheet_name=safe_name, index=False
                )
                continue

            df_write = df.copy()
            df_write.to_excel(writer, sheet_name=safe_name, index=False, startrow=1, header=False)
            ws = writer.sheets[safe_name]

            for col_idx, col_name in enumerate(df_write.columns):
                ws.write(0, col_idx, col_name, hdr_fmt)
                max_len = max(
                    len(str(col_name)),
                    df_write[col_name].astype(str).map(len).max() if len(df_write) > 0 else 10,
                )
                width = min(max_len + 4, 42)
                if pd.api.types.is_numeric_dtype(df_write[col_name]):
                    ws.set_column(col_idx, col_idx, max(width, 15), num_fmt)
                elif pd.api.types.is_datetime64_any_dtype(df_write[col_name]):
                    ws.set_column(col_idx, col_idx, 14, date_fmt)
                else:
                    ws.set_column(col_idx, col_idx, width, txt_fmt)
            ws.freeze_panes(1, 0)

    return output.getvalue()


# ---------------------------------------------------------
# SIDEBAR UI & FILE UPLOADS
# ---------------------------------------------------------
with st.sidebar:
    st.header("⚙️ Settings")
    party_bank_kw = st.text_input("Bank Statement Party Keyword", value="HAWKINS")
    gst_rate = st.number_input("Sales GST Rate (%)", min_value=0.0, max_value=28.0, value=18.0, step=0.5)
    amt_tol = st.number_input("Amount Tolerance (₹)", min_value=0.0, max_value=50.0, value=1.0, step=0.5)
    date_tol = st.number_input("Date Tolerance (Days)", min_value=0, max_value=15, value=3, step=1)

st.subheader("1. Upload Required Files")
c1, c2 = st.columns(2)
with c1:
    bank_file = st.file_uploader("🏦 Bank Statement (PDF)", type=["pdf"])
    sales_file = st.file_uploader("🧾 List of Sales Vouchers (Excel)", type=["xlsx", "xls"])
with c2:
    tally_file = st.file_uploader("📒 Tally Party Ledger (Excel)", type=["xlsx", "xls"])
    voucher_files = st.file_uploader(
        "📄 Party Payment Vouchers (Multiple PDFs)", type=["pdf"], accept_multiple_files=True
    )

if bank_file and sales_file and tally_file:
    sales_bytes = sales_file.read()
    all_parties, _, _ = get_sales_parties(sales_bytes)
    default_parties = [p for p in all_parties if party_bank_kw.lower() in p.lower()]
    if not default_parties and all_parties:
        default_parties = [all_parties[0]]

    selected_parties = st.multiselect(
        "Select Party Name(s) from Sales Sheet to include:",
        options=all_parties,
        default=default_parties,
    )

    if st.button("🚀 Run 4-Way Reconciliation & Extract Exact Outstanding", type="primary"):
        with st.spinner("Files analyze aur reconcile ho rahi hain..."):
            # 1. Bank
            _, bank_party_df = parse_bank_pdf(bank_file.read(), party_keyword=party_bank_kw)
            # 2. Sales
            sales_df = parse_sales_excel(sales_bytes, selected_parties, gst_rate=gst_rate)
            # 3. Tally
            ob_tally, cb_tally, tally_sales_df, tally_rcpt_df, tally_other_df = parse_tally_excel(tally_file.read())
            # 4. Vouchers
            if voucher_files:
                v_headers, v_lines = parse_payment_voucher_pdfs(voucher_files)
            else:
                v_headers, v_lines = pd.DataFrame(), pd.DataFrame()

            # Reconciliations
            sales_audit_df = reconcile_sales_vs_tally(sales_df, tally_sales_df, amt_tol=amt_tol)
            bank_audit_df = reconcile_bank_vs_tally(
                bank_party_df, tally_rcpt_df, amt_tol=amt_tol, date_tol_days=date_tol
            )
            voucher_bank_audit_df = reconcile_vouchers_vs_bank(
                v_headers, bank_party_df, amt_tol=amt_tol, date_tol_days=date_tol
            )
            inv_outstanding_df = build_invoice_outstanding(sales_df, v_lines)

            # Summary Calculations
            total_sales_correct = round(sales_df["Sales_Gross_Amount"].sum(), 2)
            total_bank_received = round(bank_party_df["Credit"].sum(), 2)
            exact_outstanding = round(ob_tally + total_sales_correct - total_bank_received, 2)
            net_diff_vs_tally = round(exact_outstanding - cb_tally, 2)

            summary_df = pd.DataFrame([
                {"Particulars": "Opening Balance (as per Tally)", "Amount_INR": ob_tally},
                {"Particulars": "(+) Total Correct Sales (List of Sales Sheet)", "Amount_INR": total_sales_correct},
                {"Particulars": "(-) Total Actual Payments Received (Bank Statement)", "Amount_INR": -total_bank_received},
                {"Particulars": "(=) EXACT CORRECTED OUTSTANDING", "Amount_INR": exact_outstanding},
                {"Particulars": "Tally Closing Balance (As per Tally Sheet)", "Amount_INR": cb_tally},
                {"Particulars": "Net Difference (Exact - Tally)", "Amount_INR": net_diff_vs_tally},
            ])

            # KPI Metrics
            st.divider()
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Correct Sales (Sales Sheet)", f"₹{total_sales_correct:,.2f}")
            m2.metric("Actual Received (Bank)", f"₹{total_bank_received:,.2f}")
            m3.metric("Exact Outstanding", f"₹{exact_outstanding:,.2f}")
            m4.metric("Diff vs Tally Closing", f"₹{net_diff_vs_tally:,.2f}")

            # Tabs for Detailed Review
            t1, t2, t3, t4, t5 = st.tabs([
                "📌 Summary & Outstanding",
                "🚨 Sales vs Tally Mismatches",
                "🏦 Bank vs Tally Mismatches",
                "📄 Voucher vs Bank & Prior Bills",
                "📋 Invoice-wise Outstanding",
            ])

            with t1:
                st.dataframe(summary_df, use_container_width=True)
                if not tally_other_df.empty:
                    st.warning("Tally mein Sales/Receipt ke alawa yeh extra entries (Payment/Journal/CN) bhi hain:")
                    st.dataframe(tally_other_df, use_container_width=True)

            with t2:
                sales_mm = sales_audit_df[sales_audit_df["Status"] != "Matched"]
                st.write(f"**Total Sales Mismatches:** {len(sales_mm)}")
                st.dataframe(sales_mm, use_container_width=True)

            with t3:
                bank_mm = bank_audit_df[bank_audit_df["Status"] != "Matched"]
                st.write(f"**Total Bank vs Tally Receipt Mismatches:** {len(bank_mm)}")
                st.dataframe(bank_mm, use_container_width=True)

            with t4:
                if voucher_bank_audit_df.empty:
                    st.info("Koi Payment Voucher PDF upload nahi hua hai.")
                else:
                    st.write("**Payment Voucher Total vs Bank Statement:**")
                    st.dataframe(voucher_bank_audit_df, use_container_width=True)
                    # Prior year / Opening balance bills mentioned in vouchers
                    sales_keys = set(sales_df["Inv_Loose_Key"])
                    prior_bills = v_lines[~v_lines["Inv_Loose_Key"].isin(sales_keys)]
                    if not prior_bills.empty:
                        st.write("**Vouchers mein mention kiye gaye Opening / Prior-Year Bills (Current Sales Sheet mein nahi):**")
                        st.dataframe(prior_bills, use_container_width=True)

            with t5:
                st.dataframe(inv_outstanding_df, use_container_width=True)

            # Excel Download
            excel_bytes = export_to_excel({
                "Summary_Reconciliation": summary_df,
                "Exact_Outstanding_Invoices": inv_outstanding_df,
                "Mismatch_Sales_vs_Tally": sales_audit_df[sales_audit_df["Status"] != "Matched"],
                "Mismatch_Bank_vs_Tally": bank_audit_df[bank_audit_df["Status"] != "Matched"],
                "Voucher_vs_Bank_Audit": voucher_bank_audit_df,
                "Full_Sales_Audit": sales_audit_df,
                "Full_Bank_Audit": bank_audit_df,
                "Bank_Party_Credits": bank_party_df,
            })

            st.download_button(
                label="📥 Download Complete Reconciliation & Outstanding Excel (.xlsx)",
                data=excel_bytes,
                file_name=f"{party_bank_kw}_Exact_Outstanding_Audit.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
else:
    st.info("Shuru karne ke liye kam se kam **Bank Statement PDF**, **List of Sales Excel**, aur **Tally Ledger Excel** upload karein. Payment Voucher PDFs (1 ya multiple) bhi saath mein upload kar sakte hain.")
