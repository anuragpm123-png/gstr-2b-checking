import streamlit as st
import pandas as pd
import re
from io import BytesIO

# =====================================================
# PAGE CONFIG
# =====================================================
st.set_page_config(page_title="GSTR-2B Checking", layout="wide")
st.title("GSTR-2B Checking")

# =====================================================
# FILE UPLOAD
# =====================================================
gstr2b_file = st.file_uploader("Upload GSTR-2B Excel", type="xlsx")
tally_file = st.file_uploader("Upload Tally Excel", type="xlsx")

# =====================================================
# HELPER FUNCTIONS
# =====================================================
def normalize_invoice(x):
    if pd.isna(x):
        return ""
    x = str(x).upper().strip()
    return re.sub(r'[^0-9]', '', x).lstrip('0') or '0'

def normalize_gstin(x):
    return "" if pd.isna(x) else str(x).upper().strip()

def clean_amount(x):
    if pd.isna(x):
        return 0.0
    x = str(x).replace(",", "").replace("DR", "").replace("CR", "").strip()
    try:
        return round(float(x), 2)
    except:
        return 0.0

def to_excel(dfs):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, df in dfs.items():
            df.to_excel(writer, sheet_name=name, index=False)
    return output.getvalue()

# =====================================================
# MAIN LOGIC
# =====================================================
if gstr2b_file and tally_file:

    # -------- LOAD --------
    g2b = pd.read_excel(gstr2b_file)
    tal = pd.read_excel(tally_file)

    g2b.columns = g2b.columns.str.strip()
    tal.columns = tal.columns.str.strip()

    rename = {
        "Supplier Invoice No": "Invoice_No",
        "Gross Total": "Gross",
        "INPUT IGST": "IGST",
        "INPUT CGST": "CGST",
        "INPUT SGST": "SGST"
    }

    g2b = g2b.rename(columns=rename)
    tal = tal.rename(columns=rename)

    for col in ["Gross", "IGST", "CGST", "SGST"]:
        g2b[col] = g2b[col].apply(clean_amount)
        tal[col] = tal[col].apply(clean_amount)

    for df in [g2b, tal]:
        df["GSTIN_KEY"] = df["GSTIN"].apply(normalize_gstin)
        df["INV_KEY"] = df["Invoice_No"].apply(normalize_invoice)
        df["TOTAL_TAX"] = df["IGST"] + df["CGST"] + df["SGST"]

    # -------- GROUP (invoice level) --------
    g2b_g = g2b.groupby(["GSTIN_KEY", "INV_KEY"], as_index=False).agg({
        "Gross": "sum",
        "TOTAL_TAX": "sum"
    })

    tal_g = tal.groupby(["GSTIN_KEY", "INV_KEY"], as_index=False).agg({
        "Gross": "sum",
        "TOTAL_TAX": "sum"
    })

    # -------- MERGE --------
    merged = pd.merge(
        g2b_g,
        tal_g,
        on=["GSTIN_KEY", "INV_KEY"],
        how="outer",
        suffixes=("_2B", "_TALLY"),
        indicator=True
    )

    # -------- STATUS --------
    def final_status(row):
        if row["_merge"] == "both":
            if abs(row["Gross_2B"] - row["Gross_TALLY"]) <= 1:
                return "Matched"
            return "Amount Mismatch"
        if row["_merge"] == "left_only":
            return "Missing in Tally"
        return "Missing in GSTR-2B"

    merged["Status"] = merged.apply(final_status, axis=1)

    # -------- EXPLANATION --------
    def explain(row):
        if row["Status"] == "Matched":
            return "Invoice & amount match"
        if row["Status"] == "Amount Mismatch":
            return f"Gross differs (2B: {row['Gross_2B']}, Tally: {row['Gross_TALLY']})"
        if row["Status"] == "Missing in GSTR-2B":
            return "Invoice present in Tally but not in GSTR-2B"
        return "Invoice present in GSTR-2B but not in Tally"

    merged["Explanation"] = merged.apply(explain, axis=1)

    # -------- ITC --------
    merged["ITC_Status"] = merged["Status"].apply(
        lambda x: "Eligible" if x == "Matched" else "Review / Block"
    )

    # -------- SPLIT --------
    matched = merged[merged["Status"] == "Matched"]
    mismatch = merged[merged["Status"] == "Amount Mismatch"]
    missing_2b = merged[merged["Status"] == "Missing in GSTR-2B"]
    missing_tally = merged[merged["Status"] == "Missing in Tally"]

    # =====================================================
    # DASHBOARD
    # =====================================================
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Matched", len(matched))
    c2.metric("Amount Mismatch", len(mismatch))
    c3.metric("Missing in 2B", len(missing_2b))
    c4.metric("Missing in Tally", len(missing_tally))

    st.subheader("✅ Matched Invoices")
    st.dataframe(matched)

    st.subheader("⚠️ Amount Mismatch")
    st.dataframe(mismatch)

    st.subheader("❌ Missing in GSTR-2B")
    st.dataframe(missing_2b)

    st.subheader("❌ Missing in Tally")
    st.dataframe(missing_tally)

    # -------- DOWNLOAD --------
    st.download_button(
        "⬇ Download Final Report",
        to_excel({
            "Matched": matched,
            "Amount_Mismatch": mismatch,
            "Missing_in_GSTR2B": missing_2b,
            "Missing_in_Tally": missing_tally
        }),
        "GSTR_2B_Checking_Final.xlsx"
    )
