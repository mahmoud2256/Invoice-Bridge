"""
Invoice Bridge
--------------
Reconciles internal system records (Voucher Transactions + Payments + Supplier
Masterdata) against the ETA e-invoice portal export.

Run locally:
    pip install -r requirements.txt
    streamlit run app.py
"""

import difflib
import io
import re
import xml.etree.ElementTree as ET

import pandas as pd
import streamlit as st

# --------------------------------------------------------------------------
# Page config & style
# --------------------------------------------------------------------------
st.set_page_config(page_title="Invoice Bridge", page_icon="🧾", layout="wide")

CUSTOM_CSS = """
<style>
/* ===== Invoice Bridge - Professional Fixed Theme ===== */
.stApp {
    background-color: #0F172A;
    color: #F1F5F9;
}
section[data-testid="stSidebar"] {
    background-color: #111B2F;
    border-right: 1px solid #1E293B;
}
section[data-testid="stSidebar"] * {
    color: #F1F5F9 !important;
}
h1, h2, h3 {
    color: #F8FAFC !important;
    font-weight: 700;
    letter-spacing: -0.02em;
}
p, span, label, li, div {
    color: #F1F5F9;
}

/* Metrics */
[data-testid="stMetric"] {
    background-color: #1E293B;
    border: 1px solid #334155;
    border-radius: 12px;
    padding: 16px 18px;
    box-shadow: 0 1px 3px rgba(0,0,0,0.3);
}
[data-testid="stMetricValue"] { color: #38BDF8 !important; font-weight: 700; }
[data-testid="stMetricLabel"] { color: #94A3B8 !important; font-size: 13px; }

/* ===== FIX WHITE BOXES - File Uploader Button ===== */
[data-testid="stFileUploaderDropzone"] {
    background-color: #1E293B;
    border: 1.5px dashed #3B82F6;
    border-radius: 12px;
}
[data-testid="stFileUploader"] button,
[data-testid="stFileUploaderDropzone"] button,
div[data-testid="stFileUploader"] > div > button {
    background-color: #F8FAFC !important;
    color: #0F172A !important;
    border: 1px solid #CBD5E1 !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
}
[data-testid="stFileUploader"] button p,
[data-testid="stFileUploader"] button div,
[data-testid="stFileUploader"] button span,
[data-testid="stFileUploaderDropzone"] button p,
[data-testid="stFileUploaderDropzone"] button span {
    color: #0F172A !important;
}
[data-testid="stFileUploader"] button:hover {
    background-color: #FFFFFF !important;
    border-color: #3B82F6 !important;
    color: #0F172A !important;
}

/* ===== FIX LOGIN BUTTON ===== */
div.stButton > button,
[data-testid="stFormSubmitButton"] button {
    background: linear-gradient(90deg, #3B82F6 0%, #2563EB 100%) !important;
    color: #FFFFFF !important;
    font-weight: 700 !important;
    border: none !important;
    border-radius: 10px !important;
    box-shadow: 0 4px 6px -1px rgba(59,130,246,0.3) !important;
}
div.stButton > button p,
div.stButton > button div,
div.stButton > button span,
[data-testid="stFormSubmitButton"] button p,
[data-testid="stFormSubmitButton"] button div,
[data-testid="stFormSubmitButton"] button span {
    color: #FFFFFF !important;
}
div.stButton > button:hover,
[data-testid="stFormSubmitButton"] button:hover {
    background: linear-gradient(90deg, #2563EB 0%, #1D4ED8 100%) !important;
    transform: translateY(-1px);
}

/* Log out button - secondary */
section[data-testid="stSidebar"] div.stButton > button {
    background: #1E293B !important;
    border: 1px solid #334155 !important;
    box-shadow: none !important;
    color: #F1F5F9 !important;
}
section[data-testid="stSidebar"] div.stButton > button p {
    color: #F1F5F9 !important;
}
section[data-testid="stSidebar"] div.stButton > button:hover {
    background: #EF4444 !important;
    border-color: #EF4444 !important;
}
section[data-testid="stSidebar"] div.stButton > button:hover p {
    color: white !important;
}

/* Download button */
.stDownloadButton > button {
    background: linear-gradient(90deg, #06B6D4 0%, #0891B2 100%) !important;
    color: #FFFFFF !important;
    font-weight: 600 !important;
    border: none !important;
    border-radius: 10px !important;
}
.stDownloadButton > button p { color: #FFFFFF !important; }

/* Inputs */
div[data-baseweb="input"] input {
    background-color: #1E293B;
    color: #F1F5F9 !important;
    border-radius: 8px;
}
div[data-baseweb="select"] * { color: #0F172A !important; }

/* Dataframe */
.stDataFrame, [data-testid="stDataFrame"] {
    background-color: #1E293B;
    border: 1px solid #334155;
    border-radius: 12px;
}

/* Banner */
.banner {
    background: linear-gradient(135deg, #1E293B 0%, #162032 50%, #1E293B 100%);
    padding: 22px 28px;
    border-radius: 14px;
    border-left: 4px solid #3B82F6;
    border-top: 1px solid rgba(59, 130, 246, 0.2);
    margin-bottom: 24px;
    box-shadow: 0 4px 12px rgba(0,0,0,0.25);
    display: flex;
    align-items: center;
    gap: 16px;
}
.banner-logo {
    width: 48px;
    height: 48px;
    background: linear-gradient(135deg, #3B82F6 0%, #06B6D4 100%);
    border-radius: 12px;
    display: flex;
    align-items: center;
    justify-content: center;
    box-shadow: 0 4px 8px rgba(59,130,246,0.3);
}
.banner-title {
    font-size: 28px;
    font-weight: 800;
    color: #F8FAFC !important;
    letter-spacing: -0.02em;
    margin: 0;
}
.banner-subtitle {
    color: #94A3B8 !important;
    font-size: 14px;
    margin: 4px 0 0 0;
}

.footer-credit {
    text-align: center;
    color: #64748B;
    font-size: 13px;
    margin-top: 48px;
}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# --------------------------------------------------------------------------
# Login (placeholder credentials - extend USERS dict to add more accounts)
# --------------------------------------------------------------------------
USERS = {
    "Mahmoud": "1234",
}


def login_screen():
    # New Professional Logo
    st.markdown("""
    <div style='text-align:center; margin: 30px 0 20px 0;'>
        <div style='width:72px; height:72px; background: linear-gradient(135deg, #3B82F6 0%, #06B6D4 100%); border-radius:18px; display:inline-flex; align-items:center; justify-content:center; box-shadow: 0 8px 20px rgba(59,130,246,0.35);'>
            <svg width="40" height="40" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M14 2H6C5.46957 2 4.96086 2.21071 4.58579 2.58579C4.21071 2.96086 4 3.46957 4 4V20C4 20.5304 4.21071 21.0391 4.58579 21.4142C4.96086 21.7893 5.46957 22 6 22H18C18.5304 22 19.0391 21.7893 19.4142 21.4142C19.7893 21.0391 20 20.5304 20 20V8L14 2Z" fill="white" fill-opacity="0.95"/>
                <path d="M14 2V8H20" fill="#DBEAFE" stroke="white" stroke-width="1.2" stroke-linejoin="round"/>
                <path d="M8 13H16M8 17H13" stroke="#3B82F6" stroke-width="1.6" stroke-linecap="round"/>
                <circle cx="17" cy="17" r="3.5" fill="#06B6D4" stroke="#0F172A" stroke-width="1.5"/>
                <path d="M15.8 17L16.9 18.1L18.5 16.2" stroke="white" stroke-width="1.2" stroke-linecap="round" stroke-linejoin="round"/>
            </svg>
        </div>
        <h1 style='text-align:center; margin:16px 0 6px 0; background: linear-gradient(90deg, #3B82F6 0%, #06B6D4 100%); -webkit-background-clip:text; -webkit-text-fill-color:transparent; background-clip:text; font-weight:800; font-size:32px;'>Invoice Bridge</h1>
        <p style='text-align:center; color:#94A3B8; font-size:15px; margin:0;'>Supplier ledger &amp; ETA portal reconciliation</p>
    </div>
    """, unsafe_allow_html=True)
    with st.form("login_form"):
        col1, col2, col3 = st.columns([1, 2, 1])
        with col2:
            username = st.text_input("Username")
            password = st.text_input("Password", type="password")
            submitted = st.form_submit_button("Log in", use_container_width=True)
        if submitted:
            if USERS.get(username) == password:
                st.session_state["logged_in"] = True
                st.session_state["username"] = username
                st.rerun()
            else:
                st.error("Invalid username or password.")


if "logged_in" not in st.session_state:
    st.session_state["logged_in"] = False

if not st.session_state["logged_in"]:
    login_screen()
    st.stop()

# --------------------------------------------------------------------------
# Constants / parsing helpers
# --------------------------------------------------------------------------
ACCOUNT_VENDOR_TOTAL = "21020102"
ACCOUNT_VAT = "21030309"
ACCOUNTS_SALES_AMOUNT = {"32000001", "32000002", "32000003", "32000004"}
TARGET_ACCOUNTS = {ACCOUNT_VENDOR_TOTAL, ACCOUNT_VAT} | ACCOUNTS_SALES_AMOUNT

# Vendor account used by international (Non-Air-internatio...) suppliers.
# Only used to classify the supplier type; it is not part of any calculation.
ACCOUNT_VENDOR_INTERNATIONAL = "21020103"

# Words in a vendor name that suggest an international supplier. Latin words
# must match as whole words (so "AIR" matches "NILE AIR" but not "HAIR").
# Add or remove words here as needed.
INTERNATIONAL_NAME_WORDS = [
    # foreign company forms
    "GMBH", "LTD", "LLC", "INC", "B.V", "BV", "S.A", "PTE", "PLC",
    # aviation
    "AIR", "AIRWAYS", "AIRLINES", "AIRLINE", "AVIATION",
    # cities / countries outside Egypt
    "ISTANBUL", "TURKEY", "DUBAI", "ABU DHABI", "UAE", "LONDON", "PARIS", "ROME",
    "MILAN", "BARCELONA", "MADRID", "AMSTERDAM", "BANGKOK", "SINGAPORE", "MALAYSIA",
    "JEDDAH", "RIYADH", "DOHA", "KUWAIT", "BEIRUT", "AMMAN", "NEW YORK",
]
# Arabic words are matched anywhere inside the name.
INTERNATIONAL_NAME_WORDS_AR = ["طيران"]

PLACEHOLDER_INVOICE_VALUES = {
    "", "NA", "N/A", "N/ A", ".", "000", "0000000000", "NONE", "-",
}


def clean_str(v):
    if v is None or (isinstance(v, float) and pd.isna(v)) or (isinstance(v, str) and v.strip().lower() == "nan"):
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    return str(v).strip()


def clean_id(v):
    """Normalize ID-like fields (account codes) that pandas may read as floats (e.g. 925.0 -> '925')."""
    s = clean_str(v)
    if s == "":
        return s
    if re.fullmatch(r"-?\d+\.0+", s):
        s = s.split(".")[0]
    return s


def is_placeholder_invoice(v):
    v = clean_str(v).upper().replace(" ", "")
    if v in PLACEHOLDER_INVOICE_VALUES:
        return True
    if v != "" and set(v) == {"0"}:
        return True
    return False


def normalize_invoice_no(v):
    """Loose form of an invoice number used only as a fallback for matching.

    Ignores spaces, letter case, leading/trailing dots (".375677"), a trailing
    ".0" added by Excel, and leading zeros ("0202600142" vs "202600142").
    """
    s = clean_str(v).replace(" ", "").lower()
    s = re.sub(r"\.0+$", "", s)
    s = s.strip(".")
    return s.lstrip("0")


def split_document(doc):
    """Split the 'Document' field into (sales_invoice, vendor_invoice_raw)."""
    doc = clean_str(doc)
    parts = doc.split("/")
    sales_invoice = parts[0] if parts else doc
    vendor_invoice_raw = parts[1] if len(parts) > 1 else ""
    return sales_invoice, vendor_invoice_raw


def read_spreadsheetml_xls(file_bytes):
    """Read old-style SpreadsheetML XML .xls exports (e.g. TINA reports)."""
    ns = {"ss": "urn:schemas-microsoft-com:office:spreadsheet"}
    tree = ET.parse(io.BytesIO(file_bytes))
    root = tree.getroot()
    ws = root.find("ss:Worksheet", ns)
    table = ws.find("ss:Table", ns)
    rows = table.findall("ss:Row", ns)

    data_rows = []
    header = None
    for row in rows:
        vals = []
        for cell in row.findall("ss:Cell", ns):
            data = cell.find("ss:Data", ns)
            vals.append(data.text if data is not None else None)
        if header is None:
            header = vals
        else:
            # pad short rows
            if len(vals) < len(header):
                vals = vals + [None] * (len(header) - len(vals))
            data_rows.append(vals[: len(header)])
    return pd.DataFrame(data_rows, columns=header)


def load_any_excel(uploaded_file):
    """Load .xlsx normally, fall back to SpreadsheetML parser for old .xls exports."""
    name = uploaded_file.name.lower()
    raw = uploaded_file.getvalue()
    if name.endswith(".xls"):
        try:
            return read_spreadsheetml_xls(raw)
        except Exception:
            return pd.read_excel(io.BytesIO(raw))
    return pd.read_excel(io.BytesIO(raw))


# --------------------------------------------------------------------------
# Core processing
# --------------------------------------------------------------------------
def process_voucher_transactions(df):
    """Line-level amounts per (Sales Invoice, Vendor Account) - before re-grouping by vendor invoice no."""
    df = df.copy()
    df["Main account"] = df["Main account"].apply(clean_id)
    df["Vendor account"] = df["Vendor account"].apply(clean_id)
    df["Document"] = df["Document"].apply(clean_str)
    df["Voucher"] = df["Voucher"].apply(clean_str)
    for extra_col in ("Vendor name", "Supplier_Name", "Service_name", "Account name"):
        if extra_col in df.columns:
            df[extra_col] = df[extra_col].apply(clean_str)
        else:
            df[extra_col] = ""
    df["Amount in transaction currency"] = pd.to_numeric(
        df["Amount in transaction currency"], errors="coerce"
    ).fillna(0)

    df = df[df["Main account"].isin(TARGET_ACCOUNTS)]
    # drop the aggregate/contra VAT rows that carry no vendor account
    df = df[df["Vendor account"] != ""]

    if "Date" in df.columns:
        df["Voucher Date"] = pd.to_datetime(df["Date"], errors="coerce")
    else:
        df["Voucher Date"] = pd.NaT

    split = df["Document"].apply(split_document)
    df["Sales Invoice"] = split.apply(lambda t: t[0])
    df["Vendor Invoice Raw"] = split.apply(lambda t: t[1])
    df["Vendor Invoice (Voucher)"] = df["Vendor Invoice Raw"].apply(
        lambda v: "" if is_placeholder_invoice(v) else v
    )

    rows = []
    # One group per (sales invoice, vendor account, vendor invoice number): a
    # single sales invoice can be covered by several vendor invoices, and each
    # one must be matched against the portal separately. Lines whose vendor
    # invoice number is blank / a placeholder stay grouped together.
    for (sales_inv, vendor_acc, _vendor_inv), g in df.groupby(
        ["Sales Invoice", "Vendor account", "Vendor Invoice (Voucher)"]
    ):
        vendor_total = abs(g.loc[g["Main account"] == ACCOUNT_VENDOR_TOTAL, "Amount in transaction currency"].sum())
        vat_amount = abs(g.loc[g["Main account"] == ACCOUNT_VAT, "Amount in transaction currency"].sum())
        sales_amount = abs(g.loc[g["Main account"].isin(ACCOUNTS_SALES_AMOUNT), "Amount in transaction currency"].sum())

        voucher_invoice_candidates = [v for v in g["Vendor Invoice (Voucher)"] if v]
        voucher_invoice_no = voucher_invoice_candidates[0] if voucher_invoice_candidates else ""

        # Journal "Voucher" numbers (e.g. "Tina-00000000140561") tied to this
        # Sales Invoice / Vendor pair - used below to look up the Payments
        # file. The suffix after "/" in "Document" (e.g. 3210001161) is an
        # internal Service_ID, not the same key used in the Payments file, so
        # it is never used to look up the payment reference.
        vouchers_in_group = list(dict.fromkeys(v for v in g["Voucher"] if v))

        # Vendor name; only when the whole group has none, use Supplier_Name.
        vendor_names = list(dict.fromkeys(n for n in g["Vendor name"] if n))
        if not vendor_names:
            vendor_names = list(dict.fromkeys(n for n in g["Supplier_Name"] if n))
        # Category: Service_name when it is real text (not just digits, e.g. a
        # service number); otherwise fall back to the cost account name.
        service_names = list(dict.fromkeys(
            n for n in g["Service_name"] if n and not n.replace(" ", "").isdigit()
        ))
        if service_names:
            categories = service_names
        else:
            categories = list(dict.fromkeys(
                n for n in g.loc[g["Main account"].isin(ACCOUNTS_SALES_AMOUNT), "Account name"] if n
            ))

        rows.append(
            {
                "Sales Invoice": sales_inv,
                "Voucher Date": g["Voucher Date"].min(),
                "Vendor Account": vendor_acc,
                "Sales Amount": round(sales_amount, 2),
                "VAT Amount": round(vat_amount, 2),
                "Vendor Invoice Total": round(vendor_total, 2),
                "Vendor Invoice No (Voucher)": voucher_invoice_no,
                "Vouchers": vouchers_in_group,
                "Vendor Names": vendor_names,
                "Categories": categories,
            }
        )

    return pd.DataFrame(
        rows,
        columns=[
            "Sales Invoice",
            "Voucher Date",
            "Vendor Account",
            "Sales Amount",
            "VAT Amount",
            "Vendor Invoice Total",
            "Vendor Invoice No (Voucher)",
            "Vouchers",
            "Vendor Names",
            "Categories",
        ],
    )


def build_payment_lookup(df):
    """Map Voucher -> Payment reference from the Payments / Vendor Transactions file.

    The match key is the "Voucher" column (e.g. "Tina-00000000140561"), which
    is shared with the General Journal ("Voucher Transactions") file. The
    number after "/" in this file's own "Invoice" column is a Service_ID, not
    a vendor invoice number, so it is never used as a lookup key.
    """
    df = df.copy()
    df["Voucher"] = df["Voucher"].apply(clean_str)
    df["Payment reference"] = df["Payment reference"].apply(clean_str)

    lookup = {}
    for _, row in df.iterrows():
        voucher = row["Voucher"]
        ref = row["Payment reference"]
        if not voucher or not ref or is_placeholder_invoice(ref):
            continue
        if voucher not in lookup:
            lookup[voucher] = ref
    return lookup


def build_masterdata_lookup(df):
    df = df.copy()
    df["Supplier id"] = df["Supplier id"].apply(clean_id)
    df["Fiscal code"] = df["Fiscal code"].apply(clean_str)
    return dict(zip(df["Supplier id"], df["Fiscal code"]))


def looks_international_by_name(name):
    """True when a vendor name contains a word from the international lists."""
    name = clean_str(name)
    if not name:
        return False
    upper = name.upper()
    for word in INTERNATIONAL_NAME_WORDS:
        if re.search(r"(?<![A-Z0-9])" + re.escape(word) + r"(?![A-Z0-9])", upper):
            return True
    return any(w in name for w in INTERNATIONAL_NAME_WORDS_AR)


def build_supplier_type_lookup(df):
    """Vendor account -> "Local" / "International" from the masterdata "Supplier Location" column."""
    df = df.copy()
    loc_col = next(
        (c for c in df.columns if str(c).strip().lower() == "supplier location"), None
    )
    if loc_col is None:
        return {}
    df["Supplier id"] = df["Supplier id"].apply(clean_id)
    labels = {"internal": "Local", "external": "International"}
    return {
        sid: labels.get(clean_str(loc).lower(), "")
        for sid, loc in zip(df["Supplier id"], df[loc_col])
    }


def build_stage1_output(voucher_df, payments_df, masterdata_df):
    line_level = process_voucher_transactions(voucher_df)
    payment_lookup = build_payment_lookup(payments_df)
    tax_id_lookup = build_masterdata_lookup(masterdata_df)
    supplier_type_lookup = build_supplier_type_lookup(masterdata_df)

    # Vendor accounts that have entries on the international vendor account
    intl_mask = (
        voucher_df["Main account"].astype(str).str.strip().str.replace(r"\.0+$", "", regex=True)
        == ACCOUNT_VENDOR_INTERNATIONAL
    )
    international_accounts = set(voucher_df.loc[intl_mask, "Vendor account"].apply(clean_id)) - {""}

    def lookup_payment(vouchers):
        for v in vouchers:
            if v in payment_lookup:
                return payment_lookup[v]
        return ""

    line_level["Vendor Invoice No (Payment)"] = line_level["Vouchers"].apply(lookup_payment)

    # Effective invoice number used to re-group lines that belong to the same
    # vendor invoice but were split across several of our sales invoices.
    # Payment reference (the vendor's real, consolidated invoice/payment
    # number) takes priority over the per-line Voucher-based number, since
    # one vendor invoice/payment can cover several of our sales invoices.
    def effective_invoice_no(r):
        if r["Vendor Invoice No (Payment)"]:
            return r["Vendor Invoice No (Payment)"]
        if r["Vendor Invoice No (Voucher)"]:
            return r["Vendor Invoice No (Voucher)"]
        return ""

    line_level["Effective Invoice No"] = line_level.apply(effective_invoice_no, axis=1)

    # Group key: known vendor invoice no -> merge across sales invoices.
    # Unknown vendor invoice no -> keep each (Sales Invoice, Vendor) separate.
    def group_key(r):
        if r["Effective Invoice No"]:
            return (r["Effective Invoice No"], r["Vendor Account"])
        return (f"__NOINV__{r['Sales Invoice']}", r["Vendor Account"])

    line_level["Group Key"] = line_level.apply(group_key, axis=1)

    final_rows = []
    for _, g in line_level.groupby("Group Key"):
        vendor_acc = g["Vendor Account"].iloc[0]
        sales_invoices = "/".join(dict.fromkeys(g["Sales Invoice"]))
        voucher_nos = list(dict.fromkeys(v for v in g["Vendor Invoice No (Voucher)"] if v))
        payment_nos = [v for v in g["Vendor Invoice No (Payment)"] if v]

        vendor_names = list(dict.fromkeys(n for names in g["Vendor Names"] for n in names))
        categories = list(dict.fromkeys(n for names in g["Categories"] for n in names))

        # earliest voucher date of the merged lines
        dates = g["Voucher Date"].dropna()
        voucher_date = dates.min().date() if len(dates) else None

        # Supplier type: masterdata first, then the international vendor
        # account, then (as a hint only) the vendor name.
        supplier_type = supplier_type_lookup.get(vendor_acc, "")
        if not supplier_type and vendor_acc in international_accounts:
            supplier_type = "International"
        if not supplier_type and looks_international_by_name("/".join(vendor_names)):
            supplier_type = "International (by name)"

        final_rows.append(
            {
                "Vendor Account": vendor_acc,
                "Vendor name": "/".join(vendor_names),
                "Supplier Type": supplier_type,
                "Tax ID": tax_id_lookup.get(vendor_acc, ""),
                "Sales Invoice": sales_invoices,
                "Voucher Date": voucher_date,
                "Vendor Invoice No (Voucher)": "/".join(voucher_nos),
                "Vendor Invoice No (Payment)": payment_nos[0] if payment_nos else "",
                "COGS": round(g["Sales Amount"].sum(), 2),
                "SUPPLIERS VAT": round(g["VAT Amount"].sum(), 2),
                "Vendor Invoice Total": round(g["Vendor Invoice Total"].sum(), 2),
                "Category": "/".join(categories),
            }
        )

    return pd.DataFrame(final_rows)


PORTAL_FEE_ADD_COLUMNS = [
    "رسم خدمة",
    "رسم المحليات",
    "رسوم أخرى",
    "ضريبة الدمغة النسبية",
    "ضريبة الدمغة قطعية بمقدار ثابت.1",
    "رسم تنمية الموارد.1",
    "رسم خدمة.1",
    "رسم المحليات.1",
    "رسوم أخرى.1",
    # Added as-is (sign preserved): a negative value reduces the total.
    "الخصم تحت حساب الضريبة",
]
PORTAL_FEE_SUBTRACT_COLUMNS = ["خصم الفاتورة", "خصم الأصناف"]

# Differences up to this amount (either direction) still count as "Matched".
MATCH_TOLERANCE = 10.0


def compare_with_eta(stage1_df, eta_df):
    eta = eta_df.copy()
    eta["الرقم الضريبى للبائع"] = eta["الرقم الضريبى للبائع"].apply(clean_id)
    eta["الرقم الداخلى"] = eta["الرقم الداخلى"].apply(clean_id)

    eta_index = {}
    loose_groups = {}
    for _, row in eta.iterrows():
        key = (row["الرقم الضريبى للبائع"], row["الرقم الداخلى"])
        eta_index[key] = row
        loose_key = (row["الرقم الضريبى للبائع"], normalize_invoice_no(row["الرقم الداخلى"]))
        loose_groups.setdefault(loose_key, []).append(row)
    # loose matching is only used when it points to exactly one portal invoice
    loose_index = {k: v[0] for k, v in loose_groups.items() if len(v) == 1 and k[1]}

    results = []
    for _, row in stage1_df.iterrows():
        tax_id = row["Tax ID"]
        candidates = [row["Vendor Invoice No (Voucher)"], row["Vendor Invoice No (Payment)"]]
        match = None
        matched_invoice_no = ""
        # 1) exact number, same tax ID
        for cand in candidates:
            if not cand:
                continue
            key = (tax_id, cand)
            if key in eta_index:
                match = eta_index[key]
                break
        # 2) otherwise the loosely-normalised number, still the same tax ID
        if match is None:
            for cand in candidates:
                if not cand:
                    continue
                loose_key = (tax_id, normalize_invoice_no(cand))
                if loose_key in loose_index:
                    match = loose_index[loose_key]
                    break
        if match is not None:
            matched_invoice_no = match["الرقم الداخلى"]

        result = row.to_dict()
        if match is not None:
            def _num(v):
                try:
                    if v is None or v == "":
                        return 0.0
                    f = float(v)
                    return 0.0 if pd.isna(f) else f
                except (TypeError, ValueError):
                    return 0.0

            eta_total = _num(match.get("إجمالى الفاتورة"))
            eta_sales = _num(match.get("إجمالى المبيعات"))
            eta_vat = _num(match.get("ضريبة القيمة المضافة"))
            portal_fees = round(
                sum(_num(match.get(c)) for c in PORTAL_FEE_ADD_COLUMNS)
                - sum(_num(match.get(c)) for c in PORTAL_FEE_SUBTRACT_COLUMNS),
                2,
            )

            result["Match Status"] = "Matched"  # refined below once differences are known
            result["Vendor Invoice No (Portal Matched)"] = matched_invoice_no
            result["إجمالى المبيعات"] = eta_sales
            result["ضريبة القيمة المضافة"] = eta_vat
            result["ETA Invoice Total"] = eta_total
            result["Portal Fees & Deductions"] = portal_fees
            result["COGS vs إجمالى المبيعات (Difference)"] = round(
                _num(result["COGS"]) - (eta_sales + portal_fees), 2
            )
            result["SUPPLIERS VAT vs ضريبة القيمة المضافة (Difference)"] = round(
                _num(result["SUPPLIERS VAT"]) - eta_vat, 2
            )
            result["Amount Difference"] = round(_num(result["Vendor Invoice Total"]) - eta_total, 2)

            # "Matched" when the invoice total difference is within the
            # tolerance (up to 10 either way); the COGS and VAT differences
            # are shown in their own columns but do not change the status.
            if abs(result["Amount Difference"]) > MATCH_TOLERANCE:
                result["Match Status"] = "Difference"
        else:
            result["Match Status"] = "Not Found in Portal"
            result["Vendor Invoice No (Portal Matched)"] = ""
            result["إجمالى المبيعات"] = ""
            result["ضريبة القيمة المضافة"] = ""
            result["ETA Invoice Total"] = ""
            result["Portal Fees & Deductions"] = ""
            result["COGS vs إجمالى المبيعات (Difference)"] = ""
            result["SUPPLIERS VAT vs ضريبة القيمة المضافة (Difference)"] = ""
            result["Amount Difference"] = ""
        results.append(result)

    return pd.DataFrame(results)


def find_portal_only_invoices(stage1_df, eta_df, masterdata_df):
    """ETA portal invoices (for suppliers in the masterdata) with no match in the system."""
    supplier_tax_ids = {t for t in build_masterdata_lookup(masterdata_df).values() if t}

    matched_keys = set()
    matched_loose_keys = set()
    for _, row in stage1_df.iterrows():
        tax_id = row["Tax ID"]
        numbers = [row["Vendor Invoice No (Payment)"], row["Vendor Invoice No (Voucher)"]]
        # merged rows join several voucher numbers with "/"
        numbers += [p for p in str(row["Vendor Invoice No (Voucher)"]).split("/")]
        for n in numbers:
            if n:
                matched_keys.add((tax_id, n))
                loose = normalize_invoice_no(n)
                if loose:
                    matched_loose_keys.add((tax_id, loose))

    eta = eta_df.copy()
    eta["الرقم الضريبى للبائع"] = eta["الرقم الضريبى للبائع"].apply(clean_id)
    eta["الرقم الداخلى"] = eta["الرقم الداخلى"].apply(clean_id)

    in_scope = eta["الرقم الضريبى للبائع"].isin(supplier_tax_ids)
    loose_counts = {}
    for t, n in zip(eta["الرقم الضريبى للبائع"], eta["الرقم الداخلى"]):
        k = (t, normalize_invoice_no(n))
        loose_counts[k] = loose_counts.get(k, 0) + 1

    def _is_matched(t, n):
        if (t, n) in matched_keys:
            return True
        k = (t, normalize_invoice_no(n))
        return bool(k[1]) and loose_counts[k] == 1 and k in matched_loose_keys

    not_matched = [
        not _is_matched(t, n)
        for t, n in zip(eta["الرقم الضريبى للبائع"], eta["الرقم الداخلى"])
    ]
    portal_only = eta[in_scope & pd.Series(not_matched, index=eta.index)]

    wanted = [
        "الرقم الضريبى للبائع", "الرقم الداخلى", "إجمالى الفاتورة",
        "إجمالى المبيعات", "ضريبة القيمة المضافة",
    ]
    return portal_only[[c for c in wanted if c in portal_only.columns]].reset_index(drop=True)


# Minimum invoice-number similarity (0-1) for a "possible match" hint.
POSSIBLE_MATCH_MIN_SIMILARITY = 0.75


def invoice_similarity(a, b):
    """How alike two invoice numbers are, 0 to 1 (loose form, ignores zeros/dots/case)."""
    a, b = normalize_invoice_no(a), normalize_invoice_no(b)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    short, long_ = sorted((a, b), key=len)
    if len(short) >= 4 and short in long_:
        return 0.9
    return difflib.SequenceMatcher(None, a, b).ratio()


def _system_numbers(row):
    numbers = [p for p in str(row["Vendor Invoice No (Voucher)"]).split("/") if p]
    if row["Vendor Invoice No (Payment)"]:
        numbers.append(row["Vendor Invoice No (Payment)"])
    return numbers


def _amount_label(system_total, portal_total):
    try:
        same = abs(float(system_total) - float(portal_total)) <= MATCH_TOLERANCE
    except (TypeError, ValueError):
        return "amount unknown"
    return "same amount" if same else "amount differs"


def add_possible_matches(final_df, portal_only_df):
    """Add hint-only columns linking unmatched system and portal invoices.

    Works strictly inside the same tax ID and is based on invoice-number
    similarity; the amount is only a tie-breaker and is shown in the hint.
    The hints never change a status or any figure.
    """
    final_df = final_df.copy()
    portal_only_df = portal_only_df.copy()
    final_df["Possible Portal Match"] = ""
    portal_only_df["Possible System Match"] = ""

    tax_col, no_col, total_col = "الرقم الضريبى للبائع", "الرقم الداخلى", "إجمالى الفاتورة"
    if (
        final_df.empty
        or portal_only_df.empty
        or any(c not in portal_only_df.columns for c in (tax_col, no_col))
    ):
        return final_df, portal_only_df

    system_by_tax = {}
    not_found = final_df[
        (final_df["Match Status"] == "Not Found in Portal") & (final_df["Tax ID"] != "")
    ]
    for idx, srow in not_found.iterrows():
        system_by_tax.setdefault(srow["Tax ID"], []).append((idx, srow))

    portal_by_tax = {}
    for idx, prow in portal_only_df.iterrows():
        portal_by_tax.setdefault(prow[tax_col], []).append((idx, prow))

    for tax_id, system_rows in system_by_tax.items():
        portal_rows = portal_by_tax.get(tax_id, [])
        if not portal_rows:
            continue

        # system invoice -> best portal invoice
        for s_idx, srow in system_rows:
            best = None
            for _, prow in portal_rows:
                sim = max((invoice_similarity(n, prow[no_col]) for n in _system_numbers(srow)), default=0.0)
                if sim < POSSIBLE_MATCH_MIN_SIMILARITY:
                    continue
                label = _amount_label(srow["Vendor Invoice Total"], prow.get(total_col))
                rank = (sim, label == "same amount")
                if best is None or rank > best[0]:
                    best = (rank, prow[no_col], label)
            if best:
                final_df.at[s_idx, "Possible Portal Match"] = f"{best[1]} (similar number, {best[2]})"

        # portal invoice -> best system invoice
        for p_idx, prow in portal_rows:
            best = None
            for _, srow in system_rows:
                scored = [(invoice_similarity(n, prow[no_col]), n) for n in _system_numbers(srow)]
                if not scored:
                    continue
                sim, number = max(scored)
                if sim < POSSIBLE_MATCH_MIN_SIMILARITY:
                    continue
                label = _amount_label(srow["Vendor Invoice Total"], prow.get(total_col))
                rank = (sim, label == "same amount")
                if best is None or rank > best[0]:
                    best = (rank, f"{srow['Sales Invoice']} / {number}", label)
            if best:
                portal_only_df.at[p_idx, "Possible System Match"] = f"{best[1]} (similar number, {best[2]})"

    return final_df, portal_only_df


# --------------------------------------------------------------------------
# UI
# --------------------------------------------------------------------------
st.markdown(
    """
    <div class='banner'>
        <div class='banner-logo'>
            <svg width="28" height="28" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M14 2H6C5.46957 2 4.96086 2.21071 4.58579 2.58579C4.21071 2.96086 4 3.46957 4 4V20C4 20.5304 4.21071 21.0391 4.58579 21.4142C4.96086 21.7893 5.46957 22 6 22H18C18.5304 22 19.0391 21.7893 19.4142 21.4142C19.7893 21.0391 20 20.5304 20 20V8L14 2Z" fill="white" fill-opacity="0.95"/>
                <path d="M14 2V8H20" fill="#DBEAFE" stroke="white" stroke-width="1.2" stroke-linejoin="round"/>
                <path d="M8 13H16M8 17H13" stroke="#3B82F6" stroke-width="1.6" stroke-linecap="round"/>
                <circle cx="17" cy="17" r="3.5" fill="#06B6D4" stroke="#0F172A" stroke-width="1.2"/>
                <path d="M15.8 17L16.9 18.1L18.5 16.2" stroke="white" stroke-width="1.1" stroke-linecap="round" stroke-linejoin="round"/>
            </svg>
        </div>
        <div>
            <div class='banner-title'>Invoice Bridge</div>
            <p class='banner-subtitle'>Supplier ledger reconciliation against the ETA e-invoice portal</p>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.markdown(f"**Logged in as:** {st.session_state.get('username', '')}")
    if st.button("Log out", use_container_width=True):
        st.session_state["logged_in"] = False
        st.rerun()
    st.markdown("---")
    st.markdown("### 1. Upload files")
    masterdata_file = st.file_uploader("Supplier Masterdata (.xls / .xlsx)", type=["xls", "xlsx"])
    voucher_file = st.file_uploader("Voucher Transactions (.xlsx)", type=["xlsx"])
    payments_file = st.file_uploader("Payments (.xlsx)", type=["xlsx"])
    eta_file = st.file_uploader("ETA Portal Export (.xlsx)", type=["xlsx"])
    run_btn = st.button("Run reconciliation", use_container_width=True)

if run_btn:
    if not all([masterdata_file, voucher_file, payments_file, eta_file]):
        st.warning("Please upload all four files before running.")
        st.stop()

    with st.spinner("Reading files..."):
        masterdata_df = load_any_excel(masterdata_file)
        voucher_df = load_any_excel(voucher_file)
        payments_df = load_any_excel(payments_file)
        eta_df = pd.read_excel(io.BytesIO(eta_file.getvalue()), sheet_name="جميع الفواتير")

    with st.spinner("Building system-side reconciliation..."):
        stage1_df = build_stage1_output(voucher_df, payments_df, masterdata_df)
        if stage1_df.empty:
            st.error(
                "No rows found in the Voucher Transactions file for the required "
                "accounts (21020102, 21030309, 32000001-32000004 with a Vendor "
                "account). Please check that the correct file was uploaded for "
                "this period."
            )
            st.stop()

    with st.spinner("Comparing against ETA portal..."):
        final_df = compare_with_eta(stage1_df, eta_df)

    portal_only_df = find_portal_only_invoices(stage1_df, eta_df, masterdata_df)
    final_df, portal_only_df = add_possible_matches(final_df, portal_only_df)

    st.session_state["final_df"] = final_df
    st.session_state["portal_only_df"] = portal_only_df

if "final_df" in st.session_state:
    final_df = st.session_state["final_df"]

    matched = (final_df["Match Status"] == "Matched").sum()
    differences = (final_df["Match Status"] == "Difference").sum()
    not_found = (final_df["Match Status"] == "Not Found in Portal").sum()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Vendor Invoices", len(final_df))
    c2.metric("Matched with Portal", int(matched))
    c3.metric("Difference", int(differences))
    c4.metric("Not Found in Portal", int(not_found))

    display_cols = [
        "Vendor Account", "Vendor name", "Supplier Type", "Tax ID", "Sales Invoice", "Voucher Date",
        "Vendor Invoice No (Voucher)", "Vendor Invoice No (Payment)", "Vendor Invoice No (Portal Matched)",
        "COGS", "إجمالى المبيعات", "Portal Fees & Deductions", "COGS vs إجمالى المبيعات (Difference)",
        "SUPPLIERS VAT", "ضريبة القيمة المضافة", "SUPPLIERS VAT vs ضريبة القيمة المضافة (Difference)",
        "Vendor Invoice Total", "ETA Invoice Total", "Amount Difference",
        "Match Status", "Category", "Possible Portal Match",
    ]
    final_df = final_df[[c for c in display_cols if c in final_df.columns]]

    st.markdown("### Results")
    f1, f2, f3 = st.columns(3)
    status_filter = f1.selectbox("Filter by status", ["All", "Matched", "Difference", "Not Found in Portal"])
    type_filter = f3.selectbox("Filter by supplier type", ["All", "Local", "International", "(No type)"])
    category_options = ["All"] + sorted(
        c for c in final_df["Category"].unique() if c
    ) + ["(No category)"]
    category_filter = f2.selectbox("Filter by category", category_options)

    display_df = final_df
    if status_filter != "All":
        display_df = display_df[display_df["Match Status"] == status_filter]
    if type_filter == "(No type)":
        display_df = display_df[display_df["Supplier Type"] == ""]
    elif type_filter == "International":
        display_df = display_df[display_df["Supplier Type"].str.startswith("International")]
    elif type_filter != "All":
        display_df = display_df[display_df["Supplier Type"] == type_filter]
    if category_filter == "(No category)":
        display_df = display_df[display_df["Category"] == ""]
    elif category_filter != "All":
        display_df = display_df[display_df["Category"] == category_filter]
    st.dataframe(display_df, use_container_width=True, height=500)

    category_summary = (
        final_df.assign(Category=final_df["Category"].replace("", "(No category)"))
        .groupby("Category", as_index=False)
        .agg(**{
            "Invoices": ("Vendor Invoice Total", "size"),
            "Vendor Invoice Total": ("Vendor Invoice Total", "sum"),
        })
        .sort_values("Vendor Invoice Total", ascending=False)
    )
    category_summary["Vendor Invoice Total"] = category_summary["Vendor Invoice Total"].round(2)
    st.markdown("### Summary by category")
    st.dataframe(category_summary, use_container_width=True)

    portal_only_df = st.session_state.get("portal_only_df")
    if portal_only_df is not None:
        st.markdown("### In the portal but not in the system")
        st.caption(
            "ETA invoices of suppliers in the masterdata that did not match any "
            "invoice number in your system."
        )
        st.metric("Portal invoices without a system match", len(portal_only_df))
        st.dataframe(portal_only_df, use_container_width=True, height=300)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        final_df.to_excel(writer, index=False, sheet_name="Reconciliation")
        ws = writer.sheets["Reconciliation"]

        from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        # column groups -> (header color, body tint)
        ID_COLS = {
            "Vendor Account", "Vendor name", "Supplier Type", "Tax ID", "Sales Invoice", "Voucher Date",
            "Vendor Invoice No (Voucher)", "Vendor Invoice No (Payment)",
            "Vendor Invoice No (Portal Matched)", "Category", "Possible Portal Match",
        }
        COGS_COLS = {"COGS", "إجمالى المبيعات", "Portal Fees & Deductions", "COGS vs إجمالى المبيعات (Difference)"}
        VAT_COLS = {"SUPPLIERS VAT", "ضريبة القيمة المضافة", "SUPPLIERS VAT vs ضريبة القيمة المضافة (Difference)"}
        TOTAL_COLS = {"Vendor Invoice Total", "ETA Invoice Total", "Amount Difference"}
        STATUS_COLS = {"Match Status"}

        GROUP_COLORS = {
            "id": ("2B3350", "EEF1F8"),
            "cogs": ("1F5F73", "DCEFF3"),
            "vat": ("5B3E82", "EAE1F5"),
            "total": ("2F6B4F", "DFF3E7"),
            "status": ("6B3B22", "FBE7DA"),
        }

        def group_of(col_name):
            if col_name in ID_COLS:
                return "id"
            if col_name in COGS_COLS:
                return "cogs"
            if col_name in VAT_COLS:
                return "vat"
            if col_name in TOTAL_COLS:
                return "total"
            if col_name in STATUS_COLS:
                return "status"
            return "id"

        thin_border = Border(*[Side(style="thin", color="D8DEE9")] * 4)
        columns = list(final_df.columns)

        # header row
        for idx, col_name in enumerate(columns, start=1):
            header_hex, _ = GROUP_COLORS[group_of(col_name)]
            cell = ws.cell(row=1, column=idx)
            cell.fill = PatternFill(start_color=header_hex, end_color=header_hex, fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF", size=11)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
        ws.row_dimensions[1].height = 30

        matched_fill = PatternFill(start_color="DFF5E9", end_color="DFF5E9", fill_type="solid")
        notfound_fill = PatternFill(start_color="FBE7DA", end_color="FBE7DA", fill_type="solid")
        difference_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        status_col_idx = columns.index("Match Status") + 1

        numeric_cols = set(columns) - ID_COLS - STATUS_COLS
        numeric_col_idx = {columns.index(c) + 1 for c in numeric_cols}

        for row_idx in range(2, ws.max_row + 1):
            status_val = ws.cell(row=row_idx, column=status_col_idx).value
            if status_val == "Matched":
                row_tint_override = matched_fill
            elif status_val == "Difference":
                row_tint_override = difference_fill
            else:
                row_tint_override = notfound_fill
            for col_idx, col_name in enumerate(columns, start=1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.border = thin_border
                if col_name in STATUS_COLS:
                    cell.fill = row_tint_override
                    cell.font = Font(
                        bold=True,
                        color="1F6B45" if status_val == "Matched"
                        else "8A6D00" if status_val == "Difference"
                        else "A34A1F",
                    )
                else:
                    _, tint = GROUP_COLORS[group_of(col_name)]
                    cell.fill = PatternFill(start_color=tint, end_color=tint, fill_type="solid")
                if col_name == "Voucher Date" and cell.value is not None:
                    cell.number_format = "mm-dd-yy"  # shown in the user's regional date format
                if col_idx in numeric_col_idx and isinstance(cell.value, (int, float)):
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="right")

        # column widths
        for idx, col_name in enumerate(columns, start=1):
            letter = get_column_letter(idx)
            max_len = max([len(str(col_name))] + [len(str(v)) for v in final_df[col_name].astype(str)])
            ws.column_dimensions[letter].width = min(max(max_len + 3, 12), 34)
        ws.column_dimensions[get_column_letter(columns.index("Possible Portal Match") + 1)].width = 48
        ws.column_dimensions[get_column_letter(columns.index("Voucher Date") + 1)].width = 14

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        category_summary.to_excel(writer, index=False, sheet_name="Category Summary")
        ws3 = writer.sheets["Category Summary"]
        for idx, col_name in enumerate(category_summary.columns, start=1):
            cell = ws3.cell(row=1, column=idx)
            cell.fill = PatternFill(start_color="2B3350", end_color="2B3350", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF", size=11)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws3.column_dimensions[get_column_letter(idx)].width = 28
        for r in range(2, ws3.max_row + 1):
            ws3.cell(row=r, column=3).number_format = "#,##0.00"
        ws3.freeze_panes = "A2"

        if portal_only_df is not None:
            portal_only_df.to_excel(writer, index=False, sheet_name="Portal Only")
            ws2 = writer.sheets["Portal Only"]
            for idx, col_name in enumerate(portal_only_df.columns, start=1):
                cell = ws2.cell(row=1, column=idx)
                cell.fill = PatternFill(start_color="2B3350", end_color="2B3350", fill_type="solid")
                cell.font = Font(bold=True, color="FFFFFF", size=11)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                ws2.column_dimensions[get_column_letter(idx)].width = (
                    48 if col_name == "Possible System Match" else 24
                )
            ws2.freeze_panes = "A2"

    st.download_button(
        "Download Excel report",
        data=output.getvalue(),
        file_name="Invoice_Bridge_Reconciliation.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

st.markdown("<div class='footer-credit'>Developed by Mahmoud Amin</div>", unsafe_allow_html=True)
