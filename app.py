import io
from pathlib import Path
import pandas as pd
import streamlit as st
import openpyxl

st.set_page_config(page_title="BRS & Cashflow Dashboard", page_icon="🏦", layout="wide")
st.title("Bank Reconciliation & Cashflow Dashboard")
st.caption("BA-wise cashflow and age-wise analysis of uncleared cheques | FY 2026–27 source workbook")

DEFAULT_FILE = Path(__file__).with_name("GOOGLESHEET BRS _ CASHFLOW 2026-27 NOVEMBER2026 19-12-2026 430PM.xlsx")
BA_SHEETS = [
    "CIRCLE OFFICE", "AHMEDNAGAR", "AMRAVATI", "AURANAGABAD", "CHANDRAPUR",
    "JALGAON", "KALYAN", "KOLHAPUR", "NAGPUR", "NANDED", "NASHIK", "GOA",
    "PUNE", "SATARA", "SOLAPUR", "WZBCCS PUNE", "TELECOM FACTORY", "MTNL"
]

@st.cache_data(show_spinner=False)
def load_book(file_bytes):
    # data_only=True reads the workbook's saved/calculated formula results.
    return openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=False)

def clean(v):
    if isinstance(v, str) and v.startswith("="):
        return None
    return v

def unique_headers(headers):
    seen, out = {}, []
    for h in headers:
        h = str(h).replace("\n", " ").strip() if h is not None else "Column"
        h = h or "Column"
        seen[h] = seen.get(h, 0) + 1
        out.append(h if seen[h] == 1 else f"{h} ({seen[h]})")
    return out

def frame_from_range(ws, min_row, max_row, min_col, max_col):
    if max_row < min_row:
        return pd.DataFrame()
    raw = [[clean(ws.cell(r, c).value) for c in range(min_col, max_col + 1)]
           for r in range(min_row, max_row + 1)]
    headers = unique_headers(raw[0])
    return pd.DataFrame(raw[1:], columns=headers)

def find_total_row(ws, start_row, col=3, end_row=None):
    end_row = end_row or ws.max_row
    for r in range(start_row, end_row + 1):
        value = ws.cell(r, col).value
        if isinstance(value, str) and value.strip().lower() == "total":
            return r
    return None

def get_ba_totals(wb, sheet_name):
    ws = wb[sheet_name]
    cash_total = find_total_row(ws, 3, 3)
    age_total = find_total_row(ws, 61, 3)
    cash_values = [clean(ws.cell(cash_total, c).value) for c in range(4, 24)] if cash_total else None
    age_values = [clean(ws.cell(age_total, c).value) for c in range(4, 22)] if age_total else None
    return cash_values, age_values

def display_pair(ws):
    cash_total = find_total_row(ws, 3, 3) or ws.max_row
    age_total = find_total_row(ws, 61, 3) or ws.max_row
    cash_df = frame_from_range(ws, 2, cash_total, 1, 23)
    age_df = frame_from_range(ws, 59, age_total, 1, 21)
    left, right = st.columns([1.45, 1.0], gap="medium")
    with left:
        st.subheader("Cash Flow Statement")
        st.dataframe(cash_df, use_container_width=True, height=560, hide_index=True)
    with right:
        st.subheader("Age-wise Uncleared Cheques")
        st.dataframe(age_df, use_container_width=True, height=560, hide_index=True)

st.sidebar.header("Workbook")
uploaded = st.sidebar.file_uploader("Upload an updated Excel workbook", type=["xlsx"])
if uploaded is not None:
    file_bytes, source_name = uploaded.getvalue(), uploaded.name
elif DEFAULT_FILE.exists():
    file_bytes, source_name = DEFAULT_FILE.read_bytes(), DEFAULT_FILE.name
else:
    st.error("No workbook found. Upload the Excel workbook to continue.")
    st.stop()

try:
    wb = load_book(file_bytes)
except Exception as exc:
    st.error(f"Could not open workbook: {exc}")
    st.stop()

st.sidebar.success(f"Loaded: {source_name}")
st.sidebar.caption("Figures are read from the workbook's last saved calculation cache.")
st.caption(f"Workbook contains {len(wb.sheetnames)} worksheets.")

available_bas = [name for name in BA_SHEETS if name in wb.sheetnames]
cash = wb["CASHFLOW"] if "CASHFLOW" in wb.sheetnames else None

if cash is not None:
    st.header("Circle-level Consolidation — CASHFLOW")
    st.caption("The compiled view is assembled from the `Total` row in each BA sheet. BA identifiers and labels follow the existing CASHFLOW consolidation layout.")
    meta_cash = [[clean(cash.cell(r, c).value) for c in range(1, 4)] for r in range(8, 8 + len(available_bas))]
    meta_age = [[clean(cash.cell(r, c).value) for c in range(1, 4)] for r in range(50, 50 + len(available_bas))]
    cash_headers = unique_headers([cash.cell(6, c).value for c in range(1, 24)])
    age_headers = unique_headers([cash.cell(48, c).value for c in range(1, 22)])
    cash_rows, age_rows = [], []
    for i, ba in enumerate(available_bas):
        cash_totals, age_totals = get_ba_totals(wb, ba)
        old_cash = [clean(cash.cell(8 + i, c).value) for c in range(4, 24)]
        old_age = [clean(cash.cell(50 + i, c).value) for c in range(4, 22)]
        cash_rows.append(meta_cash[i] + (cash_totals if cash_totals is not None else old_cash))
        age_rows.append(meta_age[i] + (age_totals if age_totals is not None else old_age))
    # Use the BA totals for the compiled rows and calculate totals across the included BAs.
    cash_df = pd.DataFrame(cash_rows, columns=cash_headers)
    age_df = pd.DataFrame(age_rows, columns=age_headers)
    total_cash = ["", "", "TOTAL"] + [
        pd.to_numeric(cash_df.iloc[:, j], errors="coerce").sum(min_count=1)
        for j in range(3, len(cash_headers))
    ]
    total_age = ["", "", "TOTAL"] + [
        pd.to_numeric(age_df.iloc[:, j], errors="coerce").sum(min_count=1)
        for j in range(3, len(age_headers))
    ]
    cash_df = pd.concat([cash_df, pd.DataFrame([total_cash], columns=cash_headers)], ignore_index=True)
    age_df = pd.concat([age_df, pd.DataFrame([total_age], columns=age_headers)], ignore_index=True)
    c1, c2 = st.columns([1.45, 1.0], gap="medium")
    with c1:
        st.subheader("Consolidated Cashflow — based on BA totals (A6:W26 format)")
        st.dataframe(cash_df, use_container_width=True, height=570, hide_index=True)
    with c2:
        st.subheader("Consolidated Ageing — based on BA totals (A48:U68 format)")
        st.dataframe(age_df, use_container_width=True, height=570, hide_index=True)
    st.divider()

st.header("Business Area / Unit-wise Views")
if available_bas:
    tabs = st.tabs(available_bas)
    for tab, sheet_name in zip(tabs, available_bas):
        with tab:
            st.subheader(sheet_name.title())
            display_pair(wb[sheet_name])
else:
    st.warning("No expected BA sheets were found in this workbook.")

if "BRS" in wb.sheetnames:
    with st.expander("BRS — Reference worksheet", expanded=False):
        brs = wb["BRS"]
        brs_df = frame_from_range(brs, 1, min(brs.max_row, 250), 1, min(brs.max_column, 30))
        st.dataframe(brs_df, use_container_width=True, height=500, hide_index=True)

with st.expander("Consolidation and formula notes"):
    st.markdown("""
    - **BA cashflow source:** each BA sheet's cashflow `Total` row (column C) supplies columns D:W in the consolidated view.
    - **BA ageing source:** each BA sheet's ageing `Total` row (column C) supplies columns D:U in the consolidated view.
    - **BA identifiers:** serial number, BA code and BA name are retained from the existing CASHFLOW consolidation layout.
    - **Missing total row:** if a BA total row is not detected, the dashboard falls back to that BA's existing compiled CASHFLOW row for that BA.
    - **Formula handling:** the app reads saved formula results. After editing source figures in Excel, recalculate and save the workbook before uploading it here.
    - **Read-only iteration:** the dashboard does not write values back into the source Excel workbook or change its formatting/formulas.
    """)

st.sidebar.download_button("Download source workbook", data=file_bytes, file_name=source_name,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
