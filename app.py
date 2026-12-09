"""AMH Hub – one password for the hub, a second password for Company Revenue, a third for Doctor fees."""
import streamlit as st

from hub import auth
from modules.daily.page import render as daily_render
from modules.finance.page import render as finance_render
from modules.doctor_fees.page import render as fees_render

st.set_page_config(page_title="AMH Reports Hub", page_icon="🏥", layout="wide")

if not auth.gate("hub_ok", "HUB_PASSWORD", "🏥 Amrit Multispeciality Hospital – Reports Hub", "Hub password"):
    st.stop()

# ----------------------------------------------------------------------------
# Files each tool needs: (example file name, what it is, how the name is recognised)
# ----------------------------------------------------------------------------
REQUIRED_FILES = {
    "daily": [
        ("OPD_Itemwise.xlsx", "OPD item-wise register", "name must contain OPD_Itemwise"),
        ("IPD_ItemWise.xlsx", "IPD item-wise register", "name must contain IPD_ItemWise"),
        ("BStatus.xlsx", "Bill status register", "name must contain BStatus"),
        ("IPDList.xlsx", "Indoor Patient List (current admissions)", "name must contain IPDList"),
        ("DailySmr.xls", "Pharmacy daily summary (keep as downloaded)", "name must contain DailySmr"),
        ("Collection Register.xlsx",
         "Collection register with two sheets: 'Based on Payment' and 'Pending' (keep both sheets)",
         "name must contain Collection"),
    ],
    "finance": [
        ("MasterFY26-27.xlsx", "Tally master / ledger export, current year (FY 2026-27)", "name as shown"),
        ("MasterFY25-26.xlsx", "Tally master / ledger export, previous year (FY 2025-26)", "name as shown"),
        ("TallyFY2026-2027.xlsx", "Tally full ledger export with narrations, FY 2026-27", "name as shown"),
        ("TallyFY25-26.xls", "Tally corrected export with amounts, FY 2025-26", "name as shown"),
    ],
    "fees": [
        ("OPD3C_ItemWise.xlsx", "OPD - 3C Register (item-wise)", "name must contain OPD"),
        ("IPD3C_ItemWise.xlsx", "IPD - 3C Register (item-wise)", "name must contain IPD"),
        ("BStatus.xlsx", "Bill Status register (gives the doctor for IPD bills)", "name must contain BStatus (or Bill)"),
        ("Anaesthetist list .xlsx", "OPTIONAL: anaesthetist per patient (IPD No. / Bill No. / Patient + Doctor columns)", "name must contain ANAES"),
    ],
}
FILE_NOTES = {
    "daily": "Upload all six files together. Keep them as .xlsx (DailySmr stays .xls); no need to open them in Google Sheets. "
             "A browser copy suffix such as (1) is fine.",
    "finance": "Upload all four files together.",
    "fees": "Upload one month's files at a time. Keep the words OPD / IPD / BStatus / ANAES in the names. "
            "These are the 3C registers, a different export from the Daily report's item-wise files.",
}


def files_box(key):
    with st.expander("📎 Files needed"):
        for name, what, rule in REQUIRED_FILES[key]:
            st.markdown(f"- **`{name}`** – {what} _({rule})_")
        st.caption(FILE_NOTES[key])


def home():
    st.title("🏥 AMH Reports Hub")
    st.write("Choose a tool. Files you upload are processed in memory for your session only and are never stored.")
    a, b, c = st.columns(3)
    with a:
        st.subheader("🗓️ Daily report")
        st.write("Upload the six daily HMS files and download the Excel workbook and one-page PDF.")
        files_box("daily")
        st.page_link(daily_page, label="Open daily report", icon="➡️")
    with b:
        st.subheader("📈 Company revenue")
        st.write("Tally revenue vs expense dashboard with forecasts. 🔒 Needs its own password.")
        files_box("finance")
        st.page_link(finance_page, label="Open company revenue", icon="➡️")
    with c:
        st.subheader("💰 Doctor fees")
        st.write("Professional fee statements per doctor, with sharing % and anaesthesia. 🔒 Needs its own password.")
        files_box("fees")
        st.page_link(fees_page, label="Open doctor fees", icon="➡️")


home_page = st.Page(home, title="Home", icon="🏠", url_path="home", default=True)
daily_page = st.Page(daily_render, title="Daily report", icon="🗓️", url_path="daily")
finance_page = st.Page(finance_render, title="Company revenue", icon="📈", url_path="revenue")
fees_page = st.Page(fees_render, title="Doctor fees", icon="💰", url_path="doctor-fees")

pg = st.navigation([home_page, daily_page, finance_page, fees_page])
with st.sidebar:
    if st.button("🔒 Lock the hub"):
        auth.lock_all()
        st.rerun()
pg.run()
