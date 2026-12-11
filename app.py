"""AMH Hub – one password for the hub, a second password for Company Revenue, a third for Doctor fees.
Doctor insights uses the hub password only."""
import streamlit as st

from hub import auth, shared_files
from modules.daily.page import render as daily_render
from modules.finance.page import render as finance_render
from modules.doctor_fees.page import render as fees_render
from modules.doctor_insights.page import render as insights_render

st.set_page_config(page_title="AMH Reports Hub", page_icon="🏥", layout="wide")

if not auth.gate("hub_ok", "HUB_PASSWORD", "🏥 Amrit Multispeciality Hospital – Reports Hub", "Hub password"):
    st.stop()

# ----------------------------------------------------------------------------
# Files each tool needs: (example file name, what it is, how the file is recognised)
# ----------------------------------------------------------------------------
REQUIRED_FILES = {
    "daily": [
        ("OPD3C_ItemWise.xlsx", "OPD - 3C Register (item-wise) - same export as Doctor fees", "name must be OPD3C_ItemWise"),
        ("IPD3C_ItemWise.xlsx", "IPD - 3C Register (item-wise) - same export as Doctor fees", "name must be IPD3C_ItemWise"),
        ("BStatus.xlsx", "Bill status register", "name must contain BStatus"),
        ("IPDList.xlsx", "Indoor Patient List (current admissions)", "name must contain IPDList"),
        ("DailySmr.xls", "Pharmacy daily summary (keep as downloaded)", "name must contain DailySmr"),
        ("Collection Register.xlsx",
         "Collection register with two sheets: 'Based on Payment' and 'Pending' (keep both sheets)",
         "name must contain Collection"),
    ],
    "finance": [
        ("Tally export, previous year (e.g. FY25-26) .xls / .xlsx",
         "Tally ledger-voucher export, one file per financial year. Export with narrations for the richest results",
         "any name - recognised by content"),
        ("Tally export, current year (e.g. FY26-27) .xls / .xlsx",
         "Tally ledger-voucher export for the current financial year",
         "any name - recognised by content"),
        ("OPD 3C register .xlsx", "Every OPD bill with doctor, fee and user", "any name - recognised by content"),
        ("IPD admission list .xlsx", "Every admission with doctor, ward, bill and stay", "any name - recognised by content"),
    ],
    "fees": [
        ("OPD3C_ItemWise.xlsx", "OPD - 3C Register (item-wise)", "name must contain OPD"),
        ("IPD3C_ItemWise.xlsx", "IPD - 3C Register (item-wise)", "name must contain IPD"),
        ("BStatus.xlsx", "Bill Status register (gives the doctor for IPD bills)", "name must contain BStatus (or Bill)"),
        ("Anaesthetist list .xlsx", "OPTIONAL: anaesthetist per patient (IPD No. / Bill No. / Patient + Doctor columns)", "name must contain ANAES"),
    ],
    "insights": [
        ("OPD3C_Summary.xlsx", "OPD - 3C Register (summary). Not needed if the item-wise file was already uploaded in Daily report or Doctor fees", "uploaded in its own box - any name"),
        ("IPD3C_Summary.xlsx", "IPD - 3C Register (summary). Not needed if the item-wise file was already uploaded in Daily report or Doctor fees", "uploaded in its own box - any name"),
        ("BStatus.xlsx", "Bill Status register for the SAME dates (gives the doctor for IPD bills)",
         "uploaded in its own box - any name"),
    ],
}
FILE_NOTES = {
    "daily": "Upload all six files together. Keep them as .xlsx (DailySmr stays .xls); no need to open them in Google Sheets. "
             "A browser copy suffix such as (1) is fine.",
    "finance": "Select all files together (one Tally export per financial year, plus the OPD and IPD files). "
               "File names do not matter. The master salary list is saved inside the notebook (Cell 3b); "
               "its type column must be exactly Doctor, Nurse or Staff.",
    "fees": "Upload one month's files at a time. Keep the words OPD / IPD / BStatus / ANAES in the names. ",
    "insights": "Runs with no upload if Daily report or Doctor fees was used first in this session. Otherwise upload each file in its own box. Export all three for the same date range, otherwise IPD bills "
                "cannot be matched to a doctor.",
}


def files_box(key):
    with st.expander("📎 Files needed"):
        for name, what, rule in REQUIRED_FILES[key]:
            st.markdown(f"- **`{name}`** – {what} _({rule})_")
        st.caption(FILE_NOTES[key])


def home():
    st.title("🏥 AMH Reports Hub")
    st.write("Choose a tool. Files you upload are processed in memory for your session only and are never stored.")
    a, b, c, d = st.columns(4)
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
    with d:
        st.subheader("📊 Doctor insights")
        st.write("Per-doctor OPD + IPD workbook split by SELF, company and external doctors, with tick-box filters.")
        files_box("insights")
        st.page_link(insights_page, label="Open doctor insights", icon="➡️")


home_page = st.Page(home, title="Home", icon="🏠", url_path="home", default=True)
daily_page = st.Page(daily_render, title="Daily report", icon="🗓️", url_path="daily")
finance_page = st.Page(finance_render, title="Company revenue", icon="📈", url_path="revenue")
fees_page = st.Page(fees_render, title="Doctor fees", icon="💰", url_path="doctor-fees")
insights_page = st.Page(insights_render, title="Doctor insights", icon="📊", url_path="doctor-insights")

pg = st.navigation([home_page, daily_page, finance_page, fees_page, insights_page])
with st.sidebar:
    if st.button("🔒 Lock the hub"):
        auth.lock_all()
        shared_files.clear()
        st.rerun()
    shared_files.sidebar_status()
pg.run()
