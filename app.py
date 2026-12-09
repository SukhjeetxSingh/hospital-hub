"""AMH Hub – one password for the hub, a second password for Company Revenue, a third for Doctor fees."""
import streamlit as st

from hub import auth
from modules.daily.page import render as daily_render
from modules.finance.page import render as finance_render
from modules.doctor_fees.page import render as fees_render

st.set_page_config(page_title="AMH Reports Hub", page_icon="🏥", layout="wide")

if not auth.gate("hub_ok", "HUB_PASSWORD", "🏥 Amrit Multispeciality Hospital – Hub", "Hub password"):
    st.stop()


def home():
    st.title("🏥 AMH Hub")
    st.write("Choose a tool. Files you upload are processed in memory for your session only and are never stored.")
    a, b, c = st.columns(3)
    with a:
        st.subheader("🗓️ Daily report")
        st.write("Upload the six daily HMS files and download the Excel workbook and one-page PDF.")
        st.page_link(daily_page, label="Open daily report", icon="➡️")
    with b:
        st.subheader("📈 Company revenue")
        st.write("Tally revenue vs expense dashboard with forecasts. 🔒 Needs its own password.")
        st.page_link(finance_page, label="Open company revenue", icon="➡️")
    with c:
        st.subheader("💰 External Doctor's Professional fees")
        st.write("Professional fee statements per doctor, with sharing % and anaesthesia. 🔒 Needs its own password.")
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
