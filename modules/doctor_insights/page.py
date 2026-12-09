"""Doctor Insights page for the AMH Hub - protected by the HUB password only (no extra password)."""
import streamlit as st

from hub import auth
from .engine import ALL_CATEGORIES, MASTER_RAW, build_insights

# >>> Use EXACTLY the same gate call as modules/daily/page.py (same flag + same secret) <<<
HUB_FLAG = "hub_ok"
HUB_SECRET = "HUB_PASSWORD"
HUB_TITLE = "AMH Reports Hub"
HUB_PROMPT = "Hub password"


def render():
    if not auth.gate(HUB_FLAG, HUB_SECRET, HUB_TITLE, HUB_PROMPT):
        st.stop()

    st.title("📊 Doctor Insights")
    st.caption("OPD + IPD registers and Bill Status -> one Excel workbook with a sheet per doctor, "
               "tick-box filters (SELF / Company / External doctor ...) and a summary.")

    c1, c2, c3 = st.columns(3)
    opd = c1.file_uploader("OPD3C_Summary", type=["xlsx", "xls", "csv"], key="di_opd")
    ipd = c2.file_uploader("IPD3C_Summary", type=["xlsx", "xls", "csv"], key="di_ipd")
    bst = c3.file_uploader("BStatus (same dates)", type=["xlsx", "xls", "csv"], key="di_bs")

    with st.expander("Options"):
        defaults = st.multiselect("Boxes ticked when the workbook opens", ALL_CATEGORIES,
                                  default=["EXTERNAL DOCTOR"], key="di_defaults")
        use_range = st.checkbox("Limit to a date range (otherwise the full range in the files)", key="di_userange")
        d_from = d_to = None
        if use_range:
            d1, d2 = st.columns(2)
            d_from, d_to = d1.date_input("From", key="di_from"), d2.date_input("To", key="di_to")
        master_raw = st.text_area("Master doctor list (one per line, designation at the end)",
                                  value=MASTER_RAW, height=260, key="di_master")

    if st.button("Build workbook", type="primary", disabled=not (opd and ipd and bst)):
        try:
            with st.spinner("Building..."):
                data, stats = build_insights(opd, ipd, bst, default_categories=defaults,
                                             date_from=d_from, date_to=d_to, master_raw=master_raw)
            st.session_state["di_result"] = (data, stats)
        except Exception as e:
            st.session_state.pop("di_result", None)
            st.error(f"Could not build the workbook: {e}")

    res = st.session_state.get("di_result")
    if res:
        data, stats = res
        st.success(f"{stats['rows']:,} rows for {stats['doctors']} doctors "
                   f"({stats['from']:%d/%m/%Y} to {stats['to']:%d/%m/%Y}).")
        st.download_button("⬇️ Download Doctor_Insights.xlsx", data, file_name="Doctor_Insights.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.caption("Open in Excel and click Enable Editing, then use the tick boxes at the top of each sheet.")
        for label, key in (("IPD bills with no Bill Status match (export BStatus for the same dates)", "ipd_unmatched"),
                           ("IPD bills assigned to a doctor not on the master list", "ipd_non_master"),
                           ("OPD doctors not on the master list", "opd_non_master")):
            df = stats[key]
            if len(df):
                with st.expander(f"⚠️ {label}: {len(df)}"):
                    st.dataframe(df, use_container_width=True)
