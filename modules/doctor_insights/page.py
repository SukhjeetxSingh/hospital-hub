"""Doctor Insights page. Protected by the hub password in app.py - no extra password here.
Runs from files already uploaded in Daily report / Doctor fees (item-wise rolled up to one row per bill),
or from the three summary files uploaded here."""
import io

import streamlit as st

from hub import shared_files as sf
from .engine import ALL_CATEGORIES, MASTER_RAW, build_insights


def _as_file(e):
    f = io.BytesIO(e["data"])
    f.name = e["name"]
    return f


def render():
    st.title("📊 Doctor Insights")
    st.caption("OPD + IPD registers and Bill Status -> one Excel workbook with a sheet per doctor, "
               "Include/Exclude filters (SELF / Company / External doctor ...) and a summary.")

    with st.expander("Upload or replace files here", expanded=bool(sf.missing_for("insights"))):
        c1, c2, c3 = st.columns(3)
        opd = c1.file_uploader("OPD3C_Summary", type=["xlsx", "xls", "csv"], key="di_opd")
        ipd = c2.file_uploader("IPD3C_Summary", type=["xlsx", "xls", "csv"], key="di_ipd")
        bst = c3.file_uploader("BStatus (same dates)", type=["xlsx", "xls", "csv"], key="di_bs")
        # Own boxes, so the role is known from the box, not the name.
        for f, role in ((opd, "opd_summary"), (ipd, "ipd_summary"), (bst, "bstatus")):
            if f:
                sf.put(role, f.name, f.getvalue(), "Doctor insights")

    problems = sf.panel("insights")
    opd_f, _, n1 = sf.insights_input("opd")
    ipd_f, _, n2 = sf.insights_input("ipd")
    bs = sf.get("bstatus")
    for note in n1 + n2:
        st.info(note)

    with st.expander("Options"):
        defaults = st.multiselect("Referral sources set to Include when the workbook opens", ALL_CATEGORIES,
                                  default=["EXTERNAL DOCTOR"], key="di_defaults")
        use_range = st.checkbox("Limit to a date range (otherwise the full range in the files)", key="di_userange")
        d_from = d_to = None
        if use_range:
            d1, d2 = st.columns(2)
            d_from, d_to = d1.date_input("From", key="di_from"), d2.date_input("To", key="di_to")
        master_raw = st.text_area("Master doctor list (one per line, designation at the end)",
                                  value=MASTER_RAW, height=260, key="di_master")

    ready = bool(opd_f and ipd_f and bs) and "period" not in problems
    if st.button("Build workbook", type="primary", disabled=not ready):
        try:
            with st.spinner("Building..."):
                data, stats = build_insights(opd_f, ipd_f, _as_file(bs), default_categories=defaults,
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
        st.caption("Open in Excel, click Enable Editing, then set the filters on the 'Master Sheet All Doctors' sheet.")
        for label, key in (("IPD bills with no Bill Status match (export BStatus for the same dates)", "ipd_unmatched"),
                           ("IPD bills assigned to a doctor not on the master list", "ipd_non_master"),
                           ("OPD doctors not on the master list", "opd_non_master")):
            df = stats[key]
            if len(df):
                with st.expander(f"⚠️ {label}: {len(df)}"):
                    st.dataframe(df, use_container_width=True)
