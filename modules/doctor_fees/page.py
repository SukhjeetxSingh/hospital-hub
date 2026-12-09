"""Doctor professional fees - has its own password (FEES_PASSWORD), separate from hub and Company Revenue."""
import streamlit as st

from hub import auth
from . import runner


def render():
    if not auth.gate("fees_ok", "FEES_PASSWORD", "💰 Doctor Professional Fees", "Doctor fees password"):
        st.stop()

    st.title("💰 Doctor professional fees")
    st.write("Statement of professional fee for visiting and outside doctors, with sharing % and anaesthesia charges. "
             "Files are processed in memory for your session only.")

    files = st.file_uploader(
        "Upload OPD item-wise, IPD item-wise, Bill Status (BStatus) and, optionally, the anaesthetist list",
        type=["xlsx"], accept_multiple_files=True, key="fees_files")
    st.caption("File names must contain OPD, IPD and BStatus. The anaesthetist file's name must contain ANAES.")

    ready = False
    if files:
        ok, msg = runner.check_files([f.name for f in files])
        ready = ok
        if not ok:
            st.warning("Still needed: " + msg)

    if st.button("Build statements", type="primary", disabled=not ready, key="fees_build"):
        with st.spinner("Building workbook..."):
            try:
                st.session_state["fees_result"] = runner.run({f.name: f.getvalue() for f in files})
            except Exception as e:
                st.session_state.pop("fees_result", None)
                st.error(f"Build failed: {e}")
                with st.expander("Details"):
                    st.exception(e)

    res = st.session_state.get("fees_result")
    if res:
        st.success(f"Done. Period: {res['period']}")
        st.download_button("Download Excel workbook", res["xlsx"], file_name=res["name"],
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        for w in res["warnings"]:
            st.warning(w)
        st.write("Sheets in the workbook: " + ", ".join(res["sheets"]))
        with st.expander("Run log"):
            st.text(res["log"])
