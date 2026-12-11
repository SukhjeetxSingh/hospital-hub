"""Doctor professional fees - has its own password (FEES_PASSWORD), separate from hub and Company Revenue.
Files uploaded here are shared with Daily report and Doctor insights (and vice versa)."""
import streamlit as st

from hub import auth
from hub import shared_files as sf
from . import runner


def render():
    if not auth.gate("fees_ok", "FEES_PASSWORD", "💰 Doctor Professional Fees", "Doctor fees password"):
        st.stop()

    st.title("💰 Doctor professional fees")
    st.write("Statement of professional fee for visiting and outside doctors, with sharing % and anaesthesia charges. "
             "Files are processed in memory for your session only.")

    ups = st.file_uploader(
        "Upload OPD item-wise, IPD item-wise, Bill Status (BStatus) and, optionally, the anaesthetist list "
        "(files already loaded in another tool don't need uploading again)",
        type=["xlsx"], accept_multiple_files=True, key=sf.uploader_key("fees"))
    st.caption("File names must contain OPD3C_ItemWise, IPD3C_ItemWise and BStatus. "
               "The anaesthetist file's name must contain ANAES.")
    unknown = [n for n, role in sf.register(ups, "Doctor fees") if role is None]
    if unknown:
        st.warning("Not recognised (check the file name): " + ", ".join(unknown))

    blocked = "period" in sf.panel("fees")
    files = sf.files_for("fees")          # never includes IPDList, which the notebook's 'IPD' test would grab
    ok, msg = runner.check_files(list(files)) if files else (False, "")
    if files and not ok:
        st.warning("Still needed: " + msg)

    if st.button("Build statements", type="primary", disabled=not ok or blocked, key="fees_build"):
        with st.spinner("Building workbook..."):
            try:
                st.session_state["fees_result"] = runner.run(files)
            except Exception as e:
                st.session_state.pop("fees_result", None)
                st.error(f"Build failed: {e}")
                with st.expander("Details"):
                    st.exception(e)

    res = st.session_state.get("fees_result")
    if res:
        st.success(f"Done. Period: {res['period']}. Doctor insights can now be built for the same period "
                   "without uploading anything.")
        st.download_button("Download Excel workbook", res["xlsx"], file_name=res["name"],
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        for w in res["warnings"]:
            st.warning(w)
        st.write("Sheets in the workbook: " + ", ".join(res["sheets"]))
        with st.expander("Run log"):
            st.text(res["log"])
