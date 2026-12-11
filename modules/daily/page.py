"""Daily report page (hub password only). Files uploaded here are shared with Doctor fees and Doctor insights."""
import datetime as dt

import streamlit as st

from hub import shared_files as sf
from modules.daily import runner


def render():
    st.title("🗓️ Daily report")
    st.caption("Upload today's six HMS files. They are processed in memory for this session only – nothing is saved. "
               "The workbook lists patient names, so share the downloads only with people who should see them.")

    ups = st.file_uploader("OPD item-wise, IPD item-wise, Bill status, Indoor patient list, Pharmacy summary, "
                           "Collection register (files already loaded in another tool don't need uploading again)",
                           type=["xls", "xlsx"], accept_multiple_files=True, key=sf.uploader_key("daily"))
    unknown = [n for n, role in sf.register(ups, "Daily report") if role is None]
    if unknown:
        st.warning("Not recognised (check the file name): " + ", ".join(unknown))

    missing = sf.panel("daily")
    files = sf.files_for("daily")
    ready = not missing

    c1, c2, c3 = st.columns(3)
    pdf_ok = runner.pdf_available()
    want_pdf = c1.checkbox("Also make a one-page PDF", value=pdf_ok, disabled=not pdf_ok,
                           help=None if pdf_ok else "PDF needs LibreOffice on the server (see packages.txt).")
    pdf_day = c2.date_input("PDF for day", value=dt.date.today() - dt.timedelta(days=1), disabled=not want_pdf)
    pdf_charts = c3.checkbox("Include charts in PDF", value=False, disabled=not want_pdf)

    if st.button("Build daily report", type="primary", disabled=not ready):
        bar = st.progress(0.0, text="Starting…")

        def tick(i, n, title):
            bar.progress(min((i + 1) / n, 1.0), text=title)

        try:
            res = runner.run(files, want_pdf=want_pdf,
                             pdf_date=pdf_day.strftime("%d/%m/%Y"), pdf_charts=pdf_charts, progress=tick)
        except Exception as e:
            bar.empty()
            st.session_state.pop("daily_res", None)
            st.error(f"Could not build the report: {type(e).__name__}: {e}")
        else:
            bar.empty()
            st.session_state["daily_res"] = res

    res = st.session_state.get("daily_res")
    if res:
        st.success("Daily report ready. Doctor insights can now be built for the same dates without uploading "
                   "anything; Doctor fees already has the OPD, IPD and Bill Status files.")
        d1, d2 = st.columns(2)
        d1.download_button("⬇️ Download Excel workbook", res["xlsx"], file_name="AMH_Daily_Reports.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        if res["pdf"]:
            d2.download_button("⬇️ Download one-page PDF", res["pdf"], file_name=res["pdf_name"], mime="application/pdf")
        with st.expander("Build log and warnings"):
            st.code(res["log"] or "(empty)")
        if st.button("🗑️ Clear my data", help="Removes the report and every uploaded file, in all tools"):
            st.session_state.pop("daily_res", None)
            sf.clear()
            for tool in sf.TOOL_ROLES:
                st.session_state[f"sf_gen_{tool}"] = st.session_state.get(f"sf_gen_{tool}", 0) + 1
            st.rerun()
