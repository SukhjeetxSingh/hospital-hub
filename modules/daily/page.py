"""Daily report page (hub password only)."""
import datetime as dt

import streamlit as st

from modules.daily import runner


def render():
    st.title("🗓️ Daily report")
    st.caption("Upload today's six HMS files. They are processed in memory for this session only – nothing is saved. "
               "The workbook lists patient names, so share the downloads only with people who should see them.")

    files = st.file_uploader("OPD item-wise, IPD item-wise, Bill status, Indoor patient list, Pharmacy summary, Collection register",
                             type=["xls", "xlsx"], accept_multiple_files=True, key="daily_files")

    if files:
        found = runner.match_roles([f.name for f in files])
        for role, label in runner.ROLE_LABELS.items():
            st.write(("✅ " if found.get(role) else "❌ ") + label + (f" → {found[role]}" if found.get(role) else " – not found"))
        ready = all(found.values())
    else:
        ready = False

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
            res = runner.run({f.name: f.getvalue() for f in files}, want_pdf=want_pdf,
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
        st.success("Daily report ready")
        d1, d2 = st.columns(2)
        d1.download_button("⬇️ Download Excel workbook", res["xlsx"], file_name="AMH_Daily_Reports.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        if res["pdf"]:
            d2.download_button("⬇️ Download one-page PDF", res["pdf"], file_name=res["pdf_name"], mime="application/pdf")
        with st.expander("Build log and warnings"):
            st.code(res["log"] or "(empty)")
        if st.button("🗑️ Clear my data"):
            st.session_state.pop("daily_res", None)
            st.session_state.pop("daily_files", None)
            st.rerun()
