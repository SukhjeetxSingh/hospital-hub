"""Company revenue page (second password)."""
import streamlit as st
import streamlit.components.v1 as components

from hub import auth
from modules.finance import runner


def render():
    st.title("📈 Company revenue")
    if not auth.gate("fin_ok", "FINANCE_PASSWORD", "🔒 This area has its own password", "Company revenue password"):
        return

    with st.sidebar:
        height = st.slider("Dashboard height (px)", 600, 3000, 1500, 50)
        if st.button("🗑️ Clear my data"):
            st.session_state.pop("fin_html", None)
            st.session_state.pop("fin_files", None)
            st.rerun()
        if st.button("🔒 Lock company revenue"):
            for k in ("fin_ok", "fin_html", "fin_files"):
                st.session_state.pop(k, None)
            st.rerun()

    st.caption("Upload your files. They are processed in memory for this session only – nothing is saved, "
               "and patient name / mobile columns are blanked before analysis.")
    files = st.file_uploader("Tally exports (all years), OPD 3C register, IPD admission list",
                             type=["xls", "xlsx"], accept_multiple_files=True, key="fin_files")

    if st.button("Build dashboard", type="primary", disabled=not files):
        bar = st.progress(0.0, text="Starting…")

        def tick(i, n, title):
            bar.progress(min((i + 1) / n, 1.0), text=str(title)[:80])

        try:
            html = runner.run({f.name: f.getvalue() for f in files}, tick)
        except Exception as e:
            bar.empty()
            st.session_state.pop("fin_html", None)
            st.error(f"Could not build the dashboard: {type(e).__name__}: {e}")
        else:
            bar.empty()
            st.session_state["fin_html"] = html
            st.success("Dashboard ready")

    if st.session_state.get("fin_html"):
        components.html(st.session_state["fin_html"], height=height, scrolling=True)
