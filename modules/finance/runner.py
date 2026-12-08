"""Company revenue: runs the analysis notebook in memory for one upload and returns the dashboard HTML."""
import contextlib, io, os, shutil, tempfile
from pathlib import Path
import openpyxl

from hub.nb import RUN_LOCK, code_sources

NOTEBOOK_DIR = Path(__file__).parent / "notebook"
SKIP_TITLES = ("Export cleaned workbook", "Build the self-contained HTML report", "Preview and download", "Bundle everything", "ZIP and download")   # these cells only write files / download in Colab
MASK_HEADERS = {"name", "patient name", "mobile", "mobile no", "mobile no.", "phone", "address"}           # patient-identifying columns in the registers

# Shown INSIDE the dashboard if any tab fails to draw, so the cause is visible without DevTools
_ERR_BOX = ("<script>window.addEventListener('error',function(e){var d=document.getElementById('jserr');if(!d){d=document.createElement('pre');d.id='jserr';"
            "d.style.cssText='white-space:pre-wrap;color:#fb7185;background:rgba(251,113,133,.12);border:1px solid #fb7185;border-radius:10px;padding:10px;margin:10px;font-size:12px';document.body.prepend(d)}"
            "d.textContent+='JS error: '+e.message+' (line '+e.lineno+')\\n'});</script>")
_TRY_OLD = "rendered[id]=1;R[id](root)}"
_TRY_NEW = ("rendered[id]=1;try{R[id](root)}catch(err){root.innerHTML='<div class=\"card\" style=\"padding:16px\"><h3>This tab could not be drawn</h3>"
            "<pre style=\"white-space:pre-wrap;color:#fb7185\">'+String(err.message)+'\\n'+String(err.stack||'').slice(0,700)+'</pre></div>'}}")
# inside Streamlit the dashboard lives in a sandboxed iframe (about:srcdoc) where history.replaceState throws
_HIST_OLD = "history.replaceState(null,'','#'+id);"
_HIST_NEW = "try{history.replaceState(null,'','#'+id)}catch(e){}"


def code_cells():
    out = []
    for src in code_sources(NOTEBOOK_DIR):
        first = src.strip().split("\n")[0]
        if any(t in first for t in SKIP_TITLES):
            continue
        title = "Building the dashboard" if first.startswith("DASH_TEMPLATE") else (first.lstrip("# ").strip() or "step")
        out.append((title, src))
    return out


def mask_registers(data: bytes) -> bytes:
    """Blank patient name / mobile columns in the OPD register and IPD list before anything else touches them."""
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data))
    except Exception:
        return data                                   # not an .xlsx (e.g. a Tally .xls) -> leave unchanged
    ws = wb.active
    head = " ".join(str(c.value) for row in ws.iter_rows(min_row=1, max_row=6) for c in row if isinstance(c.value, str)).lower()
    if "opd - 3c" not in head and "indoor list" not in head:
        return data
    hdr_row, cols = None, []
    for row in ws.iter_rows(min_row=1, max_row=15):
        if str(row[0].value).strip().lower().startswith("sr"):
            hdr_row = row[0].row
            cols = [c.column for c in row if str(c.value).strip().lower() in MASK_HEADERS]
            break
    if hdr_row is None:
        return data
    for col in cols:
        for r in range(hdr_row + 1, ws.max_row + 1):
            ws.cell(r, col).value = None
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def run(files: dict, progress=None) -> str:
    """files = {filename: bytes}. Returns the dashboard as one self-contained HTML string (Plotly is built in)."""
    cells = code_cells()
    with RUN_LOCK:
        tmp = tempfile.mkdtemp(prefix="hosp_")
        old = os.getcwd()
        try:
            os.chdir(tmp)
            paths = []
            for name, b in files.items():
                p = Path(tmp) / Path(name).name
                p.write_bytes(mask_registers(b))
                paths.append(str(p))
            ns = {"__name__": "__main__"}
            for i, (title, src) in enumerate(cells):
                if "SOURCE_PATH = None" in src:
                    src = src.replace("SOURCE_PATH = None", f"SOURCE_PATH = {paths!r}", 1).replace("AUTO_DOWNLOAD = True", "AUTO_DOWNLOAD = False")
                if progress:
                    progress(i, len(cells), title)
                with contextlib.redirect_stdout(io.StringIO()):
                    exec(compile(src, f"cell_{i}", "exec"), ns)
            page = ns["_page"]
        finally:
            os.chdir(old)
            shutil.rmtree(tmp, ignore_errors=True)
    return page.replace(_HIST_OLD, _HIST_NEW, 1).replace("<body>", "<body>" + _ERR_BOX, 1).replace(_TRY_OLD, _TRY_NEW, 1)
