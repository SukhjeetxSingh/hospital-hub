"""Daily report: runs the Colab notebook in memory; returns the Excel workbook, optional one-page PDF and a log."""
import contextlib, io, os, shutil, tempfile
from pathlib import Path

from hub.nb import RUN_LOCK, code_sources

NOTEBOOK_DIR = Path(__file__).parent / "notebook"
ROLE_LABELS = {
    "opd": "OPD item-wise  (OPD3C_ItemWise.xlsx)",
    "ipd_items": "IPD item-wise  (IPD3C_ItemWise.xlsx)",
    "ipd_doc": "Bill status  (BStatus.xlsx)",
    "ipd_list": "Indoor patient list  (IPDList.xlsx)",
    "pharmacy": "Pharmacy summary  (DailySmr.xls)",
    "collection": "Collection register  (Collection Register.xlsx)",
}


def pdf_available() -> bool:
    return bool(shutil.which("soffice") or shutil.which("libreoffice"))


def _file_roles():
    ns = {"__name__": "daily_settings"}
    with contextlib.redirect_stdout(io.StringIO()):
        exec(compile(code_sources(NOTEBOOK_DIR)[0], "settings_cell", "exec"), ns)    # first code cell = settings
    return ns["FILE_ROLES"]


def match_roles(names):
    """{role: file name or None} using the same name rules as the notebook."""
    roles = _file_roles()
    found = {r: None for r, _ in roles}
    for n in names:
        for role, test in roles:
            if test(os.path.basename(n).lower()):
                found[role] = found[role] or n
                break
    return found


def run(files: dict, want_pdf=True, pdf_date="", pdf_charts=False, progress=None):
    """files = {filename: bytes}. Returns dict(xlsx=bytes, pdf=bytes|None, pdf_name=str|None, log=str)."""
    cells = code_sources(NOTEBOOK_DIR)
    want_pdf = bool(want_pdf and pdf_available())
    log = io.StringIO()
    with RUN_LOCK:
        tmp = tempfile.mkdtemp(prefix="daily_")
        old = os.getcwd()
        try:
            os.chdir(tmp)
            inp = Path(tmp) / "input"
            inp.mkdir()
            for name, b in files.items():
                (inp / Path(name).name).write_bytes(b)
            ns = {"__name__": "__main__"}
            for i, src in enumerate(cells):
                if progress:
                    progress(i, len(cells), f"Step {i + 1} of {len(cells)}")
                with contextlib.redirect_stdout(log):
                    exec(compile(src, f"daily_cell_{i}", "exec"), ns)
                    if "CONFIG = dict(" in src:                                  # settings cell: point everything at the temp folder
                        ns["CONFIG"].update(INPUT_DIR=str(inp), OUTPUT_FILE=str(Path(tmp) / "AMH_Daily_Reports.xlsx"),
                                            DRIVE_FOLDER_ID="", PDF_DATE=pdf_date, PDF_INCLUDE_CHARTS=bool(pdf_charts))
                    if "def make_report_pdf" in src and not want_pdf:
                        ns["make_report_pdf"] = lambda ctx: None
            xlsx = (Path(tmp) / "AMH_Daily_Reports.xlsx").read_bytes()
            pdfs = sorted(Path(tmp).glob("AMH_Daily_Report*.pdf"))
            pdf = pdfs[0].read_bytes() if pdfs else None
            pdf_name = pdfs[0].name if pdfs else None
        finally:
            os.chdir(old)
            shutil.rmtree(tmp, ignore_errors=True)
    return dict(xlsx=xlsx, pdf=pdf, pdf_name=pdf_name, log=log.getvalue())
