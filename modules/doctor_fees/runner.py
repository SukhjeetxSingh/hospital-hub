"""Runs the Doctor Professional Charges notebook for uploaded files (no Colab/tkinter needed)."""
import contextlib, io, json, os, re, tempfile, threading
from pathlib import Path

NOTEBOOK_DIR = Path(__file__).parent / "notebook"
_LOCK = threading.Lock()          # notebook uses relative paths, so only one run at a time


def latest_notebook():
    nbs = sorted(NOTEBOOK_DIR.glob("*.ipynb"), key=lambda p: p.stat().st_mtime)
    if not nbs:
        raise FileNotFoundError("Put the Doctor Professional Charges notebook (.ipynb) in modules/doctor_fees/notebook/")
    return nbs[-1]


def check_files(names):
    """Return (ok, message) - same name rules as the notebook."""
    up = [n.upper() for n in names]
    has = lambda *keys: any(any(k in n for k in keys) for n in up)
    missing = []
    if not has("OPD"): missing.append("OPD item-wise file (name contains OPD)")
    if not has("IPD"): missing.append("IPD item-wise file (name contains IPD)")
    if not has("BSTATUS", "BILL"): missing.append("Bill Status file (name contains BStatus)")
    return (not missing, "; ".join(missing))


def run(files):
    """files: {filename: bytes}. Returns dict(xlsx, name, log, warnings, sheets, period)."""
    nb = json.loads(latest_notebook().read_text(encoding="utf-8"))
    cells = [("".join(c["source"]) if isinstance(c["source"], list) else c["source"])
             for c in nb["cells"] if c["cell_type"] == "code"]
    with _LOCK, tempfile.TemporaryDirectory() as tmp:
        paths = []
        for name, data in files.items():
            p = os.path.join(tmp, os.path.basename(name))
            with open(p, "wb") as f:
                f.write(data)
            paths.append(p)
        old = os.getcwd(); os.chdir(tmp)
        ns = {"__name__": "__main__", "UPLOADED": paths}
        buf = io.StringIO()
        try:
            with contextlib.redirect_stdout(buf):
                for src in cells:
                    src = re.sub(r"sel\s*=\s*classify\(pick_files\(\)\)", "sel=classify(UPLOADED)", src)
                    src = "\n".join(l for l in src.splitlines() if not l.strip().startswith(("%", "!")))
                    exec(compile(src, "<notebook cell>", "exec"), ns)
            out = ns["OUT_FILE"]
            with open(out, "rb") as f:
                xlsx = f.read()
            warnings = []
            for raw, (nm, cat, sc, st) in ns.get("NAME_LOG", {}).items():
                if st in ("REVIEW", "NEW DOCTOR", "NO NAME"):
                    warnings.append(f"{st}: '{str(raw).strip()}' -> {nm}")
            ab = ns.get("anaes_bills", {})
            na = sum(1 for b in ab.values() if b.get("doctor") == "NOT ASSIGNED")
            if ab and na:
                warnings.append(f"Anaesthesia: {na} of {len(ab)} patients have no anaesthetist assigned")
            import openpyxl
            sheets = openpyxl.load_workbook(io.BytesIO(xlsx), read_only=True).sheetnames
            return dict(xlsx=xlsx, name=os.path.basename(out), log=buf.getvalue(),
                        warnings=warnings, sheets=sheets, period=ns.get("PERIOD", ""))
        finally:
            os.chdir(old)
