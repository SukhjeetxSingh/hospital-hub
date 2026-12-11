"""hub/shared_files.py - files uploaded in one AMH Hub tool become available to the others.

Held in st.session_state only (this browser session, memory), never written to disk.
Each file is stored under a ROLE with a canonical name, so every tool's own name rules match:
  Daily report needs exact stems (OPD3C_ItemWise, IPD3C_ItemWise, ...), Doctor fees needs
  OPD / IPD / BStatus in the name, and must NOT be given IPDList (its 'IPD' test would grab it).

Item-wise registers are rolled up to one row per bill in the OPD3C_Summary / IPD3C_Summary
layout, so Doctor insights can run straight from Daily report or Doctor fees uploads.
"""
import datetime as dt
import hashlib
import io
import itertools
import os
import re

import pandas as pd
import streamlit as st

KEY = "_amh_shared_files"
_TICK = itertools.count(1)

# role: (canonical stem, label)
ROLES = {
    "opd_items":   ("OPD3C_ItemWise",     "OPD item-wise register"),
    "ipd_items":   ("IPD3C_ItemWise",     "IPD item-wise register"),
    "bstatus":     ("BStatus",            "Bill Status register"),
    "ipd_list":    ("IPDList",            "Indoor Patient List"),
    "pharmacy":    ("DailySmr",           "Pharmacy daily summary"),
    "collection":  ("Collection Register", "Collection register"),
    "anaes":       ("Anaesthetist_List",  "Anaesthetist list"),
    "opd_summary": ("OPD3C_Summary",      "OPD summary register"),
    "ipd_summary": ("IPD3C_Summary",      "IPD summary register"),
}
TOOL_ROLES = {
    "daily":    ["opd_items", "ipd_items", "bstatus", "ipd_list", "pharmacy", "collection"],
    "fees":     ["opd_items", "ipd_items", "bstatus", "anaes"],
    "insights": ["opd_summary", "ipd_summary", "bstatus"],
}
OPTIONAL = {"anaes"}
TOOL_NAMES = {"daily": "Daily report", "fees": "Doctor fees", "insights": "Doctor insights"}


# ---------------------------------------------------------------- small helpers
def _clean(v):
    if v is None or v is pd.NaT or (isinstance(v, float) and v != v):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return re.sub(r"\s+", " ", str(v)).strip()


def _norm(v):
    return _clean(v).upper()


def _num(v):
    try:
        x = float(str(v).replace(",", "").strip())
        return 0.0 if x != x else x
    except (TypeError, ValueError):
        return 0.0


def _is_num(v):
    s = _clean(v)
    if not s:
        return False
    try:
        float(s.replace(",", ""))
        return True
    except ValueError:
        return False


def _date(v):
    """Excel date, '17/11/2026', '17/11/26 14.35' or '2026-11-17' -> datetime (day first, like the Daily report)."""
    if isinstance(v, dt.datetime):
        return None if pd.isna(v) else dt.datetime(v.year, v.month, v.day)
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    s = _clean(v)
    try:
        m = re.match(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4}|\d{2})(?!\d)", s)
        if m:
            y = int(m.group(3))
            return dt.datetime(y + 2000 if y < 100 else y, int(m.group(2)), int(m.group(1)))
        m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
        if m:
            return dt.datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        pass
    return None


def _first_sheet(data):
    sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, header=None, dtype=object)
    df = sheets["Sheet1"] if "Sheet1" in sheets and len(sheets["Sheet1"]) else list(sheets.values())[0]
    return df.values.tolist()


def _pick(head, names):
    for n in names:
        if n in head:
            return head.index(n)
    return -1


# ---------------------------------------------------------------- recognising files
def classify(name):
    """File name -> role (or None). Same spirit as the notebooks, but one rule set for the whole hub."""
    stem = re.sub(r"\s*\(\d+\)$", "", os.path.splitext(os.path.basename(name))[0])
    flat = re.sub(r"[^A-Z0-9]", "", stem.upper())
    if re.search(r"ANAES|ANEST|ANAST", flat):
        return "anaes"
    if "IPDLIST" in flat:
        return "ipd_list"
    if "BSTATUS" in flat or "BILLSTATUS" in flat:
        return "bstatus"
    if "DAILYSMR" in flat:
        return "pharmacy"
    if "COLLECTION" in flat or "COLREG" in flat:
        return "collection"
    kind = "summary" if "SUMMARY" in flat else ("items" if "ITEM" in flat else None)
    if kind and "IPD" in flat:
        return f"ipd_{kind}"
    if kind and "OPD" in flat:
        return f"opd_{kind}"
    return None


# ---------------------------------------------------------------- item-wise -> one row per bill
# Column positions proven by the Daily report and Doctor fees notebooks (0-based).
_POS = {
    "opd": dict(date=1, case=2, name=3, doctor=4, bill=5, svc=7, amount=8, net=11, dept=13),
    "ipd": dict(date=1, ipdno=2, case=3, name=4, bill=5, svc=7, amount=8, net=12),
}
# Columns the Summary layout has but the notebooks never read: found by header name if the export has them.
_BY_NAME = {
    "refby":   ["REF.BY", "REF. BY", "REF BY", "REF.BY.", "REFERRED BY", "REFERED BY"],
    "company": ["COMPANY", "COMPANY NAME"],
    "disc":    ["DISCOUNT", "DISC.", "DISC"],
}
_TOTAL_ROW = re.compile(r"TOTAL FOR|(^|\|)(BILL TOTAL[^|]*|TOTAL)(\||$)")


def parse_itemwise(data, kind):
    """kind 'opd' / 'ipd'. Returns (bills, missing_columns). One dict per bill."""
    rows = _first_sheet(data)
    hdr = next((i for i in range(min(15, len(rows))) if "DATE" in [_norm(x) for x in rows[i]]), None)
    if hdr is None:
        raise ValueError(f"{kind.upper()} item-wise file: header row (Date) not found")
    head = [_norm(x) for x in rows[hdr]]
    pos = dict(_POS[kind])
    for f, names in _BY_NAME.items():
        pos[f] = _pick(head, names)
    width = max(len(r) for r in rows)
    g = lambda r, f: r[pos[f]] if pos.get(f, -1) >= 0 and pos[f] < width else None

    bills, cur = [], None
    for r in rows[hdr + 1:]:
        r = list(r) + [None] * (width - len(r))
        if _TOTAL_ROW.search("|".join(_norm(x) for x in r[:8])):
            cur = None
            continue
        if _is_num(r[0]):
            cur = dict(date=_date(g(r, "date")), case=_clean(g(r, "case")), ipdno=_clean(g(r, "ipdno")),
                       name=_clean(g(r, "name")), doctor=_clean(g(r, "doctor")), bill=_clean(g(r, "bill")),
                       dept=_clean(g(r, "dept")), refby=_clean(g(r, "refby")), company=_clean(g(r, "company")),
                       disc=_num(g(r, "disc")) if pos["disc"] >= 0 else None, net=_num(g(r, "net")),
                       total=0.0, less=0.0)
            bills.append(cur)
        s = _norm(g(r, "svc"))
        if cur is None or not s or s == "* I.P.D. *" or re.fullmatch(r"[\d.,\s-]+", s):
            continue
        if s.startswith("LESS "):
            cur["less"] += abs(_num(g(r, "amount")))
        else:
            cur["total"] += _num(g(r, "amount"))
    missing = [f for f in ("refby",) if kind == "opd" and pos[f] < 0] + \
              [f for f in ("company",) if kind == "ipd" and pos[f] < 0]
    return bills, missing


def rollup(kind, data):
    """Item-wise bytes -> (summary xlsx bytes, notes, bill count, (first, last) date)."""
    bills, missing = parse_itemwise(data, kind)
    out = []
    for i, b in enumerate(bills, 1):
        disc = b["disc"] if b["disc"] else (b["less"] or round(b["total"] - b["net"], 2))
        if kind == "opd":
            out.append({"Sr.": i, "Date": b["date"], "Case #": b["case"], "V.Ref.No.": b["bill"], "Name": b["name"],
                        "Dr. Name": b["doctor"], "Ref.By": b["refby"], "Department": b["dept"],
                        "Total": round(b["total"], 2), "Discount": round(disc, 2), "Net": round(b["net"], 2)})
        else:
            out.append({"Sr.": i, "Date": b["date"], "IPD. No.": b["ipdno"], "Case No.": b["case"],
                        "V.Ref.No.": b["bill"], "Name": b["name"], "Company": b["company"],
                        "Total": round(b["total"], 2), "Disc.": round(disc, 2), "Net": round(b["net"], 2)})
    buf = io.BytesIO()
    pd.DataFrame(out).to_excel(buf, index=False)
    notes = []
    if "refby" in missing:
        notes.append("The OPD item-wise file has no Ref.By column, so OPD referral categories (SELF / Company / "
                     "External doctor) will show as UNSPECIFIED. Upload OPD3C_Summary for the referral split.")
    if "company" in missing:
        notes.append("The IPD item-wise file has no Company column, so IPD bills without an OPD visit will show as "
                     "UNSPECIFIED instead of SELF / Company. Upload IPD3C_Summary for the full split.")
    dates = [b["date"] for b in bills if b["date"]]
    return buf.getvalue(), notes, len(bills), (min(dates), max(dates)) if dates else None


def _bstatus_span(data):
    rows = _first_sheet(data)
    for i in range(min(15, len(rows))):
        head = [_norm(x) for x in rows[i]]
        if "TYPE" in head and ("BILL DATE" in head or "DATE" in head):
            ct, cd = head.index("TYPE"), _pick(head, ["BILL DATE", "DATE"])
            ds = [_date(r[cd]) for r in rows[i + 1:] if _norm(r[ct]).replace(".", "") in ("IPD", "OPD")]
            ds = [d for d in ds if d]
            return (min(ds), max(ds)) if ds else None
    return None


def _summary_span(data):
    rows = _first_sheet(data)
    for i in range(min(15, len(rows))):
        head = [_norm(x) for x in rows[i]]
        if "DATE" in head:
            c = head.index("DATE")
            ds = [d for r in rows[i + 1:] if (d := _date(r[c]))]
            return (min(ds), max(ds)) if ds else None
    return None


# ---------------------------------------------------------------- the session store
def _store():
    return st.session_state.setdefault(KEY, {})


def put(role, name, data, source):
    """Store one file. Re-uploading the same bytes (every Streamlit rerun) changes nothing."""
    if role not in ROLES or not data:
        return
    data = bytes(data)
    digest = hashlib.md5(data).hexdigest()
    old = _store().get(role)
    if old and old["md5"] == digest:
        return
    ext = os.path.splitext(name)[1].lower() or ".xlsx"
    e = dict(name=ROLES[role][0] + ext, original=os.path.basename(name), data=data, md5=digest,
             source=source, tick=next(_TICK), span=None)
    try:
        if role in ("opd_items", "ipd_items"):
            e["rollup"] = rollup(role[:3], data)
            e["span"] = e["rollup"][3]
        elif role == "bstatus":
            e["span"] = _bstatus_span(data)
        elif role in ("opd_summary", "ipd_summary"):
            e["span"] = _summary_span(data)
    except Exception as ex:                       # a bad file must not break the page that uploaded it
        e["error"] = str(ex)
    _store()[role] = e


def register(uploads, source):
    """Store every recognised upload (list of UploadedFile, or {name: bytes}). Returns [(name, role or None)]."""
    if not uploads:
        return []
    items = uploads.items() if isinstance(uploads, dict) else [(u.name, u.getvalue()) for u in uploads]
    out = []
    for name, data in items:
        role = classify(name)
        put(role, name, data, source)
        out.append((name, role))
    return out


def get(role):
    return _store().get(role)


def files_for(tool):
    """{canonical name: bytes} of everything loaded for this tool - pass straight to the tool's run()."""
    return {e["name"]: e["data"] for r in TOOL_ROLES[tool] if (e := get(r))}


def missing_for(tool):
    roles = [r for r in TOOL_ROLES[tool] if r not in OPTIONAL]
    if tool == "insights":
        return [r for r in roles if not (get(r) or (r.endswith("_summary") and get(r.replace("summary", "items"))))]
    return [r for r in roles if not get(r)]


def insights_input(kind):
    """kind 'opd'/'ipd' -> (file-like for build_insights or None, description, notes).
    Uses whichever came last: a real Summary file, or the item-wise file rolled up."""
    s, it = get(f"{kind}_summary"), get(f"{kind}_items")
    if s and (not it or s["tick"] > it["tick"]):
        f = io.BytesIO(s["data"]); f.name = s["name"]
        return f, f"{s['original']} (from {s['source']})", []
    if it and "rollup" in it:
        data, notes, n, _ = it["rollup"]
        f = io.BytesIO(data); f.name = f"{ROLES[kind + '_summary'][0]}_from_itemwise.xlsx"
        return f, f"built from {it['original']} (from {it['source']}), {n} bills", notes
    if it and "error" in it:
        return None, "", [f"Could not read {it['original']}: {it['error']}"]
    return None, "", []


def _used(tool):
    """The entries this tool will actually use: [(label, entry)]."""
    out = []
    for r in TOOL_ROLES[tool]:
        e = get(r)
        if tool == "insights" and r.endswith("_summary"):
            it = get(r.replace("summary", "items"))
            e = e if e and (not it or e["tick"] > it["tick"]) else it
        if e:
            out.append((ROLES[r][1], r, e))
    return out


def period_problems(tool):
    """Plain-language list of date clashes between the files this tool will use."""
    used = [(lab, r, e) for lab, r, e in _used(tool) if e.get("span")]
    regs = [(lab, e) for lab, r, e in used if r != "bstatus"]
    bs = next((e for lab, r, e in used if r == "bstatus"), None)
    fmt = lambda e: f"{e['span'][0]:%d/%m/%Y}–{e['span'][1]:%d/%m/%Y}"
    probs = []
    for i in range(len(regs)):
        for j in range(i + 1, len(regs)):
            (la, a), (lb, b) = regs[i], regs[j]
            if a["span"][1] < b["span"][0] or b["span"][1] < a["span"][0]:
                probs.append(f"{la} is {fmt(a)} (from {a['source']}) but {lb} is {fmt(b)} (from {b['source']}).")
    if bs:
        for lab, e in regs:
            if bs["span"][0] > e["span"][0] or bs["span"][1] < e["span"][1]:
                probs.append(f"Bill Status is {fmt(bs)} (from {bs['source']}) but does not cover {lab} "
                             f"{fmt(e)} (from {e['source']}) – IPD bills outside it will have no doctor.")
    return probs


def clear(roles=None):
    for r in list(roles or ROLES):
        _store().pop(r, None)


# ---------------------------------------------------------------- UI pieces
def _span_text(e):
    sp = e.get("span") if e else None
    return f" · {sp[0]:%d/%m/%Y} to {sp[1]:%d/%m/%Y}" if sp else ""


def uploader_key(tool):
    """Use as the file_uploader key; 'Clear' bumps it so the widget empties too."""
    return f"sf_up_{tool}_{st.session_state.get(f'sf_gen_{tool}', 0)}"


def panel(tool):
    """Shows which of this tool's files are loaded (from any tool) and their dates.
    Returns the missing required roles, plus 'period' while a date clash is unconfirmed - build only when empty."""
    lines = []
    for r in TOOL_ROLES[tool]:
        label, e = ROLES[r][1], get(r)
        if tool == "insights" and r.endswith("_summary"):
            f, desc, _ = insights_input(r[:3])
            lines.append(f"✅ **{label}** – {desc}{_span_text(get(r) or get(r.replace('summary', 'items')))}"
                         if f else f"⬜ **{label}** – not loaded yet")
        elif e:
            lines.append(f"✅ **{label}** – {e['original']} (from {e['source']}){_span_text(e)}")
        elif r in OPTIONAL:
            lines.append(f"➖ {label} – optional, not loaded")
        else:
            lines.append(f"⬜ **{label}** – not loaded yet")
    with st.container(border=True):
        st.markdown("**Files for this tool** – uploads from any tool in this session count; uploading a file again replaces it  \n" + "  \n".join(lines))
        probs = period_problems(tool)
        confirmed = True
        if probs:
            st.error("**These files are from different periods:**  \n" + "  \n".join("• " + p for p in probs) +
                     "  \nUpload the missing file(s) for the new dates above – they replace the old ones.")
            confirmed = st.checkbox("The dates are right, build anyway", key=f"sf_ok_{tool}_{len(probs)}")
        if any(get(r) for r in TOOL_ROLES[tool]) and st.button("Clear these and upload again", key=f"sf_clear_{tool}"):
            clear(TOOL_ROLES[tool])
            st.session_state[f"sf_gen_{tool}"] = st.session_state.get(f"sf_gen_{tool}", 0) + 1
            st.rerun()
    return missing_for(tool) + ([] if confirmed else ["period"])


def sidebar_status():
    s = [(r, e) for r, e in _store().items() if r in ROLES]
    if s:
        st.caption("Files loaded this session")
        for r, e in s:
            st.caption(f"• {ROLES[r][1]}: {e['original']}")
