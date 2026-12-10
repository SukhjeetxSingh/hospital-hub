"""Doctor Insights engine: OPD + IPD + BStatus -> per-doctor Excel workbook (master-controlled Include/Exclude filters)."""
import difflib
import re
from io import BytesIO

import numpy as np
import pandas as pd
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation

ALL_CATEGORIES = ["SELF", "COMPANY", "EXTERNAL DOCTOR", "INTERNAL DOCTOR", "UNSPECIFIED"]
TYPES = ["OPD", "IPD"]
MASTER_SHEET_NAME = "Master Sheet All Doctors"
REVIEW_SHEETS = ["REVIEW IPD no BStatus", "REVIEW IPD non-master Dr", "REVIEW OPD non-master Dr"]

MASTER_RAW = """DR. ADIL MEVAWALAFULL TIME CONSULTANT
DR.AMRIT KAUR SAINIFULL TIME CONSULTANT
DR. CHARMI AHIRFULL TIME CONSULTANT
DR. NARENDRA RAJPUROHITFULL TIME CONSULTANT
DR. HENIL AHIRFULL TIME CONSULTANT
DR. ANKUR TIWARIVISITING CONSULTANT
DR.HITESH CHITRODAVISITING CONSULTANT
DR.NIRZAREE PARIKHVISITING CONSULTANT
DR.VISHMAY KOTHARIVISITING CONSULTANT
DR. NANDINI MEHTAVISITING CONSULTANT
DR. RAVINA RAJDEOVISITING CONSULTANT
DR.MAULIK PATELVISITING CONSULTANT
DR AFIFA PATELRMO
DR.TASKINRMO
DR. MAYURDHVAJRMO
DR.YAMIN MATAKRMO"""

DESIG = r"(FULL\s*TIME\s*CONSULTANT|VISITING\s*CONSULTANT|PART\s*TIME\s*CONSULTANT|RMO)\s*$"
NAVY, ZEBRA = "0F172A", "F1F5F9"
thin = Side(style="thin", color="CBD5E1")
INR = '[>=10000000]"₹"##\\,##\\,##\\,##0.00;[>=100000]"₹"##\\,##\\,##0.00;"₹"##,##0.00'
WIDTHS = {"Sr.": 6, "Date": 12, "Type": 8, "Doctor": 24, "Case No": 14, "Bill No": 14, "Patient": 28,
          "Referred By": 30, "Category": 18, "Total (₹)": 16, "Discount (₹)": 16, "Net (₹)": 16}
RAW = ["Date", "Type", "Doctor", "CaseNo", "BillNo", "Name", "RefBy", "Category", "Total", "Discount", "Net",
       "Incl", "Cum", "Src"]
D2R = {"Date": "Date", "Type": "Type", "Doctor": "Doctor", "Case No": "CaseNo", "Bill No": "BillNo",
       "Patient": "Name", "Referred By": "RefBy", "Category": "Category", "Total (₹)": "Total",
       "Discount (₹)": "Discount", "Net (₹)": "Net"}
TEXT_COLS = {"Type", "Doctor", "Case No", "Bill No", "Patient", "Referred By", "Category"}
ON, OFF = "☑", "☐"
DOC_SPLIT = re.compile(r"\s*[/;,&+]\s*|\s+AND\s+", re.I)


# ---------------------------------------------------------------- reading
def read_report(file, markers=("Sr.", "Type")):
    name = str(getattr(file, "name", file))
    if hasattr(file, "seek"):
        file.seek(0)
    if name.lower().endswith(".csv"):
        raw = pd.read_csv(file, header=None, dtype=object)
    else:
        raw = pd.read_excel(file, header=None, dtype=object)
    hdr = next((i for i in range(min(15, len(raw))) if any(str(x).strip() in markers for x in raw.iloc[i])), None)
    if hdr is None:
        raise ValueError(f"Header row not found in {name}")
    head, seen = [], {}
    for h in raw.iloc[hdr]:
        h = "" if pd.isna(h) else str(h).strip()
        seen[h] = seen.get(h, 0) + 1
        head.append(h if seen[h] == 1 else f"{h}.{seen[h]-1}")
    df = raw.iloc[hdr + 1:].copy()
    df.columns = head
    return df.reset_index(drop=True)


def _num(s):
    return pd.to_numeric(s, errors="coerce").fillna(0)


def _txt(s):
    return s.fillna("").astype(str).str.replace(r"\s+", " ", regex=True).str.strip().replace("nan", "")


def doc_key(name):
    s = str(name or "").upper()
    s = re.sub(r"\(.*?\)", " ", s)
    s = re.sub(DESIG, "", s.strip())
    s = re.sub(r"[^A-Z]", "", re.sub(r"^\s*DR\b[\.\s]*", "", s))
    return s.replace("NANDANI", "NANDINI")


def split_docs(raw):
    parts = [p.strip() for p in DOC_SPLIT.split(str(raw or ""))]
    return [p for p in parts if doc_key(p)]


def parse_master(master_raw):
    rows = []
    for line in master_raw.splitlines():
        if not line.strip():
            continue
        m = re.search(DESIG, line.strip(), re.I)
        desig = re.sub(r"\s+", " ", m.group(1)).title() if m else ""
        nm = re.sub(DESIG, "", line.strip(), flags=re.I).strip()
        nm = re.sub(r"^DR\b[\.\s]*", "DR. ", nm, flags=re.I)
        rows.append({"Doctor": nm.upper(), "Designation": desig, "key": doc_key(nm)})
    return pd.DataFrame(rows)


# ---------------------------------------------------------------- data
def prepare(opd_file, ipd_file, bs_file, master, fuzzy=0.85, share_mode="full"):
    mkeys = dict(zip(master.key, master.Doctor))

    def match_master(name):
        k = doc_key(name)
        if not k:
            return None
        if k in mkeys:
            return mkeys[k]
        best = difflib.get_close_matches(k, list(mkeys), n=1, cutoff=fuzzy)
        return mkeys[best[0]] if best else None

    def match_all(raw):
        out = []
        for p in split_docs(raw):
            m = match_master(p)
            if m and m not in out:
                out.append(m)
        return out

    opd = read_report(opd_file, ("Sr.",))
    opd = opd[pd.to_numeric(opd["Sr."], errors="coerce").notna()].copy()
    opd = opd.rename(columns={"Case #": "CaseNo", "V.Ref.No.": "BillNo", "Dr. Name": "DrRaw", "Ref.By": "RefBy"})
    for c in ["CaseNo", "BillNo", "DrRaw", "RefBy", "Name", "Department"]:
        opd[c] = _txt(opd[c]) if c in opd.columns else ""
    opd["Date"] = pd.to_datetime(opd["Date"], dayfirst=True, errors="coerce")
    for c in ("Total", "Discount", "Net"):
        opd[c] = _num(opd[c])
    opd["DocList"] = opd["DrRaw"].map(match_all)
    opd["Type"] = "OPD"

    bs = read_report(bs_file, ("Type",))
    bs = bs[bs["Type"].astype(str).str.upper().isin(["OPD", "IPD"])].copy()
    doc_col = "Name" if "Name" in bs.columns else [c for c in bs.columns if c.startswith("Name")][0]
    bs["BillNo"] = _txt(bs["Bill No."])
    bs["IPDNo"] = _txt(bs["IPD No."]) if "IPD No." in bs.columns else ""
    bs["DrRaw"] = _txt(bs[doc_col])
    bs["DocList"] = bs["DrRaw"].map(match_all)

    ipd = read_report(ipd_file, ("Sr.",))
    ipd = ipd[pd.to_numeric(ipd["Sr."], errors="coerce").notna()].copy()
    ipd = ipd.rename(columns={"IPD. No.": "IPDNo", "Case No.": "CaseNo", "V.Ref.No.": "BillNo", "Disc.": "Discount"})
    for c in ["IPDNo", "CaseNo", "BillNo", "Name", "Company"]:
        ipd[c] = _txt(ipd[c]) if c in ipd.columns else ""
    ipd["Date"] = pd.to_datetime(ipd["Date"], dayfirst=True, errors="coerce")
    for c in ("Total", "Discount", "Net"):
        ipd[c] = _num(ipd[c])
    ipd["Type"] = "IPD"

    by_bill = bs[bs.BillNo != ""].drop_duplicates("BillNo").set_index("BillNo")[["DrRaw", "DocList"]]
    by_ipd = bs[bs.IPDNo != ""].drop_duplicates("IPDNo").set_index("IPDNo")[["DrRaw", "DocList"]]

    def lookup(bill, ipdno):
        for tbl, key in ((by_bill, bill), (by_ipd, ipdno)):
            if key and key in tbl.index:
                return tbl.at[key, "DrRaw"], list(tbl.at[key, "DocList"]), "BStatus"
        return "", [], "NOT FOUND"

    res = [lookup(b, i) for b, i in zip(ipd["BillNo"], ipd["IPDNo"])]
    ipd["DrRaw"] = [x[0] for x in res]
    ipd["DocList"] = pd.Series([x[1] for x in res], index=ipd.index, dtype=object)
    ipd["DocSource"] = [x[2] for x in res]

    case_ref = opd[opd.CaseNo != ""].drop_duplicates("CaseNo").set_index("CaseNo")["RefBy"]

    def ipd_ref(case, company):
        ref = case_ref.get(case, "")
        if ref:
            return ref, "OPD case link"
        comp = company.upper()
        if comp == "GENERAL":
            return "SELF", "IPD Company (GENERAL)"
        return (company, "IPD Company column") if comp else ("", "Not available")

    rr = [ipd_ref(c, comp) for c, comp in zip(ipd["CaseNo"], ipd["Company"])]
    ipd["RefBy"] = [x[0] for x in rr]
    ipd["RefSource"] = [x[1] for x in rr]

    def categorise(ref):
        r = str(ref or "").strip().upper()
        if r in ("", "NAN"):
            return "UNSPECIFIED"
        if r == "SELF":
            return "SELF"
        if re.match(r"^DR\b", r):
            return "INTERNAL DOCTOR" if match_master(r) else "EXTERNAL DOCTOR"
        return "COMPANY"

    fields = ["Type", "Date", "CaseNo", "BillNo", "Name", "DrRaw", "DocList", "RefBy", "RefSource",
              "Total", "Discount", "Net"]
    allx = pd.concat([opd.reindex(columns=fields), ipd.reindex(columns=fields)], ignore_index=True)
    allx["DocList"] = allx["DocList"].map(lambda x: x if isinstance(x, list) else [])
    allx["Category"] = allx["RefBy"].map(categorise)
    allx["RefBy"] = allx["RefBy"].fillna("").str.upper().str.replace(r"^DR\s*\.?\s*", "DR. ", regex=True)

    if share_mode == "first":
        allx["DocList"] = allx["DocList"].map(lambda l: l[:1])
    elif share_mode == "split":
        n = allx["DocList"].map(len).clip(lower=1)
        for c in ("Total", "Discount", "Net"):
            allx[c] = allx[c] / n

    allx["Doctor"] = allx["DocList"].map(lambda l: l if l else [None])
    allx = allx.explode("Doctor").reset_index(drop=True)
    return opd, ipd, allx


def flat(p):
    p = p.copy()
    p.columns = [f"{t} - {c}" for t, c in p.columns]
    p["TOTAL"] = p.sum(axis=1)
    p.loc["TOTAL"] = p.sum()
    return p.reset_index().rename(columns={"index": "Doctor"})


def add_total(df, label_col, sum_cols, label="GRAND TOTAL"):
    row = {c: "" for c in df.columns}
    row[label_col] = label
    for c in sum_cols:
        row[c] = df[c].sum()
    return pd.concat([df, pd.DataFrame([row])], ignore_index=True)


# ---------------------------------------------------------------- filter panel constants
INC, EXC = "Include", "Exclude"
LIVE_SHEET = "Live Summary"
LISTS_SHEET = "Lists"
CAT_LABELS = {"SELF": "Self", "COMPANY": "Company", "EXTERNAL DOCTOR": "External Doctor",
              "INTERNAL DOCTOR": "Internal Doctor", "UNSPECIFIED": "Unspecified"}
# panel geometry (same column indexes work for master & doctor sheets)
P_REF_L, P_REF_V = (1, 3), 4          # referral labels in A:C, dropdowns in D
P_TYP_L, P_TYP_V = 5, 6               # type labels in E, dropdowns in F
P_EXT_L, P_EXT_V = 7, 8               # date / doctor labels in G, inputs in H
PANEL_TOP = 4                         # row with section headings
STATUS_ROW = 10
H = 11                                # table header row

GREEN_F = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
RED_F = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
INPUT_F = PatternFill("solid", fgColor="FFFBEB")
MIRROR_F = PatternFill("solid", fgColor="F1F5F9")
box = Border(left=Side(style="thin", color="94A3B8"), right=Side(style="thin", color="94A3B8"),
             top=Side(style="thin", color="94A3B8"), bottom=Side(style="thin", color="94A3B8"))


def _style(c, size=10, bold=False, color="1E293B", italic=False, h="left", fill=None, indent=0, wrap=False):
    c.font = Font(name="Arial", size=size, bold=bold, color=color, italic=italic)
    c.alignment = Alignment(horizontal=h, vertical="center", indent=indent, wrap_text=wrap)
    if fill:
        c.fill = fill


def write_lists_sheet(wb, doctors):
    ws = wb.create_sheet(LISTS_SHEET)
    ws["A1"], ws["B1"] = "IncludeExclude", "Doctors"
    ws["A2"], ws["A3"] = INC, EXC
    for i, d in enumerate(["ALL"] + list(doctors), start=2):
        ws.cell(row=i, column=2, value=d)
    ws.sheet_state = "hidden"
    return f"='{LISTS_SHEET}'!$B$2:$B${len(doctors) + 2}"


# ---------------------------------------------------------------- register sheets
def write_register(wb, sheet_name, heading, g, with_doctor, defaults, master_ctrl=None, doctor_list_ref=None):
    """master_ctrl=None -> this IS the master sheet (editable dropdowns). Otherwise filters mirror the master."""
    is_master = master_ctrl is None
    ws = wb.create_sheet(sheet_name[:31])
    ws.sheet_view.showGridLines = False
    g = g.sort_values((["Doctor"] if with_doctor else []) + ["Date", "Type"]).reset_index(drop=True)
    d0, d1 = g.Date.min(), g.Date.max()
    period = f"Data available from {d0:%d/%m/%Y} to {d1:%d/%m/%Y}" if pd.notna(d0) else ""
    kinds = " & ".join(sorted(g.Type.unique()))
    heads = ["Sr.", "Date", "Type"] + (["Doctor"] if with_doctor else []) + \
            ["Case No", "Bill No", "Patient", "Referred By", "Category", "Total (₹)", "Discount (₹)", "Net (₹)"]
    nc, n = len(heads), len(g)
    first, last = H + 1, H + n
    c0 = nc + 3
    rc = {k: c0 + i for i, k in enumerate(RAW)}
    L = {k: CL(v) for k, v in rc.items()}
    s0 = c0 + len(RAW) + 1
    NAMES = ALL_CATEGORIES + TYPES
    st = {nm: CL(s0 + i) for i, nm in enumerate(NAMES)}
    cT, tT = CL(s0 + 7), CL(s0 + 8)
    xT, sT, sD, sN = CL(s0 + 9), CL(s0 + 10), CL(s0 + 11), CL(s0 + 12)

    for col in range(1, nc + 1):
        ws.column_dimensions[CL(col)].width = WIDTHS[heads[col - 1]]

    # ---- title block
    for r, (txt, size, bold, ital, color) in enumerate([
            ("AMRIT MULTISPECIALITY HOSPITAL", 14, True, False, NAVY),
            (f"{heading} - {kinds} REGISTER", 11, True, False, "1E293B"),
            (period, 10, False, True, "64748B")], start=1):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=nc)
        _style(ws.cell(row=r, column=1, value=txt), size, bold, color, ital, h="center")

    # ---- filter panel
    top = PANEL_TOP
    ctrl, local = {}, {}

    def section(col_a, col_b, text):
        if col_b > col_a:
            ws.merge_cells(start_row=top, start_column=col_a, end_row=top, end_column=col_b)
        _style(ws.cell(row=top, column=col_a, value=text), 9, True, "FFFFFF",
               fill=PatternFill("solid", fgColor="334155"), indent=1)

    section(P_REF_L[0], P_REF_V, "REFERRAL SOURCE")
    section(P_TYP_L, P_TYP_V, "VISIT TYPE")
    section(P_EXT_L, P_EXT_V, "DATE RANGE" + (" & DOCTOR" if is_master else ""))

    incl_dv = DataValidation(type="list", formula1=f'"{INC},{EXC}"', allow_blank=False)
    incl_dv.error, incl_dv.errorTitle = "Pick Include or Exclude from the list.", "Invalid choice"
    incl_dv.prompt, incl_dv.promptTitle = "Choose Include or Exclude from the ▼ list", "Filter"
    date_dv = DataValidation(type="date", operator="between", formula1="DATE(2000,1,1)",
                             formula2="DATE(2100,12,31)", allow_blank=True)
    date_dv.error, date_dv.errorTitle = "Enter a date like 01/11/2026, or leave blank.", "Invalid date"
    date_dv.prompt, date_dv.promptTitle = "Type a date (dd/mm/yyyy). Leave blank for no limit.", "Date"
    if is_master:
        for dv in (incl_dv, date_dv):
            ws.add_data_validation(dv)

    def control(key, label, row, lab_cols, val_col, default, kind):
        la, lb = (lab_cols, lab_cols) if isinstance(lab_cols, int) else lab_cols
        if lb > la:
            ws.merge_cells(start_row=row, start_column=la, end_row=row, end_column=lb)
        _style(ws.cell(row=row, column=la, value=label), 10, True, "334155", indent=1)
        for cc in range(la, lb + 1):
            ws.cell(row=row, column=cc).border = Border(bottom=Side(style="hair", color="CBD5E1"))
        cell = ws.cell(row=row, column=val_col)
        addr = f"${CL(val_col)}${row}"
        if is_master:
            cell.value = default
            _style(cell, 10, True, h="center", fill=INPUT_F)
            ctrl[key] = f"'{MASTER_SHEET_NAME}'!{addr}"
            if kind == "incl":
                incl_dv.add(cell)
            elif kind == "date":
                date_dv.add(cell)
            if kind == "doc":
                dv = DataValidation(type="list", formula1=doctor_list_ref, allow_blank=False)
                dv.prompt, dv.promptTitle = "Pick ALL or one doctor from the ▼ list", "Doctor"
                ws.add_data_validation(dv)
                dv.add(cell)
        else:
            src_ref = master_ctrl[key]
            cell.value = f'=IF({src_ref}="","",{src_ref})'
            _style(cell, 10, True, "475569", h="center", fill=MIRROR_F)
        cell.border = box
        if kind == "date":
            cell.number_format = "dd/mm/yyyy"
        if kind == "incl":
            ws.conditional_formatting.add(f"{CL(val_col)}{row}", FormulaRule(
                formula=[f'{addr}="{INC}"'], fill=GREEN_F, font=Font(color="065F46", bold=True)))
            ws.conditional_formatting.add(f"{CL(val_col)}{row}", FormulaRule(
                formula=[f'{addr}="{EXC}"'], fill=RED_F, font=Font(color="991B1B", bold=True)))
        local[key] = addr

    for i, cat in enumerate(ALL_CATEGORIES):
        control(cat, CAT_LABELS[cat], top + 1 + i, P_REF_L, P_REF_V,
                INC if cat in defaults["cats"] else EXC, "incl")
    for i, ty in enumerate(TYPES):
        control(ty, ty, top + 1 + i, P_TYP_L, P_TYP_V, INC if ty in defaults["types"] else EXC, "incl")
    control("FROM", "From", top + 1, P_EXT_L, P_EXT_V, defaults.get("from"), "date")
    control("TO", "To", top + 2, P_EXT_L, P_EXT_V, defaults.get("to"), "date")
    if is_master:
        control("DOC", "Doctor", top + 4, P_EXT_L, P_EXT_V, "ALL", "doc")

    # help box on the right
    na, nb = P_EXT_V + 1, nc
    ws.merge_cells(start_row=top, start_column=na, end_row=top + 5, end_column=nb)
    hc = ws.cell(row=top, column=na)
    if is_master:
        hc.value = ("HOW TO USE\n"
                    "• Click a yellow box and pick Include or Exclude from the ▼ list.\n"
                    "• Dates: type dd/mm/yyyy, or leave blank for no limit.\n"
                    "• Doctor: ALL, or one doctor (this sheet only).\n"
                    "• Every doctor sheet and the Live Summary follow these settings.")
    else:
        hc.value = ("Filters are read-only here.\n"
                    f"They are set on the '{MASTER_SHEET_NAME}' sheet.\n\n► Click here to change them")
        hc.hyperlink = f"#'{MASTER_SHEET_NAME}'!{CL(P_REF_V)}{top + 1}"
    _style(hc, 9, False, "475569", h="left", fill=PatternFill("solid", fgColor="F8FAFC"), indent=1, wrap=True)
    hc.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
    for r in range(top, top + 6):
        ws.row_dimensions[r].height = 20
    ws.row_dimensions[top + 5].height = 22

    # ---- hidden filter state (1/0) for the row formulas
    for i, nm in enumerate(NAMES):
        ws.cell(row=3, column=s0 + i, value=nm)
        ws.cell(row=4, column=s0 + i, value=f'=IF({local[nm]}="{INC}",1,0)')
    cat_names = f"${st[ALL_CATEGORIES[0]]}$3:${st[ALL_CATEGORIES[-1]]}$3"
    cat_state = f"${st[ALL_CATEGORIES[0]]}$4:${st[ALL_CATEGORIES[-1]]}$4"
    typ_names = f"${st[TYPES[0]]}$3:${st[TYPES[-1]]}$3"
    typ_state = f"${st[TYPES[0]]}$4:${st[TYPES[-1]]}$4"
    catp = "&".join(f'IF(${st[c]}$4=1,", {CAT_LABELS[c]}","")' for c in ALL_CATEGORIES)
    typp = "&".join(f'IF(${st[t]}$4=1,", {t}","")' for t in TYPES)
    ws[f"{cT}4"] = f"=MID({catp},3,200)"
    ws[f"{tT}4"] = f"=MID({typp},3,200)"

    def rng(k):
        return f"${L[k]}${first}:${L[k]}${last}"

    ws[f"{xT}4"] = f"=SUM({rng('Incl')})"
    ws[f"{sT}4"] = f"=SUMPRODUCT({rng('Incl')},{rng('Total')})"
    ws[f"{sD}4"] = f"=SUMPRODUCT({rng('Incl')},{rng('Discount')})"
    ws[f"{sN}4"] = f"=SUMPRODUCT({rng('Incl')},{rng('Net')})"

    # ---- status bar
    F, TO = local["FROM"], local["TO"]
    dates = (f'IF({F}="","start",TEXT({F},"dd/mm/yyyy"))&" to "&IF({TO}="","end",TEXT({TO},"dd/mm/yyyy"))')
    docp = f'&"   |   Doctor: "&{local["DOC"]}' if is_master else ""
    f = (f'="SHOWING "&${xT}$4&" of {n} rows   |   Referral: "&IF(${cT}$4="","none",${cT}$4)'
         f'&"   |   Type: "&IF(${tT}$4="","none",${tT}$4)&"   |   Dates: "&{dates}{docp}'
         f'&"   |   Net ₹"&TEXT(${sN}$4,"#,##0.00")')
    ws.merge_cells(start_row=STATUS_ROW, start_column=1, end_row=STATUS_ROW, end_column=nc)
    c = ws.cell(row=STATUS_ROW, column=1, value=f)
    _style(c, 10, True, "92400E", h="center", fill=PatternFill("solid", fgColor="FEF3C7"))
    ws.row_dimensions[STATUS_ROW].height = 24

    # ---- table header
    for j, h in enumerate(heads, 1):
        c = ws.cell(row=H, column=j, value=h)
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[H].height = 28

    # ---- hidden raw data + include logic
    for k, v in rc.items():
        ws.cell(row=H, column=v, value=k)
    ws[f"{L['Cum']}{H}"] = 0
    catc, typc, dtc, docc = L["Category"], L["Type"], L["Date"], L["Doctor"]
    for i, r in g.iterrows():
        row = first + i
        vals = {"Date": r.Date.to_pydatetime() if pd.notna(r.Date) else None, "Type": r.Type, "Doctor": r.Doctor,
                "CaseNo": r.CaseNo, "BillNo": r.BillNo, "Name": r.Name, "RefBy": r.RefBy, "Category": r.Category,
                "Total": r.Total, "Discount": r.Discount, "Net": r.Net}
        for k, v in vals.items():
            ws.cell(row=row, column=rc[k], value=v)
        conds = [f"INDEX({cat_state},MATCH({catc}{row},{cat_names},0))=1",
                 f"INDEX({typ_state},MATCH({typc}{row},{typ_names},0))=1",
                 f'OR({F}="",{dtc}{row}>={F})',
                 f'OR({TO}="",{dtc}{row}<={TO})']
        if is_master:
            conds.append(f'OR({local["DOC"]}="ALL",{docc}{row}={local["DOC"]})')
        ws[f"{L['Incl']}{row}"] = f"=IFERROR(IF(AND({','.join(conds)}),1,0),0)"
        ws[f"{L['Cum']}{row}"] = f"={L['Cum']}{row-1}+{L['Incl']}{row}"
        ws[f"{L['Src']}{row}"] = (f'=IF(ROW()-{H}>${xT}$4,"",MATCH(ROW()-{H}-1,${L["Cum"]}${H}:${L["Cum"]}${last},1))')

    # ---- visible (filtered) table
    src = L["Src"]
    for i in range(n):
        row = first + i
        for j, h in enumerate(heads, 1):
            if h == "Sr.":
                fm = f'=IF(${src}{row}="","",ROW()-{H})'
            elif h == "Patient" and i == 0:
                fm = (f'=IF(${src}{row}="","No rows match the selected filters",'
                      f'INDEX({rng(D2R[h])},${src}{row})&"")')
            else:
                core = f"INDEX({rng(D2R[h])},${src}{row})"
                fm = f'=IF(${src}{row}="","",{core}&"")' if h in TEXT_COLS else f'=IF(${src}{row}="","",{core})'
            c = ws.cell(row=row, column=j, value=fm)
            c.font = Font(name="Arial", size=10)
            if h == "Date":
                c.number_format = "dd/mm/yyyy"
                c.alignment = Alignment(horizontal="center")
            if h.endswith("(₹)"):
                c.number_format = INR
            if h == "Net (₹)":
                c.font = Font(name="Arial", size=10, bold=True, color="047857")
    area = f"A{first}:{CL(nc)}{last}"
    ws.conditional_formatting.add(area, FormulaRule(
        formula=[f'AND(${src}{first}<>"",MOD(ROW(),2)=0)'],
        fill=PatternFill(start_color=ZEBRA, end_color=ZEBRA, fill_type="solid"), border=Border(bottom=thin)))
    ws.conditional_formatting.add(area, FormulaRule(formula=[f'${src}{first}<>""'], border=Border(bottom=thin)))

    gt = last + 1
    ws.merge_cells(start_row=gt, start_column=1, end_row=gt, end_column=nc - 3)
    c = ws.cell(row=gt, column=1, value=f'="GRAND TOTAL ("&${xT}$4&" rows shown)"')
    for j in range(1, nc + 1):
        cell = ws.cell(row=gt, column=j)
        cell.font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="right", vertical="center")
    for j in range(nc - 2, nc + 1):
        col = CL(j)
        cell = ws.cell(row=gt, column=j, value=f"=SUM({col}{first}:{col}{last})")
        cell.number_format = INR
        cell.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[gt].height = 24

    for col in range(c0, s0 + 13):
        ws.column_dimensions[CL(col)].hidden = True
    ws.freeze_panes = ws.cell(row=first, column=1)
    stats_cells = {"count": f"${xT}$4", "total": f"${sT}$4", "disc": f"${sD}$4", "net": f"${sN}$4"}
    return ws.title, ctrl, stats_cells


def write_live_summary(wb, master, doc_sheets):
    """Per-doctor totals that recalculate whenever the master filters change."""
    ws = wb.create_sheet(LIVE_SHEET)
    ws.sheet_view.showGridLines = False
    heads = ["Doctor", "Designation", "Rows", "Total (₹)", "Discount (₹)", "Net (₹)", "% of Net"]
    widths = [30, 22, 10, 18, 18, 18, 11]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[CL(j)].width = w
    ws.merge_cells("A1:G1")
    _style(ws.cell(row=1, column=1, value="AMRIT MULTISPECIALITY HOSPITAL - LIVE DOCTOR SUMMARY"),
           14, True, NAVY, h="center")
    ws.merge_cells("A2:G2")
    c = ws.cell(row=2, column=1, value=f"=\"Filters from '{MASTER_SHEET_NAME}':  \"&"
                                       f"SUBSTITUTE('{MASTER_SHEET_NAME}'!A{STATUS_ROW},\"   |   Doctor: \",\"   |   (doctor filter ignored here) \")")
    _style(c, 9, True, "92400E", h="center", fill=PatternFill("solid", fgColor="FEF3C7"), wrap=True)
    ws.row_dimensions[2].height = 32
    hr = 4
    for j, h in enumerate(heads, 1):
        c = ws.cell(row=hr, column=j, value=h)
        _style(c, 10, True, "FFFFFF", h="center", fill=PatternFill("solid", fgColor=NAVY))
    rows = list(master[["Doctor", "Designation"]].itertuples(index=False))
    last = hr + len(rows)
    for i, (doc, des) in enumerate(rows, start=hr + 1):
        ws.cell(row=i, column=1, value=doc)
        ws.cell(row=i, column=2, value=des)
        sh = doc_sheets.get(doc)
        for j, key in enumerate(["count", "total", "disc", "net"], start=3):
            ws.cell(row=i, column=j, value=f"='{sh[0]}'!{sh[1][key]}" if sh else 0)
        ws.cell(row=i, column=7, value=f"=IF($F${last + 1}=0,0,F{i}/$F${last + 1})")
        for j in range(1, 8):
            cell = ws.cell(row=i, column=j)
            cell.font = Font(name="Arial", size=10, bold=(j == 6), color="047857" if j == 6 else "1E293B")
            cell.border = Border(bottom=thin)
            if 4 <= j <= 6:
                cell.number_format = INR
            if j == 7:
                cell.number_format = "0.0%"
            if (i - hr) % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=ZEBRA)
    t = last + 1
    ws.cell(row=t, column=1, value="TOTAL")
    for j, col in enumerate("CDEF", start=3):
        ws.cell(row=t, column=j, value=f"=SUM({col}{hr + 1}:{col}{last})")
    ws.cell(row=t, column=7, value=f"=IF(F{t}=0,0,1)")
    for j in range(1, 8):
        cell = ws.cell(row=t, column=j)
        _style(cell, 11, True, "FFFFFF", h="right" if j > 1 else "left", fill=PatternFill("solid", fgColor=NAVY))
        if 4 <= j <= 6:
            cell.number_format = INR
        if j == 7:
            cell.number_format = "0.0%"
    ws.freeze_panes = f"A{hr + 1}"
    return ws.title


# ---------------------------------------------------------------- public entry point
def build_insights(opd_file, ipd_file, bs_file, default_categories=("EXTERNAL DOCTOR",),
                   date_from=None, date_to=None, master_raw=MASTER_RAW, fuzzy=0.85, share_mode="full",
                   default_types=("OPD", "IPD")):
    """share_mode: 'full' | 'split' | 'first'. Returns (xlsx_bytes, stats_dict).

    default_categories / default_types: which options start as 'Include' (the rest start as 'Exclude').
    date_from / date_to: pre-fill the From/To boxes; all data is still kept in the file so users can widen them.
    """
    master = parse_master(master_raw)
    opd, ipd, allx = prepare(opd_file, ipd_file, bs_file, master, fuzzy, share_mode)

    mx = allx[allx.Doctor.notna()].copy()
    if mx.empty:
        raise ValueError("No rows for the master-list doctors.")
    d_from = pd.to_datetime(date_from).to_pydatetime() if date_from else None
    d_to = pd.to_datetime(date_to).to_pydatetime() if date_to else None
    in_range = mx.copy()
    if d_from:
        in_range = in_range[in_range.Date >= d_from]
    if d_to:
        in_range = in_range[in_range.Date <= d_to]
    if in_range.empty:
        raise ValueError("No rows for the master-list doctors in the chosen range.")

    agg = dict(Cases=("BillNo", "count"), Total=("Total", "sum"), Discount=("Discount", "sum"), Net=("Net", "sum"))
    money = ["Cases", "Total", "Discount", "Net"]
    sm = in_range  # static summary uses the chosen date range
    doctor_summary = sm.groupby(["Doctor", "Type", "Category"]).agg(**agg).reset_index()
    pivot_net = (sm.pivot_table(index="Doctor", columns=["Type", "Category"], values="Net", aggfunc="sum",
                                fill_value=0).reindex(master.Doctor).fillna(0))
    pivot_cases = (sm.pivot_table(index="Doctor", columns=["Type", "Category"], values="BillNo", aggfunc="count",
                                  fill_value=0).reindex(master.Doctor).fillna(0).astype(int))
    overall = sm.groupby("Doctor").agg(**agg).reset_index()
    overall = master.drop(columns="key").merge(overall, on="Doctor", how="left").fillna(0)
    referrers = (sm[sm.Category.isin(["COMPANY", "EXTERNAL DOCTOR"])]
                 .groupby(["Doctor", "Category", "RefBy"]).agg(**agg).reset_index()
                 .sort_values(["Doctor", "Net"], ascending=[True, False]))

    overall = add_total(overall, "Doctor", money)
    doctor_summary = add_total(doctor_summary, "Doctor", money)
    referrers = add_total(referrers, "Doctor", money)

    non_master_opd = opd[opd.DocList.map(len) == 0].groupby("DrRaw").size().rename("OPD rows").reset_index()
    ipd_unmatched = ipd[ipd.DocSource == "NOT FOUND"][["Date", "IPDNo", "CaseNo", "BillNo", "Name", "Net"]]
    ipd_non_master = ipd[(ipd.DocSource == "BStatus") & (ipd.DocList.map(len) == 0)][
        ["BillNo", "IPDNo", "Name", "DrRaw", "Net"]]
    ipd_unmatched_t = add_total(ipd_unmatched, "Name", ["Net"])
    ipd_non_master_t = add_total(ipd_non_master, "Name", ["Net"])
    non_master_opd_t = add_total(non_master_opd, "DrRaw", ["OPD rows"])

    tag = "  [static: all categories & types, NOT affected by the filters]"
    blocks = [
        ("OVERALL BY DOCTOR" + tag, overall),
        ("NET REVENUE (Rs) - TYPE x REFERRAL CATEGORY" + tag, flat(pivot_net)),
        ("CASES - TYPE x REFERRAL CATEGORY" + tag, flat(pivot_cases)),
        ("DOCTOR x TYPE x CATEGORY (DETAIL)" + tag, doctor_summary),
        ("COMPANIES / EXTERNAL DOCTORS REFERRING TO EACH DOCTOR" + tag, referrers),
    ]
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        row, pos = 0, []
        for title, df in blocks:
            df.to_excel(xw, sheet_name="Summary", index=False, startrow=row + 1)
            pos.append((row + 1, title, len(df), len(df.columns)))
            row += len(df) + 4
        ipd_unmatched_t.to_excel(xw, sheet_name=REVIEW_SHEETS[0], index=False)
        ipd_non_master_t.to_excel(xw, sheet_name=REVIEW_SHEETS[1], index=False)
        non_master_opd_t.to_excel(xw, sheet_name=REVIEW_SHEETS[2], index=False)

        navy = PatternFill("solid", fgColor=NAVY)
        for ws in xw.book.worksheets:
            for i, col in enumerate(ws.iter_cols(min_row=2, max_row=300), start=1):
                w = max((len(str(c.value)) for c in col if c.value is not None), default=8)
                ws.column_dimensions[CL(i)].width = min(40, max(10, w + 2))
            if ws.title != "Summary":
                ws.freeze_panes = "A2"
                for c in ws[1]:
                    c.font = Font(bold=True, color="FFFFFF")
                    c.fill = navy
                for c in ws[ws.max_row]:
                    c.font = Font(bold=True)
                    c.fill = PatternFill("solid", fgColor="E2E8F0")

        ws = xw.book["Summary"]
        ws.sheet_view.showGridLines = False
        for hdr, title, n, ncols in pos:
            ws.cell(row=hdr, column=1, value=title).font = Font(bold=True, size=12, color=NAVY)
            for c in range(1, ncols + 1):
                cell = ws.cell(row=hdr + 1, column=c)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = navy
                cell.alignment = Alignment(horizontal="center", wrap_text=True)
                tot = ws.cell(row=hdr + 1 + n, column=c)
                tot.font = Font(bold=True)
                tot.fill = PatternFill("solid", fgColor="E2E8F0")

        defaults = {"cats": {c.upper() for c in default_categories},
                    "types": {t.upper() for t in default_types},
                    "from": d_from, "to": d_to}
        doctors_with_rows = [d for d in master.Doctor if (mx.Doctor == d).any()]
        doc_list_ref = write_lists_sheet(xw.book, doctors_with_rows)
        master_title, ctrl, _ = write_register(xw.book, MASTER_SHEET_NAME, "ALL DOCTORS", mx, True, defaults,
                                               doctor_list_ref=doc_list_ref)
        doc_titles, doc_sheets = [], {}
        for d in doctors_with_rows:
            t, _, cells = write_register(xw.book, d.replace(".", "").strip(), d, mx[mx.Doctor == d], False,
                                         defaults, master_ctrl=ctrl)
            doc_titles.append(t)
            doc_sheets[d] = (t, cells)
        live_title = write_live_summary(xw.book, master, doc_sheets)

        order = [master_title, live_title] + doc_titles + ["Summary"] + REVIEW_SHEETS + [LISTS_SHEET]
        xw.book._sheets = [xw.book[n] for n in order]
        xw.book.active = 0
        for ws in xw.book.worksheets:
            ws.sheet_view.tabSelected = ws.title == master_title
        xw.book.calculation.fullCalcOnLoad = True

    stats = {
        "rows": len(in_range), "doctors": len(doc_titles),
        "from": in_range.Date.min(), "to": in_range.Date.max(),
        "ipd_unmatched": ipd_unmatched, "ipd_non_master": ipd_non_master, "opd_non_master": non_master_opd,
    }
    return buf.getvalue(), stats
