"""Doctor Insights engine: OPD + IPD + BStatus -> per-doctor Excel workbook (master-controlled tick-box filters)."""
import difflib
import re
from io import BytesIO

import numpy as np
import pandas as pd
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL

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


# ---------------------------------------------------------------- register sheets
def write_register(wb, sheet_name, heading, g, with_doctor, default_cats, master_ctrl=None):
    """master_ctrl=None -> this IS the master sheet (real tick cells). Otherwise filters follow master_ctrl."""
    is_master = master_ctrl is None
    ws = wb.create_sheet(sheet_name[:31])
    ws.sheet_view.showGridLines = False
    g = g.sort_values((["Doctor"] if with_doctor else []) + ["Date", "Type"]).reset_index(drop=True)
    d0, d1 = g.Date.min(), g.Date.max()
    period = f"From : {d0:%d/%m/%Y} to {d1:%d/%m/%Y}" if pd.notna(d0) else ""
    kinds = " & ".join(sorted(g.Type.unique()))
    heads = ["Sr.", "Date", "Type"] + (["Doctor"] if with_doctor else []) + \
            ["Case No", "Bill No", "Patient", "Referred By", "Category", "Total (₹)", "Discount (₹)", "Net (₹)"]
    nc, n = len(heads), len(g)
    H = 7
    first, last = H + 1, H + n
    c0 = nc + 3
    rc = {k: c0 + i for i, k in enumerate(RAW)}
    L = {k: CL(v) for k, v in rc.items()}
    s0 = c0 + len(RAW) + 1
    NAMES = ALL_CATEGORIES + TYPES
    st = {nm: CL(s0 + i) for i, nm in enumerate(NAMES)}
    cT, tT = CL(s0 + 7), CL(s0 + 8)
    xT, sT, sD, sN = CL(s0 + 9), CL(s0 + 10), CL(s0 + 11), CL(s0 + 12)

    for r, (txt, size, bold, ital, color) in enumerate([
            ("AMRIT MULTISPECIALITY HOSPITAL", 14, True, False, NAVY),
            (f"{heading} - {kinds} REGISTER", 11, True, False, "1E293B"),
            (period, 10, False, True, "64748B")], start=1):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=nc)
        c = ws.cell(row=r, column=1, value=txt)
        c.font = Font(name="Arial", size=size, bold=bold, italic=ital, color=color)
        c.alignment = Alignment(horizontal="center", vertical="center")

    groups = [list(a) for a in np.array_split(np.arange(1, nc + 1), 5)]
    ctrl = {}
    green = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    grey = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")

    def tick(row, grp, name, on):
        a, b = int(grp[0]), int(grp[-1])
        state = f"${st[name]}$4"
        if is_master:
            box = ws.cell(row=row, column=a, value=bool(on))
            box.font = Font(name="Arial", size=12, bold=True)
            box.alignment = Alignment(horizontal="center", vertical="center")
            ctrl[name] = f"'{MASTER_SHEET_NAME}'!${CL(a)}${row}"
            ref = f"${CL(a)}${row}"
            label_val = name
        else:
            ref = master_ctrl[name]
            ws.cell(row=row, column=a).fill = PatternFill("solid", fgColor="F8FAFC")
            ws.cell(row=row, column=a, value=f'=IF({ref},"{ON}","{OFF}")').alignment = \
                Alignment(horizontal="center", vertical="center")
            label_val = name
        la = a + 1 if b > a else a
        if b > la:
            ws.merge_cells(start_row=row, start_column=la, end_row=row, end_column=b)
        lc = ws.cell(row=row, column=la, value=label_val)
        lc.font = Font(name="Arial", size=10, bold=True)
        lc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        rng_cells = f"{CL(a)}{row}:{CL(b)}{row}"
        ws.conditional_formatting.add(rng_cells, FormulaRule(
            formula=[f"{state}=1"], fill=green, font=Font(color="065F46", bold=True)))
        ws.conditional_formatting.add(rng_cells, FormulaRule(
            formula=[f"{state}=0"], fill=grey, font=Font(color="64748B", bold=True)))
        return ref

    refs = {}
    for i, cat in enumerate(ALL_CATEGORIES):
        refs[cat] = tick(4, groups[i], cat, cat in default_cats)
    for i, ty in enumerate(TYPES):
        refs[ty] = tick(5, groups[i], ty, True)
    a, b = int(groups[2][0]), int(groups[4][-1])
    ws.merge_cells(start_row=5, start_column=a, end_row=5, end_column=b)
    note = ("◄ Tick / untick the boxes – every doctor sheet follows these filters" if is_master
            else f"◄ Filters are controlled from the '{MASTER_SHEET_NAME}' sheet")
    c = ws.cell(row=5, column=a, value=note)
    c.font = Font(name="Arial", size=9, italic=True, color="64748B")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 24
    ws.row_dimensions[5].height = 24

    for i, nm in enumerate(NAMES):
        ws.cell(row=3, column=s0 + i, value=nm)
        ws.cell(row=4, column=s0 + i, value=f"=IF({refs[nm]},1,0)")
    cat_names = f"${st[ALL_CATEGORIES[0]]}$3:${st[ALL_CATEGORIES[-1]]}$3"
    cat_state = f"${st[ALL_CATEGORIES[0]]}$4:${st[ALL_CATEGORIES[-1]]}$4"
    typ_names = f"${st[TYPES[0]]}$3:${st[TYPES[-1]]}$3"
    typ_state = f"${st[TYPES[0]]}$4:${st[TYPES[-1]]}$4"
    catp = "&".join(f'IF(${st[c]}$4=1,", {c}","")' for c in ALL_CATEGORIES)
    typp = "&".join(f'IF(${st[t]}$4=1,", {t}","")' for t in TYPES)
    ws[f"{cT}4"] = f"=MID({catp},3,200)"
    ws[f"{tT}4"] = f"=MID({typp},3,200)"

    def rng(k):
        return f"${L[k]}${first}:${L[k]}${last}"

    ws[f"{xT}4"] = f"=SUM({rng('Incl')})"
    ws[f"{sT}4"] = f"=SUMPRODUCT({rng('Incl')},{rng('Total')})"
    ws[f"{sD}4"] = f"=SUMPRODUCT({rng('Incl')},{rng('Discount')})"
    ws[f"{sN}4"] = f"=SUMPRODUCT({rng('Incl')},{rng('Net')})"

    f = (f'="ACTIVE FILTER ►  Referral: "&IF(${cT}$4="","NONE",${cT}$4)&"   |   Type: "&IF(${tT}$4="","NONE",${tT}$4)'
         f'&"   |   "&${xT}$4&" of {n} rows   |   Total ₹"&TEXT(${sT}$4,"#,##0.00")'
         f'&"   Discount ₹"&TEXT(${sD}$4,"#,##0.00")&"   Net ₹"&TEXT(${sN}$4,"#,##0.00")')
    ws.merge_cells(start_row=6, start_column=1, end_row=6, end_column=nc)
    c = ws.cell(row=6, column=1, value=f)
    c.font = Font(name="Arial", size=10, bold=True, color="92400E")
    c.fill = PatternFill("solid", fgColor="FEF3C7")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[6].height = 24

    for j, h in enumerate(heads, 1):
        c = ws.cell(row=H, column=j, value=h)
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[CL(j)].width = WIDTHS[h]
    ws.row_dimensions[H].height = 28

    for k, v in rc.items():
        ws.cell(row=H, column=v, value=k)
    ws[f"{L['Cum']}{H}"] = 0
    catc, typc = L["Category"], L["Type"]
    for i, r in g.iterrows():
        row = first + i
        vals = {"Date": r.Date.to_pydatetime() if pd.notna(r.Date) else None, "Type": r.Type, "Doctor": r.Doctor,
                "CaseNo": r.CaseNo, "BillNo": r.BillNo, "Name": r.Name, "RefBy": r.RefBy, "Category": r.Category,
                "Total": r.Total, "Discount": r.Discount, "Net": r.Net}
        for k, v in vals.items():
            ws.cell(row=row, column=rc[k], value=v)
        ws[f"{L['Incl']}{row}"] = (f'=IFERROR(IF(AND(INDEX({cat_state},MATCH({catc}{row},{cat_names},0))=1,'
                                   f'INDEX({typ_state},MATCH({typc}{row},{typ_names},0))=1),1,0),0)')
        ws[f"{L['Cum']}{row}"] = f"={L['Cum']}{row-1}+{L['Incl']}{row}"
        ws[f"{L['Src']}{row}"] = (f'=IF(ROW()-{H}>${xT}$4,"",MATCH(ROW()-{H}-1,${L["Cum"]}${H}:${L["Cum"]}${last},1))')

    src = L["Src"]
    for i in range(n):
        row = first + i
        for j, h in enumerate(heads, 1):
            if h == "Sr.":
                fm = f'=IF(${src}{row}="","",ROW()-{H})'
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
    c = ws.cell(row=gt, column=1, value="GRAND TOTAL (filtered rows)")
    c.alignment = Alignment(horizontal="right", vertical="center")
    for j in range(1, nc + 1):
        cell = ws.cell(row=gt, column=j)
        cell.font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=NAVY)
    for j in range(nc - 2, nc + 1):
        col = CL(j)
        cell = ws.cell(row=gt, column=j, value=f"=SUM({col}{first}:{col}{last})")
        cell.number_format = INR
        cell.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[gt].height = 24

    for col in range(c0, s0 + 13):
        ws.column_dimensions[CL(col)].hidden = True
    ws.freeze_panes = ws.cell(row=first, column=1)
    return ws.title, ctrl


# ---------------------------------------------------------------- public entry point
def build_insights(opd_file, ipd_file, bs_file, default_categories=("EXTERNAL DOCTOR",),
                   date_from=None, date_to=None, master_raw=MASTER_RAW, fuzzy=0.85, share_mode="full"):
    """share_mode: 'full' | 'split' | 'first'. Returns (xlsx_bytes, stats_dict)."""
    master = parse_master(master_raw)
    opd, ipd, allx = prepare(opd_file, ipd_file, bs_file, master, fuzzy, share_mode)

    mx = allx[allx.Doctor.notna()].copy()
    if date_from:
        mx = mx[mx.Date >= pd.to_datetime(date_from)]
    if date_to:
        mx = mx[mx.Date <= pd.to_datetime(date_to)]
    if mx.empty:
        raise ValueError("No rows for the master-list doctors in the chosen range.")

    agg = dict(Cases=("BillNo", "count"), Total=("Total", "sum"), Discount=("Discount", "sum"), Net=("Net", "sum"))
    money = ["Cases", "Total", "Discount", "Net"]
    doctor_summary = mx.groupby(["Doctor", "Type", "Category"]).agg(**agg).reset_index()
    pivot_net = (mx.pivot_table(index="Doctor", columns=["Type", "Category"], values="Net", aggfunc="sum",
                                fill_value=0).reindex(master.Doctor).fillna(0))
    pivot_cases = (mx.pivot_table(index="Doctor", columns=["Type", "Category"], values="BillNo", aggfunc="count",
                                  fill_value=0).reindex(master.Doctor).fillna(0).astype(int))
    overall = mx.groupby("Doctor").agg(**agg).reset_index()
    overall = master.drop(columns="key").merge(overall, on="Doctor", how="left").fillna(0)
    referrers = (mx[mx.Category.isin(["COMPANY", "EXTERNAL DOCTOR"])]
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

    blocks = [
        ("OVERALL BY DOCTOR", overall),
        ("NET REVENUE (Rs) - TYPE x REFERRAL CATEGORY", flat(pivot_net)),
        ("CASES - TYPE x REFERRAL CATEGORY", flat(pivot_cases)),
        ("DOCTOR x TYPE x CATEGORY (DETAIL)", doctor_summary),
        ("COMPANIES / EXTERNAL DOCTORS REFERRING TO EACH DOCTOR", referrers),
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
            for i, col in enumerate(ws.iter_cols(min_row=1, max_row=300), start=1):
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

        default_cats = list(default_categories)
        master_title, ctrl = write_register(xw.book, MASTER_SHEET_NAME, "ALL DOCTORS", mx, True, default_cats)
        doc_titles = []
        for d in master.Doctor:
            g = mx[mx.Doctor == d]
            if len(g):
                t, _ = write_register(xw.book, d.replace(".", "").strip(), d, g, False, default_cats,
                                      master_ctrl=ctrl)
                doc_titles.append(t)

        order = [master_title] + doc_titles + ["Summary"] + REVIEW_SHEETS
        xw.book._sheets = [xw.book[n] for n in order]
        xw.book.active = 0
        xw.book.calculation.fullCalcOnLoad = True

    stats = {
        "rows": len(mx), "doctors": len(doc_titles),
        "from": mx.Date.min(), "to": mx.Date.max(),
        "ipd_unmatched": ipd_unmatched, "ipd_non_master": ipd_non_master, "opd_non_master": non_master_opd,
    }
    return buf.getvalue(), stats
