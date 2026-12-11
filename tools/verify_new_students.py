#!/usr/bin/env python3
"""
Independent check of the "new students" workbook (shares no code with the JS tool).

usage: python3 tools/verify_new_students.py ORIGINAL_NIF.xlsx NEW_STUDENTS.xlsx SHEET "PROGRAM" SOURCE_DIR SEMS
  SEMS like "1,2" or "1,1 (RPL)"

Checks:
 1. The file has exactly one sheet, named SHEET.
 2. Header rows are identical to the NIF sheet (values + font/fill/border/number format/alignment),
    with the same column widths, header merged cells and frozen panes.
 3. The rows are exactly the students who have Learner/Marks data for a selected sem but no row for
    PROGRAM + that sem in SHEET, and no such row in any other sheet either (worked out here from scratch).
 4. Every cell of every new row holds the expected value: Academic Session empty, identity columns from the
    student's own NIF row (or the Learner file if they are not in the NIF), personal details NIF-first then
    Learner, marks recomputed from the Marks file, nothing in the sem-specific exam columns.
 5. New cells carry the most common style of their column among PROGRAM's rows in the NIF sheet.
Exit code 0 = all good.
"""
import sys, os, re, glob, datetime, collections
import openpyxl

orig_p, new_p, sheet_name, program, src_dir, sems_arg = sys.argv[1:7]
errors = []
def err(m):
    errors.append(m)

def blank(v): return v is None or (isinstance(v, str) and v.strip() == "")
def norm(s): return re.sub(r"\s+", " ", str(s or "")).strip().lower()
def nh(s): return re.sub(r"[^a-z0-9]", "", str(s or "").lower())
def key(v):
    if blank(v): return ""
    if isinstance(v, float) and v.is_integer(): v = int(v)
    s = re.sub(r"\s+", "", str(v)).upper()
    return re.sub(r"\.0+$", "", s)

RPL = re.compile(r"(^|[^a-z])rpl([^a-z]|$)", re.I)
def sem_key(v):
    if blank(v): return None
    if isinstance(v, (int, float)): return int(v)
    s = str(v); rpl = bool(RPL.search(s))
    s2 = re.sub(r"[\(\[]\s*rpl\s*[\)\]]", " ", s, flags=re.I)
    s2 = re.sub(r"(^|[^a-z])rpl(?=[^a-z]|$)", r"\1 ", s2, flags=re.I).strip(" -_.")
    m = re.search(r"sem(?:ester)?[\s_\-.]*(\d{1,2})", s2, re.I) or re.fullmatch(r"\s*(\d{1,2})\s*", s2)
    if not m: return None
    n = int(m.group(1))
    return f"{n} (RPL)" if rpl else n
def sem_num(k): return k if isinstance(k, int) else int(str(k).split()[0])
sems = []
for part in sems_arg.split(","):
    k = sem_key(part.strip()) if not part.strip().isdigit() else int(part)
    sems.append(k)

# ---------- sources ----------
def rows_of(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    return rows
def H(h): return re.sub(r"\s+", "_", str(h or "").strip().upper())

def to_num(v):
    if v is None: return None
    if isinstance(v, (int, float)): return float(v)
    try: return float(str(v).strip())
    except ValueError: return None
def xround(x, d):
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(repr(round(x, 12))).quantize(Decimal(1).scaleb(-d), rounding=ROUND_HALF_UP))
def dob(v):
    if blank(v): return None
    if isinstance(v, datetime.datetime): return v.strftime("%d-%m-%Y")
    if isinstance(v, (int, float)):
        d = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(round(v)))
        return d.strftime("%d-%m-%Y")
    s = str(v).strip()
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m: return f"{int(m[3]):02d}-{int(m[2]):02d}-{m[1]}"
    m = re.match(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})$", s)
    if m: return f"{int(m[1]):02d}-{int(m[2]):02d}-{m[3]}"
    return s
def txt(v):
    if blank(v): return None
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v).strip()

def folder_sem(rel):
    parts = re.split(r"[\\/]", rel)[:-1]
    n = None
    for p in reversed(parts):
        q = re.sub(r"[\(\[]\s*rpl\s*[\)\]]", " ", p, flags=re.I)
        q = re.sub(r"(^|[^a-z])rpl(?=[^a-z]|$)", r"\1 ", q, flags=re.I).strip(" -_.")
        m = re.fullmatch(r"\s*sem(?:ester)?[\s_\-.]*(\d{1,2})\s*", q, re.I)
        if m: n = int(m.group(1)); break
    if n is None: return None
    return f"{n} (RPL)" if any(RPL.search(p) for p in parts) else n

learner = collections.defaultdict(dict); marks = collections.defaultdict(dict); info = collections.defaultdict(dict)
for p in glob.glob(os.path.join(src_dir, "**", "*.xls*"), recursive=True):
    if os.path.basename(p).startswith("~$"): continue
    rel = os.path.relpath(p, os.path.dirname(src_dir.rstrip("/")))
    s = folder_sem(rel)
    if s not in sems: continue
    rows = rows_of(p)
    if not rows: continue
    hd = [H(h) for h in rows[0]]
    ix = {h: i for i, h in reversed(list(enumerate(hd)))}
    g = lambda r, n: r[ix[n]] if n in ix and ix[n] < len(r) else None
    kcol = "ENROLLMENT_NO" if "ENROLLMENT_NO" in ix else "ENROLMENT_NO"
    is_marks = any(re.fullmatch(r"(SUBJ_NAME|NAME)__\d+", h) for h in hd) and ("SGPA" in ix)
    for r in rows[1:]:
        if all(blank(x) for x in r): continue
        k = key(g(r, kcol)) or key(g(r, "REGISTRATION_NO"))
        if not k: continue
        if is_marks:
            std = [n for n in ix if re.fullmatch(r"SUBJ_NAME__\d+", n)]
            alt = [n for n in ix if re.fullmatch(r"NAME__\d+", n)]
            use_alt = not any(not blank(g(r, n)) for n in std) and any(not blank(g(r, n)) for n in alt)
            slots = alt if use_alt else std
            seen, obt, cp = set(), None, None
            for n in sorted(slots, key=lambda x: int(x.split("__")[1])):
                nm = g(r, n)
                if blank(nm): continue
                t = norm(nm)
                if t in seen: continue
                seen.add(t)
                num = n.split("__")[1]
                o = to_num(g(r, ("obtainedScore__" if use_alt else "OBT_CREDS_TH__").upper() + num))
                c = to_num(g(r, ("result__" if use_alt else "CRD_POINT_TH__").upper() + num))
                if o is not None: obt = (obt or 0) + o
                if c is not None: cp = (cp or 0) + c
            sg = to_num(g(r, "SGPA"))
            marks[s][k] = {"tot": to_num(g(r, "TOTAL_OBT_MARKS" if use_alt else "TOTAL_OBT_CREDITS")),
                           "max": to_num(g(r, "GRADE_LETTER" if use_alt else "GRAND_TTL_MARKS")),
                           "obt": obt, "cp": cp, "sgpa": None if sg is None else xround(sg, 1)}
            nm = txt(g(r, "NAME"))
            if nm: nm = re.sub(r"(\s+(null|undefined))+$", "", nm, flags=re.I).strip()
            info[s].setdefault(k, {}).setdefault("name", nm)
            info[s][k].setdefault("en", g(r, kcol))
        else:
            first = " ".join(txt(x) for x in (g(r, "FIRST_NAME"), g(r, "LAST_NAME")) if txt(x))
            learner[s][k] = {"email": txt(g(r, "CONTACT_EMAIL")), "contact": txt(g(r, "CONTACT_NUMBER")),
                             "abc": txt(g(r, "ABC_ID")), "dob": dob(g(r, "DATE_OF_BIRTH")),
                             "aadhaar": txt(g(r, "AADHAAR")), "gender": txt(g(r, "GENDER"))}
            info[s][k] = {"name": first or None, "en": g(r, kcol), "reg": g(r, "REGISTRATION_NO")}

# ---------- NIF ----------
orig = openpyxl.load_workbook(orig_p)
def header_row(ws):
    for r in range(1, 11):
        if any(nh(c.value) in ("enrolmentno", "enrollmentno") for c in ws[r]): return r
    return None
def col_map(ws, hr):
    m = {}
    for c in ws[hr]:
        h = nh(c.value)
        if h: m.setdefault(h, c.column_letter)
    return m
def find(m, *names):
    for n in names:
        if n in m: return m[n]
    return None

idx = collections.defaultdict(list)  # key → [(sheet, row, program, sem, rowdict)]
for ws in orig.worksheets:
    hr = header_row(ws)
    if not hr: continue
    cm = col_map(ws, hr)
    P, E, G, S = find(cm, "currentprogramname", "programname", "program"), find(cm, "enrolmentno", "enrollmentno"), find(cm, "regno", "registrationno"), find(cm, "sem", "semester")
    for r in range(hr + 1, ws.max_row + 1):
        ks = {key(ws[f"{E}{r}"].value) if E else "", key(ws[f"{G}{r}"].value) if G else ""} - {""}
        if not ks: continue
        ent = (ws.title, r, ws[f"{P}{r}"].value if P else None, sem_key(ws[f"{S}{r}"].value) if S else None)
        for k in ks: idx[k].append(ent)

ws0 = orig[sheet_name]
hr = header_row(ws0)
cm = col_map(ws0, hr)
C = {"program": find(cm, "currentprogramname", "programname", "program"), "en": find(cm, "enrolmentno", "enrollmentno"),
     "reg": find(cm, "regno", "registrationno"), "sem": find(cm, "sem", "semester"), "session": find(cm, "academicsession", "academicyear", "session"),
     "name": find(cm, "candidatename", "studentname", "name"),
     "email": find(cm, "personalemailid", "personalemail"), "contact": find(cm, "contactno", "contactnumber", "mobileno"),
     "aadhaar": find(cm, "aadhaarno", "aadharno", "aadhaarnumber", "aadharnumber"), "gender": find(cm, "gender"),
     "dob": find(cm, "dob", "dateofbirth"), "abc": find(cm, "abcid"),
     "tot": find(cm, "totsemcredits", "totalsemcredits"), "max": find(cm, "semmaxmarks"),
     "obt": find(cm, "semobatinedmarks", "semobtainedmarks"), "cp": find(cm, "creditpointeraned", "creditpointearned", "creditpointseraned", "creditpointsearned"),
     "sgpa": find(cm, "finalsgpa")}
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl
sem_ci = ci(C["sem"])
want = norm(program)

# expected rows
matched = collections.defaultdict(set)
for r in range(hr + 1, ws0.max_row + 1):
    if norm(ws0[f"{C['program']}{r}"].value) != want: continue
    s = sem_key(ws0[f"{C['sem']}{r}"].value)
    if s not in sems: continue
    for k in {key(ws0[f"{C['en']}{r}"].value), key(ws0[f"{C['reg']}{r}"].value)} - {""}:
        if k in learner[s] or k in marks[s]: matched[s].add(k)
expected = []
for s in sems:
    for k in sorted(set(learner[s]) | set(marks[s])):
        if k in matched[s]: continue
        same = [e for e in idx.get(k, []) if norm(e[2]) == want]
        if any(e[3] == s for e in same): continue
        if any(e[3] is not None and sem_num(e[3]) == sem_num(s) for e in same): continue
        expected.append((s, k))
expected.sort(key=lambda t: (sem_num(t[0]), 1 if isinstance(t[0], str) else 0, t[1]))

# ---------- new workbook ----------
new = openpyxl.load_workbook(new_p)
if new.sheetnames != [sheet_name]: err(f"sheets are {new.sheetnames}, expected [{sheet_name!r}]")
ws1 = new[new.sheetnames[0]]

def sty(c):
    return (c.font.b, c.font.i, c.font.sz, c.font.name, str(c.font.color.rgb if c.font.color else None),
            c.fill.fill_type, str(c.fill.fgColor.rgb if c.fill and c.fill.fgColor is not None else None),
            c.border.left.style, c.border.right.style, c.border.top.style, c.border.bottom.style,
            c.number_format, c.alignment.horizontal, c.alignment.vertical, c.alignment.wrap_text)

for r in range(1, hr + 1):
    for c in range(1, ws0.max_column + 1):
        a, b = ws0.cell(r, c), ws1.cell(r, c)
        if a.value != b.value: err(f"header {a.coordinate}: {a.value!r} != {b.value!r}")
        if sty(a) != sty(b): err(f"header style {a.coordinate} changed")
for L, d in ws0.column_dimensions.items():
    if d.width != ws1.column_dimensions[L].width: err(f"column {L} width {d.width} != {ws1.column_dimensions[L].width}")
hm0 = sorted(str(m) for m in ws0.merged_cells.ranges if m.max_row <= hr)
hm1 = sorted(str(m) for m in ws1.merged_cells.ranges)
if hm0 != hm1: err(f"merged header cells {hm1} != {hm0}")
if ws0.freeze_panes != ws1.freeze_panes: err(f"freeze panes {ws1.freeze_panes} != {ws0.freeze_panes}")

got_rows = [r for r in range(hr + 1, ws1.max_row + 1) if any(not blank(ws1.cell(r, c).value) for c in range(1, ws1.max_column + 1))]
if len(got_rows) != len(expected): err(f"{len(got_rows)} rows written, expected {len(expected)}")

# most common style per column among PROGRAM rows
prog_rows = [r for r in range(hr + 1, ws0.max_row + 1) if norm(ws0[f"{C['program']}{r}"].value) == want]
common = {}
for c in range(1, ws0.max_column + 1):
    cnt = collections.Counter(ws0.cell(r, c).style_id for r in prog_rows if ws0.cell(r, c).has_style)
    if cnt:
        sid = cnt.most_common(1)[0][0]
        rr = next(r for r in prog_rows if ws0.cell(r, c).style_id == sid)
        common[c] = sty(ws0.cell(rr, c))

marks_cols = {C[f] for f in ("tot", "max", "obt", "cp", "sgpa") if C[f]}
cells_checked = 0
for i, (s, k) in enumerate(expected):
    r = hr + 1 + i
    row = {gl(c): ws1.cell(r, c).value for c in range(1, max(ws1.max_column, ws0.max_column) + 1)}
    same = sorted([e for e in idx.get(k, [])], key=lambda e: (0 if norm(e[2]) == want else 1, 0 if e[0] == sheet_name else 1, -(sem_num(e[3]) if e[3] is not None else 0), -e[1]))
    tpl = same[0] if same else None
    exp = {}
    if tpl:
        tws = orig[tpl[0]]
        thr = header_row(tws)
        tcm = col_map(tws, thr)
        for c in range(1, sem_ci):
            L = gl(c)
            h = nh(ws0[f"{L}{hr}"].value)
            if not h or L == C["session"]: continue
            tl = tcm.get(h)
            v = tws[f"{tl}{tpl[1]}"].value if tl else None
            if not blank(v): exp[L] = v
    else:
        inf = info[s].get(k, {})
        if inf.get("name"): exp[C["name"]] = inf["name"]
        en = inf.get("en") if not blank(inf.get("en")) else k
        exp[C["en"]] = int(en) if re.fullmatch(r"\d{1,15}", str(en).split(".")[0]) else en
        if not blank(inf.get("reg")):
            rg = inf["reg"]; exp[C["reg"]] = int(rg) if re.fullmatch(r"\d{1,15}", str(rg).split(".")[0]) else rg
    exp[C["program"]] = program
    lr = learner[s].get(k)
    if lr:
        for f in ("email", "contact", "aadhaar", "gender", "dob", "abc"):
            if C[f] and C[f] not in exp and lr[f] is not None: exp[C[f]] = lr[f]
    mk = marks[s].get(k)
    if mk:
        for f in ("tot", "max", "obt", "cp", "sgpa"):
            if C[f] and mk[f] is not None: exp[C[f]] = mk[f]
    exp[C["sem"]] = s
    for L in set(exp) | {L for L, v in row.items() if not blank(v)}:
        a, b = exp.get(L), row.get(L)
        if isinstance(a, float) or isinstance(b, float):
            ok = a is not None and b is not None and abs(float(a) - float(b)) < 1e-9
        else:
            ok = (a if not blank(a) else None) == (b if not blank(b) else None)
        if not ok: err(f"{k} {s} {L}{r}: got {b!r}, expected {a!r}")
        cells_checked += 1
    if not blank(row.get(C["session"])): err(f"{k}: Academic Session not empty")
    for c, st in common.items():
        if not ws1.cell(r, c).has_style or sty(ws1.cell(r, c)) != st:
            if ws1.cell(r, c).value is not None or ws1.cell(r, c).has_style:
                err(f"style of {gl(c)}{r} differs from the column's usual style")

if errors:
    print("FAIL:", len(errors), "problem(s)")
    for e in errors[:40]: print(" -", e)
    sys.exit(1)
print(f"OK: {len(expected)} new student row(s), {cells_checked} cells checked, header rows/styles/widths identical")
