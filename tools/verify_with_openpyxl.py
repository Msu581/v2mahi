#!/usr/bin/env python3
"""
Independent verifier (does not share any code with the JS tool).

usage: python3 tools/verify_with_openpyxl.py ORIGINAL.xlsx OUTPUT.xlsx SHEET "PROGRAM" SOURCE_DIR SEMS
  SEMS like "1,2"

Checks:
 1. Every cell of every sheet that had a value in ORIGINAL is identical in OUTPUT (value + style).
 2. Merged ranges, sheet names, column widths are unchanged.
 3. For rows of PROGRAM / selected sems, each target cell that was empty now holds the value
    computed here, straight from the Learner + Marks files.
 4. No cell outside the target columns of matched rows was added.
Exit code 0 = all good.
"""
import sys, os, re, glob, datetime, decimal
import openpyxl

orig_p, out_p, sheet, program, src_dir, sems = sys.argv[1:7]
sems = [int(s) for s in sems.split(",")]

def blank(v):
    return v is None or (isinstance(v, str) and v.strip() == "")

def key(v):
    if blank(v): return ""
    if isinstance(v, float) and v.is_integer(): v = int(v)
    s = re.sub(r"\s+", "", str(v)).upper()
    return re.sub(r"\.0+$", "", s)

def excel_round1(v):
    d = decimal.Decimal(repr(float(v))).quantize(decimal.Decimal("1e-12"))
    return float(d.quantize(decimal.Decimal("0.1"), rounding=decimal.ROUND_HALF_UP))

def num(v):
    if blank(v): return None
    try:
        x = float(v)
        return None if x != x else x  # NaN → None
    except Exception: return None

def text(v):
    if blank(v): return None
    if isinstance(v, float) and v.is_integer(): v = int(v)
    return str(v).strip()

# ---------- expected values from sources ----------
def sem_of(path):
    for part in reversed(os.path.dirname(path).split(os.sep)):
        m = re.match(r"^\s*sem(?:ester)?[\s_\-.]*(\d{1,2})\s*$", part, re.I)
        if m: return int(m.group(1))
    return None

expected = {}  # (sem, key) -> {col_header: value}
for p in glob.glob(os.path.join(src_dir, "**", "*.xls*"), recursive=True):
    s = sem_of(p)
    if s not in sems: continue
    ws = openpyxl.load_workbook(p, read_only=True, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    h = [str(x).strip().upper() if x else "" for x in rows[0]]
    col = lambda n: h.index(n) if n in h else -1
    is_marks = any(re.match(r"^SUBJ_NAME__\d+$", x) for x in h)
    for r in rows[1:]:
        if all(blank(v) for v in r): continue
        k = key(r[col("ENROLLMENT_NO")]) or (key(r[col("REGISTRATION_NO")]) if col("REGISTRATION_NO") >= 0 else "")
        if not k: continue
        e = expected.setdefault((s, k), {})
        if is_marks:
            std_names = [i for i, n in enumerate(h) if re.match(r"^SUBJ_NAME__\d+$", n) and not blank(r[i])]
            new_layout = not std_names and any(re.match(r"^NAME__\d+$", n) and not blank(r[i]) for i, n in enumerate(h))
            name_re, obt_p, cp_p = (r"^NAME__(\d+)$", "OBTAINEDSCORE__", "RESULT__") if new_layout else (r"^SUBJ_NAME__(\d+)$", "OBT_CREDS_TH__", "CRD_POINT_TH__")
            seen, obt, cp = set(), None, None
            for i, name in enumerate(h):
                m = re.match(name_re, name)
                if not m or blank(r[i]): continue
                nm = " ".join(str(r[i]).split()).lower()
                if nm in seen: continue
                seen.add(nm)
                o = num(r[col(obt_p + m.group(1))]) if col(obt_p + m.group(1)) >= 0 else None
                c = num(r[col(cp_p + m.group(1))]) if col(cp_p + m.group(1)) >= 0 else None
                if o is not None: obt = (obt or 0) + o
                if c is not None: cp = (cp or 0) + c
            e["Tot Sem Credits"] = num(r[col("TOTAL_OBT_MARKS" if new_layout else "TOTAL_OBT_CREDITS")])
            e["Sem Max Marks"] = num(r[col("GRADE_LETTER" if new_layout else "GRAND_TTL_MARKS")])
            e["Sem Obatined Marks"] = obt
            e["Credit Point Eraned"] = cp
            sg = num(r[col("SGPA")])
            e["Final SGPA"] = None if sg is None else excel_round1(sg)
        else:
            def g(*names):
                for n in names:
                    if col(n) >= 0: return r[col(n)]
                return None
            dob = g("DATE_OF_BIRTH")
            if isinstance(dob, datetime.datetime): dob = dob.strftime("%d-%m-%Y")
            e["Personal Email ID"] = text(g("CONTACT_EMAIL"))
            e["Contact No"] = text(g("CONTACT_NUMBER", "CONTACT_NO", "MOBILE", "MOBILE_NO"))
            e["Aadhaar No"] = text(g("AADHAAR", "AADHAAR_NO", "AADHAR"))
            e["Gender"] = text(g("GENDER"))
            e["DOB"] = text(dob)
            e["ABC ID"] = text(g("ABC_ID", "ABCID"))

# ---------- compare workbooks ----------
A = openpyxl.load_workbook(orig_p)
B = openpyxl.load_workbook(out_p)
errors = []
assert A.sheetnames == B.sheetnames, "sheet names changed"

def style(c):
    return (c.font.b, c.font.color.rgb if c.font.color is not None else None, c.fill.fill_type,
            c.fill.fgColor.rgb if c.fill.fill_type else None, c.number_format, c.border.left.style, c.alignment.horizontal)

for name in A.sheetnames:
    a, b = A[name], B[name]
    if sorted(map(str, a.merged_cells.ranges)) != sorted(map(str, b.merged_cells.ranges)):
        errors.append(f"{name}: merged cells changed")
    for k, d in a.column_dimensions.items():
        if b.column_dimensions[k].width != d.width: errors.append(f"{name}: width of {k} changed")
    for row in a.iter_rows():
        for c in row:
            cb = b[c.coordinate]
            if c.value is not None and cb.value != c.value:
                errors.append(f"{name}!{c.coordinate}: {c.value!r} -> {cb.value!r}")
            if style(c) != style(cb):
                errors.append(f"{name}!{c.coordinate}: style changed")

ws_a, ws_b = A[sheet], B[sheet]
hdr = {c.value.strip() if isinstance(c.value, str) else c.value: c.column_letter for c in ws_a[2] if c.value}
targets = ["Personal Email ID", "Contact No", "Aadhaar No", "Gender", "DOB", "ABC ID",
           "Tot Sem Credits", "Sem Max Marks", "Sem Obatined Marks", "Credit Point Eraned", "Final SGPA"]
P, G, H, R = hdr["Current Program Name"], hdr["Reg No"], hdr["Enrolment No"], hdr["Sem"]
allowed = set()
filled = 0
for r in range(3, ws_a.max_row + 1):
    if " ".join(str(ws_a[f"{P}{r}"].value or "").split()).lower() != " ".join(program.split()).lower(): continue
    try: s = int(re.search(r"\d+", str(ws_a[f"{R}{r}"].value)).group())
    except Exception: continue
    if s not in sems: continue
    k = key(ws_a[f"{H}{r}"].value)
    exp = expected.get((s, k)) or expected.get((s, key(ws_a[f"{G}{r}"].value)))
    if not exp: continue
    for t in targets:
        L = hdr[t]
        allowed.add(f"{L}{r}")
        before, after = ws_a[f"{L}{r}"].value, ws_b[f"{L}{r}"].value
        want = exp.get(t)
        if not blank(before):
            if after != before: errors.append(f"{L}{r}: prefilled value overwritten")
            continue
        if want is None:
            if not blank(after): errors.append(f"{L}{r}: unexpected value {after!r}")
            continue
        ok = (abs(float(after) - want) < 1e-9) if isinstance(want, float) and after is not None and not isinstance(after, str) else (after == want)
        if not ok: errors.append(f"{L}{r} ({t}, {k}, sem {s}): expected {want!r} got {after!r}")
        else: filled += 1

for row in ws_b.iter_rows():
    for c in row:
        if c.value is not None and ws_a[c.coordinate].value is None and c.coordinate not in allowed:
            errors.append(f"{c.coordinate}: new value outside allowed cells: {c.value!r}")

if errors:
    print("FAILED:", len(errors), "problems")
    for e in errors[:50]: print("  ", e)
    sys.exit(1)
print(f"OK: {filled} cells verified correct; no other cell or style changed in any sheet.")
