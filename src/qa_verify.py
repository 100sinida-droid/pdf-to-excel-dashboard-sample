#!/usr/bin/env python3
"""Cross-check every parsed PDF figure against KOSTAT's own Excel file.

Official xlsx keeps unrounded values (e.g. 28012.3) while the PDF prints
rounded ones (28,012).  We round the official value half-up to the precision
printed in the PDF (integer for 천명, 1 decimal for % / %p) and compare.
"""
import json
from decimal import Decimal, ROUND_HALF_UP

import openpyxl

with open("parsed_rows.json", encoding="utf-8") as f:
    pages = json.load(f)

wb = openpyxl.load_workbook("official_tables.xlsx", data_only=True)
assert len(wb.worksheets) == len(pages) == 42


def norm_label(s):
    return "".join(str(s).split())


def half_up(x, ndigits):
    q = Decimal("1") if ndigits == 0 else Decimal("1." + "0" * ndigits)
    return float(Decimal(str(x)).quantize(q, rounding=ROUND_HALF_UP))


def decimals_of(v):
    s = repr(float(v))
    if "." not in s:
        return 0
    frac = s.split(".")[1].rstrip("0")
    return len(frac)


def official_rows(ws):
    rows = []
    for r in ws.iter_rows(min_row=1, values_only=True):
        if not r or r[0] is None:
            continue
        label = norm_label(r[0])
        if not label or label in ("-",):
            continue
        vals = []
        for x in r[1:]:
            if x is None:
                continue
            if isinstance(x, (int, float)):
                vals.append(float(x))
            elif isinstance(x, str) and x.strip() == "-":
                vals.append(None)
            elif isinstance(x, str):
                try:
                    vals.append(float(x.replace(",", "")))
                except ValueError:
                    pass
        # trim trailing None
        while vals and vals[-1] is None:
            vals.pop()
        if sum(1 for v in vals if v is not None) >= 3:
            rows.append((label, vals))
    return rows


total_cells = 0
mismatch_cells = 0
missing_rows = 0
label_bad = []
value_bad = []
rows_matched = 0

for page, ws in zip(pages, wb.worksheets):
    off = official_rows(ws)
    prs = page["rows"]
    if len(off) != len(prs):
        missing_rows += abs(len(off) - len(prs))
        label_bad.append((page["page"], f"row count pdf={len(prs)} official={len(off)}"))
    for i, (o, p) in enumerate(zip(off, prs)):
        olab, ovals = o
        plab = norm_label(p["label_raw"])
        if olab != plab and not (olab.endswith(plab) or plab.endswith(olab)):
            label_bad.append((page["page"], f"label row {i}: pdf={plab!r} official={olab!r}"))
        rows_matched += 1
        # align lengths
        n = max(len(ovals), len(p["cells"]))
        if len(ovals) != len(p["cells"]):
            value_bad.append((page["page"], f"row {i} {plab}: col count pdf={len(p['cells'])} official={len(ovals)}"))
        for j in range(min(len(ovals), len(p["cells"]))):
            pv = p["cells"][j]
            ov = ovals[j]
            total_cells += 1
            if pv is None and ov is None:
                continue
            if (pv is None) != (ov is None):
                mismatch_cells += 1
                value_bad.append((page["page"], f"row {i} {plab} col{j}: pdf={pv} official={ov}"))
                continue
            if isinstance(pv, int):
                exp = half_up(ov, 0)
                if abs(pv - exp) > 1e-9:
                    mismatch_cells += 1
                    value_bad.append((page["page"], f"row {i} {plab} col{j}: pdf={pv} official={ov}->{exp}"))
            else:
                nd = decimals_of(pv)
                exp = half_up(ov, nd)
                if abs(pv - exp) > 1e-9:
                    mismatch_cells += 1
                    value_bad.append((page["page"], f"row {i} {plab} col{j}: pdf={pv} official={ov}->{exp}"))

print(f"pages={len(pages)} rows_matched={rows_matched} cells_compared={total_cells}")
print(f"value mismatches={mismatch_cells} | row/label issues={len(label_bad)} | missing rows={missing_rows}")
for x in label_bad[:40]:
    print("  LABEL:", x)
for x in value_bad[:60]:
    print("  VALUE:", x)
print("total numeric cells parsed:", sum(1 for p in pages for r in p["rows"] for c in r["cells"] if c is not None))
print("total dash/blank cells:", sum(1 for p in pages for r in p["rows"] for c in r["cells"] if c is None))


# ---- JSON report for the workbook builder ----
per_page = []
for page, ws in zip(pages, wb.worksheets):
    off = official_rows(ws)
    prs = page["rows"]
    n_num = sum(1 for r in prs for c in r["cells"] if c is not None)
    n_blank = sum(1 for r in prs for c in r["cells"] if c is None)
    bad = 0
    for o, p in zip(off, prs):
        ovals = o[1]
        for j in range(min(len(ovals), len(p["cells"]))):
            pv, ov = p["cells"][j], ovals[j]
            if pv is None or ov is None:
                if (pv is None) != (ov is None):
                    bad += 1
                continue
            if isinstance(pv, int):
                if abs(pv - half_up(ov, 0)) > 1e-9:
                    bad += 1
            else:
                if abs(pv - half_up(ov, decimals_of(pv))) > 1e-9:
                    bad += 1
    per_page.append({
        "page": page["page"], "title": page["title"],
        "printed_rows": len(prs), "numeric_values": n_num,
        "blank_or_dash": n_blank, "mismatches": bad,
    })
report = {
    "pages": len(pages),
    "printed_rows": sum(x["printed_rows"] for x in per_page),
    "numeric_values": sum(x["numeric_values"] for x in per_page),
    "blank_or_dash": sum(x["blank_or_dash"] for x in per_page),
    "mismatches": sum(x["mismatches"] for x in per_page),
    "label_issues": len(label_bad),
    "per_page": per_page,
}
with open("qa_report.json", "w", encoding="utf-8") as f:
    json.dump(report, f, ensure_ascii=False, indent=1)
print("qa_report.json saved:", report["numeric_values"], "values,", report["mismatches"], "mismatches")
