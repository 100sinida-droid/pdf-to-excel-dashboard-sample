#!/usr/bin/env python3
"""PDF -> tidy rows extraction for the KOSTAT '2025년 11월 고용동향 통계표' PDF.

The PDF has a real text layer but no ruled table lines, so off-the-shelf
table detectors fail.  We use word bounding boxes instead:
  * cluster words into visual lines by y-centre,
  * data rows = lines with >= 3 numeric/dash cells,
  * number columns are right-aligned: cluster the right edge (x1) of tokens,
  * the first data row anchors the first column, everything left of it is label,
  * period labels are completed with a small state machine
    ("2024.1/4" then "4/4" -> 2024 Q4 ; "2024.  1" then "2" -> 2024-02).
Output: parsed_rows.json
"""
import json
import re
from collections import Counter

import pymupdf

PDF = "ssec2511_tables.pdf"
YEAR_RE = re.compile(r"^(20\d{2})")
Q_RE = re.compile(r"^(\d)/4$")
NUM_ONLY = re.compile(r"^\d{1,2}$")
DASHES = ("-", "–", "—")


def is_num_token(tok):
    t = tok.strip()
    if t in DASHES:
        return True
    if t.startswith("(") and t.endswith(")"):
        t = t[1:-1]
    t = t.rstrip("%")
    if not t:
        return False
    if t.startswith("-"):
        t = t[1:]
    if not t:
        return False
    return bool(re.fullmatch(r"\d{1,3}(,\d{3})*(\.\d+)?|\d+(\.\d+)?", t))


def parse_value(tok):
    t = tok.strip().replace(",", "")
    if t in DASHES:
        return None
    paren = t.startswith("(") and t.endswith(")")
    core = t.strip("()%")
    v = float(core) if "." in core else int(core)
    return v


def cluster_lines(words, tol=4.0):
    ws = sorted(words, key=lambda w: ((w[1] + w[3]) / 2, w[0]))
    lines = []
    for w in ws:
        yc = (w[1] + w[3]) / 2
        if lines and abs(lines[-1][0] - yc) < tol:
            lines[-1][1].append(w)
        else:
            lines.append([yc, [w]])
    return [(yc, sorted(wl, key=lambda w: w[0])) for yc, wl in lines]


def line_text(wl):
    return " ".join(w[4] for w in wl)


def normalize_label(wl):
    parts = [w[4] for w in wl]
    raw = " ".join(parts).strip()
    if all(re.fullmatch(r"[가-힣·]+", p) for p in parts):
        return re.sub(r"\s+", "", raw)
    raw = re.sub(r"\s*\.\s*", ".", raw)
    raw = re.sub(r"\s*/\s*", "/", raw)
    raw = re.sub(r"\s+", " ", raw).strip()
    return raw


class PeriodState:
    def __init__(self):
        self.year = None
        self.mode = None

    def feed(self, raw):
        m = YEAR_RE.match(raw)
        if m and ("/" in raw or "." in raw):
            self.year = int(m.group(1))
            tail = raw.split(".", 1)[1]
            if "/4" in tail:
                self.mode = "quarter"
                q = int(tail.split("/")[0])
                return f"{self.year} Q{q}", f"{self.year}.{q}/4"
            self.mode = "month"
            mm = int(tail)
            return f"{self.year}-{mm:02d}", f"{self.year}.{mm}"
        if raw.isdigit() and len(raw) == 4 and 1990 <= int(raw) <= 2100:
            self.year = int(raw)
            self.mode = "annual"
            return raw, raw
        if Q_RE.match(raw):
            self.mode = "quarter"
            q = int(Q_RE.match(raw).group(1))
            return f"{self.year} Q{q}", f"{self.year}.{q}/4"
        if NUM_ONLY.match(raw) and self.mode == "month":
            return f"{self.year}-{int(raw):02d}", f"{self.year}.{int(raw)}"
        if NUM_ONLY.match(raw) and self.mode == "quarter":
            self.mode = "quarter"
            return f"{self.year} Q{raw}", f"{self.year}.{raw}/4"
        return raw, raw


def period_type(period):
    if re.fullmatch(r"\d{4}", period):
        return "Annual"
    if re.search(r" Q\d$", period):
        return "Quarterly"
    if re.fullmatch(r"\d{4}-\d{2}", period):
        return "Monthly"
    return "Point"


def _x1_clusters(lines, min_frac=0.25):
    xs = []
    for wl in lines:
        for w in wl:
            if is_num_token(w[4]):
                xs.append(w[2])
    xs.sort()
    clusters = []
    for x in xs:
        if clusters and x - clusters[-1]["last"] <= 1.4:
            clusters[-1]["xs"].append(x)
            clusters[-1]["last"] = x
        else:
            clusters.append({"xs": [x], "last": x})
    centers = [sum(c["xs"]) / len(c["xs"]) for c in clusters if len(c["xs"]) >= min_frac * len(lines)]
    # a dash '-' is centred in its cell, so its right edge sits a few pt right of
    # the right-aligned numbers of the same column: merge clusters within 7 pt.
    merged = []
    for c in sorted(centers):
        if merged and c - merged[-1] <= 7.0:
            merged[-1] = (merged[-1] + c) / 2
        else:
            merged.append(c)
    return merged


def _aligned_frac(wl, cols, tol=7.0):
    nums = [w for w in wl if is_num_token(w[4])]
    if not nums:
        return 0.0
    ok = sum(1 for w in nums if min(abs(w[2] - c) for c in cols) <= tol)
    return ok / len(nums)


def detect_columns(cand_lines):
    """Right-aligned numeric columns detected from x1 clusters, with iterative
    removal of header lines that happen to contain a few numbers."""
    cols = _x1_clusters(cand_lines)
    kept = cand_lines
    for _ in range(4):
        kept = [wl for wl in cand_lines if _aligned_frac(wl, cols) >= 0.8]
        if not kept:
            break
        cols = _x1_clusters(kept)
    # anchor: first numeric value of first kept data row (skip a leading 4-digit year)
    first = kept[0]
    k = 0
    while k < len(first):
        tok = first[k][4]
        if is_num_token(tok) and not (k == 0 and tok.isdigit() and len(tok) == 4):
            break
        k += 1
    anchor = first[k][2]
    cols = [c for c in cols if c >= anchor - 3.0]
    return cols, kept


def parse():
    doc = pymupdf.open(PDF)
    pages_out = []
    for pno, page in enumerate(doc, start=1):
        words = page.get_text("words")
        lines = [(y, wl) for (y, wl) in cluster_lines(words) if 100 < y < 790]
        all_lines = cluster_lines(words)
        title = line_text(all_lines[0][1]).strip()
        unit = ""
        for y, wl in all_lines[:5]:
            s = line_text(wl)
            if "단위" in s:
                unit = s[s.find("단위") + 2:].lstrip(": ").rstrip(")").strip()
        cand_lines = [(y, wl) for (y, wl) in lines if sum(1 for w in wl if is_num_token(w[4])) >= 3]
        if not cand_lines:
            pages_out.append({"page": pno, "title": title, "unit": unit, "columns": [], "rows": []})
            continue
        cols, kept = detect_columns([wl for _, wl in cand_lines])
        kept_ids = {id(wl) for wl in kept}
        data = [(y, wl) for (y, wl) in cand_lines if id(wl) in kept_ids]
        data_lines = [wl for _, wl in data]
        boundary = cols[0] - 6.0
        # footnote text after last data line
        last_y = data[-1][0]
        foot = [line_text(wl) for y, wl in lines if y > last_y]
        ps = PeriodState()
        rows = []
        warn = []
        for wl in data_lines:
            label_wl = [w for w in wl if w[2] < boundary]
            num_wl = [w for w in wl if w[2] >= boundary]
            raw_label = normalize_label(label_wl)
            # split tokens that are merged? each word is separate already
            period, period_raw = ps.feed(raw_label)
            cells = [None] * len(cols)
            for w in num_wl:
                tok = w[4]
                if not is_num_token(tok):
                    warn.append(f"non-numeric cell {tok!r} x1={w[2]:.1f}")
                    continue
                d = [abs(w[2] - c) for c in cols]
                j = d.index(min(d))
                if min(d) > 9.0:
                    warn.append(f"unmatched token {tok!r} x1={w[2]:.1f} (nearest {cols[j]:.1f} d={min(d):.1f})")
                    continue
                if cells[j] is not None:
                    warn.append(f"column collision at {tok!r} x1={w[2]:.1f}")
                cells[j] = parse_value(tok)
            rows.append({"label_raw": raw_label, "period": period, "period_raw": period_raw, "cells": cells})
        pages_out.append({
            "page": pno, "title": title, "unit": unit, "columns": cols,
            "n_data_rows": len(rows), "rows": rows, "footnotes": "\n".join(foot), "warnings": warn,
        })
    return pages_out


if __name__ == "__main__":
    pages = parse()
    for p in pages:
        print(f"p{p['page']:>2} cols={len(p['columns']):>2} rows={p.get('n_data_rows',0):>2} warn={len(p.get('warnings',[]))} | {p['title'][:48]} | unit={p['unit']!r}")
        for w in p.get("warnings", [])[:5]:
            print("      WARN:", w)
    with open("parsed_rows.json", "w", encoding="utf-8") as f:
        json.dump(pages, f, ensure_ascii=False, indent=1)
    print("saved parsed_rows.json")
