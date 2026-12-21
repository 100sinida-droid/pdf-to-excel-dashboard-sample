#!/usr/bin/env python3
"""Create before/after screenshots and Fiverr gig images for the R2-01 sample."""
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.font_manager as fm
import matplotlib.pyplot as plt
import openpyxl
import pymupdf
from PIL import Image, ImageDraw, ImageFilter, ImageFont

SRC = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(SRC)
SHOTS = os.path.join(ROOT, "screenshots")
GIGS = os.path.join(ROOT, "gig_images")
TMP = os.path.join(SRC, "img_tmp")
os.makedirs(SHOTS, exist_ok=True)
os.makedirs(GIGS, exist_ok=True)
os.makedirs(TMP, exist_ok=True)

FONT_TTF = "/usr/share/fonts/pickle-hwp/NotoSansCJKkr-Regular.ttf"
fm.fontManager.addfont(FONT_TTF)
plt.rcParams["font.family"] = "Noto Sans CJK KR"
plt.rcParams["axes.unicode_minus"] = False

XLSX = os.path.join(ROOT, "KOSTAT_Employment_Nov2025_PDF_to_Excel_Sample.xlsx")
PDF = os.path.join(SRC, "ssec2511_tables.pdf")

NAVY = (31, 56, 100)
NAVY_D = (15, 34, 64)
TEAL = (31, 122, 109)
TEAL_L = (111, 211, 196)
ORANGE = (197, 90, 17)
RED = (176, 58, 46)
GRAY = (107, 114, 128)
LGRAY = (229, 231, 235)
BG = (244, 247, 251)
WHITE = (255, 255, 255)

_font_cache = {}


def F(size, bold=False):
    key = (size, bold)
    if key not in _font_cache:
        _font_cache[key] = ImageFont.truetype(FONT_TTF, size)
    return _font_cache[key]


def text(d, xy, s, size=16, color=NAVY, bold=False, anchor="la", max_width=None):
    f = F(size, bold)
    if max_width:
        lines, cur = [], ""
        for word in s.split(" "):
            trial = word if not cur else cur + " " + word
            if d.textlength(trial, font=f) > max_width and cur:
                lines.append(cur)
                cur = word
            else:
                cur = trial
        if cur:
            lines.append(cur)
        x, y = xy
        for i, ln in enumerate(lines):
            d.text((x, y + i * int(size * 1.35)), ln, font=f, fill=color, anchor=anchor,
                   stroke_width=1 if bold else 0, stroke_fill=color)
        return len(lines) * int(size * 1.35)
    d.text(xy, s, font=f, fill=color, anchor=anchor, stroke_width=1 if bold else 0, stroke_fill=color)
    return size


def rrect(d, box, r=12, fill=None, outline=None, width=2):
    d.rounded_rectangle(box, radius=r, fill=fill, outline=outline, width=width)


def vgrad(w, h, top, bottom):
    img = Image.new("RGB", (w, h), top)
    d = ImageDraw.Draw(img)
    for y in range(h):
        t = y / max(1, h - 1)
        c = tuple(int(top[i] + (bottom[i] - top[i]) * t) for i in range(3))
        d.line([(0, y), (w, y)], fill=c)
    return img


# ---------------------------------------------------------------------------
# data from the workbook (cached values)
# ---------------------------------------------------------------------------
wbv = openpyxl.load_workbook(XLSX, data_only=True)
piv = wbv["Pivot_Summary"]
months = [piv.cell(row=r, column=1).value for r in range(6, 29)]  # 2024-01..2025-11
monthly = {
    "취업자": [piv.cell(row=r, column=2).value for r in range(6, 29)],
    "실업자": [piv.cell(row=r, column=3).value for r in range(6, 29)],
    "참가율": [piv.cell(row=r, column=4).value for r in range(6, 29)],
    "고용률": [piv.cell(row=r, column=5).value for r in range(6, 29)],
    "실업률": [piv.cell(row=r, column=6).value for r in range(6, 29)],
}
years = [piv.cell(row=r, column=1).value for r in range(32, 37)]
annual_emp = [piv.cell(row=r, column=2).value for r in range(32, 37)]
inds = [(piv.cell(row=r, column=1).value, piv.cell(row=r, column=4).value) for r in range(40, 62)]
ages = [[piv.cell(row=r, column=c).value for c in range(1, 6)] for r in range(66, 77)]

print("months", months[0], months[-1], "inds", len(inds))

# ---------------------------------------------------------------------------
# matplotlib charts
# ---------------------------------------------------------------------------
def save(fig, name):
    p = os.path.join(TMP, name)
    fig.savefig(p, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return p


fig, ax = plt.subplots(figsize=(6.4, 3.3))
ax.plot(months, monthly["취업자"], color="#1F3864", lw=2.6, marker="o", ms=3.5, label="취업자 (천명)")
ax2 = ax.twinx()
ax2.plot(months, monthly["실업자"], color="#C55A11", lw=2.2, marker="o", ms=3.5, label="실업자 (천명)")
ax.set_title("Monthly employed & unemployed persons (2024-01 → 2025-11)", fontsize=11, color="#1F3864", fontweight="bold")
ax.set_xticks(range(0, 23, 2))
ax.set_xticklabels([m[2:] for m in months][::2], rotation=45, fontsize=7.5)
ax.tick_params(axis="y", labelsize=8)
ax2.tick_params(axis="y", labelsize=8)
ax.grid(axis="y", color="#E3E8EF")
ax.set_ylabel("취업자 (천명)", fontsize=8.5)
ax2.set_ylabel("실업자 (천명)", fontsize=8.5)
for s in ax.spines.values():
    s.set_color("#CBD5E1")
for s in ax2.spines.values():
    s.set_color("#CBD5E1")
h1, l1 = ax.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1 + h2, l1 + l2, loc="upper center", ncol=2, fontsize=7.5, frameon=False, bbox_to_anchor=(0.5, -0.22))
chart_emp = save(fig, "chart_emp.png")

fig, ax = plt.subplots(figsize=(6.4, 3.3))
ax.plot(months, monthly["고용률"], color="#1F7A6D", lw=2.6, marker="o", ms=3.5, label="고용률 (%)")
ax2 = ax.twinx()
ax2.plot(months, monthly["실업률"], color="#B03A2E", lw=2.2, marker="o", ms=3.5, label="실업률 (%)")
ax.set_title("Monthly employment rate & unemployment rate (%)", fontsize=11, color="#1F3864", fontweight="bold")
ax.set_xticks(range(0, 23, 2))
ax.set_xticklabels([m[2:] for m in months][::2], rotation=45, fontsize=7.5)
ax.tick_params(axis="y", labelsize=8)
ax2.tick_params(axis="y", labelsize=8)
ax.grid(axis="y", color="#E3E8EF")
ax.set_ylabel("고용률 (%)", fontsize=8.5)
ax2.set_ylabel("실업률 (%)", fontsize=8.5)
for s in ax.spines.values():
    s.set_color("#CBD5E1")
for s in ax2.spines.values():
    s.set_color("#CBD5E1")
h1, l1 = ax.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1 + h2, l1 + l2, loc="upper center", ncol=2, fontsize=7.5, frameon=False, bbox_to_anchor=(0.5, -0.22))
chart_rate = save(fig, "chart_rate.png")

fig, ax = plt.subplots(figsize=(6.4, 4.6))
names = [i[0] for i in inds][::-1]
vals = [i[1] for i in inds][::-1]
colors = ["#C55A11" if v >= 0 else "#7C8AA0" for v in vals]
bars = ax.barh(names, vals, color=colors, height=0.72)
for b, v in zip(bars, vals):
    ax.text(v + (6 if v >= 0 else -6), b.get_y() + b.get_height() / 2, f"{v:+,}", va="center",
            ha="left" if v >= 0 else "right", fontsize=6.3, color="#374151")
ax.set_title("Employed persons by industry — YoY change, Nov 2025 vs Nov 2024 (천명)", fontsize=9.5, color="#1F3864", fontweight="bold")
ax.axvline(0, color="#94A3B8", lw=0.8)
ax.tick_params(axis="y", labelsize=6.6)
ax.tick_params(axis="x", labelsize=6.5)
ax.set_xlim(min(vals) - 80, max(vals) + 85)
for s in ax.spines.values():
    s.set_color("#CBD5E1")
ax.grid(axis="x", color="#E3E8EF")
chart_ind = save(fig, "chart_ind.png")

fig, ax = plt.subplots(figsize=(6.4, 3.3))
bars = ax.bar(years, annual_emp, color="#1F3864", width=0.55)
for b, v in zip(bars, annual_emp):
    ax.text(b.get_x() + b.get_width() / 2, v + 25, f"{v:,}", ha="center", va="bottom", fontsize=8, color="#1F3864")
ax.set_title("Annual employed persons (2020 → 2024, 천명)", fontsize=11, color="#1F3864", fontweight="bold")
ax.set_ylim(26800, 29150)
ax.tick_params(labelsize=8)
ax.grid(axis="y", color="#E3E8EF")
for s in ax.spines.values():
    s.set_color("#CBD5E1")
chart_annual = save(fig, "chart_annual.png")

# ---------------------------------------------------------------------------
# 01 BEFORE — PDF page render
# ---------------------------------------------------------------------------
doc = pymupdf.open(PDF)
pix = doc[0].get_pixmap(matrix=pymupdf.Matrix(2.2, 2.2))
before_pdf = os.path.join(TMP, "pdf_page1.png")
pix.save(before_pdf)
print("pdf page png", pix.width, pix.height)
pix21 = doc[20].get_pixmap(matrix=pymupdf.Matrix(2.2, 2.2))
pdf_page21 = os.path.join(TMP, "pdf_page21.png")
pix21.save(pdf_page21)


# ---------------------------------------------------------------------------
# Excel-window renderer (PIL)
# ---------------------------------------------------------------------------
def excel_chrome(d, w, h, active_tab, formula_text):
    # title bar
    d.rectangle([0, 0, w, 38], fill=(24, 92, 55))
    text(d, (16, 19), "KOSTAT_Employment_Nov2025_PDF_to_Excel_Sample.xlsx — Excel", 15, WHITE, True, "lm")
    text(d, (w - 16, 19), "AutoSave  ·  Saved", 12, (200, 230, 210), False, "rm")
    # ribbon tabs
    d.rectangle([0, 38, w, 82], fill=(243, 244, 246))
    d.line([(0, 82), (w, 82)], fill=(214, 219, 226), width=1)
    tabs = ["File", "Home", "Insert", "Page Layout", "Formulas", "Data", "Review", "View", "Help"]
    x = 16
    for t in tabs:
        col = (24, 92, 55) if t == "Home" else (55, 65, 81)
        text(d, (x, 60), t, 13, col, t == "Home", "lm")
        tw = d.textlength(t, font=F(13))
        if t == "Home":
            d.line([(x, 77), (x + tw, 77)], fill=(24, 92, 55), width=3)
        x += tw + 22
    # formula bar
    d.rectangle([0, 82, w, 112], fill=WHITE)
    d.line([(0, 112), (w, 112)], fill=(214, 219, 226), width=1)
    d.rectangle([6, 86, 64, 108], outline=(203, 213, 225), width=1, fill=WHITE)
    text(d, (35, 97), "A1", 12, (55, 65, 81), False, "mm")
    text(d, (76, 97), "fx", 13, (107, 114, 128), False, "mm")
    text(d, (100, 97), formula_text, 12, (31, 41, 55), False, "lm")
    # sheet tab bar
    ty = h - 34
    d.rectangle([0, ty, w, h], fill=(241, 243, 245))
    d.line([(0, ty), (w, ty)], fill=(203, 213, 225), width=1)
    sheets = ["README", "Dashboard", "Pivot_Summary", "Clean_Data", "Raw_Extract", "QA_Verification"]
    x = 20
    for s in sheets:
        tw = d.textlength(s, font=F(13, True)) + 28
        if s == active_tab:
            d.rectangle([x, ty + 2, x + tw, h], fill=WHITE, outline=(203, 213, 225))
            d.line([(x, h - 2), (x + tw, h - 2)], fill=(24, 92, 55), width=3)
            text(d, (x + tw / 2, ty + 17), s, 13, (24, 92, 55), True, "mm")
        else:
            text(d, (x + tw / 2, ty + 17), s, 13, (55, 65, 81), False, "mm")
        x += tw + 2
    d.rectangle([w - 120, ty + 6, w - 20, ty + 28], outline=(203, 213, 225), fill=WHITE)
    text(d, (w - 70, ty + 17), "+  New sheet", 11, (107, 114, 128), False, "mm")


def draw_grid_table(d, x0, y0, col_w, headers, rows, row_h=22, header_h=26, header_fill=(31, 56, 100),
                    header_color=WHITE, font_size=12, zebra=True, aligns=None, num_fmts=None,
                    max_rows=None, hl_rows=None):
    """Draw an Excel-like grid with column letters, row numbers, cells."""
    # column letters
    d.rectangle([x0 - 40, y0 - 24, x0 - 1, y0 - 1], fill=(241, 243, 245), outline=(203, 213, 225))
    for j, w in enumerate(col_w):
        cx = x0 + sum(col_w[:j])
        d.rectangle([cx, y0 - 24, cx + w - 1, y0 - 1], fill=(241, 243, 245), outline=(203, 213, 225))
        text(d, (cx + w / 2, y0 - 13), chr(65 + j), font_size - 1, (55, 65, 81), False, "mm")
    # header row
    for j, w in enumerate(col_w):
        cx = x0 + sum(col_w[:j])
        d.rectangle([cx, y0, cx + w - 1, y0 + header_h], fill=header_fill, outline=(203, 213, 225))
        text(d, (cx + w / 2, y0 + header_h / 2), str(headers[j]), font_size - 1, header_color, True, "mm")
    # rows
    yy = y0 + header_h
    for i, row in enumerate(rows):
        d.rectangle([x0 - 40, yy, x0 - 1, yy + row_h], fill=(241, 243, 245), outline=(203, 213, 225))
        text(d, (x0 - 20, yy + row_h / 2), str(i + 1 + (hl_rows.get("start_row", 1) if hl_rows else 1) if False else i + 1), font_size - 2, (107, 114, 128), False, "mm")
        for j, w in enumerate(col_w):
            cx = x0 + sum(col_w[:j])
            fill = WHITE
            if hl_rows and i in hl_rows.get("hl", []):
                fill = (228, 241, 238)
            elif zebra and i % 2 == 1:
                fill = (248, 250, 252)
            d.rectangle([cx, yy, cx + w - 1, yy + row_h], fill=fill, outline=(224, 230, 238))
            v = row[j] if j < len(row) else ""
            al = aligns[j] if aligns else "l"
            col = (31, 41, 55)
            if num_fmts and num_fmts[j] == "pct":
                if isinstance(v, (int, float)):
                    s = f"{v:+.1f}" if v else "0.0"
                    col = TEAL if v > 0 else (RED if v < 0 else GRAY)
                else:
                    s = str(v)
            elif isinstance(v, (int, float)):
                if num_fmts and num_fmts[j] == "int":
                    s = f"{v:,.0f}"
                elif num_fmts and num_fmts[j] == "dec":
                    s = f"{v:,.1f}"
                elif num_fmts and num_fmts[j] == "delta":
                    s = f"{v:+,.0f}" if v else "0"
                    col = TEAL if v > 0 else (RED if v < 0 else GRAY)
                elif num_fmts and num_fmts[j] == "delta1":
                    s = f"{v:+.1f}" if v else "0.0"
                    col = TEAL if v > 0 else (RED if v < 0 else GRAY)
                else:
                    s = f"{v:,}"
            else:
                s = "" if v is None else str(v)
            # clip long strings to column width
            if len(s) > 3 and d.textlength(s, font=F(font_size)) > w - 14:
                while len(s) > 1 and d.textlength(s + "…", font=F(font_size)) > w - 14:
                    s = s[:-1]
                s = s.rstrip() + "…"
            tx = cx + 8 if al == "l" else cx + w - 8
            text(d, (tx, yy + row_h / 2), s, font_size, col, False, "lm" if al == "l" else "rm")
        yy += row_h
    return yy


# ---------- Screenshot 02: Pivot_Summary view ----------
W, H = 1280, 980
img = Image.new("RGB", (W, H), WHITE)
d = ImageDraw.Draw(img)
excel_chrome(d, W, H, "Pivot_Summary",
             '=SUMIFS(Clean_Data!$I:$I, Clean_Data!$B:$B,"1. 전체 경제활동인구 총괄", Clean_Data!$C:$C,"Level", …)')

# section A title
text(d, (60, 128), "PIVOT-STYLE SUMMARY — live SUMIFS formulas on Clean_Data", 18, NAVY, True, "lm")

headers = ["Period", "취업자 (천명)", "실업자 (천명)", "경제활동참가율 (%)", "고용률 (%)", "실업률 (%)", "취업자 YoY (천명)", "고용률 YoY (%p)", "실업률 YoY (%p)"]
rows = []
for i, m in enumerate(months):
    r = 6 + i
    rows.append([m] + [("" if piv.cell(row=r, column=c).value is None else piv.cell(row=r, column=c).value) for c in range(2, 10)])
col_w = [92, 104, 100, 122, 96, 90, 118, 112, 112]
draw_grid_table(d, 60, 170, col_w, headers, rows, row_h=24, header_h=30,
                aligns=["l"] + ["r"] * 8, num_fmts=[None, "int", "int", "dec", "dec", "dec", "delta", "delta1", "delta1"],
                hl_rows={"hl": [22]})
text(d, (60, 170 + 30 + 24 * len(rows) + 22),
     "★ 2025-11 (최신): 취업자 29,046천명 (+225천명 YoY) · 고용률 63.4% (+0.2%p) · 실업률 2.2% (0.0%p)  — every cell is a formula, not a copy",
     12, TEAL, False, "lm")
img.save(os.path.join(SHOTS, "02_after_excel_pivot_summary.png"))
print("saved pivot screenshot")

# ---------- Screenshot 03: Dashboard view ----------
W, H = 1400, 1020
img = Image.new("RGB", (W, H), BG)
d = ImageDraw.Draw(img)
excel_chrome(d, W, H, "Dashboard", '=TEXT(Pivot_Summary!B28,"#,##0")&"천명"')

d.rectangle([20, 124, W - 20, 176], fill=NAVY)
text(d, (40, 150), "2025년 11월 고용동향 — Executive Dashboard", 22, WHITE, True, "lm")
text(d, (W - 40, 150), "Source: 국가데이터처 「2025년 11월 고용동향 통계표」 · live formulas on Pivot_Summary / Clean_Data", 12, (200, 214, 235), False, "rm")

cards = [
    ("취업자 (2025-11)", "29,046천명", "YoY +225천명 (+0.8%)"),
    ("고용률 (2025-11)", "63.4%", "YoY +0.2%p"),
    ("실업률 (2025-11)", "2.2%", "YoY 0.0%p"),
    ("15~64세 고용률 (OECD)", "70.2%", "YoY +0.3%p"),
]
cw = (W - 40 - 4 * 14) / 4
for i, (t, v, dl) in enumerate(cards):
    x = 20 + i * (cw + 14)
    rrect(d, [x, 190, x + cw, 316], 10, fill=WHITE, outline=(183, 195, 208))
    d.rectangle([x, 190, x + cw, 222], fill=NAVY)
    d.rounded_rectangle([x, 190, x + cw, 222], radius=10, fill=NAVY)
    d.rectangle([x, 210, x + cw, 222], fill=NAVY)
    text(d, (x + cw / 2, 206), t, 13, WHITE, True, "mm")
    text(d, (x + cw / 2, 258), v, 34, NAVY, True, "mm")
    text(d, (x + cw / 2, 296), dl, 13, TEAL, True, "mm")

# charts 2x2
chart_boxes = [(20, 334, chart_emp), (W // 2 + 7, 334, chart_rate), (20, 664, chart_ind), (W // 2 + 7, 664, chart_annual)]
for (cx, cy, path) in chart_boxes:
    cw2 = W // 2 - 27
    ch2 = 318
    rrect(d, [cx, cy, cx + cw2, cy + ch2], 10, fill=WHITE, outline=(203, 213, 225))
    im = Image.open(path).convert("RGB")
    ratio = min((cw2 - 24) / im.width, (ch2 - 20) / im.height)
    im = im.resize((int(im.width * ratio), int(im.height * ratio)), Image.LANCZOS)
    img.paste(im, (cx + (cw2 - im.width) // 2, cy + (ch2 - im.height) // 2))
img.save(os.path.join(SHOTS, "03_after_excel_dashboard.png"))
print("saved dashboard screenshot")


# ---------- Screenshot 04 (bonus): Clean_Data view ----------
W, H = 1280, 720
img = Image.new("RGB", (W, H), WHITE)
d = ImageDraw.Draw(img)
excel_chrome(d, W, H, "Clean_Data",
             'Clean_Data  ·  16,059 rows  ·  filter-ready table (Table_ID, Table, Kind, Measure, Group, Period, Period_Type, Unit, Value, Page)')
# build 22 sample rows from tidy: Table 1, Level, 2025-01..2025-02 all measures + a few others
samp = []
for r in range(2, 16061):
    tid = wbv["Clean_Data"].cell(row=r, column=1).value
    tbl = wbv["Clean_Data"].cell(row=r, column=2).value
    kind = wbv["Clean_Data"].cell(row=r, column=3).value
    meas = wbv["Clean_Data"].cell(row=r, column=4).value
    grp = wbv["Clean_Data"].cell(row=r, column=5).value
    per = wbv["Clean_Data"].cell(row=r, column=6).value
    pty = wbv["Clean_Data"].cell(row=r, column=7).value
    unit = wbv["Clean_Data"].cell(row=r, column=8).value
    val = wbv["Clean_Data"].cell(row=r, column=9).value
    pg = wbv["Clean_Data"].cell(row=r, column=10).value
    if tid == "T01" and kind == "Level" and per == "2025-11":
        samp.append([tid, tbl, kind, meas, grp, per, pty, unit, val, pg])
    if len(samp) >= 16:
        break
for r in range(2, 16061):
    if len(samp) >= 24:
        break
    tid = wbv["Clean_Data"].cell(row=r, column=1).value
    if tid == "T03" and wbv["Clean_Data"].cell(row=r, column=6).value == "2025-11" and wbv["Clean_Data"].cell(row=r, column=3).value == "Level":
        samp.append([wbv["Clean_Data"].cell(row=r, column=c).value for c in range(1, 11)])

headers = ["Table_ID", "Table", "Kind", "Measure", "Group", "Period", "Period_Type", "Unit", "Value", "Page"]
col_w = [70, 208, 66, 122, 68, 76, 76, 42, 66, 44]
text(d, (60, 126), "Clean_Data — tidy long table: one row per printed figure (filter / pivot / Google-Sheets ready)", 15, NAVY, True, "lm")
draw_grid_table(d, 60, 162, col_w, headers, samp, row_h=22, header_h=26, font_size=11,
                aligns=["l", "l", "l", "l", "l", "l", "l", "l", "r", "r"],
                num_fmts=[None, None, None, None, None, None, None, None, "dec" if isinstance(samp[0][8], float) else "int", None])
img.save(os.path.join(SHOTS, "04_after_excel_clean_data.png"))
print("saved clean_data screenshot")

# ===========================================================================
# GIG IMAGES 1280x769
# ===========================================================================
GW, GH = 1280, 769


def paste_thumb(base, path, box, border=True, shadow=True):
    x, y, w, h = box
    im = Image.open(path).convert("RGB")
    ratio = min(w / im.width, h / im.height)
    im = im.resize((max(1, int(im.width * ratio)), max(1, int(im.height * ratio))), Image.LANCZOS)
    ox, oy = x + (w - im.width) // 2, y + (h - im.height) // 2
    if shadow:
        sh = Image.new("RGBA", base.size, (0, 0, 0, 0))
        sd = ImageDraw.Draw(sh)
        sd.rounded_rectangle([ox - 4, oy - 4, ox + im.width + 4, oy + im.height + 8], 10, fill=(0, 0, 0, 90))
        sh = sh.filter(ImageFilter.GaussianBlur(10))
        base.paste(Image.alpha_composite(base.convert("RGBA"), sh).convert("RGB"))
    base.paste(im, (ox, oy))
    if border:
        dd = ImageDraw.Draw(base)
        dd.rectangle([ox - 1, oy - 1, ox + im.width, oy + im.height], outline=(255, 255, 255), width=2)
    return ox, oy, im.width, im.height


# ---------- GIG 1: cover ----------
img = vgrad(GW, GH, (13, 30, 58), (26, 62, 104))
for cx, cy, r, c in [(1180, 60, 200, (34, 78, 124)), (40, 730, 180, (20, 52, 92))]:
    ov = Image.new("RGBA", (GW, GH), (0, 0, 0, 0))
    ImageDraw.Draw(ov).ellipse([cx - r, cy - r, cx + r, cy + r], fill=c + (90,))
    img = Image.alpha_composite(img.convert("RGBA"), ov).convert("RGB")
d = ImageDraw.Draw(img)

d.rounded_rectangle([48, 40, 68, 60], 4, fill=TEAL_L)
text(d, (78, 50), "CozyPaperStudio", 17, (210, 225, 240), True, "lm")
text(d, (60 + 610, 50), "", 14, (160, 185, 215), False, "rm")
text(d, (GW - 40, 50), "Fiverr @cozypaperstudio", 14, (160, 185, 215), False, "rm")

text(d, (48, 96), "PDF → Excel", 78, WHITE, True, "la")
text(d, (48, 186), "that does the work.", 46, TEAL_L, True, "la")
text(d, (50, 248), "42-page report → clean data, live pivot & dashboard", 20, (205, 222, 240), False, "la")

chips = ["42 pages parsed", "16,059 figures", "0 mismatches vs official Excel"]
x = 48
for c in chips:
    tw = d.textlength(c, font=F(16, True)) + 26
    rrect(d, [x, 296, x + tw, 334], 19, fill=(26, 70, 110), outline=TEAL_L, width=2)
    text(d, (x + tw / 2, 315), c, 16, WHITE, True, "mm")
    x += tw + 10

# left: deliverables
text(d, (48, 412), "What you receive", 18, TEAL_L, True, "la")
text(d, (48, 444), "• cleaned .xlsx — data + pivot + charts\n• Google Sheet version on request\n• raw extract sheet for audit & traceability\n• source PDF figures 100% matched to official Excel", 17, (220, 232, 245), False, "la")

# right: BEFORE card
bx, by, bw, bh = 662, 92, 196, 236
rrect(d, [bx - 8, by - 8, bx + bw + 8, by + bh + 30], 12, fill=(10, 26, 48), outline=(90, 120, 160), width=2)
paste_thumb(img, before_pdf, (bx, by, bw, bh), border=False, shadow=False)
d = ImageDraw.Draw(img)
text(d, (bx + bw / 2, by + bh + 12), "BEFORE — 42-page PDF", 13, (190, 210, 235), True, "mm")
# arrow
text(d, (bx + bw + 26, by + bh / 2), "→", 44, TEAL_L, True, "mm")
# AFTER card
ax_, ay_, aw, ah = bx + bw + 54, 92, 330, 236
rrect(d, [ax_ - 8, ay_ - 8, ax_ + aw + 8, ay_ + ah + 30], 12, fill=(240, 246, 252), outline=TEAL_L, width=3)
paste_thumb(img, os.path.join(SHOTS, "03_after_excel_dashboard.png"), (ax_, ay_, aw, ah), border=False, shadow=False)
d = ImageDraw.Draw(img)
text(d, (ax_ + aw / 2, ay_ + ah + 12), "AFTER — clean Excel + live dashboard", 13, TEAL_L, True, "mm")

# right: pivot card below
px, py, pw, ph = 662, 392, 578, 246
rrect(d, [px - 8, py - 8, px + pw + 8, py + ph + 30], 12, fill=(10, 26, 48), outline=(90, 120, 160), width=2)
paste_thumb(img, os.path.join(SHOTS, "02_after_excel_pivot_summary.png"), (px, py, pw, ph), border=False, shadow=False)
d = ImageDraw.Draw(img)
text(d, (px + pw / 2, py + ph + 12), "Pivot-style summary — live SUMIFS formulas (updates automatically)", 13, (190, 210, 235), True, "mm")

# footer
d.rectangle([0, GH - 54, GW, GH], fill=(8, 20, 38))
text(d, (48, GH - 27), "Former bank IT 10+ yrs · Korean / Japanese documents welcome · 100% accuracy-checked", 17, WHITE, True, "lm")
text(d, (GW - 40, GH - 27), "Basic $45 · Standard $95 · Premium $199", 17, TEAL_L, True, "rm")
img.save(os.path.join(GIGS, "01_cover_before_after.png"))
print("gig1 saved")

# ---------- GIG 2: what you get ----------
img = vgrad(GW, GH, (244, 248, 252), (228, 238, 246))
d = ImageDraw.Draw(img)
d.rectangle([0, 0, GW, 92], fill=NAVY)
text(d, (48, 46), "What you get — one workbook, three views", 36, WHITE, True, "lm")
text(d, (GW - 48, 46), "PDF → Excel automation", 18, TEAL_L, True, "rm")

# big dashboard thumb left
dx, dy, dw, dh = 40, 122, 720, 520
sh = Image.new("RGBA", (GW, GH), (0, 0, 0, 0))
ImageDraw.Draw(sh).rounded_rectangle([dx - 6, dy - 6, dx + dw + 6, dy + dh + 10], 14, fill=(0, 0, 0, 70))
img = Image.alpha_composite(img.convert("RGBA"), sh.filter(ImageFilter.GaussianBlur(8))).convert("RGB")
d = ImageDraw.Draw(img)
paste_thumb(img, os.path.join(SHOTS, "03_after_excel_dashboard.png"), (dx, dy, dw, dh), border=True, shadow=False)
d = ImageDraw.Draw(img)
# callouts
calls = [
    ((dx + 300, dy - 16), "KPI cards = live formulas"),
    ((dx + 250, dy + 170), "native Excel charts"),
    ((dx + 170, dy + 336), "industry YoY pivot"),
]
for (cx, cy), s in calls:
    tw = d.textlength(s, font=F(15, True)) + 24
    rrect(d, [cx - tw / 2, cy - 16, cx + tw / 2, cy + 16], 16, fill=ORANGE)
    text(d, (cx, cy), s, 15, WHITE, True, "mm")

# right bullets
bx = 800
items = [
    ("Tidy data sheet", "16,059 rows — filter, sort, pivot or upload straight to Google Sheets."),
    ("Live pivot summary", "SUMIFS formulas by month, year, industry and age group. Data changes → summary follows."),
    ("Native charts & KPI", "4 editable Excel charts + KPI cards (no static images)."),
    ("Raw extract kept", "Every printed line preserved as extracted, blanks included — easy audit."),
    ("Any PDF, not just this one", "Statements, invoices, reports, price lists, catalogs — scanned PDFs welcome too."),
]
y = 122
for i, (t, s) in enumerate(items):
    d.ellipse([bx, y + 4, bx + 30, y + 34], fill=TEAL)
    text(d, (bx + 15, y + 19), str(i + 1), 16, WHITE, True, "mm")
    text(d, (bx + 44, y + 2), t, 21, NAVY, True, "la")
    hgt = text(d, (bx + 44, y + 32), s, 15, (60, 72, 88), False, "la", max_width=400)
    y += 62 + hgt

d.rectangle([0, GH - 56, GW, GH], fill=NAVY)
text(d, (48, GH - 28), "Excel · Google Sheets · LibreOffice  |  .xlsx + Google Sheet link on request", 18, WHITE, True, "lm")
text(d, (GW - 48, GH - 28), "2–5 day delivery", 18, TEAL_L, True, "rm")
img.save(os.path.join(GIGS, "02_what_you_get.png"))
print("gig2 saved")

# ---------- GIG 3: process + accuracy ----------
img = vgrad(GW, GH, (13, 30, 58), (24, 56, 96))
d = ImageDraw.Draw(img)
text(d, (48, 48), "3 steps. 100% checked.", 46, WHITE, True, "lm")
text(d, (48, 98), "No copy-paste. No missing rows. The numbers are verified against the source.", 20, (190, 212, 236), False, "lm")

steps = [
    ("1", "Send your PDF", "One file or 100 pages — tell me what you need: raw table, cleaned sheet, or a repeating workflow."),
    ("2", "I extract & clean", "Table-structure detection, merged headers, continuation labels, units, blanks — then a page-by-page QA check."),
    ("3", "You get a working file", "Tidy data + pivot summary + charts in .xlsx (or Google Sheet). Formulas, not dead numbers."),
]
sw = 380
for i, (n, t, s) in enumerate(steps):
    x = 48 + i * (sw + 22)
    rrect(d, [x, 152, x + sw, 396], 16, fill=(20, 48, 84), outline=(70, 105, 150), width=2)
    d.ellipse([x + 24, 176, x + 84, 236], fill=TEAL)
    text(d, (x + 54, 206), n, 30, WHITE, True, "mm")
    text(d, (x + 24, 256), t, 25, WHITE, True, "la")
    text(d, (x + 24, 296), s, 16, (196, 215, 235), False, "la", max_width=sw - 48)
    if i < 2:
        text(d, (x + sw + 11, 274), "›", 40, TEAL_L, True, "mm")

# QA badge
rrect(d, [48, 430, 620, 600], 18, fill=(240, 248, 245), outline=TEAL_L, width=3)
text(d, (80, 462), "VERIFIED against KOSTAT's official Excel", 17, TEAL, True, "la")
text(d, (80, 500), "16,059 / 16,059", 54, NAVY, True, "la")
text(d, (80, 566), "printed figures matched (0 mismatches) · 1,738 rows · 42 pages", 17, (60, 72, 88), False, "la")

# second badge: sample stats
rrect(d, [650, 430, GW - 48, 600], 18, fill=(20, 48, 84), outline=(70, 105, 150), width=2)
text(d, (680, 462), "In this sample", 17, TEAL_L, True, "la")
lines = ["42-page PDF with no table lines → parsed by word coordinates",
         "16,059 tidy rows + 1,738 raw lines kept for audit",
         "6 sheets: README · Dashboard · Pivot_Summary · Clean_Data · Raw_Extract · QA_Verification"]
yy = 494
for ln in lines:
    d.ellipse([682, yy + 6, 694, yy + 18], fill=TEAL_L)
    hgt = text(d, (706, yy), ln, 15, (220, 232, 245), False, "la", max_width=510)
    yy += max(24, hgt + 6)

# pricing strip
pk = [("BASIC  $45", "1 PDF ≤ 20 pages → clean .xlsx"), ("STANDARD  $95", "up to 5 PDFs + formulas & cleanup"),
      ("PREMIUM  $199", "repeating workflow: Apps Script / VBA + dashboard")]
for i, (a, b) in enumerate(pk):
    x = 48 + i * (392 + 4)
    rrect(d, [x, 630, x + 390, 704], 12, fill=(26, 70, 110), outline=TEAL_L, width=2)
    text(d, (x + 20, 654), a, 21, WHITE, True, "la")
    text(d, (x + 20, 682), b, 14, (190, 212, 236), False, "la")

d.rectangle([0, GH - 46, GW, GH], fill=(8, 20, 38))
text(d, (48, GH - 23), "Source in this sample: 국가데이터처 「2025년 11월 고용동향 통계표」 (public data, 공공누리 출처표시) · not affiliated", 14, (160, 185, 215), False, "lm")
text(d, (GW - 48, GH - 23), "Korean / Japanese PDFs welcome", 15, TEAL_L, True, "rm")
img.save(os.path.join(GIGS, "03_process_and_qa.png"))
print("gig3 saved")
