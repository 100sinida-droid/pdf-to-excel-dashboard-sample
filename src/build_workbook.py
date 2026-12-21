#!/usr/bin/env python3
"""Build the portfolio workbook (PDF -> cleaned Excel + pivot + dashboard).

Inputs : parsed_rows.json (parse_pdf.py), qa_report.json (qa_verify.py)
Output : ../KOSTAT_Employment_Nov2025_PDF_to_Excel_Sample.xlsx
"""
import json
import re
from collections import OrderedDict

import xlsxwriter

OUT = "../KOSTAT_Employment_Nov2025_PDF_to_Excel_Sample.xlsx"
SOURCE_URL = "https://mods.go.kr/board.es?act=view&bid=210&list_no=442326&mid=a10301030200"
SOURCE_TITLE = "국가데이터처(통계청) 「2025년 11월 고용동향 통계표」 (2025-12-10 공표, 42쪽)"

pages = json.load(open("parsed_rows.json", encoding="utf-8"))
qa = json.load(open("qa_report.json", encoding="utf-8"))

# ---------------------------------------------------------------------------
# Column definitions per PDF page
# ---------------------------------------------------------------------------
TYPE_A_LEVEL = [
    ("15세 이상 인구", "천명"), ("경제활동인구", "천명"), ("취업자", "천명"), ("실업자", "천명"),
    ("비경제활동인구", "천명"), ("경제활동참가율", "%"), ("고용률", "%"), ("실업률", "%"),
    ("실업률(계절조정)", "%"),
]
TYPE_A_CHANGE = [(n, "%p" if u == "%" else u) for n, u in TYPE_A_LEVEL[:8]]

T2 = ["전체", "15~29세", "15~19세", "20~29세", "30~39세", "40~49세", "50~59세", "60세 이상", "65세 이상", "70세 이상", "75세 이상"]
T3A = ["전체", "농림어업", "광공업", "제조업", "사회간접자본 및 기타서비스업", "전기·가스", "수도·하수·폐기물", "건설업",
       "도매 및 소매업", "운수 및 창고업", "숙박 및 음식점업"]
T3B = ["정보통신업", "금융 및 보험업", "부동산업", "전문·과학 및 기술서비스업", "사업시설 관리·사업지원 및 임대서비스업",
       "공공행정·국방 및 사회보장 행정", "교육서비스업", "보건업 및 사회복지서비스업", "예술·스포츠 및 여가관련 서비스업",
       "협회 및 단체·수리 및 기타 개인서비스업", "가구 내 고용활동", "국제 및 외국기관"]
T4 = ["전체", "관리자", "전문가 및 관련 종사자", "사무 종사자", "서비스 종사자", "판매 종사자", "농림어업 숙련 종사자",
      "기능원 및 관련 기능 종사자", "장치·기계조작 및 조립 종사자", "단순노무 종사자"]
T5 = ["전체", "비임금근로자", "고용원 있는 자영업자", "고용원 없는 자영업자", "무급가족종사자", "임금근로자", "상용", "임시", "일용"]
T6 = ["전체", "일시휴직", "1~17시간", "18~35시간", "36~52시간", "53시간 이상", "36시간 미만", "36시간 이상", "주당평균취업시간"]
T7 = ["전체", "15~64세", "15~29세", "15~19세", "20~29세", "30~39세", "40~49세", "50~59세", "60세 이상", "65세 이상", "70세 이상", "75세 이상"]
T8 = ["전체", "15~29세", "15~19세", "20~29세", "30~39세", "40~49세", "50~59세", "60세 이상", "65세 이상", "70세 이상"]
T9 = ["전체", "15~64세", "15~29세", "15~19세", "20~29세", "30~39세", "40~49세", "50~59세", "60세 이상", "65세 이상", "70세 이상"]
T10 = [("실업자", "전체", "천명"), ("실업자", "중학교 졸업 이하", "천명"), ("실업자", "고등학교 졸업", "천명"), ("실업자", "대학 졸업 이상", "천명"),
       ("실업률", "전체", "%"), ("실업률", "중학교 졸업 이하", "%"), ("실업률", "고등학교 졸업", "%"), ("실업률", "대학 졸업 이상", "%")]
T11 = [("15세 이상 인구(계절조정)", "천명"), ("경제활동인구(계절조정)", "천명"), ("취업자(계절조정)", "천명"), ("실업자(계절조정)", "천명"),
       ("비경제활동인구(계절조정)", "천명"), ("경제활동참가율(계절조정)", "%"), ("고용률(계절조정)", "%"), ("실업률(계절조정)", "%")]
T12 = [("고용보조지표1", "%"), ("시간관련 추가취업 가능자", "천명"), ("고용보조지표2", "%"), ("잠재 경제활동인구", "천명"),
       ("잠재 취업가능자", "천명"), ("잠재 구직자", "천명"), ("고용보조지표3(확장실업률)", "%")]
T13 = TYPE_A_LEVEL[:8]


def page_def(pn, page):
    """Return dict(table_id, table, kind, cols=[(group, measure, unit)], period_override, page_group)."""
    title = page["title"].strip()
    unit = page["unit"]
    is_change = "증감" in title
    kind = "Level"
    if is_change:
        kind = "Prev-period Change" if "전월(기)대비" in unit else "YoY Change"
    base_title = title.replace(" 증감", "").strip()

    if pn in (1, 2):
        cols = [(("전체" if not is_change else "전체"), n, u) for n, u in (TYPE_A_CHANGE if is_change else TYPE_A_LEVEL)]
        return dict(tid="T01", table="1. 전체 경제활동인구 총괄", kind=kind, cols=cols, title=title)
    if 3 <= pn <= 14:
        m = re.search(r"\((.*?)\)", base_title)
        age = m.group(1).replace("60세이상", "60세 이상") if m else ""
        pure = base_title.split("(")[0].strip()  # "1-1. 연령별 경제활동인구 총괄"
        tname = f"1-1. 연령별 경제활동인구 총괄 ({age})"
        cols = [(age, n, u) for n, u in (TYPE_A_CHANGE if is_change else TYPE_A_LEVEL)]
        return dict(tid="T01A_" + re.sub(r"\D", "", age), table=tname, kind=kind, cols=cols, title=title)
    if 15 <= pn <= 18:
        m = re.search(r"\((.*?)\)", base_title)
        g = m.group(1) if m else ""
        tname = f"1-2. 성별 경제활동인구 총괄 ({g})"
        cols = [(g, n, u) for n, u in (TYPE_A_CHANGE if is_change else TYPE_A_LEVEL)]
        return dict(tid="T01B_" + ("M" if g == "남자" else "F"), table=tname, kind=kind, cols=cols, title=title)
    if pn in (19, 20):
        cols = [("전체" if g == "전체" else g, "취업자", "천명") for g in T2]
        return dict(tid="T02", table="2. 연령계층별 취업자", kind=kind, cols=cols, title=title)
    if pn in (21, 23):
        cols = [(g, "취업자", "천명") for g in T3A]
        return dict(tid="T03", table="3. 산업별 취업자", kind=kind, cols=cols, title=title)
    if pn in (22, 24):
        cols = [(g, "취업자", "천명") for g in T3B]
        return dict(tid="T03", table="3. 산업별 취업자", kind=kind, cols=cols, title=title)
    if pn in (25, 26):
        cols = [(g, "취업자", "천명") for g in T4]
        return dict(tid="T04", table="4. 직업별 취업자", kind=kind, cols=cols, title=title)
    if pn in (27, 28):
        cols = [(g, "취업자", "천명") for g in T5]
        return dict(tid="T05", table="5. 종사상지위별 취업자", kind=kind, cols=cols, title=title)
    if pn in (29, 30):
        cols = [(g, "주당평균취업시간" if g == "주당평균취업시간" else "취업자",
                 "시간" if g == "주당평균취업시간" else "천명") for g in T6]
        return dict(tid="T06", table="6. 취업시간대별 취업자", kind=kind, cols=cols, title=title)
    if pn in (31, 32):
        cols = [(g, "고용률", "%p" if is_change else "%") for g in T7]
        return dict(tid="T07", table="7. 연령계층별 고용률", kind=kind, cols=cols, title=title)
    if pn in (33, 34):
        cols = [(g, "실업자", "천명") for g in T8]
        return dict(tid="T08", table="8. 연령계층별 실업자", kind=kind, cols=cols, title=title)
    if pn in (35, 36):
        cols = [(g, "실업률", "%p" if is_change else "%") for g in T9]
        return dict(tid="T09", table="9. 연령계층별 실업률", kind=kind, cols=cols, title=title)
    if pn in (37, 38):
        cols = [(g, m, ("%p" if is_change else "%") if u == "%" else u) for m, g, u in T10]
        return dict(tid="T10", table="10. 교육정도별 실업자 및 실업률", kind=kind, cols=cols, title=title)
    if pn in (39, 40):
        cols = [(("전체 (계절조정)"), n, ("%p" if is_change and u == "%" else u)) for n, u in T11]
        return dict(tid="T11", table="11. 전체 경제활동인구(계절조정) 총괄", kind=kind, cols=cols, title=title)
    if pn == 41:
        cols = [("전체", n, u) for n, u in T12]
        return dict(tid="T12", table="12. 고용보조지표", kind=kind, cols=cols, title=title)
    if pn == 42:
        return dict(tid="T13", table="13. 시도별 경제활동인구 총괄(2025. 11월)", kind="Level", cols=None, title=title)
    raise ValueError(pn)


tidy = []     # Clean_Data rows
raw_rows = []  # Raw_Extract rows
colname_rows = {}

for page in pages:
    pn = page["page"]
    pd = page_def(pn, page)
    cols = pd["cols"]
    ncols = len(page["columns"])
    if pn == 42:
        names = [n for n, _ in T13]
        units = [u for _, u in T13]
        assert len(names) == ncols
    else:
        assert len(cols) == ncols, f"page {pn}: def {len(cols)} vs detected {ncols}"
        names = [c[1] for c in cols]
        units = [c[2] for c in cols]
    colname_rows[pn] = " | ".join(names)
    for r in page["rows"]:
        period = r["period"]
        ptype = "Point" if pn == 42 else ("Annual" if re.fullmatch(r"\d{4}", period) else ("Quarterly" if " Q" in period else ("Monthly" if re.fullmatch(r"\d{4}-\d{2}", period) else "Point")))
        if pn == 42:
            period = "2025-11"
        cells = r["cells"]
        raw_rows.append([pn, pd["table"], page["unit"], r["label_raw"], period, r["period_raw"]] +
                        ["" if c is None else c for c in cells] + [""] * (12 - len(cells)) + [colname_rows[pn]])
        for j, val in enumerate(cells):
            if val is None:
                continue
            if pn == 42:
                group, measure, unit = r["label_raw"], names[j], units[j]
            else:
                group, measure, unit = cols[j]
            tidy.append([pd["tid"], pd["table"], pd["kind"], measure, group, period, ptype, unit, val, pn])

print("tidy rows:", len(tidy), "raw rows:", len(raw_rows))

# ---------------------------------------------------------------------------
# Workbook + formats
# ---------------------------------------------------------------------------
wb = xlsxwriter.Workbook(OUT)
wb.set_properties({
    "title": "KOSTAT Nov 2025 Employment Trend — PDF to Excel sample",
    "subject": "PDF to Excel conversion & spreadsheet automation portfolio sample",
    "author": "CozyPaperStudio (Fiverr @cozypaperstudio)",
    "company": "CozyPaperStudio",
    "comments": "Source: KOSTAT (국가데이터처) 2025.11 고용동향 통계표, public release.",
})

NAVY = "#1F3864"
TEAL = "#1F7A6D"
ORANGE = "#C55A11"
LIGHT = "#EEF3F8"
LIGHT2 = "#E4F1EE"
GRAY = "#6B7280"
WHITE = "#FFFFFF"

f_title = wb.add_format({"bold": True, "font_size": 20, "font_color": NAVY, "font_name": "맑은 고딕"})
f_sub = wb.add_format({"font_size": 11, "font_color": GRAY, "font_name": "맑은 고딕"})
f_h1 = wb.add_format({"bold": True, "font_size": 14, "font_color": WHITE, "bg_color": NAVY, "font_name": "맑은 고딕", "align": "left", "valign": "vcenter", "indent": 1})
f_h2 = wb.add_format({"bold": True, "font_size": 12, "font_color": NAVY, "bottom": 2, "bottom_color": TEAL, "font_name": "맑은 고딕"})
f_head = wb.add_format({"bold": True, "font_color": WHITE, "bg_color": NAVY, "border": 1, "border_color": "#B7C3D0", "align": "center", "valign": "vcenter", "text_wrap": True, "font_name": "맑은 고딕", "font_size": 10})
f_head_teal = wb.add_format({"bold": True, "font_color": WHITE, "bg_color": TEAL, "border": 1, "border_color": "#B7C3D0", "align": "center", "valign": "vcenter", "text_wrap": True, "font_name": "맑은 고딕", "font_size": 10})
f_cell = wb.add_format({"border": 1, "border_color": "#D5DCE4", "font_name": "맑은 고딕", "font_size": 10, "valign": "vcenter"})
f_cell_wrap = wb.add_format({"border": 1, "border_color": "#D5DCE4", "font_name": "맑은 고딕", "font_size": 10, "valign": "vcenter", "text_wrap": True})
f_cell_c = wb.add_format({"border": 1, "border_color": "#D5DCE4", "font_name": "맑은 고딕", "font_size": 10, "align": "center", "valign": "vcenter"})
f_num = wb.add_format({"border": 1, "border_color": "#D5DCE4", "font_name": "맑은 고딕", "font_size": 10, "num_format": "#,##0.###;(#,##0.###)", "valign": "vcenter"})
f_num0 = wb.add_format({"border": 1, "border_color": "#D5DCE4", "font_name": "맑은 고딕", "font_size": 10, "num_format": "#,##0;(#,##0)", "valign": "vcenter"})
f_num1 = wb.add_format({"border": 1, "border_color": "#D5DCE4", "font_name": "맑은 고딕", "font_size": 10, "num_format": "#,##0.0;(#,##0.0)", "valign": "vcenter"})
f_delta = wb.add_format({"border": 1, "border_color": "#D5DCE4", "font_name": "맑은 고딕", "font_size": 10, "num_format": "+#,##0.0;(#,##0.0);0.0", "valign": "vcenter"})
f_delta0 = wb.add_format({"border": 1, "border_color": "#D5DCE4", "font_name": "맑은 고딕", "font_size": 10, "num_format": "+#,##0;(#,##0);0", "valign": "vcenter"})
f_total = wb.add_format({"bold": True, "bg_color": LIGHT, "border": 2, "border_color": NAVY, "font_name": "맑은 고딕", "font_size": 10, "num_format": "#,##0;(#,##0)"})
f_lbl = wb.add_format({"bold": True, "font_name": "맑은 고딕", "font_size": 10, "font_color": NAVY, "valign": "top"})
f_txt = wb.add_format({"font_name": "맑은 고딕", "font_size": 10, "text_wrap": True, "valign": "top"})
f_txt_b = wb.add_format({"font_name": "맑은 고딕", "font_size": 10, "text_wrap": True, "valign": "top", "bold": True, "font_color": NAVY})
f_kpi_title = wb.add_format({"bold": True, "font_size": 11, "font_color": WHITE, "bg_color": NAVY, "align": "center", "valign": "vcenter", "font_name": "맑은 고딕"})
f_kpi_val = wb.add_format({"bold": True, "font_size": 24, "font_color": NAVY, "bg_color": "#F4F8FC", "align": "center", "valign": "vcenter", "border": 1, "border_color": "#B7C3D0", "font_name": "맑은 고딕"})
f_kpi_delta = wb.add_format({"font_size": 10, "font_color": TEAL, "bg_color": "#F4F8FC", "align": "center", "valign": "vcenter", "border": 1, "border_color": "#B7C3D0", "font_name": "맑은 고딕"})
f_big_lbl = wb.add_format({"bold": True, "font_size": 11, "font_color": NAVY, "font_name": "맑은 고딕", "valign": "vcenter"})
f_note = wb.add_format({"font_size": 9, "font_color": GRAY, "font_name": "맑은 고딕", "text_wrap": True, "valign": "top"})

# ---------------------------------------------------------------------------
# 1. README
# ---------------------------------------------------------------------------
ws = wb.add_worksheet("README")
ws.hide_gridlines(2)
ws.set_column("A:A", 2)
ws.set_column("B:B", 26)
ws.set_column("C:C", 110)
ws.set_row(1, 34)
ws.write("B2", "PDF → Excel / Google Sheets Automation — Portfolio Sample", f_title)
ws.write("B3", "CozyPaperStudio · Fiverr @cozypaperstudio · Sample built from a public Korean government PDF (0 cost, public data)", f_sub)

rows = [
    ("Source document", f"{SOURCE_TITLE} — 국가데이터처(통계청) 보도자료 첨부 통계표 PDF (42 pages, 1,738 printed data rows, 16,059 numeric figures)."),
    ("Source URL", SOURCE_URL),
    ("What it is", "A 42-page statistical PDF with NO ruled table lines (merged headers, multi-row column titles, skipped/blank cells, continuation labels like '4/4' and '12'). This workbook is the cleaned, structured output."),
    ("", ""),
    ("SHEET GUIDE", ""),
    ("Dashboard", "4 KPI cards + 4 native Excel charts (monthly employed/unemployed, employment & unemployment rate, industry YoY change, annual trend). All numbers are live formulas linked to Pivot_Summary / Clean_Data."),
    ("Pivot_Summary", "Pivot-style summary built with live SUMIFS formulas: (A) monthly headline indicators 2024-01→2025-11 with YoY columns, (B) annual 2020→2024, (C) all 21 industries Nov-2025 vs Nov-2024 sorted by YoY, (D) age-group employment & employment rate with YoY."),
    ("Clean_Data", "Tidy long table: one row per number (Table_ID, Table, Kind, Measure, Group, Period, Period_Type, Unit, Value, Page). Filter-ready Excel Table; pivot-ready for Google Sheets / Excel."),
    ("Raw_Extract", "원자료 — every printed line exactly as extracted from each PDF page (Label_Printed, Period, V1..V12). Blank / '-' cells are kept blank."),
    ("QA_Verification", "Page-by-page audit against KOSTAT's own official Excel file (ssec2511(통계표).xlsx). Every rounded printed figure was compared: 16,059 / 16,059 matched, 0 mismatches."),
    ("", ""),
    ("HOW IT WAS BUILT", "Python (PyMuPDF word-coordinate extraction → column clustering by right-aligned x-edges → period state machine for continuation labels → tidy transform) → xlsxwriter workbook with native Excel charts, tables and live SUMIFS formulas. No manual copy-paste."),
    ("Automation you can ask for", "Any PDF / statement / report / invoice / catalog → structured Excel or Google Sheet; or an Apps Script / VBA / Python workflow that repeats the job for you on schedule."),
    ("", ""),
    ("NOTES", "· '실업률(계절조정)' is the parenthetical column in Table 1 (seasonally adjusted unemployment rate).  · Units: 천명 = thousand persons, % , %p = percentage-point change, 시간 = hours.  · PDF prints rounded values (천명 → integer, % → 1 decimal); official unrounded values are in the source Excel and were used only to verify rounding.  · 공공누리 공공저작물 출처표시 조건에 따라 이용; 본 자료는 포트폴리오 샘플이며 국가데이터처와 무관합니다."),
]
r = 5
for k, v in rows:
    if k == "":
        if v:
            ws.write(r, 1, v, f_txt)
        r += 1
        continue
    if k in ("SHEET GUIDE", "HOW IT WAS BUILT"):
        ws.merge_range(r, 1, r, 2, k, f_h2)
        r += 1
        if v:
            ws.merge_range(r, 1, r, 2, v, f_txt)
            ws.set_row(r, 34)
            r += 1
        continue
    if k == "NOTES":
        ws.merge_range(r, 1, r, 2, "NOTES", f_h2)
        r += 1
        ws.merge_range(r, 1, r, 2, v, f_txt)
        ws.set_row(r, 60)
        r += 1
        continue
    ws.write(r, 1, k, f_lbl)
    ws.write(r, 2, v, f_txt)
    ws.set_row(r, 34 if len(v) > 100 else 18)
    r += 1

# ---------------------------------------------------------------------------
# 2. Dashboard (built after Pivot_Summary cell addresses are known)
#    -> reserve sheet first, write later
# ---------------------------------------------------------------------------
ws_dash = wb.add_worksheet("Dashboard")
ws_piv = wb.add_worksheet("Pivot_Summary")
ws_clean = wb.add_worksheet("Clean_Data")
ws_raw = wb.add_worksheet("Raw_Extract")
ws_qa = wb.add_worksheet("QA_Verification")

# ---------------------------------------------------------------------------
# Pivot_Summary (formula-driven)
# ---------------------------------------------------------------------------
ws_piv.hide_gridlines(2)
ws_piv.set_column("A:A", 22)
ws_piv.set_column("B:I", 15)
ws_piv.set_column("J:J", 2)

CLEAN = "Clean_Data"
VAL = f"{CLEAN}!$I:$I"
CRIT_T = f"{CLEAN}!$B:$B"
CRIT_K = f"{CLEAN}!$C:$C"
CRIT_M = f"{CLEAN}!$D:$D"
CRIT_G = f"{CLEAN}!$E:$E"
CRIT_P = f"{CLEAN}!$F:$F"
CRIT_U = f"{CLEAN}!$H:$H"

# lookup dict for cached values
from collections import defaultdict
lookup = {}
for t in tidy:
    key = (t[1], t[2], t[3], t[4], t[5])
    lookup[key] = t[8]

def sif(table, kind, measure, group, period, unit=None):
    parts = [VAL,
             f'{CRIT_T},"{table}"', f'{CRIT_K},"{kind}"', f'{CRIT_M},"{measure}"',
             f'{CRIT_G},"{group}"', f'{CRIT_P},"{period}"']
    if unit:
        parts.append(f'{CRIT_U},"{unit}"')
    return "=SUMIFS(" + ",".join(parts) + ")"

ws_piv.merge_range(0, 0, 0, 8, "PIVOT-STYLE SUMMARY — live SUMIFS formulas on Clean_Data", f_h1)
ws_piv.set_row(0, 24)
ws_piv.merge_range(1, 0, 1, 8, "아래 모든 셀은 Clean_Data를 SUMIFS로 집계합니다. 원자료를 바꾸면 요약과 대시보드 차트가 자동으로 갱신됩니다.", f_sub)

T1 = "1. 전체 경제활동인구 총괄"
# ---- A. monthly headline ----
row = 3
ws_piv.write(row, 0, "A. Monthly headline indicators (2024-01 → 2025-11)", f_h2)
row += 1
hdr = ["Period", "취업자 (천명)", "실업자 (천명)", "경제활동참가율 (%)", "고용률 (%)", "실업률 (%)", "취업자 YoY (천명)", "고용률 YoY (%p)", "실업률 YoY (%p)"]
for j, h in enumerate(hdr):
    ws_piv.write(row, j, h, f_head_teal if j else f_head)
ws_piv.set_row(row, 30)
A_HDR = row + 1  # excel row of header = row+2 ; first data row index = row+1
months = []
y, m = 2024, 1
while (y, m) <= (2025, 11):
    months.append(f"{y}-{m:02d}")
    m += 1
    if m == 13:
        y, m = y + 1, 1
first_data_row = row + 1  # 0-indexed
measures = ["취업자", "실업자", "경제활동참가율", "고용률", "실업률"]
for i, p in enumerate(months):
    rr = first_data_row + i
    ws_piv.write(rr, 0, p, f_cell_c)
    for j, mname in enumerate(measures):
        unit = "%" if mname in ("경제활동참가율", "고용률", "실업률") else "천명"
        f = sif(T1, "Level", mname, "전체", p, unit)
        cache = lookup.get((T1, "Level", mname, "전체", p))
        ws_piv.write_formula(rr, 1 + j, f, f_num1 if unit == "%" else f_num0, cache if cache is not None else 0)
    if i >= 12:
        ws_piv.write_formula(rr, 6, f"=B{rr+1}-B{rr+1-12}", f_delta0, lookup[(T1, "Level", "취업자", "전체", p)] - lookup[(T1, "Level", "취업자", "전체", months[i-12])])
        ws_piv.write_formula(rr, 7, f"=E{rr+1}-E{rr+1-12}", f_delta, round(lookup[(T1, "Level", "고용률", "전체", p)] - lookup[(T1, "Level", "고용률", "전체", months[i-12])], 1))
        ws_piv.write_formula(rr, 8, f"=F{rr+1}-F{rr+1-12}", f_delta, round(lookup[(T1, "Level", "실업률", "전체", p)] - lookup[(T1, "Level", "실업률", "전체", months[i-12])], 1))
    else:
        ws_piv.write(rr, 6, "", f_cell)
        ws_piv.write(rr, 7, "", f_cell)
        ws_piv.write(rr, 8, "", f_cell)
last_month_row = first_data_row + len(months) - 1  # 0-indexed

# ---- B. annual ----
row = last_month_row + 2
ws_piv.write(row, 0, "B. Annual headline (2020 → 2024)", f_h2)
row += 1
for j, h in enumerate(["Year", "취업자 (천명)", "실업자 (천명)", "고용률 (%)", "실업률 (%)", "경제활동참가율 (%)"]):
    ws_piv.write(row, j, h, f_head_teal if j else f_head)
B_first = row + 1
for i, yr in enumerate(["2020", "2021", "2022", "2023", "2024"]):
    rr = B_first + i
    ws_piv.write(rr, 0, yr, f_cell_c)
    for j, (mname, unit) in enumerate([("취업자", "천명"), ("실업자", "천명"), ("고용률", "%"), ("실업률", "%"), ("경제활동참가율", "%")]):
        ws_piv.write_formula(rr, 1 + j, sif(T1, "Level", mname, "전체", yr, unit), f_num1 if unit == "%" else f_num0,
                             lookup[(T1, "Level", mname, "전체", yr)])

# ---- C. industries ----
T3 = "3. 산업별 취업자"
ind_rows = []
for ind in T3A[1:] + T3B:
    v25 = lookup[(T3, "Level", "취업자", ind, "2025-11")]
    v24 = lookup[(T3, "Level", "취업자", ind, "2024-11")]
    ind_rows.append((ind, v25, v24, v25 - v24))
ind_rows.sort(key=lambda x: -x[3])
row = B_first + 5 + 1
ws_piv.write(row, 0, "C. Employed persons by industry — Nov 2025 vs Nov 2024 (sorted by YoY change)", f_h2)
row += 1
for j, h in enumerate(["Industry", "2025-11 (천명)", "2024-11 (천명)", "YoY (천명)", "YoY (%)"]):
    ws_piv.write(row, j, h, f_head_teal if j else f_head)
C_first = row + 1
for i, (ind, v25, v24, d) in enumerate(ind_rows):
    rr = C_first + i
    ws_piv.write(rr, 0, ind, f_cell)
    ws_piv.write_formula(rr, 1, sif(T3, "Level", "취업자", ind, "2025-11"), f_num0, v25)
    ws_piv.write_formula(rr, 2, sif(T3, "Level", "취업자", ind, "2024-11"), f_num0, v24)
    ws_piv.write_formula(rr, 3, f"=B{rr+1}-C{rr+1}", f_delta0, d)
    ws_piv.write_formula(rr, 4, f"=IFERROR((B{rr+1}-C{rr+1})/C{rr+1},0)", wb.add_format({"border": 1, "border_color": "#D5DCE4", "font_name": "맑은 고딕", "font_size": 10, "num_format": "+0.0%;(0.0%);0.0%"}), round(d / v24, 4))
C_last = C_first + len(ind_rows) - 1

# ---- D. age groups ----
T2n = "2. 연령계층별 취업자"
T7n = "7. 연령계층별 고용률"
row = C_last + 3
ws_piv.write(row, 0, "D. Employment by age group — Nov 2025 (employed & employment rate, with YoY)", f_h2)
row += 1
for j, h in enumerate(["Age group", "취업자 2025-11 (천명)", "취업자 YoY (천명)", "고용률 2025-11 (%)", "고용률 YoY (%p)"]):
    ws_piv.write(row, j, h, f_head_teal if j else f_head)
D_first = row + 1
for i, g in enumerate(T2):
    rr = D_first + i
    ws_piv.write(rr, 0, g, f_cell)
    ws_piv.write_formula(rr, 1, sif(T2n, "Level", "취업자", g, "2025-11"), f_num0, lookup[(T2n, "Level", "취업자", g, "2025-11")])
    ws_piv.write_formula(rr, 2, sif(T2n, "YoY Change", "취업자", g, "2025-11"), f_delta0, lookup[(T2n, "YoY Change", "취업자", g, "2025-11")])
    ws_piv.write_formula(rr, 3, sif(T7n, "Level", "고용률", g, "2025-11"), f_num1, lookup[(T7n, "Level", "고용률", g, "2025-11")])
    ws_piv.write_formula(rr, 4, sif(T7n, "YoY Change", "고용률", g, "2025-11"), f_delta, lookup[(T7n, "YoY Change", "고용률", g, "2025-11")])

# conditional formats: red negative, blue positive? use simple font color via conditional_format
neg_fmt = wb.add_format({"font_color": "#C0392B"})
pos_fmt = wb.add_format({"font_color": "#1F7A6D"})
for rng in [f"G{first_data_row+14}:I{last_month_row+1}", f"D{C_first+1}:D{C_last+1}", f"C{D_first+2}:C{D_first+len(T7)}", f"E{D_first+2}:E{D_first+len(T7)}"]:
    ws_piv.conditional_format(rng, {"type": "cell", "criteria": "<", "value": 0, "format": neg_fmt})
ws_piv.freeze_panes(5, 1)

# ---------------------------------------------------------------------------
# Dashboard
# ---------------------------------------------------------------------------
ws_dash.hide_gridlines(2)
ws_dash.set_column("A:A", 2)
ws_dash.set_column("B:I", 11.5)
ws_dash.set_column("J:J", 2)
ws_dash.set_row(1, 30)
ws_dash.merge_range("B2:I2", "2025년 11월 고용동향 — Executive Dashboard", f_h1)
ws_dash.merge_range("B3:I3", "Source: 국가데이터처 「2025년 11월 고용동향 통계표」(공개 PDF, 42쪽) · every KPI and chart is a live formula on Pivot_Summary / Clean_Data", f_sub)

RM = last_month_row + 1  # excel row of 2025-11 row
B11 = last_month_row - 10  # 2024-11 row index (0-idx): 22-12=10
# KPI cards: two rows of cards? 4 cards: B-C, D-E, F-G, H-I  (each 2 cols wide)
kpis = [
    ("취업자 (2025-11)", f"=TEXT(Pivot_Summary!B{RM},\"#,##0\")&\"천명\"", "29,046천명",
     f"=\"YoY \"&TEXT(Pivot_Summary!G{RM},\"+#,##0;-#,##0;0\")&\"천명  (\"&TEXT(Pivot_Summary!G{RM}/Pivot_Summary!B{RM-12},\"+0.0%;-0.0%;0.0%\")&\")\"", "YoY +225천명 (+0.8%)"),
    ("고용률 (2025-11)", f"=TEXT(Pivot_Summary!E{RM},\"0.0\")&\"%\"", "63.4%",
     f"=\"YoY \"&TEXT(Pivot_Summary!H{RM},\"+0.0;-0.0;0.0\")&\"%p\"", "YoY +0.2%p"),
    ("실업률 (2025-11)", f"=TEXT(Pivot_Summary!F{RM},\"0.0\")&\"%\"", "2.2%",
     f"=\"YoY \"&TEXT(Pivot_Summary!I{RM},\"+0.0;-0.0;0.0\")&\"%p\"", "YoY 0.0%p"),
]
# 4th KPI: 15~64 employment rate (from Clean_Data)
g1564 = "15~64세"
t1564 = "1-1. 연령별 경제활동인구 총괄 (15~64세)"
v_now = lookup[(t1564, "Level", "고용률", "15~64세", "2025-11")]
v_chg = lookup[(t1564, "YoY Change", "고용률", "15~64세", "2025-11")]
kpis.append(("15~64세 고용률 (OECD)", f"=TEXT({sif(t1564, 'Level', '고용률', '15~64세', '2025-11')[1:]},\"0.0\")&\"%\"", f"{v_now:.1f}%",
             f"=\"YoY \"&TEXT({sif(t1564, 'YoY Change', '고용률', '15~64세', '2025-11')[1:]},\"+0.0;-0.0;0.0\")&\"%p\"", f"YoY +{v_chg:.1f}%p"))
spans = [("B", "C"), ("D", "E"), ("F", "G"), ("H", "I")]
for i, (title, vf, vcache, df, dcache) in enumerate(kpis):
    c1, c2 = spans[i]
    ws_dash.merge_range(f"{c1}5:{c2}5", title, f_kpi_title)
    ws_dash.merge_range(f"{c1}6:{c2}7", "", f_kpi_val)
    ws_dash.write_formula(f"{c1}6", vf, f_kpi_val, vcache)
    ws_dash.merge_range(f"{c1}8:{c2}8", "", f_kpi_delta)
    ws_dash.write_formula(f"{c1}8", df, f_kpi_delta, dcache)
    ws_dash.set_row(4, 20)
    ws_dash.set_row(5, 26)
    ws_dash.set_row(6, 26)
    ws_dash.set_row(7, 18)

# Chart 1: monthly employed & unemployed (lines)
chart1 = wb.add_chart({"type": "line"})
chart1.add_series({
    "name": "취업자 (천명)",
    "categories": ["Pivot_Summary", first_data_row, 0, last_month_row, 0],
    "values": ["Pivot_Summary", first_data_row, 1, last_month_row, 1],
    "line": {"color": NAVY, "width": 2.5},
    "marker": {"type": "circle", "size": 4, "fill": {"color": NAVY}, "border": {"color": NAVY}},
})
chart1.add_series({
    "name": "실업자 (천명)",
    "categories": ["Pivot_Summary", first_data_row, 0, last_month_row, 0],
    "values": ["Pivot_Summary", first_data_row, 2, last_month_row, 2],
    "y2_axis": True,
    "line": {"color": ORANGE, "width": 2.25},
    "marker": {"type": "circle", "size": 4, "fill": {"color": ORANGE}, "border": {"color": ORANGE}},
})
chart1.set_title({"name": "Monthly employed & unemployed persons (2024-01 → 2025-11)", "name_font": {"size": 12, "color": NAVY, "bold": True}})
chart1.set_x_axis({"num_font": {"size": 8, "rotation": -45}, "interval_unit": 1})
chart1.set_y_axis({"name": "취업자 (천명)", "num_font": {"size": 9}, "major_gridlines": {"visible": True, "line": {"color": "#E3E8EF"}}})
chart1.set_y2_axis({"name": "실업자 (천명)", "num_font": {"size": 9}})
chart1.set_legend({"position": "bottom", "font": {"size": 9}})
chart1.set_chartarea({"border": {"none": True}})
chart1.set_size({"width": 560, "height": 300})
ws_dash.insert_chart("B10", chart1)

# Chart 2: employment rate & unemployment rate
chart2 = wb.add_chart({"type": "line"})
chart2.add_series({
    "name": "고용률 (%)",
    "categories": ["Pivot_Summary", first_data_row, 0, last_month_row, 0],
    "values": ["Pivot_Summary", first_data_row, 4, last_month_row, 4],
    "line": {"color": TEAL, "width": 2.5},
    "marker": {"type": "circle", "size": 4, "fill": {"color": TEAL}, "border": {"color": TEAL}},
})
chart2.add_series({
    "name": "실업률 (%)",
    "categories": ["Pivot_Summary", first_data_row, 0, last_month_row, 0],
    "values": ["Pivot_Summary", first_data_row, 5, last_month_row, 5],
    "y2_axis": True,
    "line": {"color": "#B03A2E", "width": 2.25},
    "marker": {"type": "circle", "size": 4, "fill": {"color": "#B03A2E"}, "border": {"color": "#B03A2E"}},
})
chart2.set_title({"name": "Monthly employment rate & unemployment rate (%)", "name_font": {"size": 12, "color": NAVY, "bold": True}})
chart2.set_x_axis({"num_font": {"size": 8, "rotation": -45}, "interval_unit": 1})
chart2.set_y_axis({"name": "고용률 (%)", "num_font": {"size": 9}, "major_gridlines": {"visible": True, "line": {"color": "#E3E8EF"}}})
chart2.set_y2_axis({"name": "실업률 (%)", "num_font": {"size": 9}})
chart2.set_legend({"position": "bottom", "font": {"size": 9}})
chart2.set_chartarea({"border": {"none": True}})
chart2.set_size({"width": 560, "height": 300})
ws_dash.insert_chart("F10", chart2)

# Chart 3: industry YoY change (bar)
chart3 = wb.add_chart({"type": "bar"})
chart3.add_series({
    "name": "YoY change (천명)",
    "categories": ["Pivot_Summary", C_first, 0, C_last, 0],
    "values": ["Pivot_Summary", C_first, 3, C_last, 3],
    "fill": {"color": ORANGE},
    "border": {"none": True},
    "data_labels": {"value": True, "num_font": {"size": 8}},
    "invert_if_negative": False,
})
chart3.set_title({"name": "Employed persons by industry — YoY change, Nov 2025 vs Nov 2024 (천명)", "name_font": {"size": 12, "color": NAVY, "bold": True}})
chart3.set_x_axis({"num_font": {"size": 8}})
chart3.set_y_axis({"num_font": {"size": 8}, "reverse": True})
chart3.set_legend({"none": True})
chart3.set_chartarea({"border": {"none": True}})
chart3.set_size({"width": 560, "height": 470})
ws_dash.insert_chart("B26", chart3)

# Chart 4: annual employed (column)
chart4 = wb.add_chart({"type": "column"})
chart4.add_series({
    "name": "취업자 (천명)",
    "categories": ["Pivot_Summary", B_first, 0, B_first + 4, 0],
    "values": ["Pivot_Summary", B_first, 1, B_first + 4, 1],
    "fill": {"color": NAVY},
    "data_labels": {"value": True, "num_font": {"size": 9}},
})
chart4.set_title({"name": "Annual employed persons (2020 → 2024, 천명)", "name_font": {"size": 12, "color": NAVY, "bold": True}})
chart4.set_x_axis({"num_font": {"size": 9}})
chart4.set_y_axis({"min": 27000, "num_font": {"size": 9}, "major_gridlines": {"visible": True, "line": {"color": "#E3E8EF"}}})
chart4.set_legend({"none": True})
chart4.set_chartarea({"border": {"none": True}})
chart4.set_size({"width": 560, "height": 300})
ws_dash.insert_chart("F26", chart4)

ws_dash.merge_range("B50:I50", "Tip: the Pivot_Summary sheet holds the live SUMIFS tables behind these charts (monthly, annual, industry, age group). Change any row in Clean_Data and the numbers recalculate.", f_note)

# ---------------------------------------------------------------------------
# Clean_Data
# ---------------------------------------------------------------------------
clean_cols = ["Table_ID", "Table", "Kind", "Measure", "Group", "Period", "Period_Type", "Unit", "Value", "Page"]
ws_clean.set_row(0, 22)
for j, h in enumerate(clean_cols):
    ws_clean.write(0, j, h, f_head)
for i, t in enumerate(tidy, start=1):
    ws_clean.write(i, 0, t[0], f_cell_c)
    ws_clean.write(i, 1, t[1], f_cell)
    ws_clean.write(i, 2, t[2], f_cell_c)
    ws_clean.write(i, 3, t[3], f_cell)
    ws_clean.write(i, 4, t[4], f_cell)
    ws_clean.write(i, 5, t[5], f_cell_c)
    ws_clean.write(i, 6, t[6], f_cell_c)
    ws_clean.write(i, 7, t[7], f_cell_c)
    ws_clean.write_number(i, 8, t[8], f_num)
    ws_clean.write_number(i, 9, t[9], f_cell_c)
ws_clean.autofilter(0, 0, len(tidy), len(clean_cols) - 1)
ws_clean.freeze_panes(1, 1)
ws_clean.set_column(0, 0, 10)
ws_clean.set_column(1, 1, 40)
ws_clean.set_column(2, 2, 13)
ws_clean.set_column(3, 3, 24)
ws_clean.set_column(4, 4, 28)
ws_clean.set_column(5, 5, 11)
ws_clean.set_column(6, 6, 11)
ws_clean.set_column(7, 7, 7)
ws_clean.set_column(8, 8, 12)
ws_clean.set_column(9, 9, 6)
# conditional colour for negatives on Value column (light red font)
ws_clean.conditional_format(1, 8, len(tidy), 8, {"type": "cell", "criteria": "<", "value": 0, "format": neg_fmt})

# ---------------------------------------------------------------------------
# Raw_Extract
# ---------------------------------------------------------------------------
raw_cols = ["Page", "Table", "Unit", "Label_Printed", "Period", "Period_Raw"] + [f"V{j}" for j in range(1, 13)] + ["Column_Names"]
ws_raw.set_row(0, 22)
for j, h in enumerate(raw_cols):
    ws_raw.write(0, j, h, f_head)
for i, rr in enumerate(raw_rows, start=1):
    ws_raw.write_number(i, 0, rr[0], f_cell_c)
    ws_raw.write(i, 1, rr[1], f_cell)
    ws_raw.write(i, 2, rr[2], f_cell)
    ws_raw.write(i, 3, rr[3], f_cell_c)
    ws_raw.write(i, 4, rr[4], f_cell_c)
    ws_raw.write(i, 5, rr[5], f_cell_c)
    for j in range(6, 18):
        v = rr[j]
        if v == "":
            ws_raw.write_blank(i, j, None, f_cell)
        else:
            ws_raw.write_number(i, j, v, f_num)
    ws_raw.write(i, 18, rr[18], f_cell_wrap)
ws_raw.autofilter(0, 0, len(raw_rows), len(raw_cols) - 1)
ws_raw.freeze_panes(1, 1)
ws_raw.set_column(0, 0, 6)
ws_raw.set_column(1, 1, 34)
ws_raw.set_column(2, 2, 18)
ws_raw.set_column(3, 3, 12)
ws_raw.set_column(4, 4, 11)
ws_raw.set_column(5, 5, 11)
ws_raw.set_column(6, 17, 10)
ws_raw.set_column(18, 18, 50)

# ---------------------------------------------------------------------------
# QA_Verification
# ---------------------------------------------------------------------------
ws_qa.hide_gridlines(2)
ws_qa.merge_range(0, 0, 0, 6, "QA VERIFICATION — parsed PDF figures vs KOSTAT official Excel", f_h1)
ws_qa.set_row(0, 24)
ws_qa.merge_range(1, 0, 1, 6, "The PDF prints rounded values; the official Excel carries unrounded values. Each printed figure was rounded half-up from the official value and compared.", f_sub)
qh = ["Page", "Table (PDF page title)", "Printed data rows", "Numeric values", "Blank / '-' cells", "Mismatches", "Result"]
for j, h in enumerate(qh):
    ws_qa.write(3, j, h, f_head)
ws_qa.set_row(3, 28)
for i, pp in enumerate(qa["per_page"]):
    r = 4 + i
    ws_qa.write_number(r, 0, pp["page"], f_cell_c)
    ws_qa.write(r, 1, pp["title"], f_cell)
    ws_qa.write_number(r, 2, pp["printed_rows"], f_cell_c)
    ws_qa.write_number(r, 3, pp["numeric_values"], f_num0)
    ws_qa.write_number(r, 4, pp["blank_or_dash"], f_cell_c)
    ws_qa.write_number(r, 5, pp["mismatches"], f_cell_c)
    ws_qa.write(r, 6, "PASS" if pp["mismatches"] == 0 else "CHECK", wb.add_format({"border": 1, "border_color": "#D5DCE4", "font_name": "맑은 고딕", "font_size": 10, "align": "center", "bold": True, "font_color": "#1F7A6D" if pp["mismatches"] == 0 else "#C0392B"}))
tr = 4 + len(qa["per_page"])
ws_qa.write(tr, 0, "TOTAL", f_total)
ws_qa.write(tr, 1, f"{qa['pages']} pages", f_total)
ws_qa.write_number(tr, 2, qa["printed_rows"], f_total)
ws_qa.write_number(tr, 3, qa["numeric_values"], f_total)
ws_qa.write_number(tr, 4, qa["blank_or_dash"], f_total)
ws_qa.write_number(tr, 5, qa["mismatches"], f_total)
ws_qa.write(tr, 6, "ALL PASS" if qa["mismatches"] == 0 else "CHECK", f_total)
ws_qa.set_column(0, 0, 7)
ws_qa.set_column(1, 1, 46)
ws_qa.set_column(2, 6, 14)

wb.close()
print("wrote", OUT)

# also save tidy summary for the image renderer
with open("tidy_dump.json", "w", encoding="utf-8") as f:
    json.dump({
        "tidy_count": len(tidy),
        "raw_count": len(raw_rows),
        "qa": {k: qa[k] for k in ("pages", "printed_rows", "numeric_values", "blank_or_dash", "mismatches")},
        "months": months,
        "pivot_rows": {
            "first_data_row": first_data_row, "last_month_row": last_month_row,
            "B_first": B_first, "C_first": C_first, "C_last": C_last, "D_first": D_first,
        },
    }, f, ensure_ascii=False)
