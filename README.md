# R2-01 포트폴리오 샘플 — PDF → Excel 정제 + Pivot + Dashboard (0원)

> 공개 PDF 1개(국가데이터처 「2025년 11월 고용동향 통계표」, 42쪽)를 100% 로컬·무료 도구(Python: PyMuPDF + openpyxl/xlsxwriter)로 추출·정제해
> **원자료 + 피벗 요약 + 차트 대시보드**가 들어간 `.xlsx` 1개와 전/후 스크린샷·기가 이미지 3장을 만든 결과물입니다.

## 산출물

| 파일 | 내용 |
|---|---|
| `KOSTAT_Employment_Nov2025_PDF_to_Excel_Sample.xlsx` | **본품 워크북 (6시트)** — README · Dashboard(4 KPI + 차트 4종) · Pivot_Summary(SUMIFS 실시간 수식) · Clean_Data(정규화 16,059행) · Raw_Extract(1,738행 원자료) · QA_Verification(대조 감사) |
| `screenshots/01_before_PDF_page1.png` | Before — 원본 PDF 1쪽 (표 선 없는 42쪽 통계표) |
| `screenshots/02_after_excel_pivot_summary.png` | After ① — Pivot_Summary (월별 헤드라인 + YoY, 전부 SUMIFS 수식) |
| `screenshots/03_after_excel_dashboard.png` | After ② — Dashboard (KPI 4개 + 네이티브 Excel 차트 4종) |
| `screenshots/04_after_excel_clean_data.png` | After ③ — Clean_Data (티디 롱테이블, 필터/피벗 준비 완료) |
| `gig_images/01_cover_before_after.png` | Fiverr 기가 이미지 ① (1280×769) Before→After 커버 |
| `gig_images/02_what_you_get.png` | Fiverr 기가 이미지 ② (1280×769) 산출물·기능 5가지 |
| `gig_images/03_process_and_qa.png` | Fiverr 기가 이미지 ③ (1280×769) 3단계 과정 + 정확도·패키지 |
| `src/` | 재현 스크립트: `parse_pdf.py` → `qa_verify.py` → `build_workbook.py` → `make_images.py` (`src/ssec2511_tables.pdf` 원본 PDF 포함, `src/official_tables.xlsx`는 검증 전용) |

## 원본·저작권

- 원본: 국가데이터처(통계청) 「2025년 11월 고용동향」 보도자료 첨부 **통계표 PDF** (2025-12-10 공표, 42쪽, 1,738개 인쇄 행, 16,059개 수치)
  - 출처 페이지: https://mods.go.kr/board.es?act=view&bid=210&list_no=442326&mid=a10301030200 (첨부 `ssec2511(통계표).pdf`)
- 공공누리(공공저작물 출처표시) 조건에 따라 출처를 표시해 포트폴리오 샘플로 이용했습니다. 국가데이터처와 무관한 비공식 샘플입니다.

## 추출 방법 (자동화 · 사람 손 0)

1. `parse_pdf.py` — PDF에 표 선이 없어 표 탐지기가 실패 → **단어 좌표(bbox)** 기반:
   - y좌표로 시각적 행 클러스터링, x1(오른쪽 끝) 클러스터링으로 우측정렬 숫자 열 검출
   - 첫 데이터 행 기준으로 라벨 영역 분리, 헤더에 섞인 숫자 줄은 반복 정렬 필터로 제거
   - 이어지는 라벨 상태기계: `2024.1/4` 다음 `4/4`→2024 Q4, `2024. 1` 다음 `2`→2024-02, `2023.3/4` 다음 `3/4`→2023 Q3 등
   - 대시(`-`)는 가운데 정렬이라 x1이 5pt가량 어긋남 → 클러스터 병합(7pt)으로 보정
2. `qa_verify.py` — KOSTAT가 함께 공개한 공식 Excel(`ssec2511(통계표).xlsx`)의 비반올림 값을 PDF 인쇄 정밀도(천명=정수, %=소수1자리)로 **ROUND_HALF_UP** 반올림해 전수 비교.
   - **결과: 42쪽 · 1,738행 · 16,059개 수치 중 16,059개 일치, 불일치 0건** (공백/대시 113칸은 공백으로 보존, 라벨 불일치 0건)
3. `build_workbook.py` — `xlsxwriter`로 워크북 생성: Clean_Data는 정규화 롱테이블(Table_ID·Table·Kind·Measure·Group·Period·Period_Type·Unit·Value·Page), Pivot_Summary/Dashboard는 **실시간 SUMIFS 수식 + 캐시값**, 네이티브 Excel 차트 4종(꺾은선 2·가로막대 1·세로막대 1), 조건부 서식(음수 빨강), 틀 고정·자동필터.
4. `make_images.py` — 전/후 스크린샷과 Fiverr 기가 이미지(1280×769) 3장을 PIL·matplotlib으로 렌더.

> 스크린샷의 Excel 화면은 이 환경에 Excel/LibreOffice가 없어 **워크북 데이터로 렌더링한 미리보기**입니다. 실제 `.xlsx`는 Excel·Google Sheets·LibreOffice에서 그대로 열립니다(수식은 열 때 재계산).

## 워크북 사용법

- `Dashboard` — 2025-11 KPI 4개(취업자 29,046천명 +225천명, 고용률 63.4% +0.2%p, 실업률 2.2% 0.0%p, 15~64세 고용률 70.2% +0.3%p) + 차트 4종.
- `Pivot_Summary` — A 월별 헤드라인(2024-01→2025-11, YoY 포함) · B 연도별(2020→2024) · C 산업 22개 YoY 순위 · D 연령계층별 취업자·고용률과 YoY.
- `Clean_Data` — 16,059행 티디 데이터. 필터/피벗/Google Sheets 업로드용.
- `Raw_Extract` — 페이지별 인쇄 행 그대로(라벨·기간·V1..V12·열이름).
- `QA_Verification` — 42쪽 페이지별 대조 결과(PASS 42/42).

## 재현

```bash
cd src && cp ../source/ssec2511_tables.pdf ../source/official_tables.xlsx .   # 원본·검증파일을 작업 폴더로
python3 parse_pdf.py     # PDF -> parsed_rows.json
python3 qa_verify.py     # official_tables.xlsx와 전수 대조 -> qa_report.json
python3 build_workbook.py
python3 make_images.py
```

## Fiverr 패키지 (기가 게시용)

| 패키지 | 가격 | 내용 | 납기 |
|---|---|---|---|
| Basic | $45 | PDF 1개(≤20쪽) → 정리된 Excel (.xlsx) | 2일 |
| Standard | $95 | PDF 최대 5개 정제 + 수식·정리 (추천) | 3일 |
| Premium | $199 | 반복 자동화(Google Apps Script / VBA / Python) + 대시보드 | 5일 |

- 차별화 문구: *Former bank IT 10 yrs — I don't just convert PDFs, I make the spreadsheet do the work. Korean/Japanese documents welcome. 100% accuracy-checked.*
- 전 패키지 구매자 선결제(에스크로) · Fiverr 수수료 20% 차감 후 실수령 $36 / $76 / $159.
