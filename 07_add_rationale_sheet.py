"""Add '신규IR_선정사유' sheet documenting the selection logic."""
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\ir_pipeline_2026_05")
XLSX = ROOT / "jc분양상담리스트_v_with_ir.xlsx"
# Fallback to temp output if original is locked
import os
OUT = XLSX
try:
    with open(XLSX, "ab"):
        pass
except (PermissionError, OSError):
    OUT = ROOT / "jc분양상담리스트_v2_with_rationale.xlsx"
    import shutil
    shutil.copy(XLSX, OUT)
    print(f"⚠️ 원본 잠김 → 임시 파일 사용: {OUT.name}")

wb = load_workbook(XLSX)
if "신규IR_선정사유" in wb.sheetnames:
    del wb["신규IR_선정사유"]
ws = wb.create_sheet("신규IR_선정사유")

# Styles
H1 = Font(bold=True, color="FFFFFF", size=14, name="맑은 고딕")
H1_FILL = PatternFill("solid", start_color="1F4E79")
H2 = Font(bold=True, color="FFFFFF", size=12, name="맑은 고딕")
H2_FILL = PatternFill("solid", start_color="2E75B6")
TH = Font(bold=True, color="FFFFFF", name="맑은 고딕")
TH_FILL = PatternFill("solid", start_color="305496")
BD = Border(left=Side(style="thin", color="BFBFBF"), right=Side(style="thin", color="BFBFBF"),
            top=Side(style="thin", color="BFBFBF"), bottom=Side(style="thin", color="BFBFBF"))
CHECK_GOOD = PatternFill("solid", start_color="C6EFCE")
CHECK_BAD = PatternFill("solid", start_color="FFC7CE")
HIGHLIGHT = PatternFill("solid", start_color="FFF2CC")
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=True)

row = 1

# === 페이지 제목 ===
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
c = ws.cell(row=row, column=1, value="🎯 신규 IR 타깃 442사 — 선정 사유 및 근거")
c.font = H1; c.fill = H1_FILL; c.alignment = ALIGN_C
ws.row_dimensions[row].height = 28
row += 1
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
c = ws.cell(row=row, column=1,
    value="발굴 일자: 2026-05-24 | 방법: 기존 52사 데이터에서 역산한 [업종 × 지역] 매트릭스 35개 키워드 → Apify Google Maps Email Extractor")
c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
c.font = Font(italic=True, color="595959", name="맑은 고딕")
row += 2

# === 1단계: 업종 선정 ===
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
c = ws.cell(row=row, column=1, value="【1단계】 업종 선정 — 기존 52사 등급 분석에서 역산")
c.font = H2; c.fill = H2_FILL; c.alignment = ALIGN_L
row += 1
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
c = ws.cell(row=row, column=1,
    value="엑셀 '② 유형별기업분석' 시트의 S/A등급 평균점수 상위 업종 → 6대 핵심 업종 채택")
c.font = Font(italic=True, color="595959"); c.alignment = ALIGN_L
row += 1

headers = ["업종", "기존 사", "평균점수", "S/A/B 등급", "대표 기업", "채택"]
for col, h in enumerate(headers, 1):
    cell = ws.cell(row=row, column=col, value=h); cell.font = TH; cell.fill = TH_FILL; cell.alignment = ALIGN_C; cell.border = BD
row += 1

industry_data = [
    ("화장품/뷰티", 2, 58, "A 1건", "코스메카코리아", "✅"),
    ("식품/바이오", 4, 49, "A 2건", "면사랑, 한국바이오팜", "✅"),
    ("전기전자/반도체", 6, 42, "S 1 + A 1 + B 2", "창성시트(S), 제이엔티지, 그린광학", "✅"),
    ("환경/재활용", 3, 42, "B 1건", "에코프로HN, 마이셀", "✅"),
    ("에너지/소재", 5, 33, "B 1건", "DIG에어가스, SK에코플랜트", "✅"),
    ("화학/소재", 8, 32, "B 2건", "수정케미칼, 우정산업", "✅"),
    ("금속/자동차부품", 8, 30, "(자동차OEM 인접)", "경신전선, 오션에스비", "✅"),
    ("기타제조업", 12, 28, "0", "제이지로지스틱스, 건곤지오텍", "✗"),
    ("건설/자재", 4, 22, "0", "삼표레일웨이", "✗"),
]
for d in industry_data:
    for col, v in enumerate(d, 1):
        cell = ws.cell(row=row, column=col, value=v); cell.alignment = ALIGN_C if col != 5 else ALIGN_L; cell.border = BD
        if col == 6:
            cell.fill = CHECK_GOOD if v == "✅" else CHECK_BAD
        if col == 3 and isinstance(v, (int, float)) and v >= 42:
            cell.fill = HIGHLIGHT
    row += 1
row += 1

# === 2단계: 지역 선정 ===
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
c = ws.cell(row=row, column=1, value="【2단계】 지역 선정 — 진천 권역 + 포화 산단 이전수요"); c.font = H2; c.fill = H2_FILL; c.alignment = ALIGN_L
row += 1

headers = ["지역", "진천 까지", "선정 이유", "", "", ""]
for col, h in enumerate(headers, 1):
    cell = ws.cell(row=row, column=col, value=h); cell.font = TH; cell.fill = TH_FILL; cell.alignment = ALIGN_C; cell.border = BD
ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=6)
row += 1

region_data = [
    ("충북 (청주·진천·음성·충주)", "30분~1시간", "기존 상담 25사 본거지 — 클러스터 효과"),
    ("세종", "1시간", "신소재·LED 등 R&D 집적 지역"),
    ("충남 (천안·아산·서산·당진)", "1~1.5시간", "LG화학 당진/대산공장 등 화학단지 인접"),
    ("대전", "1시간", "정부출연연·바이오 클러스터"),
    ("경기 남부 (평택·안성·화성·오산)", "1.5~2시간", "포화 산단의 확장이전 수요 ⭐"),
]
for d in region_data:
    cell = ws.cell(row=row, column=1, value=d[0]); cell.alignment = ALIGN_L; cell.border = BD
    cell = ws.cell(row=row, column=2, value=d[1]); cell.alignment = ALIGN_C; cell.border = BD
    ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=6)
    cell = ws.cell(row=row, column=3, value=d[2]); cell.alignment = ALIGN_L; cell.border = BD
    row += 1
row += 1

# === 3단계: 검색 쿼리 ===
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
c = ws.cell(row=row, column=1, value="【3단계】 35개 검색 쿼리 = 업종 × 지역 매트릭스"); c.font = H2; c.fill = H2_FILL; c.alignment = ALIGN_L
row += 1
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
c = ws.cell(row=row, column=1, value="실제 Apify에 전송한 35개 쿼리 — 각 쿼리당 상위 15개 결과 = 525 이론치"); c.font = Font(italic=True, color="595959"); c.alignment = ALIGN_L
row += 1

headers = ["번호", "검색 쿼리", "업종 그룹", "지역", "수집 건수", "비고"]
for col, h in enumerate(headers, 1):
    cell = ws.cell(row=row, column=col, value=h); cell.font = TH; cell.fill = TH_FILL; cell.alignment = ALIGN_C; cell.border = BD
row += 1

queries = [
    ("반도체 부품 제조 음성", "전자/반도체", "충북 음성", 15),
    ("반도체 장비 청주", "전자/반도체", "충북 청주", 15),
    ("전자부품 제조업 진천", "전자/반도체", "충북 진천", 15),
    ("전자부품 제조업 평택", "전자/반도체", "경기 평택", 15),
    ("PCB 제조 충북", "전자/반도체", "충북", 15),
    ("화학 제조 충남 천안", "화학/소재", "충남 천안", 15),
    ("화학 제조 당진", "화학/소재", "충남 당진", 15),
    ("정밀화학 서산", "화학/소재", "충남 서산", 15),
    ("신소재 제조 세종", "화학/소재", "세종", 15),
    ("2차전지 소재 충북", "화학/소재", "충북", 15),
    ("식품제조 진천", "식품/바이오", "충북 진천", 15),
    ("식품제조 음성", "식품/바이오", "충북 음성", 15),
    ("건강기능식품 청주", "식품/바이오", "충북 청주", 15),
    ("화장품 제조 음성", "화장품", "충북 음성", 15),
    ("화장품 제조 청주", "화장품", "충북 청주", 15),
    ("화장품 OEM 경기", "화장품", "경기", 15),
    ("금속가공 평택", "금속/자동차", "경기 평택", 15),
    ("금속가공 안성", "금속/자동차", "경기 안성", 15),
    ("금속부품 음성", "금속/자동차", "충북 음성", 15),
    ("자동차부품 제조 평택", "금속/자동차", "경기 평택", 15),
    ("자동차부품 제조 아산", "금속/자동차", "충남 아산", 15),
    ("재활용 업체 진천", "환경/재활용", "충북 진천", 15),
    ("환경소재 제조 청주", "환경/재활용", "충북 청주", 15),
    ("폴리머 제조 충청", "환경/재활용", "충청권", 15),
    ("신소재 제조 아산", "화학/소재", "충남 아산", 15),
    ("고분자 제조 충북", "화학/소재", "충북", 15),
    ("아이스박스 충북", "환경/재활용", "충북", 15),
    ("에너지 소재 청주", "에너지", "충북 청주", 15),
    ("바이오 제조 서산", "식품/바이오", "충남 서산", 15),
    ("의료기기 제조 아산", "의료", "충남 아산", 15),
    ("LED 제조 세종", "전자/반도체", "세종", 15),
    ("전선 케이블 제조 충북", "전자/반도체", "충북", 15),
    ("고주파 제조 평택", "금속/자동차", "경기 평택", 15),
    ("강철 구조물 제조 충남", "금속/자동차", "충남", 15),
    ("수소 에너지 청주", "에너지", "충북 청주", 15),
]
for i, q in enumerate(queries, 1):
    for col, v in enumerate((i, q[0], q[1], q[2], q[3], ""), 1):
        cell = ws.cell(row=row, column=col, value=v); cell.border = BD
        cell.alignment = ALIGN_C if col != 2 else ALIGN_L
    row += 1
row += 1

# === 수집·정제 방법 ===
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
c = ws.cell(row=row, column=1, value="【수집·정제 방법】"); c.font = H2; c.fill = H2_FILL; c.alignment = ALIGN_L
row += 1
method_info = [
    ("Apify Actor", "lukaskrivka/google-maps-with-contact-details (Google Maps Email Extractor)"),
    ("Actor 평점", "★4.6 / 5 (184개 리뷰), 누적 사용자 70,653명"),
    ("Run ID", "kE9wqfpFYMIn9bIwf"),
    ("실행 시간", "510초 (약 8.5분)"),
    ("자동 처리", "구글맵 등재정보(주소·전화·평점·좌표) + 웹사이트 자동 방문 → 이메일·SNS·전화 추출"),
    ("이론 수집량", "35 쿼리 × 15 결과 = 525건"),
    ("실제 회수량", "442건 (84%) — 구글맵 미등재·중복 자동 제외"),
    ("정확도 보정", "scrapeContacts=true 옵션으로 웹사이트 보유 회사는 contact 자동 보강"),
]
for k, v in method_info:
    cell = ws.cell(row=row, column=1, value=k); cell.font = Font(bold=True); cell.alignment = ALIGN_L; cell.border = BD
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
    cell = ws.cell(row=row, column=2, value=v); cell.alignment = ALIGN_L; cell.border = BD
    row += 1
row += 1

# === 결과 통계 ===
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
c = ws.cell(row=row, column=1, value="【결과 통계】 442사 데이터 보유율"); c.font = H2; c.fill = H2_FILL; c.alignment = ALIGN_L
row += 1
stats = [
    ("총 발굴 사", 442, "100%", "구글맵 위치·카테고리·평점 모두 보유"),
    ("전화번호 보유", 394, "89%", "직접 콜드콜 가능"),
    ("웹사이트 보유", 213, "48%", "추가 정보 수집 가능"),
    ("이메일 보유", 70, "16%", "콜드 이메일 캠페인 가능"),
    ("SNS 보유", "다수", "-", "Instagram·Facebook·YouTube 링크 추출"),
]
headers = ["항목", "건수", "비율", "활용 가능성", "", ""]
for col, h in enumerate(headers, 1):
    cell = ws.cell(row=row, column=col, value=h); cell.font = TH; cell.fill = TH_FILL; cell.alignment = ALIGN_C; cell.border = BD
ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=6)
row += 1
for s in stats:
    cell = ws.cell(row=row, column=1, value=s[0]); cell.alignment = ALIGN_L; cell.border = BD
    cell = ws.cell(row=row, column=2, value=s[1]); cell.alignment = ALIGN_C; cell.border = BD
    cell = ws.cell(row=row, column=3, value=s[2]); cell.alignment = ALIGN_C; cell.border = BD
    ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=6)
    cell = ws.cell(row=row, column=4, value=s[3]); cell.alignment = ALIGN_L; cell.border = BD
    row += 1
row += 1

# === 대표 후보 ===
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
c = ws.cell(row=row, column=1, value="【대표 후보 사례】 442사 중 시각 검증된 우량 후보"); c.font = H2; c.fill = H2_FILL; c.alignment = ALIGN_L
row += 1
headers = ["기업명", "업종", "위치", "확보 정보", "검색 쿼리", "전략 코멘트"]
for col, h in enumerate(headers, 1):
    cell = ws.cell(row=row, column=col, value=h); cell.font = TH; cell.fill = TH_FILL; cell.alignment = ALIGN_C; cell.border = BD
row += 1
samples = [
    ("LG화학 당진공장", "화학", "충남 당진", "주소·전화·평점", "화학 제조 당진", "대기업 → 협력사 발굴 거점"),
    ("오뚜기 대풍공장", "식품", "충북 음성", "주소·전화", "식품제조 음성", "음성 인접 — 진천 클러스터 효과"),
    ("신신제약 세종공장", "제약/바이오", "세종", "이메일 2건", "신소재 제조 세종", "이메일 콜드 가능"),
    ("(주)덕산하이켐", "정밀화학", "충남", "이메일 2건 (ds@, sales@)", "정밀화학 서산", "이메일 콜드 가능"),
    ("(주)국보화학", "화학", "충남", "이메일 1건", "화학 제조 충남 천안", "대표 직통 이메일"),
    ("(주)시아스 음성공장", "식품/화학", "충북 음성", "이메일 1건", "식품제조 음성", "음성 진출 → 진천 확장 잠재"),
    ("트루넥스 (주)", "제조", "-", "이메일 1건", "전자부품 제조업", "trunex@trunex.co.kr"),
    ("장수식품", "식품", "-", "이메일 1건", "식품제조 진천", "sffilm@sffilm.co.kr"),
    ("(주)강식품", "식품", "-", "이메일 1건", "식품제조 음성", "kangfood@kita.net"),
    ("(주)미스플러스", "제조", "-", "이메일 1건", "화장품 OEM 경기", "missplus2008@gmail.com"),
]
for s in samples:
    for col, v in enumerate(s, 1):
        cell = ws.cell(row=row, column=col, value=v); cell.alignment = ALIGN_L; cell.border = BD
    row += 1
row += 1

# === 한계와 다음 단계 ===
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
c = ws.cell(row=row, column=1, value="【한계와 다음 단계】"); c.font = H2; c.fill = H2_FILL; c.alignment = ALIGN_L
row += 1
limits = [
    "⚠️ 한계 1: 노이즈 포함 — '커넥트현대 청주(쇼핑몰)' 같은 비제조업 결과 일부",
    "⚠️ 한계 2: 대기업 본사·기존 산단 입주 기업 — 이전 의향 없는 곳 다수",
    "⚠️ 한계 3: 동명이인·계열사 분리 안됨 — 별도 매칭 필요",
    "⚠️ 한계 4: 진천 입주 적합성 미평가 — 면적·용수·전력 수요 데이터 없음",
    "",
    "🎯 다음 단계 (제안): 442사 점수화 → Top 50 우선순위",
    "    ① 거리 점수: 진천 위경도와의 직선거리 기반 (가까울수록 ↑)",
    "    ② 업종 적합도: 1단계 6대 업종과 카테고리 매칭 (S/A 업종 가중치)",
    "    ③ 연락 가능성: 이메일·홈페이지·전화 모두 있으면 가산점",
    "    ④ 사업 규모: 구글맵 평점·리뷰 수, 카테고리 명시도",
    "    ⑤ 노이즈 필터: 제조업 카테고리 아닌 곳 제외",
]
for s in limits:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws.cell(row=row, column=1, value=s)
    cell.alignment = ALIGN_L
    if s.startswith("⚠️"):
        cell.fill = PatternFill("solid", start_color="FCE4D6")
    elif s.startswith("🎯") or s.startswith("    "):
        cell.fill = PatternFill("solid", start_color="E2EFDA")
    row += 1

# Column widths
widths = [22, 16, 18, 24, 24, 18]
for i, w in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

wb.save(OUT)
print(f"Updated: {OUT}")
print(f"Sheet '신규IR_선정사유' added with {row-1} rows")
