"""
2차 필터링 + 데이터 코드화

[필터링 흐름]
원본 949개
 ├─ STEP 1: 비제조업 제거목록(131개) 제외 → 818개
 ├─ STEP 2: 등급 C 제외 (모니터링 대상) → S+/S/A/B만
 ├─ STEP 3: 지역 필터 (충북/충남/세종/대전/경기/서울만 유지)
 ├─ STEP 4: 연락 가능성 필터 (전화 OR 이메일 보유)
 └─ STEP 5: 코드 부여 + 점수화

[코드 체계]
- PRI_CODE  : P1(S+) / P2(S) / P3(A) / P4(B)
- REG_CODE  : CB(충북) / CN(충남) / SJ(세종) / DJ(대전) / GG(경기) / SU(서울) / ET(기타)
- IND_CODE  : ELC/CHM/FOD/COS/MET/ENV/ENR/MFG/OTH
- CON_CODE  : CN3(전화+이메일+웹) / CN2(2개) / CN1(1개) / CN0(없음)
- IR_ID     : {PRI}-{REG}-{IND}-{0001} 형태 — 종합 식별자

[점수화 (100점 만점)]
- 등급(40): S+=40, S=30, A=20, B=10
- 연락 가능성(30): CN3=30, CN2=20, CN1=10, CN0=0
- 지역(20): CB=20, SJ=18, DJ=15, CN=12, GG=10, SU=5, ET=0
- 업종 적합도(10): 1차 6대 핵심업종=10, 기타 제조=5
"""
import re
import json
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\ir_pipeline_2026_05")
SRC = ROOT / "통합마스터_transitional.xlsx"
OUT = ROOT / "통합마스터_2차필터링.xlsx"

wb = load_workbook(SRC, data_only=True)

# === 제거목록의 No 수집 ===
remove_ws = wb["🗑️ 제거목록(비제조업)"]
remove_nos = set()
for row in remove_ws.iter_rows(min_row=3, values_only=True):
    no = row[0]
    if isinstance(no, (int, float)) and not isinstance(no, bool):
        remove_nos.add(int(no))
print(f"제거목록 No 수집: {len(remove_nos)}개")

# === 통합마스터 전체 로딩 ===
master_ws = wb["📋 통합마스터"]
COLS = ["No", "등급", "기업명", "대표담당", "업종", "업종그룹", "소재지",
        "전화", "이메일", "웹사이트", "직원수", "매출", "상담일", "단계", "비고", "출처"]
master = []
for row in master_ws.iter_rows(min_row=3, values_only=True):
    if not row[0] and not row[2]:
        continue
    rec = dict(zip(COLS, row[:16]))
    if rec["No"] is None:
        continue
    try:
        rec["No"] = int(rec["No"])
    except (ValueError, TypeError):
        continue
    master.append(rec)
print(f"통합마스터 로딩: {len(master)}개")

# === STEP 1: 비제조업 제외 ===
step1 = [r for r in master if r["No"] not in remove_nos]
print(f"STEP1 (비제조업 제외): {len(master)} → {len(step1)}")

# === 코드화 함수 ===
def region_code(addr: str) -> tuple:
    if not addr:
        return "ET", "기타/불명"
    a = str(addr)
    if "충북" in a or "충청북도" in a or any(x in a for x in ["청주", "진천", "음성", "충주", "제천", "단양", "옥천", "영동", "보은", "괴산", "증평"]):
        return "CB", "충북"
    if "충남" in a or "충청남도" in a or any(x in a for x in ["천안", "아산", "서산", "당진", "공주", "보령", "논산", "계룡", "금산", "부여", "서천", "청양", "홍성", "예산", "태안"]):
        return "CN", "충남"
    if "세종" in a:
        return "SJ", "세종"
    if "대전" in a:
        return "DJ", "대전"
    if "경기" in a:
        return "GG", "경기"
    if "서울" in a:
        return "SU", "서울"
    return "ET", "기타"

INDUSTRY_KEYS = {
    "ELC": ["반도체", "전자", "전기", "PCB", "LED", "광학", "디스플레이", "전선", "케이블", "통신", "센서", "IC", "테크", "전기장비", "전기제어"],
    "CHM": ["화학", "화공", "케미칼", "고분자", "폴리머", "신소재", "수지", "도료", "코팅", "접착", "안료", "약품", "산업가스"],
    "FOD": ["식품", "식음료", "식자재", "건강기능", "바이오", "농산", "축산", "수산", "음료", "주류", "제과", "면사", "푸드", "라면"],
    "COS": ["화장품", "코스메", "뷰티", "헤어", "스킨", "세제"],
    "MET": ["금속", "철강", "스틸", "강관", "주물", "단조", "자동차", "차량", "기계", "부품", "정밀", "구조물"],
    "ENV": ["환경", "재활용", "폐기물", "정수", "여과", "필터", "처리", "정화"],
    "ENR": ["에너지", "전지", "배터리", "수소", "연료전지", "태양광", "풍력", "발전"],
}
CORE_6 = {"ELC", "CHM", "FOD", "COS", "MET", "ENV"}  # 1차 분석 6대 업종

def industry_code(industry: str, group: str) -> tuple:
    text = f"{industry or ''} {group or ''}"
    for code, keys in INDUSTRY_KEYS.items():
        if any(k in text for k in keys):
            return code, code
    if industry and ("제조" in industry or "공업" in industry or "산업" in industry):
        return "MFG", "기타제조"
    return "OTH", "분류미상"

def contact_code(phone, email, website) -> tuple:
    has_p = bool(phone and str(phone).strip())
    has_e = bool(email and str(email).strip())
    has_w = bool(website and str(website).strip())
    n = sum([has_p, has_e, has_w])
    return f"CN{n}", n

def priority_code(grade: str) -> tuple:
    g = (grade or "").strip()
    return {"S+": ("P1", 40), "S": ("P2", 30), "A": ("P3", 20), "B": ("P4", 10), "C": ("P5", 0)}.get(g, ("P9", 0))

# === STEP 2-4: 필터 + 코드화 ===
coded = []
counters = {}
stats = {"step1": len(step1), "step2_C제외": 0, "step3_지역적합": 0, "step4_연락가능": 0, "최종": 0}

# Pass 1: 코드 부여
for rec in step1:
    pri, pri_pts = priority_code(rec["등급"])
    reg, reg_name = region_code(rec["소재지"])
    ind, _ = industry_code(rec["업종"], rec["업종그룹"])
    con, n_contact = contact_code(rec["전화"], rec["이메일"], rec["웹사이트"])

    reg_pts = {"CB": 20, "SJ": 18, "DJ": 15, "CN": 12, "GG": 10, "SU": 5, "ET": 0}.get(reg, 0)
    ind_pts = 10 if ind in CORE_6 else (5 if ind == "MFG" else 0)
    con_pts = n_contact * 10

    total = pri_pts + reg_pts + ind_pts + con_pts

    rec["_PRI_CODE"] = pri; rec["_PRI_PTS"] = pri_pts
    rec["_REG_CODE"] = reg; rec["_REG_NAME"] = reg_name; rec["_REG_PTS"] = reg_pts
    rec["_IND_CODE"] = ind; rec["_IND_PTS"] = ind_pts
    rec["_CON_CODE"] = con; rec["_CON_PTS"] = con_pts
    rec["_TOTAL_PTS"] = total
    coded.append(rec)

# === 필터 적용 ===
# STEP 2: 등급 C 제외
step2 = [r for r in coded if r["_PRI_CODE"] in {"P1", "P2", "P3", "P4"}]
stats["step2_C제외"] = len(step2)
print(f"STEP2 (등급 C 제외): {len(coded)} → {len(step2)}")

# STEP 3: 지역 (CB/CN/SJ/DJ/GG/SU만)
ELIGIBLE_REG = {"CB", "CN", "SJ", "DJ", "GG", "SU"}
step3 = [r for r in step2 if r["_REG_CODE"] in ELIGIBLE_REG]
stats["step3_지역적합"] = len(step3)
print(f"STEP3 (지역 필터): {len(step2)} → {len(step3)}")

# STEP 4: 연락 가능성 CN1 이상
step4 = [r for r in step3 if r["_CON_CODE"] != "CN0"]
stats["step4_연락가능"] = len(step4)
print(f"STEP4 (연락 가능): {len(step3)} → {len(step4)}")

# 정렬: 점수 내림차순, 동점 시 등급 → 연락 → 지역 순
step4.sort(key=lambda r: (-r["_TOTAL_PTS"], r["_PRI_CODE"], -r["_CON_PTS"], r["_REG_CODE"]))

# === IR_ID 부여 (정렬 후 일련번호) ===
seq_by_combo = {}
for r in step4:
    combo = f'{r["_PRI_CODE"]}-{r["_REG_CODE"]}-{r["_IND_CODE"]}'
    seq_by_combo[combo] = seq_by_combo.get(combo, 0) + 1
    r["_IR_ID"] = f'{combo}-{seq_by_combo[combo]:04d}'

stats["최종"] = len(step4)

# === 통계 보고서용 분포 ===
def dist(records, key):
    d = {}
    for r in records:
        v = r[key]
        d[v] = d.get(v, 0) + 1
    return dict(sorted(d.items(), key=lambda x: -x[1]))

dist_pri = dist(step4, "_PRI_CODE")
dist_reg = dist(step4, "_REG_CODE")
dist_ind = dist(step4, "_IND_CODE")
dist_con = dist(step4, "_CON_CODE")
print(f"\n분포:\n  등급 {dist_pri}\n  지역 {dist_reg}\n  업종 {dist_ind}\n  연락 {dist_con}")

# === Write new sheet ===
if "2차 필터링 결과" in wb.sheetnames:
    del wb["2차 필터링 결과"]
ws2 = wb.create_sheet("2차 필터링 결과", 0)  # 첫 위치

H = Font(bold=True, color="FFFFFF", name="맑은 고딕", size=11)
HF = PatternFill("solid", start_color="305496")
SUB = Font(bold=True, color="FFFFFF", name="맑은 고딕", size=10)
SUBF = PatternFill("solid", start_color="2E75B6")
BD = Border(left=Side(style="thin", color="BFBFBF"), right=Side(style="thin", color="BFBFBF"),
            top=Side(style="thin", color="BFBFBF"), bottom=Side(style="thin", color="BFBFBF"))
CTR = Alignment(horizontal="center", vertical="center", wrap_text=True)
LFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

# 헤더 banner
ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=15)
c = ws2.cell(row=1, column=1, value=f"🎯 2차 필터링 결과 — {len(step4)}개사 (원본 949 → 비제조업 제외 818 → 등급/지역/연락 필터 → {len(step4)})")
c.font = Font(bold=True, color="FFFFFF", size=14, name="맑은 고딕"); c.fill = PatternFill("solid", start_color="1F4E79"); c.alignment = CTR
ws2.row_dimensions[1].height = 28

# 컬럼 헤더
headers = ["IR_ID", "PRI", "REG", "IND", "CON", "점수", "등급", "기업명", "대표/담당", "업종", "소재지", "전화", "이메일", "웹사이트", "상담단계"]
for col, h in enumerate(headers, 1):
    cell = ws2.cell(row=2, column=col, value=h); cell.font = H; cell.fill = HF; cell.alignment = CTR; cell.border = BD
ws2.row_dimensions[2].height = 22

# 데이터
for i, r in enumerate(step4, 3):
    cells = [
        r["_IR_ID"], r["_PRI_CODE"], r["_REG_CODE"], r["_IND_CODE"], r["_CON_CODE"],
        r["_TOTAL_PTS"], r["등급"], r["기업명"], r["대표담당"], r["업종"],
        r["소재지"], r["전화"], r["이메일"], r["웹사이트"], r["단계"],
    ]
    for col, v in enumerate(cells, 1):
        cell = ws2.cell(row=i, column=col, value=v); cell.border = BD
        cell.alignment = CTR if col <= 6 or col == 7 else LFT
        # 등급 배경색
        if col == 7:
            cell.fill = {"S+": PatternFill("solid", start_color="C00000"),
                         "S": PatternFill("solid", start_color="ED7D31"),
                         "A": PatternFill("solid", start_color="FFC000"),
                         "B": PatternFill("solid", start_color="70AD47")}.get(r["등급"], PatternFill())
            if r["등급"] in ("S+", "S"):
                cell.font = Font(bold=True, color="FFFFFF")
            elif r["등급"] in ("A", "B"):
                cell.font = Font(bold=True)

widths = [22, 5, 5, 5, 5, 7, 6, 24, 16, 30, 36, 16, 26, 26, 12]
for i, w in enumerate(widths, 1):
    ws2.column_dimensions[get_column_letter(i)].width = w
ws2.freeze_panes = "A3"

# === 필터링 과정 설명 시트 ===
if "필터링 설명" in wb.sheetnames:
    del wb["필터링 설명"]
ws3 = wb.create_sheet("필터링 설명", 1)

row = 1
ws3.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
c = ws3.cell(row=row, column=1, value="📊 2차 필터링 과정 및 데이터 코드화 체계")
c.font = Font(bold=True, color="FFFFFF", size=14, name="맑은 고딕"); c.fill = PatternFill("solid", start_color="1F4E79"); c.alignment = CTR
ws3.row_dimensions[row].height = 28
row += 2

# 필터링 흐름
ws3.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
c = ws3.cell(row=row, column=1, value="【필터링 흐름】 949개 → 최종 압축")
c.font = SUB; c.fill = SUBF; c.alignment = LFT
row += 1
for h in ["STEP", "처리 내용", "변화", "남은 수"]:
    cell = ws3.cell(row=row, column=["STEP", "처리 내용", "변화", "남은 수"].index(h)+1, value=h)
    cell.font = H; cell.fill = HF; cell.alignment = CTR; cell.border = BD
row += 1
flow = [
    ("원본", "통합마스터 시트 전체 949개", "기준", 949),
    ("STEP 1", "🗑️ 제거목록(비제조업) 131개 제외 — 폐품처리장·고물상·재활용센터 등 비제조 카테고리", f"−{949-stats['step1']}", stats["step1"]),
    ("STEP 2", "등급 C 제외 — '모니터링 대상, 정보보완 후 격상' 단계는 즉시 IR 부적합", f"−{stats['step1']-stats['step2_C제외']}", stats["step2_C제외"]),
    ("STEP 3", "지역 필터 — 진천 2시간 권역(충북·충남·세종·대전·경기·서울) 외 제외", f"−{stats['step2_C제외']-stats['step3_지역적합']}", stats["step3_지역적합"]),
    ("STEP 4", "연락 가능성 — 전화·이메일·웹사이트 0개(CN0) 제외, 콜드 접촉 불가", f"−{stats['step3_지역적합']-stats['step4_연락가능']}", stats["step4_연락가능"]),
]
for s in flow:
    for col, v in enumerate(s, 1):
        cell = ws3.cell(row=row, column=col, value=v); cell.border = BD; cell.alignment = CTR if col != 2 else LFT
        if s[0] == "STEP 4" and col == 4:
            cell.fill = PatternFill("solid", start_color="FFE599"); cell.font = Font(bold=True)
    row += 1
row += 1

# 코드 체계
ws3.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
c = ws3.cell(row=row, column=1, value="【데이터 코드화 체계】 5종 코드 + 종합 IR_ID")
c.font = SUB; c.fill = SUBF; c.alignment = LFT
row += 1
for h in ["코드", "값", "의미", "점수 가중치"]:
    cell = ws3.cell(row=row, column=["코드", "값", "의미", "점수 가중치"].index(h)+1, value=h)
    cell.font = H; cell.fill = HF; cell.alignment = CTR; cell.border = BD
row += 1
codes = [
    ("PRI", "P1", "S+ 등급 (실제 상담 완료)", "40점"),
    ("PRI", "P2", "S 등급 (전략적 핵심)", "30점"),
    ("PRI", "P3", "A 등급 (적합)", "20점"),
    ("PRI", "P4", "B 등급 (잠재)", "10점"),
    ("REG", "CB", "충북 (진천·청주·음성·충주·괴산 등)", "20점"),
    ("REG", "SJ", "세종", "18점"),
    ("REG", "DJ", "대전", "15점"),
    ("REG", "CN", "충남 (천안·아산·당진·서산 등)", "12점"),
    ("REG", "GG", "경기 (평택·안성·화성 등)", "10점"),
    ("REG", "SU", "서울", "5점"),
    ("IND", "ELC/CHM/FOD/COS/MET/ENV", "1차 6대 핵심 업종", "10점"),
    ("IND", "ENR", "에너지/소재 (S+ DIG에어가스 등 1차 분석에선 별개)", "5점"),
    ("IND", "MFG", "기타 제조업", "5점"),
    ("IND", "OTH", "분류 미상", "0점"),
    ("CON", "CN3", "전화 + 이메일 + 웹사이트 모두 보유 — 최우선 접촉 가능", "30점"),
    ("CON", "CN2", "2개 보유", "20점"),
    ("CON", "CN1", "1개만 보유", "10점"),
    ("CON", "CN0", "보유 없음 → 4단계에서 제외", "필터 제외"),
]
for s in codes:
    for col, v in enumerate(s, 1):
        cell = ws3.cell(row=row, column=col, value=v); cell.border = BD; cell.alignment = LFT
    row += 1
row += 1

# IR_ID 설명
ws3.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
c = ws3.cell(row=row, column=1, value="【IR_ID 형식】 종합 식별 코드")
c.font = SUB; c.fill = SUBF; c.alignment = LFT
row += 1
ws3.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
c = ws3.cell(row=row, column=1, value="구조: {PRI}-{REG}-{IND}-{0001}    /    예: P1-CB-ELC-0001 = S+등급·충북·전자/반도체 1번 기업")
c.font = Font(size=11, name="맑은 고딕"); c.alignment = LFT; c.fill = PatternFill("solid", start_color="FFF2CC")
ws3.row_dimensions[row].height = 22
row += 2

# 최종 분포
ws3.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
c = ws3.cell(row=row, column=1, value=f"【최종 {len(step4)}개사 분포】")
c.font = SUB; c.fill = SUBF; c.alignment = LFT
row += 1

dist_table = [
    ("등급 분포", " / ".join([f"{k}={v}" for k, v in dist_pri.items()])),
    ("지역 분포", " / ".join([f"{k}={v}" for k, v in dist_reg.items()])),
    ("업종 분포", " / ".join([f"{k}={v}" for k, v in dist_ind.items()])),
    ("연락 분포", " / ".join([f"{k}={v}" for k, v in dist_con.items()])),
]
for label, val in dist_table:
    c = ws3.cell(row=row, column=1, value=label); c.font = Font(bold=True); c.alignment = LFT; c.border = BD
    ws3.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
    c = ws3.cell(row=row, column=2, value=val); c.alignment = LFT; c.border = BD
    row += 1

widths3 = [16, 26, 50, 18]
for i, w in enumerate(widths3, 1):
    ws3.column_dimensions[get_column_letter(i)].width = w

wb.save(OUT)
print(f"\nSaved: {OUT}")
print(f"\n=== 통계 요약 ===")
for k, v in stats.items():
    print(f"  {k}: {v}")
