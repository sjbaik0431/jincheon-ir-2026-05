"""Add play button (cell with hyperlink to MP3) at top of 신규IR_선정사유 sheet."""
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\ir_pipeline_2026_05")
XLSX = ROOT / "jc분양상담리스트_v_with_ir.xlsx"

# Open with fallback
import shutil
OUT = XLSX
try:
    with open(XLSX, "ab"):
        pass
except (PermissionError, OSError):
    OUT = ROOT / "jc분양상담리스트_v3_with_audio.xlsx"
    shutil.copy(XLSX, OUT)
    print(f"⚠️ 원본 잠김 → 임시 파일: {OUT.name}")

wb = load_workbook(XLSX)
ws = wb["신규IR_선정사유"]

# Insert 3 rows at the top for the play button banner
ws.insert_rows(1, amount=3)

# Row 1: 음성 안내 라벨
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
c1 = ws.cell(row=1, column=1, value="🎧 음성 안내 — 신규 IR 442사 선정 사유 및 한계점 (약 4분 30초)")
c1.font = Font(bold=True, size=13, color="FFFFFF", name="맑은 고딕")
c1.fill = PatternFill("solid", start_color="6B5B95")
c1.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 24

# Row 2: 재생 버튼 (큰 셀, 하이퍼링크)
ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=6)
c2 = ws.cell(row=2, column=1, value="▶  클릭하여 재생  ▶")
c2.font = Font(bold=True, size=20, color="FFFFFF", name="맑은 고딕")
c2.fill = PatternFill("solid", start_color="27AE60")
c2.alignment = Alignment(horizontal="center", vertical="center")
c2.hyperlink = "narration_rationale.mp3"
ws.row_dimensions[2].height = 40

# Row 3: 안내 텍스트
ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=6)
c3 = ws.cell(row=3, column=1, value="셀을 클릭하면 기본 미디어 플레이어로 음성 안내가 재생됩니다. (mp3 파일 위치: 본 엑셀과 같은 폴더)")
c3.font = Font(italic=True, size=10, color="595959", name="맑은 고딕")
c3.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[3].height = 20

# Also add to the main 진천분양상담list1. sheet at top
main_ws = wb["진천분양상담list1."]
main_ws.insert_rows(1, amount=2)
main_ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
m1 = main_ws.cell(row=1, column=1, value="🎧 신규 IR 442사 선정 사유 음성 안내 (4분 30초)  →  [신규IR_선정사유] 시트 또는 같은 폴더의 narration_rationale.mp3 재생")
m1.font = Font(bold=True, size=11, color="FFFFFF", name="맑은 고딕")
m1.fill = PatternFill("solid", start_color="6B5B95")
m1.alignment = Alignment(horizontal="center", vertical="center")
main_ws.row_dimensions[1].height = 22

main_ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=10)
m2 = main_ws.cell(row=2, column=1, value="▶  음성 안내 재생  ▶")
m2.font = Font(bold=True, size=16, color="FFFFFF", name="맑은 고딕")
m2.fill = PatternFill("solid", start_color="27AE60")
m2.alignment = Alignment(horizontal="center", vertical="center")
m2.hyperlink = "narration_rationale.mp3"
main_ws.row_dimensions[2].height = 32

# Also add to 신규IR타깃 sheet
if "신규IR타깃" in wb.sheetnames:
    t_ws = wb["신규IR타깃"]
    t_ws.insert_rows(1, amount=2)
    t_ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
    t1 = t_ws.cell(row=1, column=1, value="🎧 이 신규 442사가 어떻게 선정되었는지 음성으로 듣기")
    t1.font = Font(bold=True, size=11, color="FFFFFF", name="맑은 고딕")
    t1.fill = PatternFill("solid", start_color="6B5B95")
    t1.alignment = Alignment(horizontal="center", vertical="center")
    t_ws.row_dimensions[1].height = 22

    t_ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=12)
    t2 = t_ws.cell(row=2, column=1, value="▶  음성 안내 재생 (4분 30초)  ▶")
    t2.font = Font(bold=True, size=14, color="FFFFFF", name="맑은 고딕")
    t2.fill = PatternFill("solid", start_color="27AE60")
    t2.alignment = Alignment(horizontal="center", vertical="center")
    t2.hyperlink = "narration_rationale.mp3"
    t_ws.row_dimensions[2].height = 30

# Make 신규IR_선정사유 the first sheet to be visible
sheet_names = wb.sheetnames
if "신규IR_선정사유" in sheet_names:
    idx = sheet_names.index("신규IR_선정사유")
    if idx != 0:
        wb.move_sheet("신규IR_선정사유", offset=-idx)

wb.save(OUT)
print(f"Updated: {OUT}")
print("Play button added to: 신규IR_선정사유 / 진천분양상담list1 / 신규IR타깃")
