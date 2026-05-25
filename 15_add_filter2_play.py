"""Add play button to 통합마스터_2차필터링.xlsx top of new sheets."""
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

ROOT = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\ir_pipeline_2026_05")
XLSX = ROOT / "통합마스터_2차필터링.xlsx"

wb = load_workbook(XLSX)

for sname, ncol in [("2차 필터링 결과", 15), ("필터링 설명", 4)]:
    if sname not in wb.sheetnames:
        continue
    ws = wb[sname]
    ws.insert_rows(1, amount=2)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c1 = ws.cell(row=1, column=1, value="🎧 음성 안내 — 2차 필터링 과정 및 데이터 코드화 (약 6분)")
    c1.font = Font(bold=True, size=11, color="FFFFFF", name="맑은 고딕")
    c1.fill = PatternFill("solid", start_color="27AE60")
    c1.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    c2 = ws.cell(row=2, column=1, value="▶  클릭하여 재생 (narration_filter2.mp3)  ▶")
    c2.font = Font(bold=True, size=14, color="FFFFFF", name="맑은 고딕")
    c2.fill = PatternFill("solid", start_color="1F8B45")
    c2.alignment = Alignment(horizontal="center", vertical="center")
    c2.hyperlink = "narration_filter2.mp3"
    ws.row_dimensions[2].height = 30

wb.save(XLSX)
print(f"Updated: {XLSX}")
