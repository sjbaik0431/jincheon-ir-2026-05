"""Inspect the new master file structure (handle hidden sheets)."""
from pathlib import Path
from openpyxl import load_workbook
import pandas as pd

SRC = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\진천_기업연락처_통합마스터.xlsx")
wb = load_workbook(SRC, read_only=False, data_only=True)
print("All sheets in workbook:")
for s in wb.sheetnames:
    ws = wb[s]
    print(f"  - '{s}' (state={ws.sheet_state}, dim={ws.dimensions}, max={ws.max_row}x{ws.max_column})")

print()
for s in wb.sheetnames:
    ws = wb[s]
    if ws.sheet_state == "hidden":
        ws.sheet_state = "visible"
    print(f"=== Sheet '{s}' (first 12 rows) ===")
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=12, values_only=True)):
        print(f"  R{row_idx+1}: {row}")
    print()
