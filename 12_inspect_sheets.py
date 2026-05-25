"""Inspect sheets in detail."""
from openpyxl import load_workbook
from pathlib import Path

SRC = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\ir_pipeline_2026_05\통합마스터_transitional.xlsx")
wb = load_workbook(SRC, data_only=True)

for sname in ["📋 통합마스터", "🗑️ 제거목록(비제조업)", "📊 통계요약", "📊 기업분석리포트"]:
    print(f"\n{'='*80}\nSHEET: {sname}\n{'='*80}")
    ws = wb[sname]
    rows = list(ws.iter_rows(values_only=True))
    for i, row in enumerate(rows[:12]):
        print(f"  R{i+1}: {row}")
    print(f"  ...total {len(rows)} rows")
    if len(rows) > 12:
        print(f"  R{len(rows)}: {rows[-1]}")
