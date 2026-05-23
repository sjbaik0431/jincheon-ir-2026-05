"""Extract clean company list from jc분양상담리스트26.05.xlsx → companies.json"""
import json
import re
from pathlib import Path
import pandas as pd

SRC = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\jc분양상담리스트26.05.xlsx")
OUT = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\ir_pipeline_2026_05\companies.json")

df = pd.read_excel(SRC, sheet_name="진천분양상담list1.", header=None)

COLS = {
    "consult_date": 0, "need_area": 1, "company": 8, "ceo": 9,
    "industry": 10, "address": 11, "phone": 12,
    "male": 18, "female": 19, "start_planned": 20, "biz_start": 21,
    "industry_code": 22, "summary": 23, "industry_group": 24, "channel": 25,
    "progress": 26, "note": 27,
}

records = []
for i in range(4, len(df)):
    row = df.iloc[i]
    company = row[8]
    if pd.isna(company) or not str(company).strip():
        continue
    rec = {}
    for k, c in COLS.items():
        v = row[c]
        if pd.isna(v):
            rec[k] = None
        else:
            s = str(v).strip().replace("\n", " ")
            rec[k] = s
    rec["company"] = re.sub(r"^\(주\)|^㈜|주식회사", "", rec["company"]).strip()
    rec["company_full"] = str(row[8]).strip()
    rec["row_index"] = int(i)
    records.append(rec)

OUT.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
print(f"Extracted {len(records)} companies → {OUT}")
print("Sample:", json.dumps(records[0], ensure_ascii=False, indent=2))
print("All company names:")
for r in records:
    print(f"  - {r['company']} ({r['ceo']}, {r['industry_group'] or r['industry']})")
