"""Build search query list 'company + city' for all 51 companies."""
import json
import re
from pathlib import Path

ROOT = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\ir_pipeline_2026_05")
companies = json.loads((ROOT / "companies.json").read_text(encoding="utf-8"))

def extract_city(addr: str) -> str:
    if not addr:
        return "한국"
    addr = addr.split(",")[0]
    tokens = addr.split()
    if not tokens:
        return "한국"
    metro_map = {
        "서울": "서울", "부산": "부산", "대구": "대구", "인천": "인천",
        "광주": "광주", "대전": "대전", "울산": "울산", "세종": "세종",
        "경기도": None, "강원도": None, "강원특별자치도": None,
        "충청북도": None, "충청남도": None, "전라북도": None, "전라남도": None,
        "경상북도": None, "경상남도": None, "제주특별자치도": None,
    }
    first = tokens[0]
    if first in metro_map:
        if metro_map[first]:
            return metro_map[first]
        if len(tokens) > 1:
            t = tokens[1]
            return re.sub(r"(시|군|구)$", "", t) or t
    if first.endswith("시") or first.endswith("군") or first.endswith("구"):
        return re.sub(r"(시|군|구)$", "", first) or first
    return tokens[0]

queries = []
for c in companies:
    city = extract_city(c["address"] or "")
    q = f"{c['company']} {city}".strip()
    queries.append({"row_index": c["row_index"], "company": c["company"], "query": q, "city": city})

(ROOT / "queries.json").write_text(json.dumps(queries, ensure_ascii=False, indent=2), encoding="utf-8")
print(f"Built {len(queries)} queries")
for q in queries:
    print(f"  {q['query']}")
print()
print("UNIQUE search strings array (Apify input):")
print(json.dumps([q["query"] for q in queries], ensure_ascii=False))
