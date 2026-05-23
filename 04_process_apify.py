"""Process Apify output files — extract minimal fields, save as JSON."""
import json
import sys
from pathlib import Path

ROOT = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\ir_pipeline_2026_05")

KEEP_FIELDS = [
    "title", "categoryName", "address", "city", "state",
    "phone", "phoneUnformatted", "website", "domain",
    "totalScore", "reviewsCount", "location", "placeId",
    "emails", "phones", "linkedIns", "facebooks", "instagrams",
    "youtubes", "searchString", "rank",
]

def trim(item):
    out = {}
    for k in KEEP_FIELDS:
        v = item.get(k)
        if v not in (None, "", [], {}):
            out[k] = v
    return out

def process(src_path: Path, out_path: Path):
    raw = src_path.read_text(encoding="utf-8")
    # The dump from MCP is JSON of the wrapper. Find items array
    data = json.loads(raw)
    items = data.get("items") if isinstance(data, dict) else data
    trimmed = [trim(it) for it in items]
    out_path.write_text(json.dumps(trimmed, ensure_ascii=False, indent=2), encoding="utf-8")
    return len(trimmed)

if len(sys.argv) > 1:
    src = Path(sys.argv[1])
    out = ROOT / sys.argv[2]
    n = process(src, out)
    print(f"Processed {n} items → {out}")
    # Print sample
    sample = json.loads(out.read_text(encoding="utf-8"))[:3]
    print(json.dumps(sample, ensure_ascii=False, indent=2)[:1500])
