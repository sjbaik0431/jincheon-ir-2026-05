import json
import sys
from pathlib import Path
p = Path(sys.argv[1])
data = json.loads(p.read_text(encoding="utf-8"))
print(f"Total items: {len(data)}")
print(f"With website: {sum(1 for d in data if d.get('website'))}")
print(f"With email:   {sum(1 for d in data if d.get('emails'))}")
print(f"With phone:   {sum(1 for d in data if d.get('phone'))}")
print()
qs = {}
for d in data:
    q = d.get("searchString", "?")
    qs[q] = qs.get(q, 0) + 1
print(f"Unique searches: {len(qs)}")
print("Top counts:")
for q, n in sorted(qs.items(), key=lambda x: -x[1])[:15]:
    print(f"  {n}건  {q}")
print()
print("With email (showing first 10):")
with_email = [d for d in data if d.get("emails")]
for d in with_email[:10]:
    print(f"  {d.get('title'):30s} | {d.get('emails')}")
