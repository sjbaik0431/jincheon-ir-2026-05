"""Merge Apify+DART results into master Excel, generate IR map dashboard HTML."""
import json
import re
from pathlib import Path
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

ROOT = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\ir_pipeline_2026_05")
SRC_XLSX = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\jc분양상담리스트26.05.xlsx")
OUT_XLSX = ROOT / "jc분양상담리스트_v_with_ir.xlsx"
OUT_HTML = ROOT / "ir_map_dashboard.html"

companies = json.loads((ROOT / "companies.json").read_text(encoding="utf-8"))
dart = json.loads((ROOT / "dart_matches.json").read_text(encoding="utf-8"))
gmaps_existing = json.loads((ROOT / "gmaps_existing.json").read_text(encoding="utf-8")) if (ROOT / "gmaps_existing.json").exists() else []
gmaps_new = json.loads((ROOT / "gmaps_new.json").read_text(encoding="utf-8")) if (ROOT / "gmaps_new.json").exists() else []

# Build lookup: company name -> dart record
dart_lookup = {}
for d in dart["matched_high_confidence"]:
    dart_lookup[d["company"]] = d

# Build lookup: search string -> gmaps record
gmaps_lookup = {}
for g in gmaps_existing:
    key = g.get("searchString", "")
    if key:
        gmaps_lookup[key] = g

# === Sheet 1: Update existing master with enrichment columns ===
wb = load_workbook(SRC_XLSX)
ws = wb["진천분양상담list1."]
header_row = 1
# Find next available column
last_col = ws.max_column
new_headers = ["DART_CorpCode", "GMap_Phone", "GMap_Address", "GMap_Website", "GMap_Email", "GMap_Rating", "GMap_Reviews", "Lat", "Lng"]
for i, h in enumerate(new_headers):
    c = ws.cell(row=2, column=last_col + 1 + i, value=h)
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", start_color="305496")
    c.alignment = Alignment(horizontal="center")

# Map company -> queries
queries = json.loads((ROOT / "queries.json").read_text(encoding="utf-8"))
query_by_row = {q["row_index"]: q["query"] for q in queries}

for c in companies:
    row = c["row_index"] + 1  # openpyxl is 1-based, df row 4 = excel row 5
    base = last_col + 1
    # DART
    d = dart_lookup.get(c["company"])
    if d:
        ws.cell(row=row, column=base, value=d.get("corp_code"))
    # GMaps
    q = query_by_row.get(c["row_index"])
    g = gmaps_lookup.get(q)
    if g:
        ws.cell(row=row, column=base + 1, value=g.get("phone"))
        ws.cell(row=row, column=base + 2, value=g.get("address"))
        ws.cell(row=row, column=base + 3, value=g.get("website") or g.get("domain"))
        emails = g.get("emails", [])
        ws.cell(row=row, column=base + 4, value=", ".join(emails[:3]) if emails else "")
        ws.cell(row=row, column=base + 5, value=g.get("totalScore"))
        ws.cell(row=row, column=base + 6, value=g.get("reviewsCount"))
        loc = g.get("location") or {}
        ws.cell(row=row, column=base + 7, value=loc.get("lat"))
        ws.cell(row=row, column=base + 8, value=loc.get("lng"))

# === Sheet: 신규 IR 타깃 ===
if "신규IR타깃" not in wb.sheetnames:
    nt = wb.create_sheet("신규IR타깃")
else:
    nt = wb["신규IR타깃"]
    nt.delete_rows(1, nt.max_row)
headers = ["순번", "업체명", "카테고리", "주소", "전화", "웹사이트", "이메일", "평점", "리뷰수", "위도", "경도", "검색어"]
for col, h in enumerate(headers, 1):
    cell = nt.cell(row=1, column=col, value=h)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", start_color="2E75B6")
    cell.alignment = Alignment(horizontal="center")
for i, g in enumerate(gmaps_new, 2):
    loc = g.get("location") or {}
    emails = g.get("emails", [])
    nt.cell(row=i, column=1, value=i - 1)
    nt.cell(row=i, column=2, value=g.get("title"))
    nt.cell(row=i, column=3, value=g.get("categoryName"))
    nt.cell(row=i, column=4, value=g.get("address"))
    nt.cell(row=i, column=5, value=g.get("phone"))
    nt.cell(row=i, column=6, value=g.get("website") or g.get("domain"))
    nt.cell(row=i, column=7, value=", ".join(emails[:3]) if emails else "")
    nt.cell(row=i, column=8, value=g.get("totalScore"))
    nt.cell(row=i, column=9, value=g.get("reviewsCount"))
    nt.cell(row=i, column=10, value=loc.get("lat"))
    nt.cell(row=i, column=11, value=loc.get("lng"))
    nt.cell(row=i, column=12, value=g.get("searchString"))
for col in range(1, len(headers) + 1):
    nt.column_dimensions[chr(64 + col) if col <= 26 else "A" + chr(64 + col - 26)].width = 18

wb.save(OUT_XLSX)
print(f"Saved: {OUT_XLSX}")

# === HTML Dashboard ===
import html

JINCHEON_LAT, JINCHEON_LNG = 36.8559, 127.4357

def safe(v, default=""):
    if v is None:
        return default
    return html.escape(str(v))

existing_markers = []
for c in companies:
    q = query_by_row.get(c["row_index"])
    g = gmaps_lookup.get(q)
    if g and g.get("location"):
        loc = g["location"]
        existing_markers.append({
            "lat": loc["lat"], "lng": loc["lng"],
            "name": c["company"], "ceo": c["ceo"] or "",
            "industry": c["industry_group"] or c["industry"] or "",
            "phone": g.get("phone") or c["phone"] or "",
            "website": g.get("website") or "",
            "emails": (g.get("emails") or [None])[0] or "",
            "address": g.get("address") or c["address"] or "",
            "rating": g.get("totalScore") or "",
            "type": "existing",
        })

new_markers = []
for g in gmaps_new:
    if g.get("location"):
        loc = g["location"]
        new_markers.append({
            "lat": loc["lat"], "lng": loc["lng"],
            "name": g.get("title") or "", "category": g.get("categoryName") or "",
            "phone": g.get("phone") or "",
            "website": g.get("website") or "",
            "emails": (g.get("emails") or [None])[0] or "",
            "address": g.get("address") or "",
            "rating": g.get("totalScore") or "",
            "type": "new",
        })

now_kst = datetime.now().strftime("%Y-%m-%d %H:%M")
html_doc = f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8">
<title>충북의 산업단지 IR 타깃 지도 — {now_kst}</title>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css"/>
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<style>
body {{ margin: 0; font-family: 'Malgun Gothic', Arial, sans-serif; }}
header {{ background: #1F4E79; color: white; padding: 14px 20px; }}
header h1 {{ margin: 0; font-size: 20px; }}
header .sub {{ font-size: 13px; opacity: 0.85; margin-top: 4px; }}
#stats {{ display: flex; gap: 20px; padding: 12px 20px; background: #f0f4f8; border-bottom: 1px solid #ddd; font-size: 14px; }}
.stat {{ background: white; padding: 8px 14px; border-radius: 6px; box-shadow: 0 1px 3px rgba(0,0,0,.06); }}
.stat .num {{ font-size: 22px; font-weight: bold; color: #1F4E79; }}
.stat .label {{ font-size: 11px; color: #666; }}
#map {{ height: calc(100vh - 130px); }}
.legend {{ background: white; padding: 8px 12px; border-radius: 4px; box-shadow: 0 1px 4px rgba(0,0,0,.15); font-size: 12px; }}
.legend .dot {{ display: inline-block; width: 10px; height: 10px; border-radius: 50%; margin-right: 6px; }}
.popup b {{ color: #1F4E79; }}
.popup a {{ color: #2A6FA6; }}
</style></head>
<body>
<header>
  <h1>🏭 충북의 산업단지 IR 타깃 지도</h1>
  <div class="sub">생성: {now_kst} | 충북의 산업단지개발(주) | Apify + Google Maps</div>
</header>
<div id="stats">
  <div class="stat"><div class="num">{len(existing_markers)}</div><div class="label">기존 상담 기업 (지도 표시)</div></div>
  <div class="stat"><div class="num">{len(new_markers)}</div><div class="label">신규 IR 타깃</div></div>
  <div class="stat"><div class="num">{sum(1 for m in new_markers if m['website'])}</div><div class="label">신규 중 웹사이트 보유</div></div>
  <div class="stat"><div class="num">{sum(1 for m in new_markers if m['emails'])}</div><div class="label">신규 중 이메일 확보</div></div>
</div>
<div id="map"></div>
<script>
var map = L.map('map').setView([{JINCHEON_LAT}, {JINCHEON_LNG}], 9);
L.tileLayer('https://{{s}}.tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png', {{maxZoom: 18, attribution: '© OpenStreetMap'}}).addTo(map);

var jincheon = L.circle([{JINCHEON_LAT}, {JINCHEON_LNG}], {{radius: 30000, color: '#E74C3C', fillColor: '#E74C3C', fillOpacity: 0.1}}).addTo(map);
jincheon.bindTooltip('충북의 산업단지 30km 권역', {{permanent: false}});
L.marker([{JINCHEON_LAT}, {JINCHEON_LNG}], {{icon: L.divIcon({{html: '🏭', iconSize: [30, 30], className: 'jincheon-icon'}})}}).addTo(map).bindPopup('<b>충북의 산업단지</b><br>충북 진천군');

var existing = {json.dumps(existing_markers, ensure_ascii=False)};
var newTargets = {json.dumps(new_markers, ensure_ascii=False)};

existing.forEach(function(m) {{
  var popup = '<div class="popup"><b>' + m.name + '</b><br>'
    + '<small>업종: ' + (m.industry||'-') + ' | 대표: ' + (m.ceo||'-') + '</small><br>'
    + '주소: ' + (m.address||'-') + '<br>'
    + '전화: ' + (m.phone||'-') + '<br>'
    + (m.website ? '웹: <a href="' + m.website + '" target="_blank">' + m.website + '</a><br>' : '')
    + (m.emails ? '이메일: ' + m.emails + '<br>' : '')
    + (m.rating ? '평점: ' + m.rating + ' ⭐' : '')
    + '</div>';
  L.circleMarker([m.lat, m.lng], {{radius: 7, color: '#1F4E79', fillColor: '#1F4E79', fillOpacity: 0.7}}).addTo(map).bindPopup(popup);
}});

newTargets.forEach(function(m) {{
  var popup = '<div class="popup"><b>' + m.name + '</b> <span style="background:#27AE60;color:white;font-size:10px;padding:2px 5px;border-radius:3px">신규</span><br>'
    + '<small>카테고리: ' + (m.category||'-') + '</small><br>'
    + '주소: ' + (m.address||'-') + '<br>'
    + '전화: ' + (m.phone||'-') + '<br>'
    + (m.website ? '웹: <a href="' + m.website + '" target="_blank">' + m.website + '</a><br>' : '')
    + (m.emails ? '이메일: ' + m.emails + '<br>' : '')
    + (m.rating ? '평점: ' + m.rating + ' ⭐' : '')
    + '</div>';
  L.circleMarker([m.lat, m.lng], {{radius: 5, color: '#27AE60', fillColor: '#27AE60', fillOpacity: 0.6}}).addTo(map).bindPopup(popup);
}});

var legend = L.control({{position: 'bottomright'}});
legend.onAdd = function() {{
  var div = L.DomUtil.create('div', 'legend');
  div.innerHTML = '<b>범례</b><br>'
    + '<span class="dot" style="background:#E74C3C"></span> 충북의 산업단지 권역<br>'
    + '<span class="dot" style="background:#1F4E79"></span> 기존 상담 ' + existing.length + '개사<br>'
    + '<span class="dot" style="background:#27AE60"></span> 신규 IR 타깃 ' + newTargets.length + '개사';
  return div;
}};
legend.addTo(map);
</script>
</body></html>
"""

OUT_HTML.write_text(html_doc, encoding="utf-8")
print(f"Saved: {OUT_HTML}")
print(f"Markers: existing={len(existing_markers)}, new={len(new_markers)}")
