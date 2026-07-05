"""Generate Top 10 IR target visit packages (HTML)."""
import json
import html
from pathlib import Path
from datetime import datetime

ROOT = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\ir_pipeline_2026_05")
companies = json.loads((ROOT / "companies.json").read_text(encoding="utf-8"))
dart = json.loads((ROOT / "dart_matches.json").read_text(encoding="utf-8"))
gmaps = json.loads((ROOT / "gmaps_existing.json").read_text(encoding="utf-8"))
queries = json.loads((ROOT / "queries.json").read_text(encoding="utf-8"))

dart_lookup = {d["company"]: d for d in dart["matched_high_confidence"]}
q_by_row = {q["row_index"]: q["query"] for q in queries}
gmap_by_q = {}
for g in gmaps:
    q = g.get("searchString")
    if q and q not in gmap_by_q:
        gmap_by_q[q] = g

# Top 10 from ④ sheet (manually entered per user's existing strategy)
TOP10 = [
    ("창성시트", "S", 83, "광학필름", "박병현 전무 / 박영민 기획부장", "26.3월 착공",
     "최우선 계약 대상. LG디스플레이 협력사 가능성. 전담 PM 배치, 군수 면담 주선."),
    ("코스메카코리아", "A", 70, "화장품제조", "나수민전무", "2026 전반기",
     "청약완료/필지결정 단계. 2주 내 재방문 - 필지 확정 + 지원금 상세 안내."),
    ("한국바이오팜", "A", 67, "건강기능식품", "박정현 부장", "26.6월",
     "유해물질 기업과 분리한 필지 제안 필수(고객 요청사항). 청정필지 패키지."),
    ("면사랑", "A", 64, "식품제조", "진경동부장 / 한준수과장", "빠른시기",
     "공장 확장이전 수요. 용수·폐수 처리 역량 사전 확보 필요."),
    ("제이엔티지", "A", 62, "반도체", "이은숙대표 / 송창운 관재팀장", "26 하반기",
     "20kW 전력 공급 시설 확인. 산업용수 공급 가능성 공유."),
    ("제이지로지스틱스", "B", 59, "액체 여과기", "김정구대표", "26.3~5월",
     "월 1~2회 정기연락. 경쟁단지 차별화 인센티브 패키지 제안."),
    ("에코프로HN", "B", 57, "환경/재활용", "김영훈 플랜트사업1팀 수석", "27년~",
     "에코프로 그룹 상장사. 청주 본사와 연계 시너지. 장기 관계 관리."),
    ("DIG에어가스", "B", 56, "산업용가스", "조형세 과장", "2023.07",
     "LG화학 협력사 검토 진행 중. 4차 상담 완료, 차주 결정 임박."),
    ("수정케미칼", "B", 54, "화학소재", "장수정대표", "SPC진행 중",
     "SPC 단계 도달. 계약서 작성 준비. 즉시 행동."),
    ("마이셀", "B", 54, "친환경가죽(버섯균사체)", "한성은 매니저(담당자 변경)", "25년말~26년초",
     "친환경 산업 ESG 가산점. 정부 지원사업 매칭 제안."),
]

def safe(v): return html.escape(str(v)) if v else "-"

rows_html = ""
for rank, (name, grade, score, ind, ceo, when, action) in enumerate(TOP10, 1):
    # find matching company in our data
    c = next((x for x in companies if x["company"] == name or x["company_full"] == name or name in x["company_full"]), None)
    dart_info = dart_lookup.get(name) or dart_lookup.get(c["company"] if c else "")
    q = q_by_row.get(c["row_index"]) if c else None
    g = gmap_by_q.get(q) if q else None

    addr = (c["address"] if c else "") or "-"
    phone = (g.get("phone") if g else "") or (c["phone"] if c else "") or "-"
    website = (g.get("website") if g else "") or (f"http://{g.get('domain')}" if g and g.get("domain") else "")
    emails = ", ".join(g.get("emails", [])[:3]) if g else ""
    dart_html = ""
    if dart_info:
        cc = dart_info["corp_code"]
        sc = dart_info.get("stock_code", "")
        dart_html = f'DART corp_code: <code>{cc}</code>' + (f' | 상장 <code>{sc}</code>' if sc else '')

    grade_color = {"S": "#C0392B", "A": "#E67E22", "B": "#F1C40F", "C": "#3498DB", "D": "#7F8C8D"}.get(grade, "#666")

    rows_html += f"""
    <article class="card">
      <div class="head">
        <div class="rank">#{rank}</div>
        <div class="grade" style="background:{grade_color}">{grade}</div>
        <div class="score">{score}점</div>
        <h2>{safe(name)}</h2>
        <div class="meta">{safe(ind)} | 착공 예정: {safe(when)}</div>
      </div>
      <div class="body">
        <div class="row"><b>대표/담당:</b> {safe(ceo)}</div>
        <div class="row"><b>주소:</b> {safe(addr)}</div>
        <div class="row"><b>전화:</b> {safe(phone)}</div>
        {f'<div class="row"><b>웹:</b> <a href="{html.escape(website)}" target="_blank">{html.escape(website)}</a></div>' if website else ''}
        {f'<div class="row"><b>이메일:</b> {safe(emails)}</div>' if emails else ''}
        {f'<div class="row dart">{dart_html}</div>' if dart_html else ''}
      </div>
      <div class="action">
        <b>🎯 추천 액션:</b> {safe(action)}
      </div>
    </article>
    """

now = datetime.now().strftime("%Y-%m-%d %H:%M")
doc = f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8">
<title>충북의 산업단지 Top10 IR 방문 패키지</title>
<style>
@page {{ size: A4; margin: 12mm; }}
body {{ font-family: 'Malgun Gothic', 'Noto Sans KR', sans-serif; max-width: 1100px; margin: 0 auto; padding: 20px; background: #F5F7FA; color: #222; }}
h1 {{ background: linear-gradient(135deg, #1F4E79, #2E75B6); color: white; padding: 16px 24px; border-radius: 8px; margin: 0 0 8px; }}
.sub {{ color: #555; font-size: 13px; padding: 0 8px 16px; }}
.card {{ background: white; border-radius: 10px; padding: 18px 24px; margin-bottom: 16px; box-shadow: 0 2px 8px rgba(0,0,0,.08); page-break-inside: avoid; }}
.head {{ display: grid; grid-template-columns: 50px 50px 80px 1fr; align-items: center; gap: 12px; margin-bottom: 10px; border-bottom: 2px solid #f0f0f0; padding-bottom: 10px; }}
.rank {{ font-size: 22px; font-weight: bold; color: #1F4E79; }}
.grade {{ color: white; font-weight: bold; text-align: center; padding: 6px 0; border-radius: 6px; font-size: 18px; }}
.score {{ font-size: 14px; color: #666; }}
h2 {{ grid-column: 1 / -1; margin: 8px 0 0; font-size: 19px; color: #1F4E79; }}
.meta {{ grid-column: 1 / -1; color: #888; font-size: 13px; }}
.body .row {{ padding: 4px 0; font-size: 14px; }}
.body .row b {{ display: inline-block; min-width: 80px; color: #555; }}
.dart {{ font-size: 12px; color: #2E75B6; background: #EBF3FA; padding: 6px 10px; border-radius: 4px; }}
.dart code {{ background: white; padding: 1px 6px; border-radius: 3px; }}
.action {{ margin-top: 10px; background: #FFF8E1; padding: 10px 14px; border-left: 4px solid #FFB300; border-radius: 4px; font-size: 14px; }}
a {{ color: #2E75B6; }}
.print-btn {{ position: fixed; top: 20px; right: 20px; background: #1F4E79; color: white; padding: 10px 20px; border: none; border-radius: 6px; cursor: pointer; font-size: 14px; box-shadow: 0 2px 8px rgba(0,0,0,.2); }}
@media print {{ .print-btn {{ display: none; }} body {{ background: white; }} }}
</style></head>
<body>
<button class="print-btn" onclick="window.print()">🖨 인쇄/PDF 저장</button>
<h1>🏭 충북의 산업단지 Top 10 IR 방문 패키지</h1>
<div class="sub">생성: {now} | 충북의 산업단지개발(주) | 분양상담 상위 10개사 (S 1 + A 4 + B 5)</div>
{rows_html}
<div style="text-align:center; padding: 20px; color:#888; font-size:12px;">
  자료 출처: 분양상담리스트 + DART(opendart MCP) + Google Maps(Apify lukaskrivka/google-maps-with-contact-details)
</div>
</body></html>
"""

(ROOT / "ir_top10_package.html").write_text(doc, encoding="utf-8")
print(f"Saved: {ROOT / 'ir_top10_package.html'}")
