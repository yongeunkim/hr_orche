#!/usr/bin/env python3
"""make_dashboard: 퇴직위험 결과 엑셀을 단일 HTML 대시보드 두 개로 만든다.

사용법:
  python3 make_dashboard/scripts/make_dashboard.py --result <퇴직위험_결과_YYYYMM.xlsx>
      [--source <원본.xlsx>] [--keymap <내부용_키매핑_YYYYMM.csv>] [--out-dir <폴더>]
      [--analyst-json <01_analyst.json>] [--json <02_dashboard.json>]

결과:
  dashboard.html        내부용 (직원 목록·필터·HR 메모)
  dashboard_share.html  공유용 (개인 행 없음, 조직별 요약만, 정적 HTML)

원칙: 점수·등급은 결과 엑셀 값을 그대로 쓴다(재계산 금지). 빈 등급은 미분류로 전체 인원에 포함.
"""
import argparse, html, json, math, os, sys

import pandas as pd

GRADES = ["상", "중", "하", "미분류"]


def die(msg):
    print(f"[make_dashboard] 중단: {msg}", file=sys.stderr)
    sys.exit(2)


def num(v, nd=1):
    try:
        f = float(v)
        return None if math.isnan(f) else round(f, nd)
    except Exception:
        return None


def source_as_of(path):
    xl = pd.ExcelFile(path)
    if "개요" in xl.sheet_names:
        ov = xl.parse("개요")
        hit = ov[ov.iloc[:, 0].astype(str).str.strip() == "기준일"]
        if len(hit):
            return str(hit.iloc[0, 1])[:10]
    if "v_employees_current" in xl.sheet_names:
        v = pd.to_datetime(xl.parse("v_employees_current")["as_of"]).dropna().unique()
        if len(v) == 1:
            return pd.Timestamp(v[0]).strftime("%Y-%m-%d")
    return None


def load_result(path):
    if not os.path.exists(path):
        die(f"결과 엑셀이 없습니다: {path}")
    xl = pd.ExcelFile(path)
    if "직원별_위험" not in xl.sheet_names:
        die("결과 엑셀에 '직원별_위험' 시트가 없습니다. hr-risk 결과 파일이 맞는지 확인하세요.")
    s = {n: xl.parse(n) for n in xl.sheet_names}
    meta = {}
    if "메타" in s:
        meta = dict(zip(s["메타"]["key"].astype(str), s["메타"]["value"]))
    as_of = str(meta.get("as_of", ""))[:10] or None
    if not as_of and "분석_설명" in s:
        n = s["분석_설명"]
        hit = n[n["항목"] == "기준일"]
        as_of = str(hit.iloc[0, 1])[:10] if len(hit) else None
    if not as_of:
        die("결과 엑셀에서 기준일을 읽을 수 없습니다.")
    return s, as_of


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--result", required=True)
    ap.add_argument("--source")
    ap.add_argument("--keymap")
    ap.add_argument("--out-dir", default=".")
    ap.add_argument("--analyst-json")
    ap.add_argument("--json")
    a = ap.parse_args()

    s, as_of = load_result(a.result)
    notes_reason = []
    if a.source:
        src = source_as_of(a.source)
        if src is None:
            die(f"원본 엑셀에서 기준일을 읽을 수 없습니다: {a.source}")
        if src != as_of:
            die(f"기준일 불일치: 결과 엑셀 {as_of} / 원본 {src}. 다른 달 자료는 섞지 않습니다. 같은 달 파일을 주세요.")
    else:
        notes_reason.append("원본 인사 데이터 없이 결과 엑셀만으로 만들었습니다.")

    emp = s["직원별_위험"].copy()
    # 빈 등급도 전체 인원에 포함하고 미분류로 표시 (재계산 없음)
    emp["위험등급"] = emp["위험등급"].where(emp["위험등급"].isin(GRADES[:3]), "미분류")
    total = len(emp)
    counts = {g: int((emp["위험등급"] == g).sum()) for g in GRADES}
    if a.analyst_json and os.path.exists(a.analyst_json):
        aj = json.load(open(a.analyst_json, encoding="utf-8"))
        mine = {"total": total, "high": counts["상"], "mid": counts["중"], "low": counts["하"], "unclassified": counts["미분류"]}
        diff = {k: (aj.get(k), v) for k, v in mine.items() if aj.get(k) != v}
        if diff or str(aj.get("as_of"))[:10] != as_of:
            die(f"01_analyst.json 과 결과 엑셀이 다릅니다: {diff or ('as_of', aj.get('as_of'), as_of)}. 분석 단계를 확인하세요.")

    names = {}
    if a.keymap and os.path.exists(a.keymap):
        km = pd.read_csv(a.keymap, dtype=str)
        names = dict(zip(km["분석키"], km["name"]))

    col = lambda c: emp[c] if c in emp.columns else pd.Series([None] * total)
    avg = {"ot": num(col("최근3개월_평균초과근무(h)").mean()), "raise": num(col("최근인상률(%)").mean()),
           "otd": num(col("초과근무_증가폭(h)").mean())}
    employees = []
    for _, r in emp.iterrows():
        employees.append({
            "key": r["분석키"], "name": names.get(r["분석키"], ""), "div": str(r.get("본부", "")), "org": str(r.get("조직", "")),
            "job": str(r.get("직군", "")), "lvl": str(r.get("직급", "")), "status": str(r.get("재직상태", "")),
            "grade": r["위험등급"], "score": num(r.get("위험점수"), 0), "rank": num(r.get("확인순위"), 0),
            "ot": num(r.get("최근3개월_평균초과근무(h)")), "otd": num(r.get("초과근무_증가폭(h)")),
            "rp": "" if pd.isna(r.get("직전평가")) else str(r.get("직전평가")),
            "rl": "" if pd.isna(r.get("최근평가")) else str(r.get("최근평가")),
            "raise": num(r.get("최근인상률(%)")), "reason": str(r.get("판단근거", "")), "action": str(r.get("권장조치(HR 확인)", "")),
        })

    monthly = None
    if "월별_초과근무" in s and len(s["월별_초과근무"]):
        m = s["월별_초과근무"]
        m = m[m["월"].astype(str) <= as_of[:7]]
        monthly = {"months": m["월"].astype(str).tolist(),
                   "series": {c: [num(v, 2) for v in m[c]] for c in m.columns if c != "월"}}
    notes = s["분석_설명"].values.tolist() if "분석_설명" in s else []
    hyp = s["가설_검증"].to_dict("records") if "가설_검증" in s else []

    data = {"asOf": as_of, "total": total, "counts": counts, "avg": avg, "employees": employees,
            "monthly": monthly, "notes": [[str(x) for x in n] for n in notes], "hyp": hyp,
            "warn": notes_reason}
    os.makedirs(a.out_dir, exist_ok=True)
    internal = os.path.join(a.out_dir, "dashboard.html")
    share = os.path.join(a.out_dir, "dashboard_share.html")
    with open(internal, "w", encoding="utf-8") as f:
        f.write(INTERNAL.replace("__DATA__", json.dumps(data, ensure_ascii=False).replace("</", "<\\/")))
    with open(share, "w", encoding="utf-8") as f:
        f.write(render_share(data, emp))

    contract = {"as_of": as_of, "total": total, "high": counts["상"], "mid": counts["중"], "low": counts["하"],
                "unclassified": counts["미분류"], "files": {"internal": internal, "share": share}}
    if a.json:
        os.makedirs(os.path.dirname(a.json) or ".", exist_ok=True)
        json.dump(contract, open(a.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(json.dumps(contract, ensure_ascii=False))


# ---------------------------------------------------------------- share (static, no personal rows)
def esc(x):
    return html.escape("" if x is None else str(x))


def render_share(d, emp):
    c, t = d["counts"], d["total"]
    pct = lambda n: f"{(100 * n / t):.1f}%" if t else "정의되지 않음(0명)"
    g = (emp.groupby(["본부", "조직"]).agg(
        인원=("분석키", "size"), 상=("위험등급", lambda x: (x == "상").sum()), 중=("위험등급", lambda x: (x == "중").sum()),
        하=("위험등급", lambda x: (x == "하").sum()), 미분류=("위험등급", lambda x: (x == "미분류").sum()),
        초과근무=("최근3개월_평균초과근무(h)", "mean"), 인상률=("최근인상률(%)", "mean")).reset_index()
         .sort_values(["본부", "조직"]))
    rows = "".join(
        f"<tr><td>{esc(r.본부)}</td><td>{esc(r.조직)}</td><td>{r.인원}</td><td class=h>{r.상}</td><td>{r.중}</td><td>{r.하}</td>"
        f"<td>{r.미분류}</td><td>{100*r.상/r.인원:.1f}%</td><td>{'' if pd.isna(r.초과근무) else f'{r.초과근무:.1f}h'}</td>"
        f"<td>{'' if pd.isna(r.인상률) else f'{r.인상률:.1f}%'}</td></tr>" for r in g.itertuples())
    divs = (emp.groupby("본부").agg(인원=("분석키", "size"), 상=("위험등급", lambda x: (x == "상").sum())).reset_index())
    dbars = "".join(
        f"<div class=bar><span>{esc(r.본부)}</span><i style='width:{100*r.상/max(r.인원,1):.1f}%'></i><b>{r.상}/{r.인원}명</b></div>"
        for r in divs.itertuples())
    trend = svg_trend(d["monthly"]) if d["monthly"] else "<p class=na>월별 근태 자료 없음 — 결과 엑셀에 월별_초과근무 시트가 없습니다.</p>"
    return f"""<!DOCTYPE html><html lang=ko><head><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1">
<title>퇴직 위험 요약 (공유용) · {esc(d['asOf'])}</title><style>{CSS}</style></head><body>
<header><h1>퇴직 위험 조직 요약 <small>공유용 · 기준일 {esc(d['asOf'])}</small></h1>
<p class=note>개인별 정보는 포함하지 않습니다. 점수와 등급은 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다.</p></header>
<section class=kpis>
<div class=kpi><span>기준일</span><b>{esc(d['asOf'])}</b></div><div class=kpi><span>전체 인원</span><b>{t}명</b></div>
<div class="kpi hi"><span>상</span><b>{c['상']}명</b></div><div class="kpi mid"><span>중</span><b>{c['중']}명</b></div>
<div class="kpi lo"><span>하</span><b>{c['하']}명</b></div><div class=kpi><span>미분류</span><b>{c['미분류']}명</b></div>
<div class=kpi><span>상 비율 (상÷전체)</span><b>{pct(c['상'])}</b></div></section>
<section><h2>본부별 상 등급 인원</h2>{dbars}</section>
<section><h2>조직별 요약</h2><table><thead><tr><th>본부</th><th>조직</th><th>인원</th><th>상</th><th>중</th><th>하</th><th>미분류</th><th>상 비율</th><th>평균 초과근무(최근3개월)</th><th>평균 인상률</th></tr></thead><tbody>{rows}</tbody></table></section>
<section><h2>본부별 월평균 초과근무</h2>{trend}</section>
<footer>hr-plugin · make_dashboard · 등급은 결과 엑셀 값을 그대로 사용(재계산 없음)</footer></body></html>"""


PALETTE = ["#7aa2f7", "#e0af68", "#9ece6a", "#f7768e", "#bb9af7", "#2ac3de"]


def svg_trend(m):
    months, series = m["months"], m["series"]
    vals = [v for s in series.values() for v in s if v is not None]
    if not months or not vals:
        return "<p class=na>월별 근태 자료 없음</p>"
    W, H, P = 760, 240, 40
    mx = max(vals) * 1.1 or 1
    x = lambda i: P + i * (W - 2 * P) / max(len(months) - 1, 1)
    y = lambda v: H - P - v / mx * (H - 2 * P)
    out = [f"<svg viewBox='0 0 {W} {H}' class=chart role=img aria-label='본부별 월평균 초과근무'>"]
    for k in range(5):
        v = mx * k / 4
        out.append(f"<line x1={P} x2={W-P} y1={y(v):.1f} y2={y(v):.1f} class=grid /><text x=4 y={y(v)+4:.1f} class=ax>{v:.0f}h</text>")
    for i, mo in enumerate(months):
        if i % 2 == 0 or i == len(months) - 1:
            out.append(f"<text x={x(i):.1f} y={H-12} class=ax text-anchor=middle>{mo[2:]}</text>")
    for j, (name, s) in enumerate(series.items()):
        pts = " ".join(f"{x(i):.1f},{y(v):.1f}" for i, v in enumerate(s) if v is not None)
        colr = PALETTE[j % len(PALETTE)]
        out.append(f"<polyline points='{pts}' fill=none stroke='{colr}' stroke-width=2 />")
    out.append("</svg><div class=legend>")
    for j, name in enumerate(series):
        out.append(f"<span><i style='background:{PALETTE[j % len(PALETTE)]}'></i>{esc(name)}</span>")
    out.append("</div>")
    return "".join(out)


CSS = """:root{--bg:#16171a;--panel:#1f2125;--line:#2e3137;--tx:#e6e6e6;--mut:#9aa0a6;--hi:#f7768e;--mid:#e0af68;--lo:#9ece6a;--un:#8a8f98}
*{box-sizing:border-box}body{margin:0;padding:24px 32px;background:var(--bg);color:var(--tx);font:14px/1.5 -apple-system,'Pretendard','Noto Sans KR',sans-serif}
h1{font-size:22px;margin:0}h1 small{font-size:13px;color:var(--mut);font-weight:400;margin-left:8px}h2{font-size:16px;margin:0 0 12px}
section,header{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:16px 18px;margin-bottom:16px}
.note{color:var(--mut);margin:6px 0 0}.na{color:var(--mid);background:#2a2620;padding:10px;border-radius:6px}
.kpis{display:flex;gap:10px;flex-wrap:wrap}.kpi{flex:1 1 120px;background:#25282d;border-radius:8px;padding:10px 12px}.kpi span{display:block;color:var(--mut);font-size:12px}.kpi b{font-size:22px}
.kpi.hi b{color:var(--hi)}.kpi.mid b{color:var(--mid)}.kpi.lo b{color:var(--lo)}
table{width:100%;border-collapse:collapse;font-size:13px}th,td{padding:6px 8px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}th{color:var(--mut);font-weight:500;position:sticky;top:0;background:var(--panel)}
td.h{color:var(--hi);font-weight:600}.bar{display:flex;align-items:center;gap:10px;margin:6px 0}.bar span{width:110px;color:var(--mut)}.bar i{display:block;height:14px;background:var(--hi);border-radius:3px;min-width:2px}.bar b{font-weight:500;font-size:12px}
.chart{width:100%;max-width:900px}.chart .grid{stroke:var(--line)}.chart .ax{fill:var(--mut);font-size:11px}.chart .lg{font-size:11px}.legend{display:flex;gap:16px;flex-wrap:wrap;font-size:12px;color:var(--mut);margin-top:6px}.legend i{display:inline-block;width:12px;height:3px;margin-right:6px;vertical-align:middle}
footer{color:var(--mut);font-size:12px;margin-top:8px}"""

INTERNAL = """<!DOCTYPE html><html lang=ko><head><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1">
<title>퇴직 위험 대시보드 (내부용)</title><style>""" + CSS + """
.filters{display:flex;gap:8px;flex-wrap:wrap;align-items:center;position:sticky;top:0;z-index:5}
select,input,button{background:#25282d;color:var(--tx);border:1px solid var(--line);border-radius:6px;padding:6px 8px;font:inherit}button{cursor:pointer}button:hover{border-color:#555}
.tag{display:inline-block;padding:1px 8px;border-radius:10px;font-size:12px;font-weight:600}.g상{background:#3a2228;color:var(--hi)}.g중{background:#3a3222;color:var(--mid)}.g하{background:#24321f;color:var(--lo)}.g미분류{background:#2b2d31;color:var(--un)}
.tbl{max-height:520px;overflow:auto}.cmp{color:var(--mut);font-size:11px}.up{color:var(--hi)}td input,td select{padding:2px 4px;font-size:12px;width:100%}
.heat td.c{text-align:right}.dist{display:flex;height:26px;border-radius:6px;overflow:hidden;margin:6px 0 4px}.dist div{display:flex;align-items:center;justify-content:center;font-size:12px;color:#111;font-weight:600}
.grid2{display:grid;grid-template-columns:2fr 1fr;gap:16px}@media(max-width:900px){.grid2{grid-template-columns:1fr}}details summary{cursor:pointer;font-weight:600}
</style></head><body>
<header><h1>퇴직 위험 대시보드 <small id=sub></small></h1>
<p class=note>점수는 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다. 필터는 보여 주는 범위만 좁히며 점수·등급은 다시 계산하지 않습니다. 꼭 붙잡아야 할 인재 판단은 HR이 따로 정합니다.</p>
<p class=na id=warn hidden></p></header>
<section class=filters>
<select id=fDiv><option value="">전체 본부</option></select><select id=fOrg><option value="">전체 조직</option></select>
<input id=fQ placeholder="분석키·이름 검색"><select id=fG><option value="">전체 등급</option><option>상</option><option>중</option><option>하</option><option>미분류</option></select>
<select id=fS><option value="">전체 확인 상태</option><option>미확인</option><option>확인중</option><option>완료</option></select>
<button id=reset>필터 초기화</button><span style="flex:1"></span>
<button id=exp>HR 메모 내보내기(JSON)</button><label><button id=impb>HR 메모 가져오기</button><input type=file id=imp accept=".json" hidden></label></section>
<section><h2>1. 핵심 요약 지표</h2><div class=kpis id=kpis></div></section>
<section><h2>2. 직원별 현황 <small class=cmp id=cnt></small></h2><div class=tbl><table><thead><tr>
<th>순위</th><th>분석키</th><th>조직</th><th>등급</th><th>점수</th><th>초과근무(최근3개월)</th><th>평가</th><th>인상률</th><th>판단 근거</th><th>담당자</th><th>확인 상태</th><th>다음 확인일</th></tr></thead><tbody id=rows></tbody></table></div></section>
<div class=grid2><section><h2>3. 조직 단위 분석 — 지표 히트맵</h2><div class=tbl><table class=heat><thead><tr><th>본부</th><th>조직</th><th>인원</th><th>상 비율</th><th>평균 초과근무</th><th>평균 증가폭</th><th>평균 인상률</th><th>평균 점수</th></tr></thead><tbody id=heat></tbody></table></div></section>
<section><h2>위험 등급 분포</h2><div id=dist></div><div id=distLegend class=cmp></div></section></div>
<section><h2>4. 월간 변화 추이 — 본부별 월평균 초과근무</h2><div id=trend></div></section>
<section><details><summary>5. 상세 분석 정보 (정의 · 가설과 검증 · 한계)</summary><div id=detail></div></details></section>
<footer>hr-plugin · make_dashboard · HR 메모는 이 브라우저에만 저장됩니다(내보내기로 백업).</footer>
<script>
const D=__DATA__;const G=['상','중','하','미분류'],GC={상:'#f7768e',중:'#e0af68',하:'#9ece6a',미분류:'#8a8f98'};
const MK='hrdash-memo-'+D.asOf;let memo=JSON.parse(localStorage.getItem(MK)||'{}');const $=id=>document.getElementById(id);
const e=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
$('sub').textContent='내부용 · 기준일 '+D.asOf+' · 전체 '+D.total+'명';if(D.warn.length){$('warn').hidden=false;$('warn').textContent=D.warn.join(' ')}
const divs=[...new Set(D.employees.map(x=>x.div))].sort();divs.forEach(d=>$('fDiv').add(new Option(d,d)));
function fillOrg(){const d=$('fDiv').value,cur=$('fOrg').value;$('fOrg').length=1;[...new Set(D.employees.filter(x=>!d||x.div==d).map(x=>x.org))].sort().forEach(o=>$('fOrg').add(new Option(o,o)));$('fOrg').value=cur}
fillOrg();const st=k=>(memo[k]&&memo[k].status)||'미확인';
function filtered(){const d=$('fDiv').value,o=$('fOrg').value,q=$('fQ').value.trim(),g=$('fG').value,s=$('fS').value;
 return D.employees.filter(x=>(!d||x.div==d)&&(!o||x.org==o)&&(!g||x.grade==g)&&(!s||st(x.key)==s)&&(!q||x.key.includes(q)||x.name.includes(q)))}
const f1=v=>v==null?'–':v.toFixed(1);
function render(){const L=filtered(),n=L.length,c={};G.forEach(g=>c[g]=L.filter(x=>x.grade==g).length);
 $('kpis').innerHTML=`<div class=kpi><span>기준일</span><b>${D.asOf}</b></div><div class=kpi><span>총인원 ${n==D.total?'':'(필터 '+n+' / 전체 '+D.total+')'}</span><b>${n}명</b></div>`+
  G.map(g=>`<div class="kpi ${{상:'hi',중:'mid',하:'lo'}[g]||''}"><span>${g}</span><b>${c[g]}명</b></div>`).join('')+
  `<div class=kpi><span>상 비율 (상÷총인원)</span><b>${n?(100*c['상']/n).toFixed(1)+'%':'정의되지 않음(0명)'}</b></div>`;
 $('cnt').textContent=n+'명 표시 · 전사 평균 초과근무 '+f1(D.avg.ot)+'h, 인상률 '+f1(D.avg.raise)+'%';
 $('rows').innerHTML=L.map(x=>{const m=memo[x.key]||{};return `<tr><td>${x.rank??'–'}</td><td>${e(x.key)}${x.name?'<div class=cmp>'+e(x.name)+'</div>':''}</td><td>${e(x.org)}<div class=cmp>${e(x.div)} · ${e(x.lvl)}${x.status!='재직'?' · '+e(x.status):''}</div></td>
 <td><span class="tag g${x.grade}">${x.grade}</span></td><td>${x.score??'–'}</td>
 <td class=${x.ot!=null&&x.ot>D.avg.ot?'up':''}>${f1(x.ot)}h <span class=cmp>(평균 ${f1(D.avg.ot)}${x.otd!=null?', 증감 '+(x.otd>0?'+':'')+x.otd.toFixed(1):''})</span></td>
 <td>${e(x.rp||'–')}→${e(x.rl||'–')}</td><td class=${x.raise!=null&&x.raise<D.avg.raise?'up':''}>${f1(x.raise)}% <span class=cmp>(평균 ${f1(D.avg.raise)})</span></td>
 <td style="max-width:300px">${e(x.reason)}<div class=cmp>${e(x.action)}</div></td>
 <td><input data-k="${e(x.key)}" data-f=owner value="${e(m.owner)}"></td><td><select data-k="${e(x.key)}" data-f=status>${['미확인','확인중','완료'].map(s=>`<option ${st(x.key)==s?'selected':''}>${s}</option>`).join('')}</select></td>
 <td><input type=date data-k="${e(x.key)}" data-f=next value="${e(m.next)}"></td></tr>`}).join('')||'<tr><td colspan=12 class=na>조건에 맞는 직원이 없습니다.</td></tr>';
 const orgs={};L.forEach(x=>{const k=x.div+'|'+x.org;(orgs[k]=orgs[k]||[]).push(x)});const avgOf=(a,f)=>{const v=a.map(f).filter(v=>v!=null);return v.length?v.reduce((s,y)=>s+y,0)/v.length:null};
 const H=Object.entries(orgs).map(([k,a])=>{const[d,o]=k.split('|');return{d,o,n:a.length,hr:100*a.filter(x=>x.grade=='상').length/a.length,ot:avgOf(a,x=>x.ot),otd:avgOf(a,x=>x.otd),ra:avgOf(a,x=>x.raise),sc:avgOf(a,x=>x.score)}}).sort((a,b)=>b.hr-a.hr);
 const rng=f=>{const v=H.map(f).filter(v=>v!=null);return[Math.min(...v),Math.max(...v)]};const cell=(v,f,inv,fmt)=>{if(v==null)return '<td class=c>–</td>';const[a,b]=rng(f);let t=b>a?(v-a)/(b-a):0;if(inv)t=1-t;return `<td class=c style="background:rgba(247,118,142,${(0.08+0.55*t).toFixed(2)})">${fmt(v)}</td>`};
 $('heat').innerHTML=H.map(h=>`<tr><td>${e(h.d)}</td><td>${e(h.o)}</td><td class=c>${h.n}</td>${cell(h.hr,x=>x.hr,0,v=>v.toFixed(1)+'%')}${cell(h.ot,x=>x.ot,0,v=>v.toFixed(1)+'h')}${cell(h.otd,x=>x.otd,0,v=>(v>0?'+':'')+v.toFixed(1)+'h')}${cell(h.ra,x=>x.ra,1,v=>v.toFixed(1)+'%')}${cell(h.sc,x=>x.sc,0,v=>v.toFixed(1))}</tr>`).join('')||'<tr><td colspan=8 class=na>표시할 조직이 없습니다.</td></tr>';
 $('dist').innerHTML=n?'<div class=dist>'+G.filter(g=>c[g]).map(g=>`<div style="width:${100*c[g]/n}%;background:${GC[g]}">${c[g]}</div>`).join('')+'</div>':'<p class=na>표시할 인원이 없습니다.</p>';
 $('distLegend').innerHTML=G.map(g=>`<span style="color:${GC[g]}">■</span> ${g} ${c[g]}명 (${n?(100*c[g]/n).toFixed(1):'0.0'}%)`).join(' &nbsp; ');
 trend()}
function trend(){const M=D.monthly;if(!M){$('trend').innerHTML='<p class=na>월별 근태 자료 없음 — 결과 엑셀에 월별_초과근무 시트가 없습니다.</p>';return}
 const sel=$('fDiv').value,S=Object.entries(M.series).filter(([k])=>!sel||k==sel);const W=900,Hh=260,P=44,vals=S.flatMap(([,v])=>v).filter(v=>v!=null);if(!vals.length){$('trend').innerHTML='<p class=na>선택한 본부의 월별 자료 없음</p>';return}
 const mx=Math.max(...vals)*1.1||1,x=i=>P+i*(W-2*P)/Math.max(M.months.length-1,1),y=v=>Hh-P-v/mx*(Hh-2*P);const pal=['#7aa2f7','#e0af68','#9ece6a','#f7768e','#bb9af7','#2ac3de'];
 let s=`<svg viewBox="0 0 ${W} ${Hh}" class=chart>`;for(let k=0;k<=4;k++){const v=mx*k/4;s+=`<line x1=${P} x2=${W-P} y1=${y(v)} y2=${y(v)} class=grid /><text x=4 y=${y(v)+4} class=ax>${v.toFixed(0)}h</text>`}
 M.months.forEach((m,i)=>{s+=`<text x=${x(i)} y=${Hh-14} class=ax text-anchor=middle>${m.slice(2)}</text>`});
 Object.keys(M.series).forEach((k,j)=>{const e2=S.find(z=>z[0]==k);if(!e2)return;const v=e2[1];s+=`<polyline fill=none stroke="${pal[j%6]}" stroke-width=2 points="${v.map((q,i)=>q==null?'':x(i)+','+y(q)).join(' ')}"/>`;
  v.forEach((q,i)=>{if(q!=null)s+=`<circle cx=${x(i)} cy=${y(q)} r=2.5 fill="${pal[j%6]}"><title>${k} ${M.months[i]}: ${q}h</title></circle>`});});
 const lg='<div class=legend>'+Object.keys(M.series).map((k,j)=>S.find(z=>z[0]==k)?`<span><i style="background:${pal[j%6]}"></i>${e(k)}</span>`:'').join('')+'</div>';
 $('trend').innerHTML=s+'</svg>'+lg+'<p class=cmp>기준월('+D.asOf.slice(0,7)+')까지의 월평균. 본부 필터를 고르면 해당 본부만 표시됩니다.</p>'}
function detail(){$('detail').innerHTML='<table>'+D.notes.map(n=>`<tr><th style="width:180px">${e(n[0])}</th><td>${e(n[1])}</td></tr>`).join('')+'</table>'+
 (D.hyp.length?'<h2 style="margin-top:14px">가설과 검증 결과</h2><table><tr>'+Object.keys(D.hyp[0]).map(k=>'<th>'+e(k)+'</th>').join('')+'</tr>'+D.hyp.map(h=>'<tr>'+Object.values(h).map(v=>'<td>'+e(v)+'</td>').join('')+'</tr>').join('')+'</table>':'<p class=na>가설 검증 자료 없음</p>')}
document.addEventListener('change',ev=>{const t=ev.target;if(t.dataset.k){(memo[t.dataset.k]=memo[t.dataset.k]||{})[t.dataset.f]=t.value;localStorage.setItem(MK,JSON.stringify(memo));if(t.dataset.f=='status')render()}});
['fDiv','fOrg','fG','fS'].forEach(i=>$(i).addEventListener('change',()=>{if(i=='fDiv')fillOrg();render()}));$('fQ').addEventListener('input',render);
$('reset').onclick=()=>{['fDiv','fOrg','fG','fS','fQ'].forEach(i=>$(i).value='');fillOrg();render()};
$('exp').onclick=()=>{const b=new Blob([JSON.stringify({asOf:D.asOf,memo},null,1)],{type:'application/json'});const a=document.createElement('a');a.href=URL.createObjectURL(b);a.download='hr_memo_'+D.asOf+'.json';a.click()};
$('impb').onclick=()=>$('imp').click();$('imp').onchange=ev=>{const f=ev.target.files[0];if(!f)return;f.text().then(t=>{const j=JSON.parse(t);if(j.asOf&&j.asOf!=D.asOf&&!confirm('기준일이 다른 메모입니다('+j.asOf+'). 그래도 가져올까요?'))return;memo=Object.assign(memo,j.memo||j);localStorage.setItem(MK,JSON.stringify(memo));render()})};
render();detail();
</script></body></html>"""

if __name__ == "__main__":
    main()
