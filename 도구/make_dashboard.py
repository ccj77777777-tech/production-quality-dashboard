"""생산·품질 하루 현황 대시보드 생성기.

사용법: python 도구/make_dashboard.py 2026-11-24

데이터/ 의 엑셀은 읽기만 한다. 지표 정의와 이상값 처리 규칙은 prd.md 5장·6장을 따른다.
집계 결과를 콘솔에 출력하고 docs/index.html(외부 링크 없는 단일 파일, 인라인 SVG)을 만든다.
"""
import html
import math
import sys
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"

F_PROD = "생산실적_2026-11.xlsx"
F_QC = "품질검사_2026-11.xlsx"
F_DEF = "불량이력_2026-11.xlsx"
F_STD = "관리기준.xlsx"

ACHIEVE_LIMIT = 1.5  # 행 달성률 150% 초과 → 데이터 확인 필요


# ---------------------------------------------------------------- 읽기
def read_sheet(filename, sheet=None):
    """시트를 [{열이름: 값}] 목록으로 읽는다. 엑셀 행 번호(_row)를 함께 남긴다."""
    wb = openpyxl.load_workbook(DATA / filename, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = ws.iter_rows(values_only=True)
        header = [str(h).strip() if h is not None else "" for h in next(rows)]
        out = []
        for i, r in enumerate(rows, start=2):
            if r is None or all(v is None for v in r):
                continue
            rec = {h: (r[j] if j < len(r) else None) for j, h in enumerate(header)}
            rec["_row"] = i
            out.append(rec)
        return out
    finally:
        wb.close()


def to_day(v):
    """문자열 날짜·일시나 datetime을 'YYYY-MM-DD' 문자열로 바꾼다."""
    if v is None:
        return None
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()[:10]


def is_blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def ratio(a, b):
    return a / b * 100 if b else None


def load_all():
    return {
        "prod": read_sheet(F_PROD),
        "qc": read_sheet(F_QC, "검사결과"),
        "defect": read_sheet(F_DEF),
        "std": read_sheet(F_STD),
    }


# ---------------------------------------------------------------- 집계
def aggregate(d, day):
    prod_all, qc_all, def_all, std = d["prod"], d["qc"], d["defect"], d["std"]
    issues = []  # 데이터 확인 필요

    def issue(file, row, lot, kind, detail):
        issues.append({"파일": file, "엑셀행": row, "로트번호": lot, "유형": kind, "원래값": detail})

    # 같은 로트번호 묶음 (파일 전체 기준)
    by_lot = defaultdict(list)
    for r in prod_all:
        by_lot[r["로트번호"]].append(r)

    def same(a, b):
        return all(a[k] == b[k] for k in a if k != "_row")

    rows = [r for r in prod_all if to_day(r["일자"]) == day]
    included = []
    for r in rows:
        lot, plan, out = r["로트번호"], num(r["계획량(톤)"]), num(r["생산량(톤)"])
        excluded = False
        shown = lambda v: "(빈칸)" if is_blank(v) else v
        raw = f"계획 {shown(r['계획량(톤)'])} / 생산 {shown(r['생산량(톤)'])}"

        if is_blank(r["생산량(톤)"]) or out is None:
            issue(F_PROD, r["_row"], lot, "생산량 빈칸·숫자 아님", raw)
            excluded = True
        if plan is None or plan <= 0:
            issue(F_PROD, r["_row"], lot, "계획량 빈칸·0 이하", raw)
            excluded = True
        if out is not None and plan and out / plan > ACHIEVE_LIMIT:
            issue(F_PROD, r["_row"], lot, "행 달성률 150% 초과",
                  f"{raw} (달성률 {out / plan * 100:,.0f}%)")
            excluded = True

        group = by_lot[lot]
        if len(group) > 1:
            rows_txt = ", ".join(str(g["_row"]) for g in group)
            if all(same(group[0], g) for g in group[1:]):
                if r is not group[0]:
                    issue(F_PROD, r["_row"], lot, "같은 로트 중복(완전히 같은 행)",
                          f"엑셀 {rows_txt}행 동일 → 첫 행만 집계")
                    excluded = True
            else:
                issue(F_PROD, r["_row"], lot, "같은 로트 중복(내용 다름)",
                      f"엑셀 {rows_txt}행 → 모두 집계 제외")
                excluded = True

        if not excluded:
            included.append(r)

    inc_lots = {r["로트번호"] for r in included}
    excluded_rows = len(rows) - len(included)

    # 검사: 로트별 판정
    qc_by_lot = defaultdict(list)
    for q in qc_all:
        qc_by_lot[q["로트번호"]].append(q)

    # 불량이력: 로트별 불량중량
    def_by_lot = defaultdict(list)
    for x in def_all:
        def_by_lot[x["로트번호"]].append(x)
    prod_lots = set(by_lot)
    for x in def_all:
        if x["로트번호"] not in prod_lots and to_day(x["발생일시"]) == day:
            issue(F_DEF, x["_row"], x["로트번호"], "생산실적에 없는 로트",
                  f"{x['발생일시']} {x['라인']} {x['불량유형']} {x['불량중량(톤)']}톤 → 집계 제외")

    # 라인 목록: 관리기준 순서 + 데이터에만 있는 라인
    std_by_line = {s["라인"]: s for s in std}
    lines = list(std_by_line) + sorted({r["라인"] for r in rows} - set(std_by_line))

    def summarize(sel):
        plan = sum(num(r["계획량(톤)"]) for r in sel)
        out = sum(num(r["생산량(톤)"]) for r in sel)
        lots = [r["로트번호"] for r in sel]
        inspected = passed = 0
        for lot in lots:
            qs = qc_by_lot.get(lot, [])
            if len(qs) == 1:
                inspected += 1
                passed += qs[0]["판정"] == "합격"
        dw = sum(num(x["불량중량(톤)"]) or 0 for lot in lots for x in def_by_lot.get(lot, []))
        return {
            "계획량": plan, "생산량": out, "달성률": ratio(out, plan),
            "로트수": len(lots), "검사수": inspected, "합격수": passed,
            "합격률": ratio(passed, inspected),
            "불량중량": dw, "불량률": ratio(dw, out),
        }

    # 검사 기록 없음 / 검사 기록 중복
    for r in included:
        n = len(qc_by_lot.get(r["로트번호"], []))
        if n == 0:
            issue(F_QC, None, r["로트번호"], "검사 기록 없음", "합격률 분모에서 제외")
        elif n > 1:
            rows_txt = ", ".join(str(q["_row"]) for q in qc_by_lot[r["로트번호"]])
            issue(F_QC, rows_txt, r["로트번호"], "검사 기록 중복", "합격률 분모에서 제외")

    total = summarize(included)
    per_line = {}
    for ln in lines:
        s = summarize([r for r in included if r["라인"] == ln])
        s["비가동(분)"] = sum(num(r["비가동(분)"]) or 0 for r in rows if r["라인"] == ln)
        per_line[ln] = s

    # 관리기준 이탈
    deviations = []
    for ln in lines:
        st, s = std_by_line.get(ln), per_line[ln]
        if not st:
            deviations.append({"라인": ln, "항목": "관리기준 없음", "값": "-", "기준": "-"})
            continue
        if s["달성률"] is not None and s["달성률"] < st["목표달성률(%)"]:
            deviations.append({"라인": ln, "항목": "달성률 미달", "값": s["달성률"], "기준": f"≥ {st['목표달성률(%)']}%"})
        if s["합격률"] is not None and s["합격률"] < st["목표합격률(%)"]:
            deviations.append({"라인": ln, "항목": "합격률 미달", "값": s["합격률"], "기준": f"≥ {st['목표합격률(%)']}%"})
        if s["불량률"] is not None and s["불량률"] > st["불량률관리한계(%)"]:
            deviations.append({"라인": ln, "항목": "불량률 초과", "값": s["불량률"], "기준": f"≤ {st['불량률관리한계(%)']}%"})
    for r in rows:
        st = std_by_line.get(r["라인"])
        dt = num(r["비가동(분)"])
        if st and dt is not None and dt >= st["비가동사유필수(분)"] and is_blank(r["비가동사유"]):
            deviations.append({"라인": r["라인"], "항목": f"비가동 사유 누락 ({r['로트번호']})",
                               "값": f"{dt}분", "기준": f"{st['비가동사유필수(분)']}분 이상이면 사유 필수"})

    return {
        "기준일": day, "전체": total, "라인별": per_line, "관리기준": std_by_line,
        "이탈": deviations, "확인필요": issues,
        "기준일행수": len(rows), "집계행수": len(included), "제외행수": excluded_rows,
    }


# ---------------------------------------------------------------- 출력
def fmt(v, unit="", nd=1):
    if v is None:
        return "-"
    if isinstance(v, (int, float)):
        return f"{v:,.{nd}f}{unit}"
    return str(v)


def print_summary(a):
    t = a["전체"]
    print(f"기준일 {a['기준일']}  |  기준일 행 {a['기준일행수']} · 집계 {a['집계행수']} · "
          f"제외 {a['제외행수']}  (데이터 확인 필요 {len(a['확인필요'])}건)")
    print(f"[카드] 생산량 {fmt(t['생산량'], '톤', 2)}  달성률 {fmt(t['달성률'], '%')}  "
          f"합격률 {fmt(t['합격률'], '%')}  불량률 {fmt(t['불량률'], '%', 2)}")
    print("\n[라인별]")
    print(f"{'라인':<8}{'계획':>9}{'생산':>9}{'달성률':>8}{'로트':>5}{'검사':>5}{'합격':>5}"
          f"{'합격률':>8}{'불량톤':>7}{'불량률':>7}{'비가동':>7}")
    for ln, s in a["라인별"].items():
        print(f"{ln:<8}{fmt(s['계획량'], '', 2):>9}{fmt(s['생산량'], '', 2):>9}{fmt(s['달성률'], '%'):>8}"
              f"{s['로트수']:>5}{s['검사수']:>5}{s['합격수']:>5}{fmt(s['합격률'], '%'):>8}"
              f"{fmt(s['불량중량'], '', 2):>7}{fmt(s['불량률'], '%', 2):>7}{s['비가동(분)']:>6}분")
    print("\n[관리기준 이탈]")
    for x in a["이탈"] or [{"라인": "-", "항목": "없음", "값": "", "기준": ""}]:
        print(f"  {x['라인']}  {x['항목']}  {fmt(x['값'], '%') if isinstance(x['값'], float) else x['값']}  {x['기준']}")
    print("\n[데이터 확인 필요]")
    for x in a["확인필요"] or [{"파일": "-", "엑셀행": "", "로트번호": "", "유형": "없음", "원래값": ""}]:
        where = f"{x['파일']} {x['엑셀행']}행" if x["엑셀행"] else f"{x['파일']} (해당 행 없음)"
        print(f"  {x['로트번호']}  {x['유형']}  |  {where}  |  {x['원래값']}")


# ---------------------------------------------------------------- HTML
def esc(v):
    return html.escape("" if v is None else str(v))


def bar_chart(title, items, limit, limit_label, bad, nd, unit="%"):
    """가로 막대그래프(인라인 SVG). items=[(라벨, 값|None)], bad(값)→기준 이탈 여부."""
    W, row_h, left, right, top = 560, 44, 84, 92, 30
    vals = [v for _, v in items if v is not None]
    vmax = max(vals + [limit]) * 1.15 or 1
    pw = W - left - right
    H = top + row_h * len(items) + 26
    x = lambda v: left + pw * v / vmax
    out = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="{esc(title)}" class="chart">']
    # 눈금
    step = nice_step(vmax)
    t = 0.0
    while t <= vmax + 1e-9:
        out.append(f'<line x1="{x(t):.1f}" y1="{top - 6}" x2="{x(t):.1f}" y2="{H - 22}" class="grid"/>'
                   f'<text x="{x(t):.1f}" y="{H - 6}" class="tick" text-anchor="middle">{t:g}{unit}</text>')
        t += step
    for i, (label, v) in enumerate(items):
        y = top + i * row_h + 8
        h = row_h - 16
        out.append(f'<text x="{left - 10}" y="{y + h / 2 + 5:.1f}" class="lab" text-anchor="end">{esc(label)}</text>')
        if v is None:
            out.append(f'<text x="{left + 6}" y="{y + h / 2 + 5:.1f}" class="val">값 없음</text>')
            continue
        is_bad = bad(v)
        w = max(x(v) - left, 1)
        cls = "bar bad" if is_bad else "bar"
        tip = f"{label}: {v:.{nd}f}{unit} (기준 {limit_label})" + (" — 기준 이탈" if is_bad else "")
        if w >= 8:  # 끝만 4px 둥글게, 기준선(왼쪽)은 직각
            shape = f'<path class="{cls}" d="M{left},{y} h{w - 4:.1f} a4,4 0 0 1 4,4 v{h - 8} a4,4 0 0 1 -4,4 h-{w - 4:.1f} z"/>'
        else:
            shape = f'<rect class="{cls}" x="{left}" y="{y}" width="{w:.1f}" height="{h}"/>'
        out.append(f'<g class="mark"><title>{esc(tip)}</title>'
                   f'<rect x="{left}" y="{y - 4}" width="{pw}" height="{h + 8}" fill="transparent"/>'
                   + shape +
                   f'<text x="{max(left + w, x(limit)) + 8:.1f}" y="{y + h / 2 + 5:.1f}" class="val">{v:.{nd}f}{unit}'
                   + (' <tspan class="badtxt">⚠ 이탈</tspan>' if is_bad else "") + '</text></g>')
    lx = x(limit)
    out.append(f'<line x1="{lx:.1f}" y1="{top - 8}" x2="{lx:.1f}" y2="{H - 22}" class="limit"/>'
               f'<text x="{lx:.1f}" y="{top - 14}" class="limtxt" text-anchor="middle">기준 {esc(limit_label)}</text>')
    out.append("</svg>")
    return "\n".join(out)


def nice_step(vmax):
    raw = vmax / 5
    mag = 10 ** math.floor(math.log10(raw)) if raw > 0 else 1
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag:
            return m * mag
    return 10 * mag


CSS = """
:root{color-scheme:light;--bg:#f6f6f4;--surface:#fff;--border:#e2e2de;--text:#191919;--text2:#666;
--series:#257de0;--critical:#dc3c3d;--crit-bg:#fdecec;--crit-border:#f0b4b4;--grid:#ececea;--ok:#006c10}
@media (prefers-color-scheme:dark){:root{color-scheme:dark;--bg:#111;--surface:#191919;--border:#333;
--text:#efefef;--text2:#9c9c9c;--series:#338ced;--crit-bg:#3a1a1a;--crit-border:#7a2e2e;--grid:#2a2a2a;--ok:#4cc35e}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--text);font:15px/1.5 "Malgun Gothic","Apple SD Gothic Neo",system-ui,sans-serif}
main{max-width:1120px;margin:0 auto;padding:28px 20px 48px}
h1{font-size:22px;margin:0 0 4px}h2{font-size:17px;margin:0 0 12px}
.sub{color:var(--text2);margin:0 0 20px}
.cards{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:12px}
.card,.panel{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:16px 18px}
.card .k{color:var(--text2);font-size:13px}.card .v{font-size:28px;font-weight:700;font-variant-numeric:tabular-nums}
.card .n{color:var(--text2);font-size:12px}
.alert{background:var(--crit-bg);border:2px solid var(--critical);border-radius:10px;padding:12px 16px;margin-bottom:20px;font-weight:600}
.alert a{color:inherit}
.panel{margin-bottom:20px;overflow-x:auto}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:20px}
table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}
th,td{padding:8px 10px;border-bottom:1px solid var(--border);text-align:right;white-space:nowrap}
th{color:var(--text2);font-weight:600;font-size:13px}
th:first-child,td:first-child,.l{text-align:left}
td.bad{color:var(--critical);font-weight:700}
.check{border:2px solid var(--critical)}
.check h2{color:var(--critical)}
.check tbody tr{background:var(--crit-bg)}
.check td{white-space:normal;vertical-align:top}.check td:nth-child(-n+2){white-space:nowrap}
.tag{display:inline-block;background:var(--critical);color:#fff;border-radius:4px;padding:1px 7px;font-size:12px;font-weight:700}
.none{color:var(--ok);font-weight:600}
.chart{width:100%;height:auto;display:block}
.chart .grid{stroke:var(--grid)}.chart .tick{fill:var(--text2);font-size:11px}
.chart .lab{fill:var(--text);font-size:13px}.chart .val{fill:var(--text);font-size:13px;font-weight:600}
.chart .bar{fill:var(--series)}.chart .bar.bad{fill:var(--critical)}
.chart .badtxt{fill:var(--critical);font-weight:700}
.chart .limit{stroke:var(--text);stroke-width:1.5;stroke-dasharray:4 3}
.chart .limtxt{fill:var(--text2);font-size:12px}
.chart .mark:hover .bar{opacity:.8}
footer{color:var(--text2);font-size:12px}
@media (max-width:760px){.cards{grid-template-columns:repeat(2,1fr)}.grid2{grid-template-columns:1fr}}
@media print{.alert,.check{-webkit-print-color-adjust:exact;print-color-adjust:exact}}
"""


def render_html(a):
    t, std = a["전체"], a["관리기준"]
    n_issue = len(a["확인필요"])
    lines = list(a["라인별"].items())

    def cell(v, unit, nd, is_bad=False):
        return f'<td class="bad">{fmt(v, unit, nd)} ⚠</td>' if is_bad else f"<td>{fmt(v, unit, nd)}</td>"

    def b_ach(ln, v):
        return ln in std and v is not None and v < std[ln]["목표달성률(%)"]

    def b_pass(ln, v):
        return ln in std and v is not None and v < std[ln]["목표합격률(%)"]

    def b_def(ln, v):
        return ln in std and v is not None and v > std[ln]["불량률관리한계(%)"]

    rows_html = []
    for ln, s in lines:
        rows_html.append(
            f'<tr><td>{esc(ln)}</td><td>{fmt(s["계획량"], "", 2)}</td><td>{fmt(s["생산량"], "", 2)}</td>'
            + cell(s["달성률"], "%", 1, b_ach(ln, s["달성률"]))
            + f'<td>{s["로트수"]}</td><td>{s["검사수"]}</td><td>{s["합격수"]}</td>'
            + cell(s["합격률"], "%", 1, b_pass(ln, s["합격률"]))
            + f'<td>{fmt(s["불량중량"], "", 2)}</td>'
            + cell(s["불량률"], "%", 2, b_def(ln, s["불량률"]))
            + f'<td>{s["비가동(분)"]:,}</td></tr>')
    rows_html.append(
        f'<tr><th class="l">전체</th><th>{fmt(t["계획량"], "", 2)}</th><th>{fmt(t["생산량"], "", 2)}</th>'
        f'<th>{fmt(t["달성률"], "%")}</th><th>{t["로트수"]}</th><th>{t["검사수"]}</th><th>{t["합격수"]}</th>'
        f'<th>{fmt(t["합격률"], "%")}</th><th>{fmt(t["불량중량"], "", 2)}</th><th>{fmt(t["불량률"], "%", 2)}</th>'
        f'<th>{sum(s["비가동(분)"] for _, s in lines):,}</th></tr>')

    # 차트: 관리기준이 라인마다 같을 때만 기준선 한 줄. 다르면 표로만 비교한다.
    def single(col):
        vals = {std[ln][col] for ln, _ in lines if ln in std}
        return vals.pop() if len(vals) == 1 and all(ln in std for ln, _ in lines) else None

    charts = []
    lim_a, lim_d = single("목표달성률(%)"), single("불량률관리한계(%)")
    if lim_a is not None:
        charts.append(("라인별 달성률", bar_chart("라인별 달성률", [(ln, s["달성률"]) for ln, s in lines],
                                              lim_a, f"≥ {lim_a}%", lambda v: v < lim_a, 1)))
    if lim_d is not None:
        charts.append(("라인별 불량률", bar_chart("라인별 불량률", [(ln, s["불량률"]) for ln, s in lines],
                                              lim_d, f"≤ {lim_d}%", lambda v: v > lim_d, 2)))
    charts_html = "".join(f'<div class="panel"><h2>{esc(h)}</h2>{svg}</div>' for h, svg in charts)
    if len(charts) < 2:
        charts_html += '<div class="panel">라인마다 관리기준이 달라 일부 그래프를 생략했습니다. 표를 참고하세요.</div>'

    dev_html = "".join(
        f'<tr><td>{esc(x["라인"])}</td><td class="l">{esc(x["항목"])}</td>'
        f'<td class="bad">{esc(fmt(x["값"], "%", 2 if "불량" in x["항목"] else 1) if isinstance(x["값"], float) else x["값"])}</td>'
        f'<td class="l">{esc(x["기준"])}</td></tr>' for x in a["이탈"])
    dev_block = (f'<table><thead><tr><th>라인</th><th class="l">항목</th><th>값</th><th class="l">기준</th></tr></thead>'
                 f'<tbody>{dev_html}</tbody></table>') if a["이탈"] else '<p class="none">✓ 관리기준 이탈 없음</p>'

    iss_html = "".join(
        f'<tr><td><span class="tag">데이터 확인 필요</span></td><td class="l">{esc(x["로트번호"])}</td>'
        f'<td class="l">{esc(x["유형"])}</td><td class="l">{esc(x["원래값"])}</td>'
        f'<td class="l">{esc(x["파일"])}{" " + esc(x["엑셀행"]) + "행" if x["엑셀행"] else " (해당 행 없음)"}</td></tr>'
        for x in a["확인필요"])
    iss_block = (f'<table><thead><tr><th class="l">표시</th><th class="l">로트번호</th><th class="l">문제</th>'
                 f'<th class="l">원래 값 · 처리</th><th class="l">출처</th></tr></thead><tbody>{iss_html}</tbody></table>'
                 ) if n_issue else '<p class="none">✓ 확인이 필요한 데이터 없음</p>'

    alert = (f'<div class="alert">⚠ 데이터 확인 필요 {n_issue}건 — 생산 기록 {a["제외행수"]}행을 집계에서 제외했습니다. '
             f'<a href="#check">목록 보기 ↓</a></div>') if n_issue else ""
    note = f'집계 {a["집계행수"]}행 / 기준일 {a["기준일행수"]}행'

    return f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>생산·품질 하루 현황 {esc(a["기준일"])}</title>
<style>{CSS}</style></head>
<body><main>
<h1>생산·품질 하루 현황</h1>
<p class="sub">기준일 <strong>{esc(a["기준일"])}</strong> · 열연 {len(lines)}개 라인 · 가상 데이터</p>
<section class="cards">
<div class="card"><div class="k">전체 생산량</div><div class="v">{fmt(t["생산량"], "", 2)}<small>톤</small></div><div class="n">{note}</div></div>
<div class="card"><div class="k">달성률</div><div class="v">{fmt(t["달성률"], "%")}</div><div class="n">생산량 ÷ 계획량 {fmt(t["계획량"], "톤", 1)}</div></div>
<div class="card"><div class="k">합격률</div><div class="v">{fmt(t["합격률"], "%")}</div><div class="n">합격 {t["합격수"]} / 검사 {t["검사수"]} 로트</div></div>
<div class="card"><div class="k">불량률</div><div class="v">{fmt(t["불량률"], "%", 2)}</div><div class="n">불량 {fmt(t["불량중량"], "톤", 2)} ÷ 생산량</div></div>
</section>
{alert}
<div class="panel"><h2>라인별 현황</h2>
<table><thead><tr><th>라인</th><th>계획(톤)</th><th>생산(톤)</th><th>달성률</th><th>로트</th><th>검사</th><th>합격</th>
<th>합격률</th><th>불량(톤)</th><th>불량률</th><th>비가동(분)</th></tr></thead><tbody>
{"".join(rows_html)}</tbody></table></div>
<div class="grid2">{charts_html}</div>
<div class="panel"><h2>관리기준 이탈</h2>{dev_block}</div>
<div class="panel check" id="check"><h2>⚠ 데이터 확인 필요 ({n_issue}건)</h2>
<p class="sub">아래 값은 고치지 않고 원래 그대로 보여 줍니다. 생산 기록 이상 행은 위 카드·표·그래프 집계에서 빠져 있습니다.</p>
{iss_block}</div>
<footer>지표: 기준일에 생산된 로트 기준. 달성률 = 생산량 ÷ 계획량, 합격률 = 합격 ÷ 검사 로트(검사 기록 없는 로트 제외),
불량률 = 불량이력 불량중량 ÷ 생산량. 원본: {esc(F_PROD)}, {esc(F_QC)}(검사결과), {esc(F_DEF)}, {esc(F_STD)}.</footer>
</main></body></html>
"""


def main(argv):
    if len(argv) != 2:
        print("사용법: python 도구/make_dashboard.py YYYY-MM-DD")
        return 2
    day = argv[1]
    try:
        datetime.strptime(day, "%Y-%m-%d")
    except ValueError:
        print(f"날짜 형식이 아닙니다: {day} (예: 2026-11-24)")
        return 2
    a = aggregate(load_all(), day)
    if a["기준일행수"] == 0:
        print(f"{day} 생산실적이 없습니다.")
        return 1
    print_summary(a)
    out = ROOT / "docs" / "index.html"
    out.parent.mkdir(exist_ok=True)
    out.write_text(render_html(a), encoding="utf-8")
    print(f"\n→ {out.relative_to(ROOT)} 생성")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main(sys.argv))
