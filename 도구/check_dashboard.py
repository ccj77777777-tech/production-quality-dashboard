"""검산: docs/index.html 의 수치를 엑셀에서 독립적으로 다시 계산해 비교한다.

사용법: python 도구/check_dashboard.py 2026-11-24

make_dashboard.py 를 import 하지 않는다. 엑셀은 열 이름→열 위치로 셀을 직접 읽고,
HTML 은 실제로 화면에 찍힌 글자를 파싱해서 비교한다.
"""
import re
import sys
from html.parser import HTMLParser
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
HTML = ROOT / "docs" / "index.html"


def table(fn, sheet=None):
    ws = openpyxl.load_workbook(DATA / fn, data_only=True)[sheet] if sheet else \
        openpyxl.load_workbook(DATA / fn, data_only=True).active
    head = [c.value for c in ws[1]]
    col = {h: i for i, h in enumerate(head)}
    data = [[c.value for c in r] for r in ws.iter_rows(min_row=2)]
    return col, [r for r in data if any(v is not None for v in r)]


def expected(day):
    pc, prod = table("생산실적_2026-11.xlsx")
    qc_c, qc = table("품질검사_2026-11.xlsx", "검사결과")
    dc, dfx = table("불량이력_2026-11.xlsx")
    sc, std = table("관리기준.xlsx")
    L, LOT, PLAN, OUT, DT, WHY = (pc[k] for k in ("라인", "로트번호", "계획량(톤)", "생산량(톤)", "비가동(분)", "비가동사유"))

    today = [r for r in prod if str(r[pc["일자"]])[:10] == day]
    seen, keep, bad_lots = [], [], set()
    for r in today:
        bad = False
        if not isinstance(r[OUT], (int, float)):
            bad_lots.add(r[LOT]); bad = True
        elif r[OUT] > 1.5 * r[PLAN]:
            bad_lots.add(r[LOT]); bad = True
        if tuple(r) in seen:  # 완전히 같은 행이 앞에 있었다
            bad_lots.add(r[LOT]); bad = True
        seen.append(tuple(r))
        if not bad:
            keep.append(r)
    # 같은 로트인데 내용이 다른 행 (이번 데이터에는 없지만 규칙대로 확인)
    for lot in {r[LOT] for r in prod}:
        variants = {tuple(r) for r in prod if r[LOT] == lot}
        if len(variants) > 1:
            keep = [r for r in keep if r[LOT] != lot]

    verdict = {}
    for q in qc:
        verdict.setdefault(q[qc_c["로트번호"]], []).append(q[qc_c["판정"]])
    dweight = {}
    for x in dfx:
        dweight[x[dc["로트번호"]]] = dweight.get(x[dc["로트번호"]], 0) + x[dc["불량중량(톤)"]]

    def calc(rows):
        plan = sum(r[PLAN] for r in rows); out = sum(r[OUT] for r in rows)
        ins = [verdict[r[LOT]][0] for r in rows if len(verdict.get(r[LOT], [])) == 1]
        ok = ins.count("합격"); dw = sum(dweight.get(r[LOT], 0) for r in rows)
        return dict(plan=plan, out=out, ach=out / plan * 100 if plan else None, lots=len(rows),
                    ins=len(ins), ok=ok, pas=ok / len(ins) * 100 if ins else None,
                    dw=dw, dr=dw / out * 100 if out else None)

    lines = [s[sc["라인"]] for s in std]
    per = {}
    for ln in lines:
        per[ln] = calc([r for r in keep if r[L] == ln])
        per[ln]["down"] = sum(r[DT] for r in today if r[L] == ln)
    tot = calc(keep)
    tot["down"] = sum(r[DT] for r in today)

    dev = set()
    for s in std:
        ln, p = s[sc["라인"]], per[s[sc["라인"]]]
        if p["ach"] is not None and p["ach"] < s[sc["목표달성률(%)"]]: dev.add((ln, "달성률 미달"))
        if p["pas"] is not None and p["pas"] < s[sc["목표합격률(%)"]]: dev.add((ln, "합격률 미달"))
        if p["dr"] is not None and p["dr"] > s[sc["불량률관리한계(%)"]]: dev.add((ln, "불량률 초과"))
        for r in today:
            if r[L] == ln and r[DT] >= s[sc["비가동사유필수(분)"]] and not r[WHY]:
                dev.add((ln, f"비가동 사유 누락 ({r[LOT]})"))

    prod_lots = {r[LOT] for r in prod}
    issues = set(bad_lots)
    issues |= {x[dc["로트번호"]] for x in dfx if x[dc["로트번호"]] not in prod_lots and str(x[dc["발생일시"]])[:10] == day}
    issues |= {r[LOT] for r in keep if len(verdict.get(r[LOT], [])) != 1}
    return dict(tot=tot, per=per, dev=dev, issues=issues, rows=len(today), kept=len(keep))


class Grab(HTMLParser):
    def __init__(self):
        super().__init__(); self.tables, self.cards, self.titles = [], [], []
        self._row = self._cell = None; self._cls = []; self._title = None
    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == "table": self.tables.append([])
        elif tag == "tr": self._row = []
        elif tag in ("td", "th"): self._cell = ""
        elif tag == "div" and a.get("class") == "v": self._cls.append("")
        elif tag == "title" and self.tables is not None and self.cards: self._title = ""
    def handle_endtag(self, tag):
        if tag in ("td", "th") and self._cell is not None:
            self._row.append(self._cell.strip()); self._cell = None
        elif tag == "tr" and self._row is not None:
            self.tables[-1].append(self._row); self._row = None
        elif tag == "div" and self._cls:
            self.cards.append(self._cls.pop().strip())
        elif tag == "title" and self._title is not None:
            self.titles.append(self._title); self._title = None
    def handle_data(self, d):
        if self._cell is not None: self._cell += d
        if self._cls: self._cls[-1] += d
        if self._title is not None: self._title += d


def f(v, nd):
    return "-" if v is None else f"{v:,.{nd}f}"


def main(day):
    e = expected(day)
    src = HTML.read_text(encoding="utf-8")
    g = Grab(); g.feed(src)
    fails, n = [], 0

    def check(name, want, got):
        nonlocal n; n += 1
        if want != got: fails.append(f"{name}: 기대 {want!r} / HTML {got!r}")

    check("기준일", True, f"기준일 <strong>{day}</strong>" in src)
    t = e["tot"]
    for i, (name, want) in enumerate([("카드 생산량", f(t["out"], 2) + "톤"), ("카드 달성률", f(t["ach"], 1) + "%"),
                                      ("카드 합격률", f(t["pas"], 1) + "%"), ("카드 불량률", f(t["dr"], 2) + "%")]):
        check(name, want, g.cards[i] if i < len(g.cards) else None)

    line_tab = g.tables[0]
    body = {r[0]: r for r in line_tab[1:]}
    for ln, p in list(e["per"].items()) + [("전체", t)]:
        got = [c.replace(" ⚠", "") for c in body.get(ln, [])]
        want = [ln, f(p["plan"], 2), f(p["out"], 2), f(p["ach"], 1) + "%", str(p["lots"]), str(p["ins"]),
                str(p["ok"]), f(p["pas"], 1) + "%", f(p["dw"], 2), f(p["dr"], 2) + "%", f"{p['down']:,}"]
        check(f"표 {ln}", want, got)

    for ln, p in e["per"].items():
        check(f"그래프 달성률 {ln}", True, any(s.startswith(f"{ln}: {f(p['ach'], 1)}%") for s in g.titles))
        check(f"그래프 불량률 {ln}", True, any(s.startswith(f"{ln}: {f(p['dr'], 2)}%") for s in g.titles))

    dev_tab = next((tb for tb in g.tables[1:] if tb and tb[0][:2] == ["라인", "항목"]), [])
    check("관리기준 이탈", sorted(e["dev"]), sorted((r[0], r[1]) for r in dev_tab[1:]))

    iss_tab = next((tb for tb in g.tables if tb and tb[0][:2] == ["표시", "로트번호"]), [])
    check("데이터 확인 필요 로트", sorted(e["issues"]), sorted(r[1] for r in iss_tab[1:]))
    if e["issues"]:
        check("경고 띠 건수", True, f"데이터 확인 필요 {len(e['issues'])}건" in src)
    else:
        check("확인 필요 없음 표시", True, "확인이 필요한 데이터 없음" in src and 'class="alert"' not in src)
    check("집계 행수", True, f"집계 {e['kept']}행 / 기준일 {e['rows']}행" in src)
    check("외부 참조 없음", [], re.findall(r"https?://|<script|<link|<img|src=", src, re.I))

    print(f"검산 {day}: {n}개 항목 중 {n - len(fails)}개 일치")
    for x in fails: print("  ✗", x)
    print("결과:", "통과" if not fails else "불일치 있음")
    return 1 if fails else 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"): sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) != 2: print("사용법: python 도구/check_dashboard.py YYYY-MM-DD"); sys.exit(2)
    sys.exit(main(sys.argv[1]))
