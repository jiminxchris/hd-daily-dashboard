"""검산: make_dashboard.py 와 별도로(openpyxl만 사용) 다시 계산해 docs/index.html 값과 대조한다.

대조 대상
1. 라인별 표(화면에 보이는 문자열)
2. 그래프용 JSON: 기준일 라인별 지표, 일자별 추이(11월 첫날~기준일), 로트별 상세
3. '데이터 확인 필요' 목록에 이상값 로트가 원본 값 그대로 있는지
4. 외부 참조(http, CDN)가 없는지

사용법:  python 도구/verify.py 2026-11-24
"""
import json
import re
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
HTML = ROOT / "docs" / "index.html"
TOL = 1e-6


def rows(name, sheet=None):
    wb = openpyxl.load_workbook(DATA / name, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = next(it)
    return [dict(zip(head, r)) for r in it]


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


PROD = rows("생산실적_2026-11.xlsx")
QUAL = {}
for q in rows("품질검사_2026-11.xlsx", "검사결과"):
    QUAL.setdefault(q["로트번호"], q)
DFCT = rows("불량이력_2026-11.xlsx")
LOT_COUNT = {}
for r in PROD:
    LOT_COUNT[r["로트번호"]] = LOT_COUNT.get(r["로트번호"], 0) + 1


def day_calc(day):
    """규칙: 생산량·계획량 숫자 아님 → 제외, 달성률 > 150% → 제외, 같은 로트는 처음 나온 행만."""
    seen, kept, flagged, lots = set(), [], [], []
    for r in PROD:
        lot = r["로트번호"]
        first = lot not in seen
        seen.add(lot)
        if str(r["일자"])[:10] != day:
            continue
        ok = True
        if LOT_COUNT[lot] > 1:
            flagged.append((lot, "같은 로트 중복"))
        if not is_num(r["생산량(톤)"]) or not is_num(r["계획량(톤)"]) or r["계획량(톤)"] <= 0:
            flagged.append((lot, "(빈칸)" if r["생산량(톤)"] is None else str(r["생산량(톤)"])))
            ok = False
        elif r["생산량(톤)"] / r["계획량(톤)"] * 100 > 150:
            flagged.append((lot, f"{r['생산량(톤)']:g}"))
            ok = False
        if ok and not first:
            ok = False
        lots.append((lot, r["라인"], r["계획량(톤)"], r["생산량(톤)"], ok))
        if ok:
            kept.append(r)

    def agg(rs):
        names = {r["로트번호"] for r in rs}
        plan = sum(r["계획량(톤)"] for r in rs)
        out = sum(r["생산량(톤)"] for r in rs)
        insp = [QUAL[l]["판정"] for l in names if l in QUAL]
        dw = sum(d["불량중량(톤)"] for d in DFCT if d["로트번호"] in names and is_num(d["불량중량(톤)"]))
        return dict(plan=plan, out=out, rate=out / plan * 100 if plan else None,
                    n_insp=len(insp), n_pass=insp.count("합격"),
                    pass_rate=insp.count("합격") / len(insp) * 100 if insp else None,
                    defect=dw, defect_rate=dw / out * 100 if out else None,
                    downtime=sum(r["비가동(분)"] for r in rs if is_num(r["비가동(분)"])))

    lines = sorted({r["라인"] for r in PROD if str(r["일자"])[:10] == day})
    by_line = {ln: agg([r for r in kept if r["라인"] == ln]) for ln in lines}
    return dict(by_line=by_line, total=agg(kept), flagged=flagged, lots=lots)


def same(a, b):
    if a is None or b is None:
        return a is None and b is None
    return abs(a - b) <= TOL


def main(day):
    bad = 0
    page = HTML.read_text(encoding="utf-8")
    exp = day_calc(day)

    # 1. 라인별 표
    table = page.split("<h2>라인별 현황</h2>")[1].split("</table>")[0]
    got = {}
    for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", table)[1:]:
        cells = [re.sub(r"<[^>]+>", "", c) for c in re.findall(r"<t[hd][^>]*>(.*?)</t[hd]>", tr)]
        got[cells[0]] = dict(zip(["계획량", "생산량", "달성률", "검사", "합격률", "불량중량", "불량률"], cells[1:8]))
    n = 0
    for line, m in list(exp["by_line"].items()) + [("전체", exp["total"])]:
        want = {"계획량": f"{m['plan']:,.2f}", "생산량": f"{m['out']:,.2f}", "달성률": f"{m['rate']:,.2f}%",
                "검사": f"{m['n_pass']} / {m['n_insp']}", "합격률": f"{m['pass_rate']:,.2f}%",
                "불량중량": f"{m['defect']:,.2f}", "불량률": f"{m['defect_rate']:,.2f}%"}
        for k, v in want.items():
            n += 1
            if got.get(line, {}).get(k) != v:
                bad += 1
                print(f"  [표 불일치] {line} {k}: 검산 {v} / HTML {got.get(line, {}).get(k)}")
    print(f"1. 라인별 표: {n}개 값 대조")

    # 2. JSON
    data = json.loads(re.search(r'<script type="application/json" id="dash-data">(.*?)</script>', page, re.S).group(1))
    keys = ("plan", "out", "rate", "n_insp", "n_pass", "pass_rate", "defect", "defect_rate", "downtime")
    n = 0
    for line, m in exp["by_line"].items():
        for k in keys:
            n += 1
            if not same(m[k], data["byLine"][line][k]):
                bad += 1
                print(f"  [JSON 불일치] {line} {k}: 검산 {m[k]} / JSON {data['byLine'][line][k]}")
    print(f"2-1. 기준일 라인별 JSON: {n}개 값 대조")

    tr_ = data["trend"]
    n = 0
    metric_keys = ("rate", "pass_rate", "defect_rate", "downtime")
    for i, d in enumerate(tr_["days"]):
        e = day_calc(d)
        for line in data["lines"]:
            for k in metric_keys:
                n += 1
                want = e["by_line"][line][k] if line in e["by_line"] else None
                if not same(want, tr_["series"][line][k][i]):
                    bad += 1
                    print(f"  [추이 불일치] {d} {line} {k}: 검산 {want} / JSON {tr_['series'][line][k][i]}")
        for k in metric_keys:
            n += 1
            if not same(e["total"][k], tr_["total"][k][i]):
                bad += 1
                print(f"  [추이 불일치] {d} 전체 {k}: 검산 {e['total'][k]} / JSON {tr_['total'][k][i]}")
    print(f"2-2. 일자별 추이 JSON: {len(tr_['days'])}일 × {n // len(tr_['days'])}개 = {n}개 값 대조 "
          f"({tr_['days'][0]} ~ {tr_['days'][-1]})")

    if len(exp["lots"]) != len(data["lots"]):
        bad += 1
        print(f"  [로트 수 불일치] 검산 {len(exp['lots'])} / JSON {len(data['lots'])}")
    n = 0
    for (lot, line, plan, out, ok), j in zip(exp["lots"], data["lots"]):
        n += 1
        want_out = out if is_num(out) else None
        if (lot, line, ok) != (j["lot"], j["line"], j["included"]) or not same(plan, j["plan"]) or not same(want_out, j["out"]):
            bad += 1
            print(f"  [로트 불일치] {lot}: 검산 {(line, plan, out, ok)} / JSON {(j['line'], j['plan'], j['out'], j['included'])}")
    print(f"2-3. 로트별 JSON: {n}개 로트 대조 (라인·계획·생산·집계 포함 여부)")

    # 3. 확인 필요 목록
    check = page.split('id="check"')[1].split("<footer")[0]
    for lot, value in exp["flagged"]:
        ok = any(lot in tr and value in tr for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", check))
        bad += not ok
        print(f"3. 확인 필요 목록에 {lot} '{value}': {'OK' if ok else '없음'}")

    # 4. 외부 참조
    ext = re.findall(r'(?:src|href)\s*=\s*["\']?(?:https?:)?//', page) + re.findall(r"@import|url\(\s*['\"]?https?:", page)
    print(f"4. 외부 참조: {len(ext)}건 {'OK' if not ext else ext}")
    bad += len(ext)

    print(f"\n불일치 {bad}건")
    return bad


if __name__ == "__main__":
    sys.exit(1 if main(sys.argv[1]) else 0)
