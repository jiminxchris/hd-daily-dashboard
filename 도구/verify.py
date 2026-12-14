"""검산: make_dashboard.py 와 별도로(openpyxl만 사용) 다시 계산해 docs/index.html 값과 대조한다.

사용법:  python 도구/verify.py 2026-11-24
"""
import re
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
HTML = ROOT / "docs" / "index.html"


def rows(name, sheet=None):
    wb = openpyxl.load_workbook(DATA / name, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = next(it)
    return [dict(zip(head, r)) for r in it]


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def main(day):
    prod = rows("생산실적_2026-11.xlsx")
    qual = {r["로트번호"]: r for r in rows("품질검사_2026-11.xlsx", "검사결과")}
    dfct = rows("불량이력_2026-11.xlsx")

    # 규칙: 생산량 숫자 아님 → 제외, 생산량/계획량 > 150% → 제외, 같은 로트는 처음 나온 행만
    seen, kept, flagged = set(), [], []  # flagged: (로트, 원본 생산량)
    lot_count = {}
    for r in prod:
        lot_count[r["로트번호"]] = lot_count.get(r["로트번호"], 0) + 1
    for r in prod:
        lot = r["로트번호"]
        first = lot not in seen
        seen.add(lot)
        if str(r["일자"])[:10] != day:
            continue
        if lot_count[lot] > 1:
            flagged.append((lot, "같은 로트 중복"))
        if not is_num(r["생산량(톤)"]) or not is_num(r["계획량(톤)"]) or r["계획량(톤)"] <= 0:
            flagged.append((lot, "(빈칸)" if r["생산량(톤)"] is None else str(r["생산량(톤)"])))
            continue
        if r["생산량(톤)"] / r["계획량(톤)"] * 100 > 150:
            flagged.append((lot, f"{r['생산량(톤)']:g}"))
            continue
        if not first:
            continue
        kept.append(r)

    expect = {}
    for line in sorted({r["라인"] for r in prod if str(r["일자"])[:10] == day}) + ["전체"]:
        rs = [r for r in kept if line == "전체" or r["라인"] == line]
        lots = {r["로트번호"] for r in rs}
        plan = sum(r["계획량(톤)"] for r in rs)
        out = sum(r["생산량(톤)"] for r in rs)
        insp = [qual[l]["판정"] for l in lots if l in qual]
        dw = sum(d["불량중량(톤)"] for d in dfct if d["로트번호"] in lots)
        expect[line] = {
            "계획량": f"{plan:,.2f}", "생산량": f"{out:,.2f}", "달성률": f"{out / plan * 100:,.2f}%",
            "검사": f"{insp.count('합격')} / {len(insp)}", "합격률": f"{insp.count('합격') / len(insp) * 100:,.2f}%",
            "불량중량": f"{dw:,.2f}", "불량률": f"{dw / out * 100:,.2f}%",
        }

    page = HTML.read_text(encoding="utf-8")
    table = page.split("<h2>라인별 현황</h2>")[1].split("</table>")[0]
    got = {}
    for tr in re.findall(r"<tr>(.*?)</tr>", table)[1:]:
        cells = [re.sub(r"<[^>]+>", "", c) for c in re.findall(r"<t[hd][^>]*>(.*?)</t[hd]>", tr)]
        got[cells[0]] = dict(zip(["계획량", "생산량", "달성률", "검사", "합격률", "불량중량", "불량률"], cells[1:8]))

    bad = 0
    print(f"{'라인':8} {'항목':6} {'검산값':>12} {'HTML':>12}  결과")
    for line, e in expect.items():
        for k, v in e.items():
            g = got.get(line, {}).get(k)
            ok = g == v
            bad += not ok
            print(f"{line:8} {k:6} {v:>12} {str(g):>12}  {'OK' if ok else '불일치'}")

    # 이상값이 원본 그대로 '데이터 확인 필요'에 있는지
    check = page.split('id="check"')[1].split("<footer")[0]
    print(f"검산이 찾은 확인 필요 항목 {len(flagged)}건")
    for lot, value in flagged:
        ok = any(lot in tr and value in tr for tr in re.findall(r"<tr>(.*?)</tr>", check))
        bad += not ok
        print(f"  확인 필요 목록에 {lot} '{value}': {'OK' if ok else '없음'}")

    # 외부 참조가 없는지
    ext = re.findall(r'(?:src|href)\s*=\s*["\']?(?:https?:)?//', page) + re.findall(r"@import|url\(\s*['\"]?https?:", page)
    print(f"외부 참조: {len(ext)}건 {'OK' if not ext else ext}")
    bad += len(ext)

    print(f"\n불일치 {bad}건")
    return bad


if __name__ == "__main__":
    sys.exit(1 if main(sys.argv[1]) else 0)
