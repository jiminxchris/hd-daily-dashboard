"""열연 일일 생산·품질 대시보드 생성기.

사용법:  python 도구/make_dashboard.py 2026-11-24   →  docs/index.html

규칙 (prd.md):
- 데이터/ 는 읽기만 한다.
- 이상값은 숨기지도 고치지도 않고 '데이터 확인 필요'로 표시한다.
- 달성률 150% 초과·생산량 빈칸 행은 합계에서 빼고, 같은 로트 중복은 처음 나온 1행만 센다.
- 합격률·불량률은 기준일에 생산된 로트를 로트번호로 연결해 계산한다(생산일 기준).
"""
import sys
import html
import math
import datetime as dt
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
OUT = ROOT / "docs" / "index.html"

F_PROD = "생산실적_2026-11.xlsx"
F_QUAL = "품질검사_2026-11.xlsx"
F_DEF = "불량이력_2026-11.xlsx"
F_STD = "관리기준.xlsx"

RATE_LIMIT = 150.0  # 로트 달성률이 이 값을 넘으면 '데이터 확인 필요'


# ───────────────────────── 읽기 ─────────────────────────
def read(name, sheet=0):
    path = DATA / name
    if not path.exists():
        sys.exit(f"[오류] 입력 파일이 없습니다: {path}")
    return pd.read_excel(path, sheet_name=sheet, dtype=object)


def norm_date(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (dt.date, dt.datetime, pd.Timestamp)):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()[:10]


def num(series):
    return pd.to_numeric(series, errors="coerce")


def blank(v):
    return v is None or (isinstance(v, float) and pd.isna(v)) or (isinstance(v, str) and not v.strip())


def raw(v):
    """원본 값을 화면용 문자열로 (고치지 않음)."""
    return "(빈칸)" if blank(v) else str(v)


def pct(a, b):
    return None if (b is None or b == 0 or pd.isna(b)) else a / b * 100


# ───────────────────────── 집계 ─────────────────────────
def compute(day):
    prod = read(F_PROD)
    qual = read(F_QUAL, "검사결과")
    spec = read(F_QUAL, "강종별규격")
    dfct = read(F_DEF)
    std = read(F_STD)

    checks = []  # 데이터 확인 필요 목록

    def check(rule, lot, line, detail, handling, source):
        checks.append(dict(rule=rule, lot=raw(lot), line=raw(line), detail=detail,
                           handling=handling, source=source))

    # ── 생산실적: 행별 이상값 표시 ──
    prod = prod.copy()
    prod["_행"] = prod.index + 2  # 엑셀 행 번호(헤더=1행)
    prod["_일자"] = prod["일자"].map(norm_date)
    prod["_계획"] = num(prod["계획량(톤)"])
    prod["_생산"] = num(prod["생산량(톤)"])
    prod["_비가동"] = num(prod["비가동(분)"])
    prod["_달성률"] = prod["_생산"] / prod["_계획"].where(prod["_계획"] > 0) * 100
    dup_any = prod["로트번호"].duplicated(keep=False)
    dup_later = prod["로트번호"].duplicated(keep="first")

    day_rows = prod[prod["_일자"] == day]
    if day_rows.empty:
        days = sorted(d for d in prod["_일자"].dropna().unique())
        sys.exit(f"[오류] 기준일 {day} 의 생산실적이 없습니다. 있는 날짜: {days[0]} ~ {days[-1]}")

    include = {}
    for i, r in day_rows.iterrows():
        src = f"{F_PROD} {r['_행']}행"
        excluded = False
        if pd.isna(r["_생산"]):
            what = "생산량 빈칸" if blank(r["생산량(톤)"]) else "생산량이 숫자가 아님"
            check(what, r["로트번호"], r["라인"], f"생산량 = {raw(r['생산량(톤)'])}", "집계 제외", src)
            excluded = True
        if pd.isna(r["_계획"]) or r["_계획"] <= 0:
            check("계획량 빈칸 또는 0 이하", r["로트번호"], r["라인"],
                  f"계획량 = {raw(r['계획량(톤)'])}", "집계 제외", src)
            excluded = True
        elif pd.notna(r["_달성률"]) and r["_달성률"] > RATE_LIMIT:
            check(f"달성률 {RATE_LIMIT:g}% 초과", r["로트번호"], r["라인"],
                  f"계획 {raw(r['계획량(톤)'])}톤 / 생산 {raw(r['생산량(톤)'])}톤 "
                  f"(달성률 {r['_달성률']:,.1f}%)", "집계 제외", src)
            excluded = True
        if dup_any[i]:
            rows = prod.loc[prod["로트번호"] == r["로트번호"], "_행"].tolist()
            if dup_later[i]:
                handling = "집계 제외 (같은 로트의 앞 행만 집계)"
            else:
                handling = "집계 제외" if excluded else "이 행만 집계 (처음 나온 행)"
            check("같은 로트 중복", r["로트번호"], r["라인"],
                  f"엑셀 {', '.join(map(str, rows))}행에 같은 로트번호", handling, src)
            excluded = excluded or dup_later[i]
        include[i] = not excluded

    day_rows = day_rows.assign(_집계=pd.Series(include))
    inc = day_rows[day_rows["_집계"]]
    inc_lots = set(inc["로트번호"])
    lot_line = dict(zip(inc["로트번호"], inc["라인"]))

    # ── 품질검사: 판정 연결 + 규격 교차확인 ──
    qual = qual.copy()
    qual["_행"] = qual.index + 2
    qual = qual.merge(spec, on="강종", how="left")
    q_day = qual[qual["로트번호"].isin(set(day_rows["로트번호"]))]
    q_dup = q_day["로트번호"].duplicated(keep=False)
    judged = {}  # lot -> True(합격)/False(불합격), 합격률 분모에 들어가는 로트만
    for i, r in q_day.iterrows():
        src = f"{F_QUAL} 검사결과 {r['_행']}행"
        lot = r["로트번호"]
        line = lot_line.get(lot, day_rows.loc[day_rows["로트번호"] == lot, "라인"].iloc[0])
        if q_dup[i]:
            check("검사결과 로트 중복", lot, line, f"판정 = {raw(r['판정'])}", "합격률에서 제외", src)
            continue
        if r["판정"] not in ("합격", "불합격"):
            check("판정 값 이상", lot, line, f"판정 = {raw(r['판정'])}", "합격률에서 제외", src)
            continue
        # 규격 교차확인 (판정은 고치지 않음)
        try:
            tgt, act, tol = float(r["목표두께(mm)"]), float(r["실측두께(mm)"]), float(r["두께공차(±mm)"])
            ts, lo, hi = float(r["인장강도(MPa)"]), float(r["인장강도_하한(MPa)"]), float(r["인장강도_상한(MPa)"])
            ok_spec = abs(act - tgt) <= tol + 1e-9 and lo <= ts <= hi
            if ok_spec != (r["판정"] == "합격"):
                check("판정이 규격과 다름", lot, line,
                      f"두께 {raw(r['실측두께(mm)'])} (목표 {raw(r['목표두께(mm)'])}, 공차 ±{raw(r['두께공차(±mm)'])}), "
                      f"인장강도 {raw(r['인장강도(MPa)'])} (규격 {raw(r['인장강도_하한(MPa)'])}~{raw(r['인장강도_상한(MPa)'])}) "
                      f"→ 판정 '{r['판정']}'", "원본 판정대로 집계", src)
        except (TypeError, ValueError):
            check("규격 확인 불가", lot, line, f"강종 {raw(r['강종'])}의 규격 또는 측정값이 숫자가 아님",
                  "원본 판정대로 집계", src)
        if lot in inc_lots:
            judged[lot] = r["판정"] == "합격"
    for lot in sorted(inc_lots - set(q_day["로트번호"])):
        r = inc[inc["로트번호"] == lot].iloc[0]
        check("검사결과 없음", lot, r["라인"], f"{F_QUAL} 검사결과 시트에 로트 없음",
              "합격률에서 제외 (생산량은 집계)", f"{F_PROD} {r['_행']}행")

    # ── 불량이력 ──
    dfct = dfct.copy()
    dfct["_행"] = dfct.index + 2
    dfct["_일자"] = dfct["발생일시"].map(norm_date)
    dfct["_중량"] = num(dfct["불량중량(톤)"])
    all_lots = set(prod["로트번호"])
    for _, r in dfct[(dfct["_일자"] == day) & ~dfct["로트번호"].isin(all_lots)].iterrows():
        check("불량이력 로트가 생산실적에 없음", r["로트번호"], r["라인"],
              f"{raw(r['발생일시'])} {raw(r['불량유형'])} {raw(r['불량중량(톤)'])}톤",
              "집계 제외", f"{F_DEF} {r['_행']}행")
    d_inc = dfct[dfct["로트번호"].isin(inc_lots)]
    def_by_lot = {}
    for _, r in d_inc.iterrows():
        src = f"{F_DEF} {r['_행']}행"
        if pd.isna(r["_중량"]):
            check("불량중량이 숫자가 아님", r["로트번호"], r["라인"],
                  f"불량중량 = {raw(r['불량중량(톤)'])}", "집계 제외", src)
            continue
        if r["라인"] != lot_line[r["로트번호"]]:
            check("불량이력 라인이 생산실적과 다름", r["로트번호"], r["라인"],
                  f"생산실적 라인 = {lot_line[r['로트번호']]}", "생산실적 라인으로 집계", src)
        def_by_lot[r["로트번호"]] = def_by_lot.get(r["로트번호"], 0.0) + float(r["_중량"])

    # ── 관리기준 ──
    std = std.set_index("라인")
    lines = list(std.index)
    for extra in sorted(set(day_rows["라인"]) - set(lines)):
        check("관리기준에 없는 라인", "-", extra, "관리기준.xlsx에 행 없음", "기준 비교 생략", F_STD)
        lines.append(extra)

    def metrics(rows):
        lots = list(rows["로트번호"])
        plan, out = float(rows["_계획"].sum()), float(rows["_생산"].sum())
        insp = [judged[l] for l in lots if l in judged]
        dw = sum(def_by_lot.get(l, 0.0) for l in lots)
        return dict(plan=plan, out=out, rate=pct(out, plan), n_lot=len(lots),
                    n_insp=len(insp), n_pass=sum(insp), pass_rate=pct(sum(insp), len(insp)),
                    defect=dw, defect_rate=pct(dw, out), downtime=float(rows["_비가동"].sum()))

    by_line = {}
    for ln in lines:
        m = metrics(inc[inc["라인"] == ln])
        m["excluded"] = int((day_rows["라인"].eq(ln) & ~day_rows["_집계"]).sum())
        by_line[ln] = m
    total = metrics(inc)
    total["excluded"] = int((~day_rows["_집계"]).sum())

    # ── 관리기준 이탈 ──
    devs = []
    for ln in lines:
        if ln not in std.index:
            continue
        s, m = std.loc[ln], by_line[ln]
        if m["rate"] is not None and m["rate"] < float(s["목표달성률(%)"]):
            devs.append(dict(line=ln, item="달성률", value=f"{m['rate']:.2f}%", limit=f"{s['목표달성률(%)']}% 이상"))
        if m["pass_rate"] is not None and m["pass_rate"] < float(s["목표합격률(%)"]):
            devs.append(dict(line=ln, item="합격률", value=f"{m['pass_rate']:.2f}%", limit=f"{s['목표합격률(%)']}% 이상"))
        if m["defect_rate"] is not None and m["defect_rate"] > float(s["불량률관리한계(%)"]):
            devs.append(dict(line=ln, item="불량률", value=f"{m['defect_rate']:.2f}%", limit=f"{s['불량률관리한계(%)']}% 이하"))
    for _, r in day_rows.iterrows():
        ln = r["라인"]
        if ln in std.index and pd.notna(r["_비가동"]) and r["_비가동"] >= float(std.loc[ln, "비가동사유필수(분)"]) \
                and blank(r["비가동사유"]):
            devs.append(dict(line=ln, item=f"비가동 사유 누락 ({r['로트번호']})",
                             value=f"{raw(r['비가동(분)'])}분, 사유 빈칸",
                             limit=f"{std.loc[ln, '비가동사유필수(분)']}분 이상이면 사유 필수"))

    return dict(day=day, lines=lines, by_line=by_line, total=total, devs=devs, checks=checks,
                std=std, n_rows=len(day_rows))


# ───────────────────────── 콘솔 출력 ─────────────────────────
def f(v, d=2, unit=""):
    return "—" if v is None else f"{v:,.{d}f}{unit}"


def print_summary(r):
    t = r["total"]
    print(f"기준일 {r['day']}  생산실적 {r['n_rows']}행 (집계 제외 {t['excluded']}행)")
    print(f"전체  생산 {f(t['out'])}톤  달성률 {f(t['rate'], 2, '%')}  합격률 {f(t['pass_rate'], 2, '%')}"
          f"  불량률 {f(t['defect_rate'], 2, '%')}")
    for ln, m in r["by_line"].items():
        print(f"  {ln}: 계획 {f(m['plan'])} 생산 {f(m['out'])} 달성률 {f(m['rate'], 2, '%')} "
              f"합격 {m['n_pass']}/{m['n_insp']} ({f(m['pass_rate'], 2, '%')}) "
              f"불량 {f(m['defect'])}톤 ({f(m['defect_rate'], 2, '%')}) 비가동 {f(m['downtime'], 0)}분 "
              f"제외 {m['excluded']}행")
    print(f"관리기준 이탈 {len(r['devs'])}건")
    for d in r["devs"]:
        print(f"  - {d['line']} {d['item']}: {d['value']} (기준 {d['limit']})")
    print(f"데이터 확인 필요 {len(r['checks'])}건")
    for c in r["checks"]:
        print(f"  - [{c['rule']}] {c['lot']} {c['line']}: {c['detail']} → {c['handling']}")


# ───────────────────────── HTML ─────────────────────────
E = html.escape

CSS = """
:root{color-scheme:light;--page:#f9f9f9;--surface:#fff;--ink:#191919;--ink2:#666;--grid:#e7e7e7;
--axis:#c2c2c2;--border:rgba(11,11,11,.10);--series:#257de0;--critical:#dc3c3d;--crit-bg:#fdecec;
--warn-bg:#fff4d6;--warn-ink:#7a5200}
@media (prefers-color-scheme:dark){:root{color-scheme:dark;--page:#0b0b0b;--surface:#191919;--ink:#efefef;
--ink2:#9c9c9c;--grid:#303030;--axis:#474747;--border:rgba(255,255,255,.10);--series:#338ced;
--critical:#eb6263;--crit-bg:#3a1515;--warn-bg:#3a2e0c;--warn-ink:#fbb315}}
*{box-sizing:border-box}
body{margin:0;background:var(--page);color:var(--ink);font:14px/1.5 system-ui,-apple-system,"Segoe UI","Malgun Gothic",sans-serif}
main{max-width:1100px;margin:0 auto;padding:24px 16px 48px}
h1{font-size:22px;margin:0 0 4px}h2{font-size:16px;margin:32px 0 10px}
.sub{color:var(--ink2);margin:0 0 20px}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px}
.card{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:14px 16px}
.card .k{color:var(--ink2);font-size:13px}.card .v{font-size:26px;font-weight:600;margin-top:2px}
.card .n{color:var(--ink2);font-size:12px}
.alert{margin-top:12px;padding:10px 14px;border-radius:8px;background:var(--warn-bg);color:var(--warn-ink);font-weight:600}
.panel{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:14px 16px;overflow-x:auto}
table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}
th,td{padding:7px 10px;border-bottom:1px solid var(--grid);text-align:left;white-space:nowrap}
th{color:var(--ink2);font-weight:600;font-size:13px}td.r,th.r{text-align:right}
td.wrap{min-width:260px}.check td{white-space:normal}.check td.nw{white-space:nowrap}
.bad{color:var(--critical);font-weight:600}
.charts{display:grid;grid-template-columns:repeat(auto-fit,minmax(420px,1fr));gap:12px}
.charts h3{font-size:14px;margin:0 0 6px}
svg text{fill:var(--ink);font-size:12px}svg .t2{fill:var(--ink2)}
svg .bar{fill:var(--series)}svg .bar.over{fill:var(--critical)}
svg .grid{stroke:var(--grid)}svg .axis{stroke:var(--axis)}svg .ref{stroke:var(--ink2);stroke-dasharray:4 3}
.badge{display:inline-block;padding:2px 8px;border-radius:999px;background:var(--critical);color:#fff;font-size:12px;font-weight:700}
.check{border:2px solid var(--critical)}
.check tr td{background:var(--crit-bg)}
.none{color:var(--ink2)}
footer{margin-top:32px;color:var(--ink2);font-size:12px}
"""


def bar_chart(title, items, ref, ref_label, unit, over):
    """items: [(라인, 값|None)], over(v)->bool 이탈 여부. 0 기준 가로 막대 + 기준선."""
    w, left, right, top, row = 520, 80, 90, 24, 40
    h = top + row * len(items) + 24
    vals = [v for _, v in items if v is not None] + [ref]
    hi = max(vals) * 1.1 or 1
    mag = 10 ** math.floor(math.log10(hi / 4))
    step = next(s * mag for s in (1, 2, 2.5, 5, 10) if hi / (s * mag) <= 5)
    n_ticks = math.ceil(hi / step)
    xmax = step * n_ticks
    sx = lambda v: left + (w - left - right) * v / xmax
    out = [f'<svg viewBox="0 0 {w} {h}" width="100%" role="img" aria-label="{E(title)}">']
    for k in range(n_ticks + 1):  # 눈금
        v = step * k
        x = sx(v)
        out.append(f'<line class="grid" x1="{x:.1f}" y1="{top - 6}" x2="{x:.1f}" y2="{h - 22}"/>')
        out.append(f'<text class="t2" x="{x:.1f}" y="{h - 6}" text-anchor="middle">{v:g}{unit}</text>')
    out.append(f'<line class="axis" x1="{left}" y1="{top - 6}" x2="{left}" y2="{h - 22}"/>')
    for n, (name, v) in enumerate(items):
        y = top + n * row
        out.append(f'<text x="{left - 8}" y="{y + 18}" text-anchor="end">{E(name)}</text>')
        if v is None:
            out.append(f'<text class="t2" x="{left + 6}" y="{y + 18}">데이터 없음</text>')
            continue
        bad = over(v)
        bw = max(sx(v) - left, 1)
        tip = f"{name} {v:.2f}{unit}" + (" — 관리기준 이탈" if bad else "")
        out.append(f'<g><title>{E(tip)}</title>'
                   f'<path class="bar{" over" if bad else ""}" d="M{left},{y + 6} h{bw - 4:.1f} '
                   f'a4,4 0 0 1 4,4 v12 a4,4 0 0 1 -4,4 h{-(bw - 4):.1f} z"/></g>')
        label = f"{v:.2f}{unit}" + ("  ⚠ 이탈" if bad else "")
        out.append(f'<text x="{left + bw + 6:.1f}" y="{y + 18}"{" class=\"bad\" style=\"fill:var(--critical);font-weight:600\"" if bad else ""}>{E(label)}</text>')
    xr = sx(ref)
    out.append(f'<line class="ref" x1="{xr:.1f}" y1="{top - 4}" x2="{xr:.1f}" y2="{h - 22}"/>')
    out.append(f'<text class="t2" x="{xr:.1f}" y="{top - 9}" text-anchor="middle">{E(ref_label)}</text>')
    out.append("</svg>")
    return "".join(out)


def render(r):
    t, std = r["total"], r["std"]
    ck = len(r["checks"])

    def cell(v, d=2, unit="", bad=False):
        return f'<td class="r{" bad" if bad else ""}">{E(f(v, d, unit))}</td>'

    cards = [
        ("기준일", r["day"], f"생산실적 {r['n_rows']}행"),
        ("전체 생산량", f(t["out"], 2, " 톤"), f"계획 {f(t['plan'])} 톤"),
        ("달성률", f(t["rate"], 2, "%"), "생산량 ÷ 계획량"),
        ("합격률", f(t["pass_rate"], 2, "%"), f"합격 {t['n_pass']} / 검사 {t['n_insp']} 로트"),
        ("불량률", f(t["defect_rate"], 2, "%"), f"불량 {f(t['defect'])} 톤 ÷ 생산량"),
    ]
    h = ['<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8">',
         '<meta name="viewport" content="width=device-width,initial-scale=1">',
         f'<title>열연 일일 생산·품질 현황 {E(r["day"])}</title><style>{CSS}</style></head><body><main>',
         f'<h1>열연 일일 생산·품질 현황</h1><p class="sub">기준일 {E(r["day"])} · 생산일 기준 집계 · 가상 데이터</p>',
         '<div class="cards">']
    for k, v, n in cards:
        h.append(f'<div class="card"><div class="k">{E(k)}</div><div class="v">{E(v)}</div><div class="n">{E(n)}</div></div>')
    h.append("</div>")
    if ck:
        h.append(f'<div class="alert">⚠ 데이터 확인 필요 {ck}건 · 집계 제외 {t["excluded"]}행 — '
                 f'<a href="#check">아래 목록</a>을 확인하세요. 원본 값은 고치지 않았습니다.</div>')

    # 라인별 표
    h.append('<h2>라인별 현황</h2><div class="panel"><table><thead><tr>'
             '<th>라인</th><th class="r">계획량(톤)</th><th class="r">생산량(톤)</th><th class="r">달성률</th>'
             '<th class="r">검사 로트</th><th class="r">합격률</th><th class="r">불량중량(톤)</th>'
             '<th class="r">불량률</th><th class="r">비가동(분)</th><th class="r">집계 제외</th></tr></thead><tbody>')
    for ln in r["lines"]:
        m = r["by_line"][ln]
        s = std.loc[ln] if ln in std.index else None
        bad_rate = s is not None and m["rate"] is not None and m["rate"] < float(s["목표달성률(%)"])
        bad_pass = s is not None and m["pass_rate"] is not None and m["pass_rate"] < float(s["목표합격률(%)"])
        bad_def = s is not None and m["defect_rate"] is not None and m["defect_rate"] > float(s["불량률관리한계(%)"])
        h.append(f"<tr><td>{E(ln)}</td>{cell(m['plan'])}{cell(m['out'])}{cell(m['rate'], 2, '%', bad_rate)}"
                 f"<td class=\"r\">{m['n_pass']} / {m['n_insp']}</td>{cell(m['pass_rate'], 2, '%', bad_pass)}"
                 f"{cell(m['defect'])}{cell(m['defect_rate'], 2, '%', bad_def)}{cell(m['downtime'], 0)}"
                 f"<td class=\"r{' bad' if m['excluded'] else ''}\">{m['excluded']}행</td></tr>")
    h.append(f"<tr><th>전체</th>{cell(t['plan'])}{cell(t['out'])}{cell(t['rate'], 2, '%')}"
             f"<td class=\"r\">{t['n_pass']} / {t['n_insp']}</td>{cell(t['pass_rate'], 2, '%')}"
             f"{cell(t['defect'])}{cell(t['defect_rate'], 2, '%')}{cell(t['downtime'], 0)}"
             f"<td class=\"r\">{t['excluded']}행</td></tr></tbody></table></div>")

    # 막대그래프
    ln0 = r["lines"][0]
    tgt = float(std.loc[ln0, "목표달성률(%)"])
    lim = float(std.loc[ln0, "불량률관리한계(%)"])
    same = all(ln in std.index and float(std.loc[ln, "목표달성률(%)"]) == tgt
               and float(std.loc[ln, "불량률관리한계(%)"]) == lim for ln in r["lines"])
    h.append('<h2>라인별 달성률 · 불량률</h2><div class="charts">')
    h.append('<div class="panel"><h3>달성률</h3>' + bar_chart(
        "라인별 달성률", [(ln, r["by_line"][ln]["rate"]) for ln in r["lines"]], tgt,
        f"목표 {tgt:g}%", "%", lambda v: v < tgt) + "</div>")
    h.append('<div class="panel"><h3>불량률</h3>' + bar_chart(
        "라인별 불량률", [(ln, r["by_line"][ln]["defect_rate"]) for ln in r["lines"]], lim,
        f"한계 {lim:g}%", "%", lambda v: v > lim) + "</div></div>")
    if not same:
        h.append('<p class="sub">※ 라인별 관리기준이 서로 달라 그래프 기준선은 첫 라인 기준입니다. 이탈 여부는 아래 목록을 따르세요.</p>')

    # 관리기준 이탈
    h.append(f'<h2>관리기준 이탈 <span class="badge">{len(r["devs"])}</span></h2><div class="panel">')
    if r["devs"]:
        h.append('<table><thead><tr><th>라인</th><th>항목</th><th>실적</th><th>기준</th></tr></thead><tbody>')
        for d in r["devs"]:
            h.append(f'<tr><td>{E(d["line"])}</td><td>{E(d["item"])}</td><td class="bad">⚠ {E(d["value"])}</td>'
                     f'<td>{E(d["limit"])}</td></tr>')
        h.append("</tbody></table>")
    else:
        h.append('<p class="none">이탈 없음</p>')
    h.append("</div>")

    # 데이터 확인 필요
    h.append(f'<h2 id="check">⚠ 데이터 확인 필요 <span class="badge">{ck}</span></h2>')
    if ck:
        h.append('<div class="panel check"><table><thead><tr><th>확인 사유</th><th>로트</th><th>라인</th>'
                 '<th>원본 값</th><th>집계 처리</th><th>위치</th></tr></thead><tbody>')
        for c in r["checks"]:
            h.append(f'<tr><td class="bad">{E(c["rule"])}</td><td class="nw">{E(c["lot"])}</td><td class="nw">{E(c["line"])}</td>'
                     f'<td class="wrap">{E(c["detail"])}</td><td>{E(c["handling"])}</td><td>{E(c["source"])}</td></tr>')
        h.append("</tbody></table></div>")
    else:
        h.append('<div class="panel"><p class="none">없음</p></div>')

    h.append(f'<footer>출처: {E(F_PROD)}, {E(F_QUAL)}(검사결과·강종별규격), {E(F_DEF)}, {E(F_STD)} · '
             f'달성률 {RATE_LIMIT:g}% 초과·생산량 빈칸 행은 합계 제외, 같은 로트 중복은 첫 행만 집계 · '
             '합격률·불량률은 기준일 생산 로트를 로트번호로 연결</footer></main></body></html>')
    return "".join(h)


def main():
    if len(sys.argv) != 2:
        sys.exit("사용법: python 도구/make_dashboard.py YYYY-MM-DD")
    day = sys.argv[1]
    try:
        dt.date.fromisoformat(day)
    except ValueError:
        sys.exit(f"[오류] 날짜 형식이 아닙니다: {day} (예: 2026-11-24)")
    r = compute(day)
    print_summary(r)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(render(r), encoding="utf-8")
    print(f"→ {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
