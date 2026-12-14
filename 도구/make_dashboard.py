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
import json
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
def load():
    return dict(prod=read(F_PROD), qual=read(F_QUAL, "검사결과"), spec=read(F_QUAL, "강종별규격"),
                dfct=read(F_DEF), std=read(F_STD))


def compute(frames, day):
    prod, qual, spec, dfct, std = (frames[k] for k in ("prod", "qual", "spec", "dfct", "std"))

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
            devs[-1]["downtime"] = True

    # ── 지표별 기준·차이·이탈 여부 (그래프용, 모두 여기서 계산) ──
    refs, diff, bad = {}, {}, {}
    for ln in lines:
        s = std.loc[ln] if ln in std.index else None
        m = by_line[ln]
        refs[ln] = {k: (None if s is None else float(s[col])) for k, col in REF_COLS.items()}
        refs[ln]["downtime"] = None
        diff[ln] = {k: (None if m[k] is None or refs[ln][k] is None else m[k] - refs[ln][k]) for k in REF_COLS}
        bad[ln] = {
            "rate": diff[ln]["rate"] is not None and diff[ln]["rate"] < 0,
            "pass_rate": diff[ln]["pass_rate"] is not None and diff[ln]["pass_rate"] < 0,
            "defect_rate": diff[ln]["defect_rate"] is not None and diff[ln]["defect_rate"] > 0,
            "downtime": any(d["line"] == ln and d.get("downtime") for d in devs),
        }

    # ── 로트별 상세 (드릴다운용) ──
    judge = {}
    for _, r in q_day.iterrows():
        judge.setdefault(r["로트번호"], raw(r["판정"]))
    dw_any = dfct.groupby("로트번호")["_중량"].sum(min_count=1)
    lots = []
    for i, r in day_rows.iterrows():
        rate = None if pd.isna(r["_달성률"]) else float(r["_달성률"])
        lots.append(dict(
            row=int(r["_행"]), lot=raw(r["로트번호"]), line=raw(r["라인"]),
            shift=f"{raw(r['교대조'])} {raw(r['근무'])}", grade=raw(r["강종"]),
            plan=None if pd.isna(r["_계획"]) else float(r["_계획"]),
            out=None if pd.isna(r["_생산"]) else float(r["_생산"]), out_raw=raw(r["생산량(톤)"]),
            rate=rate, included=bool(r["_집계"]),
            in_scale=bool(pd.notna(r["_생산"]) and (rate is None or rate <= RATE_LIMIT)),
            judge=judge.get(r["로트번호"]),
            defect=None if pd.isna(dw_any.get(r["로트번호"], float("nan"))) else float(dw_any[r["로트번호"]]),
            downtime=None if pd.isna(r["_비가동"]) else float(r["_비가동"]), reason=raw(r["비가동사유"]),
            flags=sorted({c["rule"] for c in checks if c["lot"] == raw(r["로트번호"])}),
        ))

    return dict(day=day, lines=lines, by_line=by_line, total=total, devs=devs, checks=checks,
                std=std, n_rows=len(day_rows), refs=refs, diff=diff, bad=bad, lots=lots)


REF_COLS = {"rate": "목표달성률(%)", "pass_rate": "목표합격률(%)", "defect_rate": "불량률관리한계(%)"}
METRICS = [  # (키, 이름, 단위, 기준 이름)
    ("rate", "달성률", "%", "목표"),
    ("pass_rate", "합격률", "%", "목표"),
    ("defect_rate", "불량률", "%", "한계"),
    ("downtime", "비가동", "분", None),
]


def trend(frames, day, lines):
    """11월 첫날부터 기준일까지, 날마다 compute()와 같은 규칙으로 집계한 라인별 지표."""
    days = sorted(d for d in frames["prod"]["일자"].map(norm_date).dropna().unique() if d <= day)
    keys = [k for k, *_ in METRICS]
    series = {ln: {k: [] for k in keys} for ln in lines}
    total = {k: [] for k in keys}
    n_checks, n_excluded = [], []
    for d in days:
        r = compute(frames, d)
        for ln in lines:
            m = r["by_line"].get(ln)
            for k in keys:
                series[ln][k].append(None if m is None else m[k])
        for k in keys:
            total[k].append(r["total"][k])
        n_checks.append(len(r["checks"]))
        n_excluded.append(r["total"]["excluded"])
    return dict(days=days, series=series, total=total, checks=n_checks, excluded=n_excluded)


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
--warn-bg:#fff4d6;--warn-ink:#7a5200;--s1:#257de0;--s2:#f47230;--s3:#00b894;--s4:#f2a600;
--hatch-bg:#d6e6fa;--sel-bg:#eef5fd}
@media (prefers-color-scheme:dark){:root{color-scheme:dark;--page:#0b0b0b;--surface:#191919;--ink:#efefef;
--ink2:#9c9c9c;--grid:#303030;--axis:#474747;--border:rgba(255,255,255,.10);--series:#338ced;
--critical:#eb6263;--crit-bg:#3a1515;--warn-bg:#3a2e0c;--warn-ink:#fbb315;--s1:#338ced;--s2:#e76624;
--s3:#00a888;--s4:#d28e05;--hatch-bg:#1c2f47;--sel-bg:#16263a}}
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
td.wrap{min-width:260px}.check td{white-space:normal}.check td.nw{white-space:nowrap}.check td:first-child{min-width:150px}
tr.sel td{background:var(--sel-bg)}tr.sel td:first-child{font-weight:700}tr.dim{opacity:.4}
.bad{color:var(--critical);font-weight:600}
.charts{display:grid;grid-template-columns:repeat(auto-fit,minmax(420px,1fr));gap:12px;align-items:start}
.panel h3{font-size:14px;margin:0 0 4px}
.cap{color:var(--ink2);font-size:12px;margin:0 0 8px}
.badge{display:inline-block;padding:2px 8px;border-radius:999px;background:var(--critical);color:#fff;font-size:12px;font-weight:700}
.check{border:2px solid var(--critical)}
.check tr td{background:var(--crit-bg)}
.none{color:var(--ink2)}
footer{margin-top:32px;color:var(--ink2);font-size:12px}
.js-only{display:none}.js .js-only{display:block}
.filters{display:none;position:sticky;top:0;z-index:5;flex-wrap:wrap;gap:8px 24px;align-items:center;
margin:16px -16px 0;padding:10px 16px;background:var(--page);border-bottom:1px solid var(--border)}
.js .filters{display:flex}
.seg{display:flex;align-items:center;gap:4px;flex-wrap:wrap}
.seg-k{color:var(--ink2);font-size:13px;margin-right:4px}
.seg button{font:inherit;font-size:13px;padding:4px 12px;border:1px solid var(--border);background:var(--surface);
color:var(--ink);border-radius:999px;cursor:pointer}
.seg button:hover{background:var(--grid)}
.seg button[aria-pressed=true]{background:var(--ink);color:var(--surface);border-color:var(--ink);font-weight:600}
.hint{color:var(--ink2);font-size:12px}
.legend{display:flex;flex-wrap:wrap;gap:6px 14px;font-size:12px;color:var(--ink2);margin:0 0 8px;align-items:center}
.legend i{display:inline-block;vertical-align:middle;margin-right:5px}
.legend button{font:inherit;font-size:12px;color:var(--ink);background:none;border:1px solid transparent;
border-radius:6px;padding:2px 6px;cursor:pointer}
.legend button:hover{border-color:var(--border)}
.legend button[aria-pressed=true]{border-color:var(--ink);font-weight:600}
.k-bar{width:12px;height:10px;border-radius:2px;background:var(--series)}
.k-hatch{width:12px;height:10px;border-radius:2px;background:repeating-linear-gradient(45deg,var(--series) 0 2px,var(--hatch-bg) 2px 5px)}
.k-plan{width:2px;height:12px;background:var(--ink)}
.k-line{width:14px;height:2px;border-radius:1px}
.k-ref{width:14px;border-top:2px dashed var(--ink2)}
svg{display:block}
svg text{fill:var(--ink);font-size:12px}svg .t2{fill:var(--ink2)}
svg .bar{fill:var(--series)}svg .bar.over{fill:var(--critical)}svg .bar.excl{fill:url(#hatch)}
svg .bar.sel{stroke:var(--ink);stroke-width:2}
svg .grid{stroke:var(--grid)}svg .axis{stroke:var(--axis)}svg .ref{stroke:var(--ink2);stroke-dasharray:4 3}
svg .hit{fill:transparent}
svg .mark{cursor:pointer;outline:none}
svg .mark:hover .bar,svg .mark:focus-visible .bar{stroke:var(--ink);stroke-width:1.5}
svg .mark:focus-visible .hit{stroke:var(--ink);stroke-dasharray:2 2}
svg .hatch-bg{fill:var(--hatch-bg)}svg .hatch-ln{stroke:var(--series);stroke-width:2.5}
svg .plan{stroke:var(--ink);stroke-width:2}
svg .brk{stroke:var(--surface);stroke-width:3}
svg .badt{fill:var(--critical);font-weight:600}
svg .tline{fill:none;stroke-width:2;stroke-linejoin:round;stroke-linecap:round}
svg .dot{stroke:var(--surface);stroke-width:2}
svg .xh{stroke:var(--ink2);stroke-width:1.5}
svg .ov{fill:transparent;cursor:crosshair;outline:none}
svg .ov:focus-visible{stroke:var(--ink);stroke-dasharray:2 2}
#tip{position:fixed;z-index:20;pointer-events:none;background:var(--surface);color:var(--ink);
border:1px solid var(--border);border-radius:8px;box-shadow:0 4px 16px rgba(0,0,0,.15);padding:8px 10px;
font-size:12px;min-width:170px;max-width:340px}
.tt-h{color:var(--ink2);margin-bottom:4px;font-weight:600}
.tt-r{display:flex;align-items:center;gap:8px;line-height:1.7}
.tt-r b{font-variant-numeric:tabular-nums}.tt-r span{color:var(--ink2)}.tt-r.bad b{color:var(--critical)}
.tt-k{width:12px;height:2px;border-radius:1px;flex:none}
"""

# 그래프용 JS: 파이썬이 넣은 JSON 값을 그리기만 한다(지표 계산 없음).
JS = r"""
(function () {
'use strict';
document.documentElement.classList.add('js');
const D = JSON.parse(document.getElementById('dash-data').textContent);
const NS = 'http://www.w3.org/2000/svg';
const S = { line: '', metric: 'rate' };
const MET = {}; D.metrics.forEach(m => { MET[m.key] = m; });
const COLORS = ['var(--s1)', 'var(--s2)', 'var(--s3)', 'var(--s4)'];
const colorOf = ln => COLORS[D.lines.indexOf(ln)] || 'var(--ink2)';

function el(tag, attrs, parent, text) {
  const e = document.createElementNS(NS, tag);
  if (attrs) for (const k in attrs) e.setAttribute(k, attrs[k]);
  if (text != null) e.textContent = text;
  if (parent) parent.appendChild(e);
  return e;
}
function fmt(v, d, u) {
  if (v == null) return '—';
  return v.toLocaleString('ko-KR', { minimumFractionDigits: d, maximumFractionDigits: d }) + (u || '');
}
const dg = m => (m.key === 'downtime' ? 0 : 2);
const fmtM = (m, v) => fmt(v, dg(m), m.unit);
const fmtRef = (m, v) => fmt(v, v % 1 ? 1 : 0, m.unit);
function fmtDiff(v) {
  if (v == null) return '—';
  return (v > 0 ? '+' : v < 0 ? '−' : '±') + fmt(Math.abs(v), 2, '%p');
}
function niceScale(lo, hi, maxTicks) {
  if (!(hi > lo)) hi = lo + 1;
  const raw = (hi - lo) / maxTicks, mag = Math.pow(10, Math.floor(Math.log10(raw)));
  let step = 10 * mag;
  for (const s of [1, 2, 2.5, 5, 10]) { if (s * mag >= raw) { step = s * mag; break; } }
  const a = Math.floor(lo / step + 1e-9) * step, b = Math.ceil(hi / step - 1e-9) * step, ticks = [];
  for (let v = a; v <= b + step / 2; v += step) ticks.push(+v.toFixed(10));
  return { lo: a, hi: b, ticks };
}
function barPath(x, y, w, h) {
  w = Math.max(w, 1); const r = Math.min(4, w, h / 2);
  return `M${x},${y}h${w - r}a${r},${r} 0 0 1 ${r},${r}v${h - 2 * r}a${r},${r} 0 0 1 ${-r},${r}h${-(w - r)}z`;
}

// ── 툴팁 ──
const tip = document.getElementById('tip');
function tipShow(title, rows, x, y) {
  tip.replaceChildren();
  const h = document.createElement('div'); h.className = 'tt-h'; h.textContent = title; tip.appendChild(h);
  for (const r of rows) {
    const row = document.createElement('div'); row.className = 'tt-r' + (r.bad ? ' bad' : '');
    if (r.color) { const k = document.createElement('i'); k.className = 'tt-k'; k.style.background = r.color; row.appendChild(k); }
    const b = document.createElement('b'); b.textContent = r.value; row.appendChild(b);
    if (r.label) { const s = document.createElement('span'); s.textContent = r.label; row.appendChild(s); }
    tip.appendChild(row);
  }
  tip.hidden = false;
  const w = tip.offsetWidth, hh = tip.offsetHeight;
  let left = x + 14, top = y + 14;
  if (left + w > innerWidth - 8) left = x - w - 14;
  if (top + hh > innerHeight - 8) top = y - hh - 14;
  tip.style.left = Math.max(8, left) + 'px'; tip.style.top = Math.max(8, top) + 'px';
}
function tipHide() { tip.hidden = true; }
function bindMark(g, content, onClick, label) {
  g.setAttribute('class', 'mark'); g.setAttribute('tabindex', '0'); g.setAttribute('aria-label', label);
  g.addEventListener('pointermove', e => { const c = content(); tipShow(c[0], c[1], e.clientX, e.clientY); });
  g.addEventListener('pointerleave', tipHide);
  g.addEventListener('focus', () => { const c = content(), b = g.getBoundingClientRect(); tipShow(c[0], c[1], b.left + b.width * 0.6, b.top); });
  g.addEventListener('blur', tipHide);
  if (onClick) {
    g.setAttribute('role', 'button');
    g.addEventListener('click', onClick);
    g.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); onClick(); } });
  }
}

// ── 라인별 막대 ──
function barTip(m, it) {
  const b = D.byLine[it.ln], rows = [{ value: fmtM(m, it.v), label: m.label + (it.bad ? ' · 관리기준 이탈' : ''), bad: it.bad }];
  if (it.ref != null) {
    rows.push({ value: fmtRef(m, it.ref), label: m.refName });
    rows.push({ value: fmtDiff(it.diff), label: '기준 대비', bad: it.bad });
  }
  if (m.key === 'rate') rows.push({ value: `${fmt(b.out, 2)} / ${fmt(b.plan, 2)}톤`, label: '생산 / 계획' });
  if (m.key === 'pass_rate') rows.push({ value: `${b.n_pass} / ${b.n_insp}`, label: '합격 / 검사 로트' });
  if (m.key === 'defect_rate') rows.push({ value: `${fmt(b.defect, 2)} / ${fmt(b.out, 2)}톤`, label: '불량 / 생산' });
  if (m.key === 'downtime') (D.downtimeIssues[it.ln] || []).forEach(d => rows.push({ value: d.value, label: d.item, bad: true }));
  if (b.excluded) rows.push({ value: `${b.excluded}행`, label: '집계 제외(확인 필요)', bad: true });
  return [it.ln, rows];
}
function renderBars() {
  const m = MET[S.metric];
  document.getElementById('bars-title').textContent = '라인별 ' + m.label;
  const items = D.lines.map(ln => ({ ln, v: D.byLine[ln][m.key], ref: D.refs[ln][m.key], diff: D.diff[ln][m.key], bad: D.bad[ln][m.key] }));
  const refs = [...new Set(items.map(i => i.ref).filter(v => v != null))];
  document.getElementById('bars-cap').textContent = m.key === 'downtime'
    ? '라인별 비가동 합계. ⚠는 기준 시간 이상인데 사유가 빈 로트가 있다는 뜻입니다.'
    : (refs.length > 1 ? '라인마다 기준이 달라 기준선 대신 툴팁에 기준을 표시합니다.' : '점선은 관리기준입니다. 막대를 클릭하면 그 라인만 봅니다.');
  const W = 520, L = 84, R = 118, T = 28, ROW = 46, H = T + ROW * items.length + 24;
  const vals = items.map(i => i.v).filter(v => v != null).concat(refs);
  const sc = niceScale(0, (Math.max(0, ...vals) * 1.08) || 1, 5);
  const sx = v => L + (W - L - R) * (v - sc.lo) / (sc.hi - sc.lo);
  const svg = el('svg', { viewBox: `0 0 ${W} ${H}`, width: '100%', role: 'group', 'aria-label': `라인별 ${m.label} 막대그래프` });
  for (const t of sc.ticks) {
    const x = sx(t);
    el('line', { class: 'grid', x1: x, y1: T - 6, x2: x, y2: H - 22 }, svg);
    el('text', { class: 't2', x, y: H - 6, 'text-anchor': 'middle' }, svg, fmt(t, t % 1 ? 1 : 0, m.unit));
  }
  el('line', { class: 'axis', x1: L, y1: T - 6, x2: L, y2: H - 22 }, svg);
  if (refs.length === 1) {
    const xr = sx(refs[0]);
    el('line', { class: 'ref', x1: xr, y1: T - 4, x2: xr, y2: H - 22 }, svg);
    el('text', { class: 't2', x: xr, y: T - 9, 'text-anchor': 'middle' }, svg, `${m.refName} ${fmtRef(m, refs[0])}`);
  }
  items.forEach((it, n) => {
    const y = T + n * ROW, sel = S.line === it.ln;
    const g = el('g', {}, svg);
    if (S.line && !sel) g.setAttribute('opacity', '0.35');
    el('rect', { class: 'hit', x: 0, y, width: W, height: ROW }, g);
    el('text', { x: L - 8, y: y + ROW / 2 + 4, 'text-anchor': 'end', 'font-weight': sel ? 700 : 400 }, g, it.ln);
    if (it.v == null) el('text', { class: 't2', x: L + 6, y: y + ROW / 2 + 4 }, g, '데이터 없음');
    else {
      const w = sx(it.v) - L;
      el('path', { class: 'bar' + (it.bad ? ' over' : '') + (sel ? ' sel' : ''), d: barPath(L, y + ROW / 2 - 11, w, 22) }, g);
      el('text', { x: L + Math.max(w, 1) + 6, y: y + ROW / 2 + 4, class: it.bad ? 'badt' : '' }, g, fmtM(m, it.v) + (it.bad ? '  ⚠ 이탈' : ''));
    }
    bindMark(g, () => barTip(m, it), () => setLine(it.ln),
      `${it.ln} ${m.label} ${fmtM(m, it.v)}${it.bad ? ', 관리기준 이탈' : ''}. 누르면 이 라인만 봅니다`);
    g.setAttribute('aria-pressed', sel ? 'true' : 'false');
  });
  document.getElementById('chart-bars').replaceChildren(svg);
}

// ── 로트별 드릴다운 ──
function lotTip(l) {
  const rows = [
    { value: l.out == null ? l.out_raw : fmt(l.out, 2) + '톤', label: '생산량', bad: l.out == null || !l.in_scale },
    { value: l.plan == null ? '(빈칸)' : fmt(l.plan, 2) + '톤', label: '계획량' },
    { value: fmt(l.rate, 1, '%'), label: '달성률', bad: !l.in_scale },
    { value: l.judge || '검사결과 없음', label: '판정', bad: !l.judge || l.judge === '불합격' },
    { value: l.defect == null ? '없음' : fmt(l.defect, 2) + '톤', label: '불량중량' },
    { value: fmt(l.downtime, 0, '분') + (l.reason !== '(빈칸)' ? ' · ' + l.reason : ''), label: '비가동' },
    { value: l.included ? '포함' : '제외', label: '집계', bad: !l.included },
  ];
  l.flags.forEach(f => rows.push({ value: '⚠ ' + f, bad: true }));
  return [`${l.lot} · ${l.line} · ${l.shift} · ${l.grade} · 엑셀 ${l.row}행`, rows];
}
function renderLots() {
  const lots = D.lots.filter(l => !S.line || l.line === S.line);
  document.getElementById('lots-title').textContent = '로트별 계획 대비 생산 (톤) · ' + (S.line || '전체 라인');
  const names = S.line ? [S.line] : [...new Set(D.lots.map(l => l.line))];
  const groups = names.map(ln => [ln, lots.filter(l => l.line === ln)]).filter(g => g[1].length);
  const W = 520, L = 96, R = 150, T = 6, ROW = 26, GH = S.line ? 0 : 24;
  const H = T + groups.reduce((a, g) => a + GH + g[1].length * ROW, 0) + 26;
  const scaleVals = lots.filter(l => l.in_scale).map(l => l.out).concat(lots.map(l => l.plan || 0));
  const sc = niceScale(0, (Math.max(1, ...scaleVals) * 1.05), 5);
  const sx = v => L + (W - L - R) * v / sc.hi;
  const svg = el('svg', { viewBox: `0 0 ${W} ${H}`, width: '100%', role: 'group', 'aria-label': '로트별 계획 대비 생산' });
  const p = el('pattern', { id: 'hatch', width: 6, height: 6, patternUnits: 'userSpaceOnUse', patternTransform: 'rotate(45)' }, el('defs', {}, svg));
  el('rect', { class: 'hatch-bg', width: 6, height: 6 }, p);
  el('line', { class: 'hatch-ln', x1: 0, y1: 0, x2: 0, y2: 6 }, p);
  for (const t of sc.ticks) {
    const x = sx(t);
    el('line', { class: 'grid', x1: x, y1: T, x2: x, y2: H - 22 }, svg);
    el('text', { class: 't2', x, y: H - 6, 'text-anchor': 'middle' }, svg, fmt(t, t % 1 ? 1 : 0));
  }
  el('line', { class: 'axis', x1: L, y1: T, x2: L, y2: H - 22 }, svg);
  let y = T;
  for (const [ln, ls] of groups) {
    if (GH) { el('text', { x: 2, y: y + 16, 'font-weight': 700 }, svg, ln); y += GH; }
    for (const l of ls) {
      const g = el('g', {}, svg), flagged = l.flags.length > 0, mid = y + ROW / 2 + 4;
      el('rect', { class: 'hit', x: 0, y, width: W, height: ROW }, g);
      el('text', { x: L - 8, y: mid, 'text-anchor': 'end', class: flagged ? 'badt' : '' }, g, l.lot);
      const xp = l.plan != null && l.plan <= sc.hi ? sx(l.plan) : null;
      if (l.out == null) {
        el('text', { x: (xp || L) + 6, y: mid, class: 'badt' }, g, `⚠ 생산량 ${l.out_raw}`);
      } else {
        const clipped = l.out > sc.hi, w = sx(Math.min(l.out, sc.hi)) - L;
        el('path', { class: 'bar' + (l.included ? '' : ' excl'), d: barPath(L, y + 5, w, ROW - 10) }, g);
        if (clipped) {
          const bx = L + w - 20;
          el('path', { class: 'brk', d: `M${bx},${y + 3}l6,${ROW - 6}M${bx + 6},${y + 3}l6,${ROW - 6}` }, g);
        }
        // 라벨은 막대 끝과 계획 눈금 중 더 오른쪽 뒤에 둔다
        const tx = Math.max(L + w, xp || 0) + 6;
        const txt = clipped ? `⚠ ${l.out_raw}톤 (축 밖)` : fmt(l.out, 2) + (flagged ? '  ⚠' : '');
        el('text', { x: tx, y: mid, class: flagged ? 'badt' : '' }, g, txt);
      }
      if (xp != null) el('line', { class: 'plan', x1: xp, y1: y + 2, x2: xp, y2: y + ROW - 2 }, g);
      bindMark(g, () => lotTip(l), null,
        `${l.lot} 생산 ${l.out == null ? l.out_raw : fmt(l.out, 2)}톤, 계획 ${fmt(l.plan, 2)}톤${flagged ? ', 확인 필요: ' + l.flags.join(', ') : ''}`);
      y += ROW;
    }
  }
  document.getElementById('chart-lots').replaceChildren(svg);
}

// ── 월간 추이 ──
function renderTrend() {
  const m = MET[S.metric], TR = D.trend, n = TR.days.length;
  document.getElementById('trend-title').textContent =
    `월간 추이 · 라인별 일자 ${m.label} (${TR.days[0].slice(5)} ~ ${D.day.slice(5)})`;
  // 범례 (클릭하면 라인 필터)
  const lg = document.getElementById('trend-legend'); lg.replaceChildren();
  D.lines.forEach(ln => {
    const b = document.createElement('button'); b.type = 'button';
    b.setAttribute('aria-pressed', S.line === ln ? 'true' : 'false');
    const k = document.createElement('i'); k.className = 'k-line'; k.style.background = colorOf(ln); b.appendChild(k);
    b.appendChild(document.createTextNode(ln)); b.addEventListener('click', () => setLine(ln)); lg.appendChild(b);
  });
  const refs = [...new Set(D.lines.map(ln => D.refs[ln][m.key]).filter(v => v != null))];
  if (refs.length === 1) {
    const s = document.createElement('span'), k = document.createElement('i'); k.className = 'k-ref';
    s.appendChild(k); s.appendChild(document.createTextNode(`${m.refName} ${fmtRef(m, refs[0])}`)); lg.appendChild(s);
  }
  const W = 1000, L = 56, R = 104, T = 16, B = 34, H = 300;
  const vals = [];
  D.lines.forEach(ln => TR.series[ln][m.key].forEach(v => { if (v != null) vals.push(v); }));
  let lo, hi;
  if (m.key === 'rate' || m.key === 'pass_rate') {
    lo = Math.min(...vals, ...refs); hi = Math.max(...vals, ...refs);
    const pad = (hi - lo) * 0.12 || 1; lo -= pad; hi += pad;
    if (m.key === 'pass_rate') hi = Math.min(hi, 100);
  } else { lo = 0; hi = (Math.max(0, ...vals, ...refs) * 1.1) || 1; }
  const sc = niceScale(lo, hi, 5);
  const sx = i => (n > 1 ? L + (W - L - R) * i / (n - 1) : (L + W - R) / 2);
  const sy = v => T + (H - T - B) * (1 - (v - sc.lo) / (sc.hi - sc.lo));
  const svg = el('svg', { viewBox: `0 0 ${W} ${H}`, width: '100%', role: 'group', 'aria-label': `라인별 일자 ${m.label} 선그래프` });
  for (const t of sc.ticks) {
    const y = sy(t);
    el('line', { class: 'grid', x1: L, y1: y, x2: W - R, y2: y }, svg);
    el('text', { class: 't2', x: L - 8, y: y + 4, 'text-anchor': 'end' }, svg, fmt(t, t % 1 ? 1 : 0, m.unit));
  }
  el('line', { class: 'axis', x1: L, y1: H - B, x2: W - R, y2: H - B }, svg);
  const every = Math.ceil(n / 10);
  TR.days.forEach((d, i) => {
    if (i % every && i !== n - 1) return;
    if (i !== n - 1 && n - 1 - i < every / 2) return;
    el('text', { class: i === n - 1 ? '' : 't2', x: sx(i), y: H - B + 18, 'text-anchor': 'middle', 'font-weight': i === n - 1 ? 700 : 400 }, svg, d.slice(5));
  });
  if (refs.length === 1) {
    const y = sy(refs[0]);
    el('line', { class: 'ref', x1: L, y1: y, x2: W - R, y2: y }, svg);
  }
  const order = D.lines.filter(ln => ln !== S.line).concat(S.line ? [S.line] : []);
  const ends = [];
  for (const ln of order) {
    const arr = TR.series[ln][m.key], c = colorOf(ln), dim = S.line && S.line !== ln;
    let d = '', pen = false, last = -1;
    arr.forEach((v, i) => { if (v == null) { pen = false; return; } d += (pen ? 'L' : 'M') + sx(i).toFixed(1) + ',' + sy(v).toFixed(1); pen = true; last = i; });
    const g = el('g', { opacity: dim ? 0.2 : 1 }, svg);
    el('path', { class: 'tline', d, stroke: c, 'stroke-width': S.line === ln ? 3 : 2 }, g);
    if (last >= 0) {
      el('circle', { class: 'dot', cx: sx(last), cy: sy(arr[last]), r: 4, fill: c }, g);
      ends.push({ ln, y: sy(arr[last]), c, dim });
    }
  }
  ends.sort((a, b) => a.y - b.y);
  for (let i = 1; i < ends.length; i++) if (ends[i].y - ends[i - 1].y < 15) ends[i].y = ends[i - 1].y + 15;
  for (const e of ends) {
    const g = el('g', { opacity: e.dim ? 0.35 : 1 }, svg);
    el('line', { x1: W - R + 8, y1: e.y, x2: W - R + 20, y2: e.y, stroke: e.c, 'stroke-width': 2 }, g);
    el('text', { x: W - R + 24, y: e.y + 4 }, g, e.ln);
  }
  // 십자선 + 툴팁
  const xh = el('g', { visibility: 'hidden' }, svg);
  const vline = el('line', { class: 'xh', y1: T, y2: H - B }, xh);
  const dots = D.lines.map(ln => el('circle', { class: 'dot', r: 4.5, fill: colorOf(ln) }, xh));
  const ov = el('rect', { class: 'ov', x: L - 12, y: T, width: W - L - R + 24, height: H - T - B, tabindex: 0,
    'aria-label': `일자별 ${m.label}. 좌우 화살표로 날짜를 옮깁니다` }, svg);
  let cur = n - 1;
  function show(i, cx, cy) {
    cur = i;
    const x = sx(i);
    vline.setAttribute('x1', x); vline.setAttribute('x2', x); xh.setAttribute('visibility', 'visible');
    const rows = [];
    D.lines.forEach((ln, k) => {
      const v = TR.series[ln][m.key][i];
      if (v == null) { dots[k].setAttribute('visibility', 'hidden'); }
      else { dots[k].setAttribute('visibility', 'visible'); dots[k].setAttribute('cx', x); dots[k].setAttribute('cy', sy(v)); }
      const ref = D.refs[ln][m.key];
      const bad = v != null && ref != null && (m.key === 'defect_rate' ? v > ref : v < ref);
      rows.push({ value: fmtM(m, v) + (bad ? ' ⚠' : ''), label: ln, color: colorOf(ln), bad });
    });
    rows.push({ value: fmtM(m, TR.total[m.key][i]), label: '전체' });
    if (TR.checks[i]) rows.push({ value: `${TR.checks[i]}건`, label: `데이터 확인 필요 (집계 제외 ${TR.excluded[i]}행)`, bad: true });
    if (cx == null) { const b = ov.getBoundingClientRect(); cx = b.left + b.width * (x - (L - 12)) / (W - L - R + 24); cy = b.top + 20; }
    tipShow(TR.days[i] + (i === n - 1 ? ' (기준일)' : ''), rows, cx, cy);
  }
  function idxAt(e) {
    const b = svg.getBoundingClientRect(), xs = (e.clientX - b.left) * W / b.width;
    return n > 1 ? Math.max(0, Math.min(n - 1, Math.round((xs - L) / ((W - L - R) / (n - 1))))) : 0;
  }
  ov.addEventListener('pointermove', e => show(idxAt(e), e.clientX, e.clientY));
  ov.addEventListener('pointerleave', () => { xh.setAttribute('visibility', 'hidden'); tipHide(); });
  ov.addEventListener('focus', () => show(cur));
  ov.addEventListener('blur', () => { xh.setAttribute('visibility', 'hidden'); tipHide(); });
  ov.addEventListener('keydown', e => {
    const k = { ArrowLeft: -1, ArrowRight: 1 }[e.key];
    if (k) { e.preventDefault(); show(Math.max(0, Math.min(n - 1, cur + k))); }
    if (e.key === 'Home') { e.preventDefault(); show(0); }
    if (e.key === 'End') { e.preventDefault(); show(n - 1); }
  });
  document.getElementById('chart-trend').replaceChildren(svg);
}

// ── 필터 ──
function filterTables() {
  document.querySelectorAll('#line-table tr[data-line]').forEach(tr => {
    tr.classList.toggle('sel', !!S.line && tr.dataset.line === S.line);
    tr.classList.toggle('dim', !!S.line && tr.dataset.line !== S.line);
  });
  for (const id of ['devs', 'checks']) {
    const sec = document.getElementById(id); if (!sec) continue;
    const trs = sec.querySelectorAll('tr[data-line]'); let shown = 0;
    trs.forEach(tr => { const on = !S.line || tr.dataset.line === S.line; tr.hidden = !on; if (on) shown++; });
    const c = document.getElementById(id + '-count');
    if (c) c.textContent = S.line ? `${shown} / ${trs.length}` : String(trs.length);
    const empty = sec.querySelector('.filtered-empty');
    if (empty) empty.hidden = !(S.line && trs.length && shown === 0);
    const tbl = sec.querySelector('table'); if (tbl) tbl.hidden = !!(S.line && trs.length && shown === 0);
  }
}
function syncButtons() {
  document.querySelectorAll('#f-line button').forEach(b => b.setAttribute('aria-pressed', b.dataset.line === S.line ? 'true' : 'false'));
  document.querySelectorAll('#f-metric button').forEach(b => b.setAttribute('aria-pressed', b.dataset.metric === S.metric ? 'true' : 'false'));
}
// 필터 상태를 주소(#line=…&metric=…)에 남겨 공유할 수 있게 한다
function readHash() {
  const p = new URLSearchParams(location.hash.slice(1));
  S.line = D.lines.includes(p.get('line')) ? p.get('line') : '';
  S.metric = MET[p.get('metric')] ? p.get('metric') : 'rate';
}
function writeHash() {
  const p = new URLSearchParams();
  if (S.line) p.set('line', S.line);
  if (S.metric !== 'rate') p.set('metric', S.metric);
  const h = p.toString();
  history.replaceState(null, '', h ? '#' + h : location.pathname + location.search);
}
function renderAll() { tipHide(); syncButtons(); renderBars(); renderLots(); renderTrend(); filterTables(); }
function update() { writeHash(); renderAll(); }
function setLine(ln) { S.line = S.line === ln ? '' : ln; update(); }
document.querySelectorAll('#f-line button').forEach(b => b.addEventListener('click', () => { S.line = b.dataset.line; update(); }));
document.querySelectorAll('#f-metric button').forEach(b => b.addEventListener('click', () => { S.metric = b.dataset.metric; update(); }));
addEventListener('hashchange', () => { readHash(); renderAll(); });
addEventListener('scroll', tipHide, { passive: true });
readHash();
renderAll();
})();
"""


def clean(o):
    """JSON용: NaN→null, numpy 숫자→파이썬 숫자."""
    if isinstance(o, dict):
        return {str(k): clean(v) for k, v in o.items()}
    if isinstance(o, (list, tuple)):
        return [clean(v) for v in o]
    if o is None or isinstance(o, (bool, str, int)):
        return o
    try:
        v = float(o)
    except (TypeError, ValueError):
        return str(o)
    return None if math.isnan(v) else v


def data_json(r):
    keys = ("plan", "out", "rate", "n_insp", "n_pass", "pass_rate", "defect", "defect_rate", "downtime", "excluded")
    issues = {}
    for d in r["devs"]:
        if d.get("downtime"):
            issues.setdefault(d["line"], []).append(dict(item=d["item"], value=d["value"]))
    d = dict(
        day=r["day"], lines=r["lines"],
        metrics=[dict(key=k, label=lb, unit=u, refName=rn) for k, lb, u, rn in METRICS],
        byLine={ln: {k: r["by_line"][ln][k] for k in keys} for ln in r["lines"]},
        total={k: r["total"][k] for k in keys},
        refs=r["refs"], diff=r["diff"], bad=r["bad"], downtimeIssues=issues,
        lots=r["lots"], trend=r["trend"],
    )
    s = json.dumps(clean(d), ensure_ascii=False, allow_nan=False)
    return s.replace("<", "\\u003c")  # </script> 방지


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

    # 필터 (JS가 있을 때만 보임)
    h.append('<div class="filters" role="toolbar" aria-label="필터"><div class="seg" id="f-line" role="group" aria-label="라인">'
             '<span class="seg-k">라인</span><button type="button" data-line="" aria-pressed="true">전체</button>')
    for ln in r["lines"]:
        h.append(f'<button type="button" data-line="{E(ln)}" aria-pressed="false">{E(ln)}</button>')
    h.append('</div><div class="seg" id="f-metric" role="group" aria-label="지표"><span class="seg-k">지표</span>')
    for k, lb, _, _ in METRICS:
        h.append(f'<button type="button" data-metric="{k}" aria-pressed="{"true" if k == "rate" else "false"}">{E(lb)}</button>')
    h.append('</div><span class="hint">막대·범례를 클릭해도 라인이 선택됩니다</span></div>')

    # 라인별 표
    h.append('<h2>라인별 현황</h2><div class="panel"><table id="line-table"><thead><tr>'
             '<th>라인</th><th class="r">계획량(톤)</th><th class="r">생산량(톤)</th><th class="r">달성률</th>'
             '<th class="r">검사 로트</th><th class="r">합격률</th><th class="r">불량중량(톤)</th>'
             '<th class="r">불량률</th><th class="r">비가동(분)</th><th class="r">집계 제외</th></tr></thead><tbody>')
    for ln in r["lines"]:
        m, b = r["by_line"][ln], r["bad"][ln]
        h.append(f'<tr data-line="{E(ln)}"><td>{E(ln)}</td>{cell(m["plan"])}{cell(m["out"])}{cell(m["rate"], 2, "%", b["rate"])}'
                 f'<td class="r">{m["n_pass"]} / {m["n_insp"]}</td>{cell(m["pass_rate"], 2, "%", b["pass_rate"])}'
                 f'{cell(m["defect"])}{cell(m["defect_rate"], 2, "%", b["defect_rate"])}{cell(m["downtime"], 0)}'
                 f'<td class="r{" bad" if m["excluded"] else ""}">{m["excluded"]}행</td></tr>')
    h.append(f"<tr><th>전체</th>{cell(t['plan'])}{cell(t['out'])}{cell(t['rate'], 2, '%')}"
             f"<td class=\"r\">{t['n_pass']} / {t['n_insp']}</td>{cell(t['pass_rate'], 2, '%')}"
             f"{cell(t['defect'])}{cell(t['defect_rate'], 2, '%')}{cell(t['downtime'], 0)}"
             f"<td class=\"r\">{t['excluded']}행</td></tr></tbody></table></div>")

    # 그래프 (JS가 그림)
    h.append('<noscript><p class="sub">그래프를 보려면 JavaScript를 켜 주세요. 표와 목록은 그대로 볼 수 있습니다.</p></noscript>'
             '<section class="js-only"><h2>라인별 비교</h2><div class="charts">'
             '<div class="panel"><h3 id="bars-title"></h3><p class="cap" id="bars-cap"></p><div id="chart-bars"></div></div>'
             '<div class="panel"><h3 id="lots-title"></h3><div class="legend"><span><i class="k-bar"></i>생산량</span>'
             '<span><i class="k-hatch"></i>집계 제외</span><span><i class="k-plan"></i>계획량</span>'
             '<span class="bad">⚠ 확인 필요</span></div><div id="chart-lots"></div></div></div>'
             '<h2 id="trend-title"></h2><div class="panel"><div class="legend" id="trend-legend"></div>'
             '<div id="chart-trend"></div><p class="cap">선 위에 마우스를 올리면(또는 포커스 후 ←/→) 그날의 세 라인 값을 함께 봅니다. '
             '날마다 기준일과 같은 규칙으로 집계했습니다.</p></div></section>')

    # 관리기준 이탈
    h.append(f'<h2>관리기준 이탈 <span class="badge" id="devs-count">{len(r["devs"])}</span></h2><div class="panel" id="devs">')
    if r["devs"]:
        h.append('<table><thead><tr><th>라인</th><th>항목</th><th>실적</th><th>기준</th></tr></thead><tbody>')
        for d in r["devs"]:
            h.append(f'<tr data-line="{E(d["line"])}"><td>{E(d["line"])}</td><td>{E(d["item"])}</td>'
                     f'<td class="bad">⚠ {E(d["value"])}</td><td>{E(d["limit"])}</td></tr>')
        h.append("</tbody></table>")
    else:
        h.append('<p class="none">이탈 없음</p>')
    h.append('<p class="none filtered-empty" hidden>선택한 라인에는 없습니다.</p></div>')

    # 데이터 확인 필요
    h.append(f'<h2 id="check">⚠ 데이터 확인 필요 <span class="badge" id="checks-count">{ck}</span></h2>')
    if ck:
        h.append('<div class="panel check" id="checks"><table><thead><tr><th>확인 사유</th><th>로트</th><th>라인</th>'
                 '<th>원본 값</th><th>집계 처리</th><th>위치</th></tr></thead><tbody>')
        for c in r["checks"]:
            h.append(f'<tr data-line="{E(c["line"])}"><td class="bad">{E(c["rule"])}</td><td class="nw">{E(c["lot"])}</td>'
                     f'<td class="nw">{E(c["line"])}</td><td class="wrap">{E(c["detail"])}</td><td>{E(c["handling"])}</td>'
                     f'<td>{E(c["source"])}</td></tr>')
        h.append('</tbody></table><p class="none filtered-empty" hidden>선택한 라인에는 없습니다.</p></div>')
    else:
        h.append('<div class="panel"><p class="none">없음</p></div>')

    h.append(f'<footer>출처: {E(F_PROD)}, {E(F_QUAL)}(검사결과·강종별규격), {E(F_DEF)}, {E(F_STD)} · '
             f'달성률 {RATE_LIMIT:g}% 초과·생산량 빈칸 행은 합계 제외, 같은 로트 중복은 첫 행만 집계 · '
             '합격률·불량률은 기준일 생산 로트를 로트번호로 연결 · 그래프 수치는 모두 파이썬 계산값</footer></main>'
             '<div id="tip" role="tooltip" hidden></div>'
             f'<script type="application/json" id="dash-data">{data_json(r)}</script>'
             f'<script>{JS}</script></body></html>')
    return "".join(h)


def main():
    if len(sys.argv) != 2:
        sys.exit("사용법: python 도구/make_dashboard.py YYYY-MM-DD")
    day = sys.argv[1]
    try:
        dt.date.fromisoformat(day)
    except ValueError:
        sys.exit(f"[오류] 날짜 형식이 아닙니다: {day} (예: 2026-11-24)")
    frames = load()
    r = compute(frames, day)
    r["trend"] = trend(frames, day, r["lines"])
    print_summary(r)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(render(r), encoding="utf-8")
    print(f"→ {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
