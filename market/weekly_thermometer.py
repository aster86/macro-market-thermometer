#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""주간 시장 온도계 (Weekly Market Thermometer) — 매주 자동 실행용.

하는 일
  1) FRED 11개 시계열 + Yahoo 2개(^GSPC, ^IXIC) 최신 CSV를 매 실행마다 새로 내려받아
     market/ 에 갱신한다. (최대 3회 재시도, 실패 시 기존 파일로 폴백 + 경고 기록)
  2) 11개 지표의 최신 관측일·최신값, 2000~현재 역사적 위치(백분위 0=과열 ↔ 100=위기),
     주간(WoW, 5영업일)·월간(MoM, 21영업일) 값 변화와 위치 %p 변화를 계산한다.
  3) 레인지 바 차트를 docs/시장온도계-레인지바-latest.png 로 저장한다.
  4) 결과를 market/weekly_summary.json 으로 저장한다.

사용법
  python3 market/weekly_thermometer.py              # 전체 실행
  python3 market/weekly_thermometer.py --offline    # 다운로드 없이 기존 CSV로만 실행
  python3 market/weekly_thermometer.py --no-chart   # JSON만 생성
"""
from __future__ import annotations

import argparse
import bisect
import csv
import datetime as dt
import io
import json
import os
import re
import statistics
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

import xlrd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patheffects as pe
from matplotlib.patches import Rectangle, FancyArrowPatch
from matplotlib.lines import Line2D
from matplotlib import font_manager as fm

ROOT = Path(__file__).resolve().parent.parent
MKT = ROOT / "market"
DOCS = ROOT / "docs"
SUMMARY = MKT / "weekly_summary.json"
CHART_OUT = DOCS / "시장온도계-레인지바-latest.png"

# 원본 시계열 -------------------------------------------------------------
FRED_IDS = [
    "BAA10Y", "BAA", "AAA", "DGS10", "DFII10", "T10Y2Y", "VIXCLS", "GFDEGDQ188S",
    "BAMLH0A0HYM2", "BAMLC0A0CM", "BAMLH0A3HYC",
]
YAHOO_SYMS = [("^GSPC", "GSPC_daily.csv"), ("^IXIC", "IXIC_daily.csv")]
UA = ("Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/126.0 Safari/537.36")
# Yahoo 차트 API는 브라우저 UA가 없으면 Edge에서 429를 준다
YAHOO_HEADERS = {"User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                                "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"),
                 "Accept": "application/json, text/plain, */*"}

START = "2000-01-01"            # 백분위 기준 창 시작
CAPE_FALLBACK = ("2026-10", 41.9)   # multpl.com Shiller PE, 2026-10 (갱신 실패 시 유지)
CAPE_FALLBACK_NOTE = "multpl 2026-10"

# ---------------------------------------------------------------- download
try:                    # requests 기본 헤더가 이 환경의 프록시 캐시와 잘 맞아 빠르다
    import requests
except Exception:        # noqa: BLE001
    requests = None


def _http_get(url: str, timeout: int = 30, headers: dict | None = None) -> bytes:
    if requests is not None:
        r = requests.get(url, timeout=(10, timeout), headers=headers)
        r.raise_for_status()
        return r.content
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "*/*"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def _days_old(d: str) -> int:
    try:
        return (dt.date.today() - dt.date.fromisoformat(d[:10])).days
    except Exception:        # noqa: BLE001
        return 0


def _with_retry(url: str, validate, tries: int = 3, waits=(3, 8, 15), timeout: int = 30,
                headers: dict | None = None):
    """URL을 받아 검증까지 통과한 bytes를 돌려준다. 실패하면 RuntimeError.
    일시적 네트워크 오류·429(과다 요청)에는 점점 긴 간격으로 재시도한다."""
    last = ""
    for i in range(tries):
        wait = waits[i] if i < len(waits) else waits[-1]
        try:
            raw = _http_get(url, timeout=timeout, headers=headers)
            ok, info = validate(raw)
            if ok:
                return raw, info
            last = f"검증 실패({info})"
        except Exception as e:                                   # noqa: BLE001
            resp = getattr(e, "response", None)
            code = getattr(resp, "status_code", None) or (
                e.code if isinstance(e, urllib.error.HTTPError) else None)
            last = (f"HTTP {code}" if code else f"{type(e).__name__}: {str(e)[:90]}")
            if code == 429:
                ra = (resp.headers.get("Retry-After") if resp is not None and
                      getattr(resp, "headers", None) is not None else None)
                wait = max(wait * 4, 20)
                if ra and str(ra).strip().isdigit():
                    wait = min(max(int(ra), 5), 60)
        if i < tries - 1:
            time.sleep(wait)
    raise RuntimeError(last)


def _parse_fred(raw: bytes):
    txt = raw.decode("utf-8", "ignore")
    r = csv.reader(io.StringIO(txt))
    head = next(r, None)
    if not head or len(head) < 2:
        return None
    rows = [row for row in r if len(row) >= 2 and row[1] not in ("", ".")]
    return rows, head[1]


def _validate_fred(raw: bytes):
    p = _parse_fred(raw)
    if not p:
        return False, "헤더 없음"
    rows, _ = p
    if len(rows) < 60:
        return False, f"행 {len(rows)}개"
    return True, rows[-1][0]


def _validate_yahoo(raw: bytes):
    try:
        j = json.loads(raw)
    except Exception:
        return False, "JSON 아님"
    if j.get("chart", {}).get("error"):
        return False, str(j["chart"]["error"])[:80]
    res = (j.get("chart", {}).get("result") or [None])[0]
    if not res:
        return False, "result 없음"
    ts = res.get("timestamp") or []
    cl = (res.get("indicators", {}).get("quote") or [{}])[0].get("close") or []
    if len(ts) < 500 or len(ts) != len(cl):
        return False, f"봉 {len(ts)}개"
    last = dt.datetime.fromtimestamp(ts[-1], dt.timezone.utc).strftime("%Y-%m-%d")
    return True, (ts, cl, last)


def _write_atomic(path: Path, data: bytes):
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def _csv_last_date(path: Path) -> str:
    """기존 CSV의 마지막 관측일(실패 시 기존 파일이 얼마나 오래됐는지 판단용)."""
    try:
        last = ""
        with open(path, newline="") as fh:
            for row in csv.reader(fh):
                if len(row) >= 2 and row[0][:2] == "20" and row[0][:4].isdigit():
                    last = row[0][:10]
        return last
    except Exception:        # noqa: BLE001
        return ""


def refresh_data(offline: bool, log):
    """FRED/Yahoo CSV 갱신. 반환: {series: status dict}"""
    status = {}
    fails = 0
    fred_down = False
    for sid in FRED_IDS:
        path = MKT / f"{sid}.csv"
        if offline:
            status[sid] = {"updated": False, "note": "offline"}
            continue
        if fred_down:
            status[sid] = {"updated": False, "note": "skipped(fred_down)",
                           "used_cached": path.exists()}
            continue
        url = f"https://fred.stlouisfed.org/graph/fredgraph.csv?id={sid}"
        try:
            raw, last_dt = _with_retry(url, _validate_fred, tries=3, waits=(2, 5), timeout=30)
            if _days_old(last_dt) > 7:      # 캐시본이 오래됨 → 원본을 한 번 더 시도
                try:
                    raw2, last2 = _with_retry(url + "&cosd=1994-01-01", _validate_fred,
                                              tries=2, waits=(5,), timeout=60)
                    if last2 > last_dt:
                        raw, last_dt = raw2, last2
                        log(f"  FRED {sid:<14} 캐시본이 오래되어 새로 받음 ({last2})")
                except Exception:        # noqa: BLE001
                    pass
            _write_atomic(path, raw)
            status[sid] = {"updated": True, "last_date": last_dt, "bytes": len(raw)}
            fails = 0
            log(f"  FRED {sid:<14} 갱신  최종 {last_dt}")
        except Exception as e:                                   # noqa: BLE001
            fails += 1
            cached = _csv_last_date(path)
            age = _days_old(cached) if cached else 999
            status[sid] = {"updated": False, "error": str(e), "used_cached": path.exists(),
                           "cached_last_date": cached or None, "cached_age_days": age,
                           "stale": age > 5}
            log(f"  FRED {sid:<14} 실패  {e}  → 기존 파일 사용(최신 {cached}, {age}일 전)"
                if path.exists() else f"  FRED {sid:<14} 실패  {e}  → 기존 파일 없음!")
            if fails >= 2:
                fred_down = True
                log("  FRED 연속 실패 — 남은 FRED 지표는 기존 파일 사용")

    for sym, fname in YAHOO_SYMS:
        path = MKT / fname
        if offline:
            status[sym] = {"updated": False, "note": "offline"}
            continue
        q = urllib.parse.quote(sym, safe="")
        # period1=1994-01-01(낙폭 5년 창에 충분), period2는 고정 미래값이라 URL이 안정적
        url = (f"https://query1.finance.yahoo.com/v8/finance/chart/{q}"
               f"?period1=757382400&period2=2524608000&interval=1d&includePrePost=false")
        try:
            raw, (ts, cl, last_dt) = _with_retry(url, _validate_yahoo, headers=YAHOO_HEADERS)
            buf = io.StringIO()
            w = csv.writer(buf)
            w.writerow(["date", "close"])
            n = 0
            for t, c in zip(ts, cl):
                if c is None:
                    continue
                d = dt.datetime.fromtimestamp(t, dt.timezone.utc).strftime("%Y-%m-%d")
                w.writerow([d, f"{float(c):.2f}"])
                n += 1
            _write_atomic(path, buf.getvalue().encode())
            status[sym] = {"updated": True, "last_date": last_dt, "rows": n}
            log(f"  YAHOO {sym:<13} 갱신  최종 {last_dt} · {n}행")
        except Exception as e:                                   # noqa: BLE001
            cached = _csv_last_date(path)
            age = _days_old(cached) if cached else 999
            status[sym] = {"updated": False, "error": str(e), "used_cached": path.exists(),
                           "cached_last_date": cached or None, "cached_age_days": age,
                           "stale": age > 5}
            log(f"  YAHOO {sym:<13} 실패  {e}  → 기존 파일 사용(최신 {cached}, {age}일 전)"
                if path.exists() else f"  YAHOO {sym:<13} 실패  {e}  → 기존 파일 없음!")
    return status


# ---------------------------------------------------------------- loading
def load_fred(path: Path, col: int = 1):
    out = []
    with open(path, newline="") as fh:
        r = csv.reader(fh)
        next(r, None)
        for row in r:
            if len(row) <= col or row[col] in ("", "."):
                continue
            try:
                out.append((row[0], float(row[col])))
            except ValueError:
                pass
    return out


def load_yahoo(path: Path):
    out = []
    with open(path, newline="") as fh:
        r = csv.reader(fh)
        next(r, None)
        for row in r:
            if len(row) < 2:
                continue
            try:
                out.append((row[0][:10], float(row[1])))
            except ValueError:
                pass
    return out


def clamp_series(series, start, end):
    return [(d, x) for d, x in series if start <= d <= end]


# ---------------------------------------------------------------- helpers
def bdays_before(d: str, n: int) -> str:
    """d에서 n영업일 전 날짜(주말만 제외)."""
    day = dt.date.fromisoformat(d)
    c = 0
    while c < n:
        day -= dt.timedelta(days=1)
        if day.weekday() < 5:
            c += 1
    return day.isoformat()


def end_date(d: str, k: str) -> str:
    """막대 양 끝 관측일 표기: 일별=전체, 월별=YYYY-MM, 분기=YYYY Qn."""
    if k == "debt":
        y, m = d.split("-")[:2]
        return f"{y} Q{(int(m) - 1) // 3 + 1}"
    if k in ("cape",):
        return d[:7]
    if d.endswith("-01") and k == "baaaa":
        return d[:7]
    return d


def kdate(d: str) -> str:
    y, m, dd = d.split("-")[:3]
    return f"{int(y)}년 {int(m)}월 {int(dd)}일"


def _idx_before(dates, d: str) -> int:
    cut = (dt.date.fromisoformat(d[:10]) - dt.timedelta(days=365 * 5 + 2)).isoformat()
    return bisect.bisect_left(dates, cut)


def drawdown_series(series):
    """직전 5년 고점 대비 낙폭(%)."""
    dates = [d for d, _ in series]
    out = []
    for i, (d, x) in enumerate(series):
        if d < START:
            continue
        j = _idx_before(dates, d)
        hi = max(y for _, y in series[j:i + 1])
        out.append((d, (x / hi - 1) * 100))
    return out


def cape_from_multpl(timeout: int = 8):
    """multpl.com Shiller PE 최신 월 값. 실패하면 None (도메인 차단 잦음)."""
    url = "https://www.multpl.com/shiller-pe/table/by-month"
    try:
        raw = _http_get(url, timeout=timeout).decode("utf-8", "ignore")
    except Exception:                                            # noqa: BLE001
        return None
    rows = re.findall(
        r"<td[^>]*>\s*([A-Z][a-z]{2}\s+\d{1,2},\s+\d{4})\s*</td>\s*"
        r"<td[^>]*>\s*([\d.]+)\s*</td>", raw)
    for date_s, val_s in rows[:6]:
        try:
            d = dt.datetime.strptime(" ".join(date_s.split()), "%b %d, %Y")
            v = float(val_s)
        except ValueError:
            continue
        if 5 < v < 120:
            return d.strftime("%Y-%m"), v
    return None


def load_hy_full() -> list[tuple[str, float]]:
    out = []
    p = MKT / "HY_OAS_full.csv"
    if p.exists():
        with open(p, newline="") as f:
            for r in csv.reader(f):
                if len(r) >= 2 and r[0][:2] == "20":
                    try:
                        out.append((r[0], float(r[1])))
                    except ValueError:
                        pass
    d_set = {d for d, _ in out}
    p2 = MKT / "BAMLH0A0HYM2.csv"
    if p2.exists():
        with open(p2, newline="") as f:
            for r in csv.reader(f):
                if len(r) >= 2 and r[0][:2] == "20" and r[0] not in d_set:
                    try:
                        out.append((r[0], float(r[1]) * 100.0))
                    except ValueError:
                        pass
    out.sort()
    return out


def resolve_cape(log):
    """CAPE 최신 값: ① multpl  ② 지난 실행의 weekly_summary  ③ 고정 폴백."""
    hit = cape_from_multpl()
    if hit:
        log(f"  CAPE   multpl {hit[0]} = {hit[1]}")
        return hit[0], hit[1], "multpl"
    if SUMMARY.exists():
        try:
            j = json.loads(SUMMARY.read_text())
            c = j.get("cape") or {}
            if c.get("value"):
                log(f"  CAPE   이전 값 유지 {c.get('month')} = {c.get('value')}")
                return c.get("month"), float(c["value"]), "carried"
        except Exception:                                        # noqa: BLE001
            pass
    log(f"  CAPE   폴백 {CAPE_FALLBACK[0]} = {CAPE_FALLBACK[1]}")
    return CAPE_FALLBACK[0], CAPE_FALLBACK[1], "fallback"


# ---------------------------------------------------------------- rows
ROW_SPECS = [
        dict(k="hy_oas", name="미 하이일드 스프레드 (HY OAS)", short="HY 스프레드",
         unit="bp",
         sub="bp · 투기등급 가산금리 (신용 경색 1차 지표)",
         scale=1, reverse=False, dec=0, word=("타이트", "확대"),
         fmt=lambda x: f"{x:,.0f}bp"),
    dict(k="baa10y", name="Baa−10Y 신용 스프레드", short="Baa−10Y",
         unit="bp",
         sub="bp · 회사채가 국채보다 얼마나 비싼가",
         scale=1, reverse=False, dec=0, word=("타이트", "확대"),
         fmt=lambda x: f"{x:,.0f}bp"),
    dict(k="baaaa", name="Baa−Aaa 신용 격차", short="Baa−Aaa",
         unit="bp",
         sub="bp · 우량/비우량 등급값 차이",
         scale=1, reverse=False, dec=0, word=("균질", "분화"),
         fmt=lambda x: f"{x:,.0f}bp"),
    dict(k="dgs10", name="미 10년 국채금리", short="10년 금리",
         unit="%",
         sub="% · 명목 장기금리",
         scale=1, reverse=True, dec=2, word=("고금리", "저금리"),
         fmt=lambda x: f"{x:.2f}%"),
    dict(k="dfii10", name="10년 실질금리 (TIPS)", short="실질금리",
         unit="%",
         sub="% · 물가연동, 2003년~",
         scale=1, reverse=True, dec=2, word=("긴축", "완화"),
         fmt=lambda x: f"{x:.2f}%"),
    dict(k="t10y2y", name="10Y−2Y 커브", short="10Y−2Y",
         unit="%p",
         sub="%p · 장단기 금리차",
         scale=1, reverse=False, dec=2, word=("역전", "가파름"),
         fmt=lambda x: f"{x:+.2f}%p".replace("-", "\u2212")),
    dict(k="vix", name="VIX (변동성지수)", short="VIX",
         unit="pt",
         sub="pt · 시장 공포 수준",
         scale=1, reverse=False, dec=1, word=("안도", "공포"),
         fmt=lambda x: f"{x:.1f}"),
    dict(k="spdd", name="S&P500 고점대비 낙폭", short="S&P 낙폭",
         unit="%",
         sub="% · 직전 5년 고점 기준",
         scale=-1, reverse=False, dec=1, word=("고점", "폭락"),
         fmt=lambda x: "0.0%" if abs(x) < 0.05 else
         (f"\u2212{abs(x):.1f}%" if x < 0 else f"{x:.1f}%")),
    dict(k="ixdd", name="나스닥 고점대비 낙폭", short="나스닥 낙폭",
         unit="%",
         sub="% · 직전 5년 고점 기준",
         scale=-1, reverse=False, dec=1, word=("고점", "폭락"),
         fmt=lambda x: "0.0%" if abs(x) < 0.05 else
         (f"\u2212{abs(x):.1f}%" if x < 0 else f"{x:.1f}%")),
    dict(k="debt", name="연방부채 / GDP", short="부채/GDP",
         unit="%",
         sub="% · 재정 완충 여력",
         scale=1, reverse=False, dec=0, word=("건전", "한계"),
         fmt=lambda x: f"{x:.0f}%"),
    dict(k="cape", name="CAPE (경기조정 PER)", short="CAPE",
         unit="배",
         sub="배 · Shiller, {cape} 최신",
         scale=1, reverse=True, dec=1, word=("고평가", "저평가"),
         fmt=lambda x: f"{x:.1f}\u00d7"),
    dict(k="eyreal", name="CAPE 이익수익률 − 실질금리", short="주식 vs 채권",
         unit="%p",
         sub="%p · 주식 vs 채권 매력",
         scale=1, reverse=False, dec=2, word=("주식비쌈", "주식쌈"),
         fmt=lambda x: f"{x:+.2f}%p".replace("-", "\u2212")),
]


def build(as_of: str, D: dict, SPX, IXIC, cape_hist, cape_now, log):
    # --- 파생 시계열
    aaa = dict(D["AAA"])
    baaa = [(d, (x - aaa[d]) * 100) for d, x in D["BAA"] if d in aaa]

    cape = [(k, x) for k, x in cape_hist if "2000-01" <= k <= as_of[:7]]
    cape = cape + [(cape_now[0], cape_now[1])]
    cape = [(k, x) for k, x in cape if k <= as_of[:7]]

    def month_mean(series, ym):
        xs = [x for d, x in series if d[:7] == ym]
        return statistics.mean(xs) if xs else None

    eyreal = []
    for k, x in cape:
        rr = month_mean(D["DFII10"], k)
        if rr is None and k >= "2003-01":
            continue
        if rr is None:
            continue
        eyreal.append((k, 100.0 / x - rr))

    S = {
        "hy_oas": [(d, x) for d, x in clamp_series(load_hy_full(), START, as_of)],
        "baa10y": [(d, x * 100) for d, x in clamp_series(D["BAA10Y"], START, as_of)],
        "baaaa":  [(d, x) for d, x in clamp_series(baaa, START, as_of)],
        "dgs10":  [(d, x) for d, x in clamp_series(D["DGS10"], START, as_of)],
        "dfii10": [(d, x) for d, x in clamp_series(D["DFII10"], "2003-01-01", as_of)],
        "t10y2y": [(d, x) for d, x in clamp_series(D["T10Y2Y"], START, as_of)],
        "vix":    [(d, x) for d, x in clamp_series(D["VIXCLS"], START, as_of)],
        "spdd":   [(d, x) for d, x in clamp_series(drawdown_series(SPX), START, as_of)],
        "ixdd":   [(d, x) for d, x in clamp_series(drawdown_series(IXIC), START, as_of)],
        "debt":   [(d, x) for d, x in clamp_series(D["GFDEGDQ188S"], START, as_of)],
        "cape":   [(k, x) for k, x in cape if "2000-01" <= k <= as_of[:7]],
        "eyreal": [(k, x) for k, x in eyreal if "2000-01" <= k <= as_of[:7]],
    }

    w_target = bdays_before(as_of, 5)
    m_target = bdays_before(as_of, 21)
    rows = []
    for spec in ROW_SPECS:
        k = spec["k"]
        s = S[k]
        if len(s) < 10:
            raise RuntimeError(f"시계열 부족: {k} ({len(s)}개)")
        dates = [d for d, _ in s]
        pv = [x * spec["scale"] for _, x in s]
        pvs = sorted(pv)
        n = len(pv)

        def pos(val, _pvs=pvs, _n=n, _sp=spec):
            if val is None:
                return None
            p = 100.0 * bisect.bisect_right(_pvs, val * _sp["scale"]) / _n
            return p if _sp["reverse"] else 100 - p

        def at(d, _s=s, _dates=dates):
            i = bisect.bisect_right(_dates, d) - 1
            return None if i < 0 else _s[i]

        last_dt, last_v = s[-1]
        rw, rm = at(w_target), at(m_target)

        def delta(ref):
            if ref is None:
                return dict(date=None, value=None, value_change=None,
                            position=None, position_change=None, new_data=False)
            return dict(
                date=ref[0], value=round(ref[1], 4),
                value_change=round(last_v - ref[1], 4),
                position=round(pos(ref[1]), 1),
                position_change=round(pos(last_v) - pos(ref[1]), 1),
                new_data=(ref[0] != last_dt),
            )

        p_now = pos(last_v)
        row = dict(spec)
        _fn_fmt = spec["fmt"]
        row.pop("fmt", None)
        row.update(
            _fmt=_fn_fmt,
            series=s, pv=pv, n=n,
            last_date=last_dt, last_value=round(last_v, 4),
            position=round(p_now, 1),
            position_text=f"{p_now:.0f}%",
            value_text=spec["fmt"](last_v),
            wow=delta(rw), mom=delta(rm),
            pmin=min(pv) / spec["scale"], pmax=max(pv) / spec["scale"],
            min_dt=min(s, key=lambda t: t[1] * spec["scale"])[0],
            max_dt=max(s, key=lambda t: t[1] * spec["scale"])[0],
            _pos=pos,
        )
        lo_dt = row["min_dt"]
        hi_dt = row["max_dt"]
        lo_v = min(s, key=lambda t: t[1] * spec["scale"])[1]
        hi_v = max(s, key=lambda t: t[1] * spec["scale"])[1]
        row["left_value"], row["left_date"] = (lo_v, lo_dt) if spec["reverse"] else (hi_v, hi_dt)
        row["right_value"], row["right_date"] = (hi_v, hi_dt) if spec["reverse"] else (lo_v, lo_dt)
        row["left_text"] = spec["fmt"](row["left_value"])
        row["right_text"] = spec["fmt"](row["right_value"])
        rows.append(row)
    return rows, S


# ---------------------------------------------------------------- triggers
def last_obs(series, as_of):
    i = bisect.bisect_right([d for d, _ in series], as_of) - 1
    return series[i] if i >= 0 else (None, None)


def build_triggers(D, as_of, log):
    out = {}

    def add(key, label, series, unit, warn_below=None, alert_below=None,
            warn_above=None, alert_above=None, fmt=lambda x: f"{x:.2f}"):
        d, v = last_obs(series, as_of)
        status = "normal"
        note = ""
        if v is not None:
            if alert_below is not None and v <= alert_below:
                status, note = "overheat", f"{fmt(alert_below)} 이하 (타이트)"
            elif alert_above is not None and v >= alert_above:
                status, note = "stress", f"{fmt(alert_above)} 이상"
            elif warn_below is not None and v <= warn_below:
                status, note = "watch", f"{fmt(warn_below)} 이하"
            elif warn_above is not None and v >= warn_above:
                status, note = "watch", f"{fmt(warn_above)} 이상"
        out[key] = dict(label=label, date=d, value=None if v is None else round(v, 3),
                        value_text=None if v is None else fmt(v),
                        status=status, note=note,
                        thresholds=dict(warn_below=warn_below, alert_below=alert_below,
                                        warn_above=warn_above, alert_above=alert_above))

    add("hy_oas", "HY OAS (하이일드 스프레드)", D["BAMLH0A0HYM2"], "%",
        alert_below=3.20, alert_above=4.50, fmt=lambda x: f"{x * 100:,.0f}bp")
    add("ig_oas", "IG OAS (투자등급 스프레드)", D["BAMLC0A0CM"], "%",
        alert_below=0.90, alert_above=1.30, fmt=lambda x: f"{x * 100:,.0f}bp")
    add("ccc_oas", "CCC OAS (정크 최하위)", D["BAMLH0A3HYC"], "%",
        warn_above=12.0, alert_above=16.0, fmt=lambda x: f"{x:.2f}%")
    add("baa10y", "Baa−10Y 스프레드", D["BAA10Y"], "%",
        warn_above=1.50, alert_above=1.80, fmt=lambda x: f"{x * 100:,.0f}bp")

    # 10Y-2Y: 0 재역전 여부
    d, v = last_obs(D["T10Y2Y"], as_of)
    vals = [x for dd, x in D["T10Y2Y"] if dd <= as_of][-40:]
    cross = None
    for i in range(1, len(vals)):
        if vals[i - 1] > 0 >= vals[i]:
            cross = i
    status, note = "normal", "정상(플러스)"
    if v is not None and v < 0:
        status = "inverted"
        note = "역전 상태"
        if cross is not None and len(vals) - cross <= 20:
            status, note = "re_inverted", "재역전(최근 20영업일 내 +→− 전환)"
    out["t10y2y"] = dict(label="10Y−2Y 커브 0 재역전", date=d,
                         value=None if v is None else round(v, 3),
                         value_text=None if v is None else f"{v:+.2f}%p",
                         status=status, note=note,
                         thresholds=dict(zero="0.00%p"))

    hits = [k for k, t in out.items() if t["status"] in ("overheat", "stress", "inverted", "re_inverted")]
    out["_hits"] = hits
    out["_count"] = len(hits)
    out["_total"] = 5
    log(f"  트리거 {len(hits)}/5 발동: {', '.join(hits) if hits else '없음'}")
    return out


# ---------------------------------------------------------------- chart
def build_interpretation(rows, triggers):
    """차트·JSON에 들어갈 현재 국면 해석 4줄을 데이터에서 매번 생성한다."""
    over = sorted(rows, key=lambda r: -r["position"])
    crisis = sorted(rows, key=lambda r: r["position"])
    n_over = sum(1 for r in rows if r["position"] >= 80)
    n_crisis = sum(1 for r in rows if r["position"] <= 20)
    n_mid = len(rows) - n_over - n_crisis
    hits = triggers["_count"]
    T = triggers

    l1 = (f"과열 20% 안 {n_over}개 · 중간 {n_mid}개 · 위기 20% 안 {n_crisis}개 — 가장 과열 쪽은 "
          f"{over[0]['short']} {over[0]['value_text']}({over[0]['position']:.0f}%)·{over[1]['short']}({over[1]['position']:.0f}%), "
          f"가장 위기 쪽은 {crisis[0]['short']} {crisis[0]['value_text']}({crisis[0]['position']:.0f}%)·{crisis[1]['short']}({crisis[1]['position']:.0f}%).")

    def _mv(r, kind):
        d = r[kind]
        s = "+" if d["position_change"] >= 0 else "\u2212"
        return f"{r['short']} {s}{abs(d['position_change']):.1f}%p→{r['position']:.0f}%"

    wrows = sorted([r for r in rows if r["wow"]["new_data"]],
                   key=lambda r: -abs(r["wow"]["position_change"]))[:2]
    mrows = sorted([r for r in rows if r["mom"]["new_data"]],
                   key=lambda r: -abs(r["mom"]["position_change"]))[:1]
    l2 = ("(주간) " + (" · ".join(_mv(r, "wow") for r in wrows) if wrows else "변동 없음") +
          ("   /   (월간) " + " · ".join(_mv(r, "mom") for r in mrows) if mrows else ""))

    inv = T["t10y2y"]["status"] in ("inverted", "re_inverted")
    l3 = (f"트리거 {hits}/{T['_total']} — HY {T['hy_oas']['value_text']}(기준 320↓·450↑) · "
          f"IG {T['ig_oas']['value_text']}(90↓·130↑) · CCC {T['ccc_oas']['value_text']}(16↑) · "
          f"Baa−10Y {T['baa10y']['value_text']}(180↑) · 10Y−2Y {T['t10y2y']['value_text']}"
          f"({'역전' if inv else '역전 아님'})")

    sp_chg = [r["wow"]["position_change"] for r in rows
              if r["k"] in ("baa10y", "baaaa") and r["wow"]["new_data"]]
    widening = any(c < -0.5 for c in sp_chg)
    risk_rows = [r for r in rows if r["k"] in ("vix", "spdd", "ixdd") and r["wow"]["new_data"]]
    easing = sum(1 for r in risk_rows if r["wow"]["position_change"] > 1) >= 2
    stress = sum(1 for r in risk_rows if r["wow"]["position_change"] < -2) >= 2
    if hits >= 3:
        l4 = (f"트리거 {hits}건 발동 — 침체 전이 신호가 다수 켜진 상태. 신용 하위 등급(CCC)과 하이일드 스프레드, "
              "위험 자산 익스포저를 우선 점검할 국면.")
    elif hits >= 1:
        nm_hit = ", ".join(T[k]["label"].split(" (")[0] for k in T["_hits"])
        l4 = (f"트리거 {hits}건({nm_hit}) 발동 — 위험 선호가 꺾이는 초입. 스프레드 확대 추세와 커브 재역전을 주간으로 "
              "확인할 자리이고, 아직은 침체 확정이 아니다.")
    elif widening:
        l4 = ("신용 스프레드가 벌어지기 시작했다. 가격·변동성 조정이 신용 경계로 번지는지가 다음 분기점 — "
              "HY 450bp·IG 130bp·CCC 16%를 주간으로 추적.")
    elif stress:
        srt = sorted(risk_rows, key=lambda r: r["wow"]["position_change"])
        nm = "·".join(f"{r['short']} {r['value_text']}" for r in srt[:2])
        l4 = (f"주가·변동성이 먼저 위기 쪽으로 밀렸다({nm}). 신용 스프레드는 HY {T['hy_oas']['value_text']}로 "
              "아직 450bp 트리거 아래 — 주식 조정이 크레딧 경계로 번지는지가 다음 분기점.")
    elif easing:
        l4 = ("조정 종료 쪽 신호(변동성·낙폭 진정)는 나왔고, 침체 전이 신호(스프레드 확대·커브 역전)는 아직 없다. "
              "‘과열 조정’에 가까운 자리 — 신용 스프레드가 벌어지는지가 다음 분기점.")
    else:
        l4 = ("신용·변동성 모두 큰 움직임 없이 과열 쪽에 머무는 자리. 트리거가 켜지는지, "
              "신용 스프레드가 벌어지는지를 주간으로 확인.")

    return {"verdict": l1, "moves": l2, "triggers": l3, "implication": l4}


def draw_chart(rows, as_of, triggers, cape_now, cape_src, generated, out_path, interp,
               warn_n=0, stale_days=0):
    FP_CANDIDATES = [
        "/usr/share/fonts/pickle-hwp/NotoSansCJKkr-Regular.ttf",
        "/usr/share/fonts/pickle-hwp/NotoSansCJKkr-Regular.otf",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    ]
    FP = next((p for p in FP_CANDIDATES if os.path.exists(p)), None)
    if FP is None:
        raise RuntimeError("한글 폰트를 찾을 수 없습니다: " + ", ".join(FP_CANDIDATES))
    fm.fontManager.addfont(FP)
    plt.rcParams["font.family"] = fm.FontProperties(fname=FP).get_name()
    plt.rcParams["axes.unicode_minus"] = False

    # 폭을 좁히고 세로를 늘려 모바일 가독성 최적화
    W, H, DPI = 10.8, 18.6, 200
    fig = plt.figure(figsize=(W, H), dpi=DPI, facecolor="white")

    INK, GRAY, MID, FAINT = "#141414", "#5F6672", "#9AA0A6", "#C8CCD2"
    BAR = "#C5C9CF"
    Z_RED, Z_MID, Z_BLUE = "#F8E5DE", "#F5F5F1", "#DFE8F4"
    RULE = "#DCDDD8"
    AMBER, BLUE = "#B45309", "#1D4ED8"

    X_LAB, X_B0, X_B1, X_R = 0.032, 0.335, 0.770, 0.968
    Y_TOP, RH, BAND_H = 0.750, 0.0540, 0.0235
    T_AUG, T_MOM, T_WOW, T_NOW = 16.0, 11.0, 6.0, 0.0   # pt, 궤적 레인(막대 중심 기준)

    def ypt(p):
        return p / (72 * H)

    def tx(x, y, s, size=9, color=INK, ha="left", va="center", weight="normal", **kw):
        t = fig.text(x, y, s, fontsize=size, color=color, ha=ha, va=va,
                     transform=fig.transFigure, **kw)
        if weight == "bold":
            t.set_path_effects([pe.withStroke(linewidth=size * 0.045, foreground=color)])
        return t

    def xp(p):
        return X_B0 + p / 100 * (X_B1 - X_B0)

    n_rows = len(rows)

    # ---- 1. Header
    tx(X_LAB, 0.9800, "시장 온도계 — 역사적 범위 안의 현재 위치", 22, INK, weight="bold")
    tx(X_LAB, 0.9635,
       f"2000년 닷컴 버블 · 2008년 금융위기 · 2020년 코로나 · 2022년 긴축 대비 {kdate(as_of)}의 위치",
       11.2, GRAY)
    tx(X_R, 0.9800, f"데이터 기준  {as_of}", 10, GRAY, ha="right")
    tx(X_R, 0.9635, f"생성 {generated}  |  FRED · Yahoo Finance · Shiller",
       8.8, MID, ha="right")
    fig.add_artist(Line2D([X_LAB, X_R], [0.9525, 0.9525], color=INK, lw=1.8,
                          transform=fig.transFigure))

    # ---- 2. 현재 국면 해석 박스 (상단 배치)
    l1, l2, l3, l4 = (interp["verdict"], interp["moves"],
                      interp["triggers"], interp["implication"])
    lines = [("판정", l1), ("주간·월간", l2), ("트리거", l3), ("시사점", l4)]

    BX0, BY0, BH = X_LAB, 0.8640, 0.0780
    fig.add_artist(Rectangle((BX0, BY0), X_R - BX0, BH, facecolor="#F5F6F1",
                             edgecolor="none", transform=fig.transFigure, zorder=0.3))
    fig.add_artist(Rectangle((BX0, BY0), 0.0040, BH, facecolor=AMBER,
                             edgecolor="none", transform=fig.transFigure, zorder=0.4))
    tx(BX0 + 0.014, BY0 + BH - 0.0125, "현재 국면 해석", 12.0, INK, weight="bold")
    if warn_n:
        tx(X_R - 0.012, BY0 + BH - 0.0125, f"일부 지표 갱신 실패 {warn_n}건 — 기존 파일 사용",
           8.8, "#A33A2A", ha="right")
    elif stale_days > 7:
        tx(X_R - 0.012, BY0 + BH - 0.0125, f"데이터 {stale_days}일 지연", 8.8, "#A33A2A", ha="right")
    else:
        tx(X_R - 0.012, BY0 + BH - 0.0125, f"자동 생성 · {as_of} 데이터", 8.8, MID, ha="right")

    fig.canvas.draw()
    rend = fig.canvas.get_renderer()
    fw = fig.get_size_inches()[0] * DPI

    LX, TX0 = BX0 + 0.014, BX0 + 0.068
    for i, (tag, txt) in enumerate(lines):
        yy = BY0 + BH - 0.0285 - i * 0.0135
        tagt = tx(LX, yy, tag, 9.8, INK, weight="bold")
        x_txt = max(TX0, tagt.get_window_extent(rend).x1 / fw + 0.008)
        t = tx(x_txt, yy, txt, 9.6, "#222222")
        for _ in range(12):                     # 넘치면 글자를 줄인다
            bb = t.get_window_extent(rend)
            if (bb.x1 - bb.x0) / fw <= (X_R - 0.012 - x_txt):
                break
            t.set_fontsize(t.get_fontsize() - 0.2)

    # ---- 3. Legend
    ly = 0.8400
    fig.add_artist(Line2D([X_LAB, X_LAB + 0.026], [ly, ly], color=BAR, lw=9.5,
                          solid_capstyle="round", transform=fig.transFigure))
    tx(X_LAB + 0.032, ly, f"2000~{as_of[:4]} 실측 범위", 9.6, GRAY)

    # trail legend: 8월정점 → 1개월전 → 1주전 → 현재
    tx0 = 0.215
    fig.add_artist(FancyArrowPatch((tx0, ly), (tx0 + 0.036, ly), arrowstyle="-|>",
                                   mutation_scale=7, lw=0.9, color="#7A828E",
                                   transform=fig.transFigure, shrinkA=3, shrinkB=5, zorder=3))
    for xx, ms, fc, ec, mew, mk in [(tx0, 7.2, "#E11D48", "white", 0.7, "*"),
                                    (tx0 + 0.012, 5.0, "#C3C7CE", "#8A9099", 0.8, "o"),
                                    (tx0 + 0.024, 5.8, "#DCE7F7", BLUE, 1.0, "o"),
                                    (tx0 + 0.036, 10.0, "#111111", "white", 1.2, "o")]:
        fig.add_artist(Line2D([xx], [ly], marker=mk, ms=ms, mfc=fc, mec=ec, mew=mew,
                              ls="none", transform=fig.transFigure, zorder=4))
    tx(tx0 + 0.044, ly, "8월정점(★) → 1M(○) → 1W(○) → 현재(●)", 9.0, INK)

    PHASES = [("00닷컴", 0, "#1D4ED8", "o"), ("02바닥", 1, "#7C2D12", "s"),
              ("07신용", 2, "#4D7C0F", "h"), ("08위기", 3, "#6D28D9", "^"),
              ("19고점", 4, "#B45309", "v"), ("20코로나", 5, "#C81E1E", "D"),
              ("22긴축", 6, "#0F766E", "X")]
    px = 0.548
    for name, _i, col, mk in PHASES:
        fig.add_artist(Line2D([px], [ly], marker=mk, ms=5.5, mfc="white", mec=col, mew=1.2,
                              ls="none", transform=fig.transFigure))
        tx(px + 0.008, ly, name, 8.1, col)
        px += 0.008 + len(name) * 0.0101 + 0.009

    # ---- 4. Zone labels + column header (왼쪽=위기, 오른쪽=과열)
    for x, lab, col in [(xp(10), "위기 · 침체 구간", BLUE),
                        (xp(50), "정상 구간", GRAY),
                        (xp(90), "과열 · 버블 구간", AMBER)]:
        tx(x, 0.8160, lab, 10.5, col, ha="center", weight="bold")
    tx(X_LAB, 0.7985, "지표", 10.0, GRAY, weight="bold")
    tx((X_B0 + X_B1) / 2, 0.7985,
       "←  (위험을 높게 봄) 위기 · 공포          과열 · 낙관 (위험을 낮게 봄)  →",
       9.4, GRAY, ha="center")
    tx(X_R, 0.7985, "현재값 · 위치 · 변화", 10.0, GRAY, ha="right", weight="bold")
    fig.add_artist(Line2D([X_LAB, X_R], [0.7875, 0.7875], color=MID, lw=0.8,
                          transform=fig.transFigure))

    # 중앙값(백분위 50) 기준선
    fig.add_artist(Line2D([xp(50)] * 2,
                          [Y_TOP - (n_rows - 1) * RH - 0.020, Y_TOP + 0.014],
                          color="#DFE0DA", lw=1.0, ls=(0, (2, 2)),
                          transform=fig.transFigure, zorder=0.6))

    labels_to_place = []   # (y, artist, priority)

    for i, r in enumerate(rows):
        y = Y_TOP - i * RH

        # 좌측: 위기(파랑), 중간: 정상, 우측: 과열(주황)
        for x0f, x1f, col in [(0.0, 0.20, Z_BLUE), (0.20, 0.80, Z_MID), (0.80, 1.0, Z_RED)]:
            fig.add_artist(Rectangle((xp(x0f * 100), y - BAND_H / 2),
                                     xp(x1f * 100) - xp(x0f * 100), BAND_H,
                                     facecolor=col, edgecolor="none",
                                     transform=fig.transFigure, zorder=0.5, alpha=0.85))
        fig.add_artist(Line2D([X_LAB, X_R], [y + RH / 2, y + RH / 2], color=RULE, lw=0.7,
                              transform=fig.transFigure, zorder=0.4))

        tx(X_LAB, y + ypt(10.0), r["name"], 12.2, INK, weight="bold")
        tx(X_LAB, y - ypt(10.0), r["sub"].format(cape=r["sub_cape"]), 9.0, MID)

        # 기준 막대
        fig.add_artist(Line2D([X_B0, X_B1], [y, y], color=BAR, lw=10.0,
                              solid_capstyle="round", transform=fig.transFigure, zorder=2))
        ld = end_date(r["left_date"], r["k"])
        rd = end_date(r["right_date"], r["k"])
        # 왼쪽 = 위기 극단(word[1]), 오른쪽 = 과열 극단(word[0])
        tx(X_B0, y - ypt(30.0), f'{r["left_text"]} · {ld}  {r["word"][1]}', 8.2, MID, ha="left")
        tx(X_B1, y - ypt(30.0), f'{r["word"][0]}  {r["right_text"]} · {rd}', 8.2, MID, ha="right")

        # 국면 마커 (막대 위) + 라벨 (막대 아래)
        for name, di, col, mk in PHASES:
            p = r["phase_pos"][di]
            if p is None:
                continue
            xx = xp(p)
            fig.add_artist(Line2D([xx], [y], marker=mk, ms=5.2, mfc="white", mec=col,
                                  mew=1.2, ls="none", transform=fig.transFigure, zorder=6,
                                  clip_on=False))
            if abs(p - r["position"]) > 3.0:      # 현재 점에 가려지는 국면은 라벨 생략
                labels_to_place.append((y, tx(xx, y - ypt(11.0), name, 7.8, col, ha="center")))

        # 8월 정점(★) → 1개월 전(○) → 1주 전(○) → 현재(●) 궤적
        p_aug, p_mom, p_wow, p_now = r["trail"]
        pts = [(p, off) for p, off in ((p_aug, T_AUG), (p_mom, T_MOM), (p_wow, T_WOW), (p_now, T_NOW))
               if p is not None]
        if len(pts) >= 2:
            fig.add_artist(Line2D([xp(p) for p, _o in pts], [y + ypt(o) for _p, o in pts],
                                  color="#7A828E", lw=1.2, ls="-", solid_capstyle="round",
                                  transform=fig.transFigure, zorder=7, clip_on=False))
        if p_aug is not None:
            fig.add_artist(Line2D([xp(p_aug)], [y + ypt(T_AUG)], marker="*", ms=8.5,
                                  mfc="#E11D48", mec="white", mew=0.8, ls="none",
                                  transform=fig.transFigure, zorder=8))
            # 별 바로 위 미니 수치 라벨
            tx(xp(p_aug), y + ypt(T_AUG + 5.5), r.get("aug_text", ""), 7.5, "#BE123C",
               ha="center", weight="bold")
        if p_mom is not None:
            fig.add_artist(Line2D([xp(p_mom)], [y + ypt(T_MOM)], marker="o", ms=5.2,
                                  mfc="#C9CDD4", mec="#7F858F", mew=0.9, ls="none",
                                  transform=fig.transFigure, zorder=8))
        if p_wow is not None:
            fig.add_artist(Line2D([xp(p_wow)], [y + ypt(T_WOW)], marker="o", ms=5.8,
                                  mfc="#DCE7F7", mec=BLUE, mew=1.1, ls="none",
                                  transform=fig.transFigure, zorder=8))
        fig.add_artist(Line2D([xp(p_now)], [y], marker="o", ms=11.2, mfc="#111111",
                              mec="white", mew=1.5, ls="none", transform=fig.transFigure,
                              zorder=9))

        # 우측 컬럼
        tx(X_R, y + ypt(10.5), r["value_text"], 15.5, INK, ha="right", weight="bold")
        pcol = BLUE if r["position"] <= 20 else (AMBER if r["position"] >= 80 else GRAY)
        tx(X_R, y - ypt(2.0), f'위치 {r["position"]:.0f}%', 9.8, pcol, ha="right", weight="bold")
        tx(X_R, y - ypt(13.5), r["delta_text"], 8.4, GRAY, ha="right")
        tx(X_R, y - ypt(22.5), f"★ 8월 정점 {r.get('aug_text', '—')}", 8.2, "#BE123C", ha="right")

    # ---- 라벨 충돌 정리 (아래쪽 2레인)
    fig.canvas.draw()
    rend = fig.canvas.get_renderer()
    fw = fig.get_size_inches()[0] * DPI
    LANES = [-11.0, -19.0]
    y_of = {}
    for yy, t in labels_to_place:
        y_of.setdefault(yy, []).append(t)
    for yy, items in y_of.items():
        occ = {i: [] for i in range(len(LANES))}
        items.sort(key=lambda t: t.get_position()[0])
        for t in items:
            bb = t.get_window_extent(rend)
            x0, x1 = bb.x0 / fw, bb.x1 / fw
            if x1 > X_B1 + 0.002:
                dx = x1 - X_B1 - 0.002
                t.set_x(t.get_position()[0] - dx)
                x0, x1 = x0 - dx, x1 - dx
            elif x0 < X_B0 - 0.002:
                dx = X_B0 - 0.002 - x0
                t.set_x(t.get_position()[0] + dx)
                x0, x1 = x0 + dx, x1 + dx
            placed = False
            for i, off in enumerate(LANES):
                if all(x1 < a - 0.004 or x0 > b + 0.004 for a, b in occ[i]):
                    occ[i].append((x0, x1))
                    t.set_y(yy + ypt(off))
                    placed = True
                    break
            if not placed:
                t.set_visible(False)

    # ---- 각주 (하단)
    tx(X_LAB, 0.1060, "읽는 법", 9.4, INK, weight="bold")
    tx(X_LAB + 0.052, 0.1060,
       f"막대 = 2000-01~{as_of} 실측 범위 · ● = 현재 위치. 막대 위 궤적은 8월 정점(붉은 ★) → 1개월 전(회색 ○) → 1주 전(파란 ○) → 현재(●)의 이동.",
       9.0, GRAY)
    tx(X_LAB + 0.052, 0.0900,
       "행마다 방향을 통일했다: 왼쪽 = 위기·침체(위험을 높게 봄), 오른쪽 = 과열·버블(위험을 낮게 봄). 옅은 존 = 범위의 좌우 20% 구간.",
       9.0, GRAY)
    tx(X_LAB + 0.052, 0.0740,
       f"주간 = 5영업일 전, 월간 = 21영업일 전 대비 위치 변화(%p). 하락폭은 직전 5년 고점 대비, 부채/GDP는 분기, "
       f"10년 실질금리는 2003-01 이후. CAPE는 Shiller 월별 값({cape_now[0]}, "
       f"{'갱신' if cape_src == 'multpl' else '이전 값 유지'}).", 9.0, GRAY)
    fig.add_artist(Line2D([X_LAB, X_R], [0.0580, 0.0580], color=RULE, lw=0.8,
                          transform=fig.transFigure))
    tx(X_LAB, 0.0420, f"시장 온도계 레인지 바 · {generated} 생성 · 데이터: FRED, Yahoo Finance, "
                      f"Robert Shiller(Shiller CAPE), multpl", 8.4, MID)
    tx(X_R, 0.0420, "투자 권유가 아닌 정보 정리", 8.4, MID, ha="right")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=DPI, facecolor="white")
    plt.close(fig)
    return out_path


# ---------------------------------------------------------------- main
def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--offline", action="store_true", help="다운로드 없이 기존 CSV 사용")
    ap.add_argument("--no-chart", action="store_true")
    ap.add_argument("--out", default=str(CHART_OUT))
    args = ap.parse_args(argv)

    logs = []

    def log(msg):
        print(msg, flush=True)
        logs.append(msg)

    t0 = time.time()
    log("▶ 주간 시장 온도계")
    log("· 데이터 갱신")
    status = refresh_data(args.offline, log)

    # ---- load
    D = {sid: load_fred(MKT / f"{sid}.csv") for sid in FRED_IDS}
    SPX = load_yahoo(MKT / "GSPC_daily.csv")
    IXIC = load_yahoo(MKT / "IXIC_daily.csv")
    for name, s in list(D.items()) + [("GSPC", SPX), ("IXIC", IXIC)]:
        if not s:
            raise RuntimeError(f"{name} 데이터 없음 (market/{name}.csv)")

    # ---- as-of
    core = ["VIXCLS", "DGS10", "T10Y2Y", "DFII10", "BAA10Y"]
    cand = [D[k][-1][0] for k in core] + [SPX[-1][0], IXIC[-1][0]]
    as_of = max(cand)
    as_of_age = _days_old(as_of)
    log(f"· 기준일 {as_of} (지표별 최신: " +
        ", ".join(f"{k} {D[k][-1][0]}" for k in core) + f", GSPC {SPX[-1][0]})")

    # ---- CAPE
    cape_month, cape_val, cape_src = resolve_cape(log)
    cape_hist = []
    shiller = MKT / "shiller.xls"
    if not shiller.exists():
        try:
            raw, _ = _with_retry("http://www.econ.yale.edu/~shiller/data/ie_data.xls",
                                 lambda b: (len(b) > 200_000, len(b)), timeout=60)
            _write_atomic(shiller, raw)
            log("  Shiller ie_data.xls 내려받음")
        except Exception as e:                                   # noqa: BLE001
            log(f"  Shiller 데이터 없음: {e}")
    if shiller.exists():
        sh = xlrd.open_workbook(str(shiller)).sheet_by_index(1)
        for r_ in range(8, sh.nrows):
            dv = sh.cell_value(r_, 0)
            try:
                dv = float(dv)
            except (TypeError, ValueError):
                break
            y = int(dv)
            mo = round((dv - y) * 100 + 1e-6)
            val = sh.cell_value(r_, 12)
            if isinstance(val, (int, float)) and val > 0:
                cape_hist.append((f"{y:04d}-{mo:02d}", float(val)))
    cape_hist = [(k, v) for k, v in cape_hist if v > 0]

    # ---- build
    log("· 지표 계산")
    rows, S = build(as_of, D, SPX, IXIC, cape_hist, (cape_month, cape_val), log)
    for r in rows:
        r["sub_cape"] = cape_month
    # 국면별 위치(차트용)
    dates_idx = {"00닷컴": "2000-03-31", "02바닥": "2002-10-09", "07신용": "2007-06-29",
                 "08위기": "2008-12-15", "19고점": "2019-12-31", "20코로나": "2020-03-23",
                 "22긴축": "2022-10-12"}
    for r in rows:
        s_ser = r["series"]
        r["phase_pos"] = []
        for _nm in ["00닷컴", "02바닥", "07신용", "08위기", "19고점", "20코로나", "22긴축"]:
            d = dates_idx[_nm]
            i = bisect.bisect_right([x[0] for x in s_ser], d) - 1
            r["phase_pos"].append(None if i < 0 else r["_pos"](s_ser[i][1]))

        # 2026년 8월 정점 위치 및 값
        target_aug = "2026-08" if r["k"] in ("cape", "eyreal") else ("2026-07-01" if r["k"] == "debt" else "2026-08-28")
        i_aug = bisect.bisect_right([x[0] for x in s_ser], target_aug) - 1
        if i_aug >= 0:                      # 8월 값이 없으면(자료 공백) 정점 표기를 생략
            def _as_date(s):
                s = str(s)
                return s + "-01" if len(s) == 7 else (s + "-01-01" if len(s) == 4 else s[:10])
            if (dt.date.fromisoformat(_as_date(target_aug))
                    - dt.date.fromisoformat(_as_date(s_ser[i_aug][0]))).days > 100:
                i_aug = -1
        p_aug = None if i_aug < 0 else r["_pos"](s_ser[i_aug][1])
        v_aug = None if i_aug < 0 else s_ser[i_aug][1]
        r["aug_value"] = v_aug
        r["aug_text"] = r["_fmt"](v_aug) if v_aug is not None else "—"

        def dtext(d):
            pc = d["position_change"]
            if pc is None or not d["new_data"]:
                return "—"
            sign = "+" if pc >= 0 else "\u2212"
            return f"{sign}{abs(pc):.1f}%p"

        r["delta_text"] = f"주간 {dtext(r['wow'])} · 월간 {dtext(r['mom'])}"
        def _tr(d):                     # 현재와 사실상 같은 위치면 이동 표시를 그리지 않는다
            p = d.get("position")
            return p if (d.get("new_data") and p is not None
                         and abs(p - r["position"]) > 0.8) else None
        r["trail"] = (p_aug, _tr(r["mom"]), _tr(r["wow"]), r["position"])

    trig = build_triggers(D, as_of, log)

    # ---- 경고
    warn_list = []
    fetch_fails = 0
    for sid, st in status.items():
        if st.get("note") == "offline" or st.get("updated"):
            continue
        if not st.get("stale"):      # 갱신은 실패했지만 기존 파일이 최신이면 조용히 넘어간다
            continue
        fetch_fails += 1
        warn_list.append(f"{sid} 갱신 실패: {st.get('error') or st.get('note')}")
    if cape_src != "multpl":
        warn_list.append(f"CAPE 갱신 실패 — {cape_month} 값 유지")
    if as_of_age > 7:
        warn_list.append(f"기준일 {as_of} — 오늘보다 {as_of_age}일 지연")
    for w in warn_list:
        log(f"  ⚠ {w}")

    interp = build_interpretation(rows, trig)

    # ---- chart
    generated = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    out = None
    if not args.no_chart:
        out = draw_chart(rows, as_of, trig, (cape_month, cape_val), cape_src, generated,
                         Path(args.out), interp, warn_n=fetch_fails, stale_days=as_of_age)
        log(f"· 차트 저장 {out}")

    # ---- json
    payload = {
        "as_of": as_of,
        "generated_at": dt.datetime.now().isoformat(timespec="seconds"),
        "window": {"start": START, "end": as_of,
                   "position_scale": "0=위기(막대 왼쪽), 100=과열(막대 오른쪽)"},
        "cape": {"month": cape_month, "value": cape_val, "source": cape_src},
        "data_status": status,
        "indicators": [],
        "triggers": {k: v for k, v in trig.items() if not k.startswith("_")},
        "trigger_summary": {"hits": trig["_count"], "total": trig["_total"],
                            "hit_keys": trig["_hits"]},
        "warnings": warn_list,
        "interpretation": interp,
    }
    for r in rows:
        payload["indicators"].append({
            "key": r["k"], "name": r["name"], "unit": r["unit"],
            "last_date": r["last_date"], "last_value": r["last_value"],
            "value_text": r["value_text"],
            "position_pct": r["position"], "position_text": r["position_text"],
            "zone": ("crisis" if r["position"] <= 20 else
                     "overheat" if r["position"] >= 80 else "normal"),
            "bar": {"left": r["left_text"], "left_date": r["left_date"],
                    "right": r["right_text"], "right_date": r["right_date"],
                    "n_obs": r["n"],
                    "series_start": r["series"][0][0], "series_end": r["series"][-1][0]},
            "wow": r["wow"], "mom": r["mom"],
        })
    SUMMARY.write_text(json.dumps(payload, ensure_ascii=False, indent=2))

    # ---- stdout 표
    print("\n| 지표 | 최신일 | 값 | 위치 | 주간 | 월간 |")
    print("|---|---|---|---|---|---|")
    for r in rows:
        w, m = r["wow"], r["mom"]
        pc = lambda d: (f'{d["position_change"]:+.1f}' if d["position_change"] is not None
                        and d["new_data"] else "—")
        print(f'| {r["name"]} | {r["last_date"]} | {r["value_text"]} | {r["position"]:.0f}% | '
              f'{pc(w)} | {pc(m)} |')
    log(f"· 완료 {time.time() - t0:.1f}s · JSON {SUMMARY}")
    return 0


PHASES_ORDER = [("00닷컴", 0), ("02바닥", 1), ("07신용", 2), ("08위기", 3),
                ("19고점", 4), ("20코로나", 5), ("22긴축", 6)]


if __name__ == "__main__":
    sys.exit(main())
