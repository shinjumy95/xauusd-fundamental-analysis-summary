#!/usr/bin/env python3
"""
Auto-fill XAUUSD_Fundamental_to_Technical_Guide.xlsx with live market & economic data.

What it fills (yellow input cells):
  * Correlation Check  - Up / Down / Flat for USDX, AUD/USD, NZD/USD, USD/CHF, USD/CAD,
                         EUR/USD, US 10Y yield, EUR/JPY
  * Bias Scorecard     - every score except Correlated pairs (a formula)
  * News Playbook      - CONSENSUS forecasts and release times for this week's US releases (Forex Factory),
                         and ACTUAL figures (FRED) once each release is out and FRED has the new figure
  * Conflict Resolver  - long-term factor scores, price tie-breaker, COT label, and the
                         short-term event scores (from the News Playbook surprises)
  * Data Log           - new sheet listing every value written, the numbers behind it and the source

Left for you: the trade checklist.

Data sources (free, no API key):
  * FRED (St. Louis Fed)  - yields, real yields, Fed funds, CPI, PCE, jobs, GDP, retail sales, UMich, trade
  * Yahoo Finance         - DXY, gold futures, FX pairs, VIX  (via the yfinance package)
                            If Yahoo is blocked: FRED for FX, dollar index and VIX; Stooq for gold
  * CFTC                  - Commitments of Traders, gold managed-money positions
  * Forex Factory         - this week's calendar feed (consensus forecasts, release times)
  * Federal Reserve       - speeches feed (Fed speech tone, hawkish vs dovish phrases)
  * Caldara-Iacoviello    - daily Geopolitical Risk (GPR) index, matteoiacoviello.com
  * FRED / US Treasury    - TIC foreign net purchases of US Treasuries (capital flows)

Install once:
    pip install pandas requests yfinance openpyxl xlrd

Run (workbook in the same folder):
    python update_xauusd_workbook.py
    python update_xauusd_workbook.py --dry-run            # show what would change, save nothing
    python update_xauusd_workbook.py --file "C:/path/XAUUSD_Fundamental_to_Technical_Guide.xlsx"
    python update_xauusd_workbook.py --no-actuals         # don't touch News Playbook actuals
    python update_xauusd_workbook.py --no-calendar        # skip Forex Factory (consensus stays as typed)

A timestamped backup of the workbook is saved before every update.
Close the workbook in Excel before running. Open it afterwards: Excel recalculates all formulas.
"""
from __future__ import annotations

import argparse
import datetime as dt
import io
import shutil
import sys
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill

# --------------------------------------------------------------------------------------
# Settings you can tune
# --------------------------------------------------------------------------------------
CFG = {
    "sma_days": 50,            # daily trend rule: price vs 50-day average ...
    "slope_lookback": 10,      # ... and the average higher/lower than 10 bars ago
    "weekly_sma": 50,          # weekly DXY trend: price vs 50-week average
    "weekly_slope_lookback": 4,
    "yield_move_short": 0.15,  # 10Y move over 4 weeks that counts (percentage points)
    "yield_move_long": 0.25,   # 10Y / real-yield move over ~3 months that counts
    "fed_spread": 0.25,        # 2Y yield vs Fed funds gap that signals cuts/hikes priced in
    "cot_years": 3,            # COT look-back for "extreme" positioning
    "cot_extreme": 0.90,       # top 10% = extreme net long, bottom 10% = extreme net short
    "vix_jump": 0.10,          # VIX change over 5 days that counts as a risk-off / risk-on move
    "breakout_weeks": 20,      # gold weekly structure range used for the price tie-breaker
    "cpi_series": "CPIAUCSL",  # headline CPI; use "CPILFESL" for core CPI
    "pce_series": "PCEPILFE",  # core PCE (market mover); use "PCEPI" for headline
}

FRED_URL = "https://fred.stlouisfed.org/graph/fredgraph.csv?id={}"
CFTC_URL = "https://publicreporting.cftc.gov/resource/72hh-3qpy.json"  # Disaggregated, futures only
CFTC_GOLD_CODE = "088691"                                              # Gold, COMEX
HTTP_HEADERS = {"User-Agent": "xauusd-workbook-updater/1.0"}
YAHOO = {
    "DXY": "DX-Y.NYB", "GOLD": "GC=F", "AUDUSD": "AUDUSD=X", "NZDUSD": "NZDUSD=X",
    "USDCHF": "USDCHF=X", "USDCAD": "USDCAD=X", "EURUSD": "EURUSD=X", "EURJPY": "EURJPY=X",
    "VIX": "^VIX",
}
AUTO_FILL = PatternFill("solid", fgColor="E2EFDA")  # light green = filled by this script


# --------------------------------------------------------------------------------------
# Data fetchers (cached so each series is downloaded once per run)
# --------------------------------------------------------------------------------------
_cache: dict[str, pd.Series] = {}


def fred(series_id: str) -> pd.Series:
    key = "FRED:" + series_id
    if key not in _cache:
        # FRED stalls some custom User-Agent headers, so use the requests default here
        r = requests.get(FRED_URL.format(series_id), timeout=30)
        r.raise_for_status()
        df = pd.read_csv(io.StringIO(r.text))
        df.columns = ["date", "value"]
        df["date"] = pd.to_datetime(df["date"])
        df["value"] = pd.to_numeric(df["value"], errors="coerce")
        s = df.dropna().set_index("date")["value"].sort_index()
        if s.empty:
            raise RuntimeError(f"FRED returned no data for {series_id}")
        _cache[key] = s
    return _cache[key]


_yahoo_down = False
_src: dict[str, str] = {}  # which source each price series actually came from

# FRED fallbacks when Yahoo Finance is unreachable (FRED FX rates are daily, published weekly)
FRED_FALLBACK = {
    "DXY": ("DTWEXBGS", "FRED DTWEXBGS (broad trade-weighted dollar, not DXY)"),
    "AUDUSD": ("DEXUSAL", "FRED DEXUSAL"),
    "NZDUSD": ("DEXUSNZ", "FRED DEXUSNZ"),
    "USDCHF": ("DEXSZUS", "FRED DEXSZUS"),
    "USDCAD": ("DEXCAUS", "FRED DEXCAUS"),
    "EURUSD": ("DEXUSEU", "FRED DEXUSEU"),
    "VIX": ("VIXCLS", "FRED VIXCLS"),
}


def _yahoo_raw(name: str) -> pd.Series:
    import yfinance as yf  # imported here so --help works without it
    hist = yf.Ticker(YAHOO[name]).history(period="3y", auto_adjust=False, timeout=20)
    if hist.empty:
        raise RuntimeError(f"Yahoo Finance returned no data for {YAHOO[name]}")
    s = hist["Close"].dropna()
    if getattr(s.index, "tz", None) is not None:
        s.index = s.index.tz_localize(None)
    return s.sort_index()


def _stooq_gold() -> pd.Series:
    r = requests.get("https://stooq.com/q/d/l/?s=xauusd&i=d", headers=HTTP_HEADERS, timeout=20)
    r.raise_for_status()
    df = pd.read_csv(io.StringIO(r.text))
    if "Close" not in df.columns:
        raise RuntimeError("Stooq returned no price data")
    s = pd.Series(pd.to_numeric(df["Close"], errors="coerce").values, index=pd.to_datetime(df["Date"]))
    return s.dropna().sort_index()


def price(name: str) -> pd.Series:
    """Daily closes: Yahoo Finance first; if it is unreachable, FRED (FX, dollar index, VIX) or Stooq (gold)."""
    global _yahoo_down
    key = "PX:" + name
    if key in _cache:
        return _cache[key]
    errors = []
    if not _yahoo_down:
        try:
            _cache[key], _src[name] = _yahoo_raw(name), f"Yahoo {YAHOO[name]}"
            return _cache[key]
        except Exception as e:  # blocked / rate-limited: stop asking Yahoo for the rest of the run
            _yahoo_down = True
            errors.append(f"Yahoo: {e}")
    try:
        if name in FRED_FALLBACK:
            sid, label = FRED_FALLBACK[name]
            s = fred(sid)
        elif name == "EURJPY":
            eur, jpy = fred("DEXUSEU"), fred("DEXJPUS")
            s, label = (eur * jpy).dropna(), "FRED DEXUSEU x DEXJPUS"
        elif name == "GOLD":
            s, label = _stooq_gold(), "Stooq XAUUSD"
        else:
            raise RuntimeError("no fallback source")
    except Exception as e:
        errors.append(f"fallback: {e}")
        raise RuntimeError("; ".join(errors))
    _cache[key], _src[name] = s, label
    return s


def src(*names: str) -> str:
    return ", ".join(_src.get(n, n) for n in names)


def cot_gold_net() -> pd.Series:
    """Managed-money net position (long - short) in COMEX gold, weekly."""
    key = "COT:GOLD"
    if key not in _cache:
        params = {
            "cftc_contract_market_code": CFTC_GOLD_CODE,
            "$order": "report_date_as_yyyy_mm_dd DESC",
            "$limit": str(CFG["cot_years"] * 52 + 5),
        }
        r = requests.get(CFTC_URL, params=params, headers=HTTP_HEADERS, timeout=30)
        r.raise_for_status()
        rows = r.json()
        if not rows:
            raise RuntimeError("CFTC returned no gold rows")
        k_long = next(k for k in rows[0] if k.startswith("m_money_positions_long"))
        k_short = next(k for k in rows[0] if k.startswith("m_money_positions_short"))
        data = {pd.to_datetime(x["report_date_as_yyyy_mm_dd"]): float(x[k_long]) - float(x[k_short])
                for x in rows if x.get(k_long) is not None and x.get(k_short) is not None}
        _cache[key] = pd.Series(data).sort_index()
    return _cache[key]


# --------------------------------------------------------------------------------------
# Signal helpers
# --------------------------------------------------------------------------------------
def trend(s: pd.Series, n: int, lookback: int) -> tuple[str, str]:
    sma = s.rolling(n).mean().dropna()
    if len(sma) <= lookback:
        raise RuntimeError("not enough history for trend rule")
    last, avg, avg_prev = s.iloc[-1], sma.iloc[-1], sma.iloc[-1 - lookback]
    basis = f"last {last:.4g} vs {n}-bar avg {avg:.4g} (avg {lookback} bars ago {avg_prev:.4g})"
    if last > avg and avg > avg_prev:
        return "Up", basis
    if last < avg and avg < avg_prev:
        return "Down", basis
    return "Flat", basis


def change_over(s: pd.Series, days: int) -> tuple[float, float, float]:
    """(change, past value, last value) over `days` calendar days."""
    past = s[s.index <= s.index[-1] - pd.Timedelta(days=days)]
    if past.empty:
        raise RuntimeError("not enough history")
    return s.iloc[-1] - past.iloc[-1], past.iloc[-1], s.iloc[-1]


def threshold_score(change: float, thr: float, falling_is_bullish: bool = True) -> int:
    if change <= -thr:
        return 1 if falling_is_bullish else -1
    if change >= thr:
        return -1 if falling_is_bullish else 1
    return 0


def pct_rank_last(s: pd.Series) -> float:
    return float((s <= s.iloc[-1]).mean())


def period_label(ts: pd.Timestamp, freq: str) -> str:
    if freq == "Q":
        return f"{ts.year} Q{(ts.month - 1) // 3 + 1}"
    if freq == "M":
        return ts.strftime("%b %Y")
    return ts.strftime("%Y-%m-%d")


def sign(x: float) -> int:
    return (x > 0) - (x < 0)


# --------------------------------------------------------------------------------------
# Signals
# --------------------------------------------------------------------------------------
def gold_own_trend():
    """Gold's own daily trend: the same 50-day rule as the Correlation Check (backtest: the better signal)."""
    t, basis = trend(price("GOLD"), CFG["sma_days"], CFG["slope_lookback"])
    return {"Up": 1, "Down": -1, "Flat": 0}[t], f"Gold {t}: {basis}", src("GOLD")


def fed_expectations():
    two, ff = fred("DGS2"), fred("DFF")
    gap = two.iloc[-1] - ff.iloc[-1]
    score = 1 if gap <= -CFG["fed_spread"] else (-1 if gap >= CFG["fed_spread"] else 0)
    basis = f"2Y {two.iloc[-1]:.2f}% - Fed funds {ff.iloc[-1]:.2f}% = {gap:+.2f} (below 0 = cuts priced in)"
    return score, basis, "FRED DGS2, DFF"


def inflation_score():
    cpi = fred(CFG["cpi_series"])
    yoy = (cpi.pct_change(12) * 100).dropna()
    now, before = yoy.iloc[-1], yoy.iloc[-4]
    fed, _, _ = fed_expectations()
    if fed == -1:
        score, why = -1, "Fed seen hiking"
    elif now > 2 and now - before >= 0.1:
        score, why = 1, "above 2% and rising, Fed not hawkish"
    elif before - now >= 0.1:
        score, why = -1, "cooling"
    else:
        score, why = 0, "steady"
    basis = f"CPI y/y {now:.2f}% ({period_label(yoy.index[-1], 'M')}) vs {before:.2f}% 3 months earlier: {why}"
    return score, basis, f"FRED {CFG['cpi_series']}"


def usd_trend_score():
    t, basis = trend(price("DXY"), CFG["sma_days"], CFG["slope_lookback"])
    return {"Down": 1, "Up": -1, "Flat": 0}[t], f"Dollar index {t}: {basis}", src("DXY")


def ten_year_short():
    ch, a, b = change_over(fred("DGS10"), 28)
    return threshold_score(ch, CFG["yield_move_short"]), f"10Y {a:.2f}% -> {b:.2f}% over 4 weeks ({ch:+.2f})", "FRED DGS10"


def ten_year_long():
    ch, a, b = change_over(fred("DGS10"), 91)
    return threshold_score(ch, CFG["yield_move_long"]), f"10Y {a:.2f}% -> {b:.2f}% over 3 months ({ch:+.2f})", "FRED DGS10"


def real_yield_long():
    ch, a, b = change_over(fred("DFII10"), 91)
    return threshold_score(ch, CFG["yield_move_long"]), f"10Y real yield {a:.2f}% -> {b:.2f}% over 3 months ({ch:+.2f})", "FRED DFII10"


def risk_sentiment():
    vix, gold, dxy = price("VIX"), price("GOLD"), price("DXY")
    v = vix.iloc[-1] / vix.iloc[-6] - 1
    g = gold.iloc[-1] / gold.iloc[-6] - 1
    d = dxy.iloc[-1] / dxy.iloc[-6] - 1
    if v >= CFG["vix_jump"] and g > 0:
        score, why = 1, "risk-off, money went to gold"
    elif v >= CFG["vix_jump"] and d > 0 and g < 0:
        score, why = -1, "risk-off, money went to USD"
    elif v <= -CFG["vix_jump"] and g > 0:
        score, why = 1, "risk-on, money into gold & commodities"
    else:
        score, why = 0, "no clear flow"
    basis = f"5-day: VIX {v:+.1%}, gold {g:+.1%}, DXY {d:+.1%} -> {why}"
    return score, basis, src("VIX", "GOLD", "DXY")


def cot_signal():
    net = cot_gold_net()
    pr = pct_rank_last(net)
    if pr >= CFG["cot_extreme"]:
        label, score = "Extreme net long", -1
    elif pr <= 1 - CFG["cot_extreme"]:
        label, score = "Extreme net short", 1
    else:
        label, score = "Normal", 0
    basis = (f"managed-money net {net.iloc[-1]:,.0f} contracts ({net.index[-1].date()}), "
             f"percentile {pr:.0%} of last {CFG['cot_years']} years")
    return score, label, basis, "CFTC Disaggregated COT (gold 088691)"


def fed_cycle():
    tgt = fred("DFEDTARU")
    ch, a, b = change_over(tgt, 182)
    if ch < 0:
        return 1, f"Fed target upper bound {a:.2f}% -> {b:.2f}% in 6 months (cutting)", "FRED DFEDTARU"
    if ch > 0:
        return -1, f"Fed target upper bound {a:.2f}% -> {b:.2f}% in 6 months (hiking)", "FRED DFEDTARU"
    score, basis, src = fed_expectations()
    return score, f"No change in 6 months ({b:.2f}%); using market pricing: {basis}", "FRED DFEDTARU, " + src


def weekly_dxy():
    w = price("DXY").resample("W-FRI").last().dropna()
    t, basis = trend(w, CFG["weekly_sma"], CFG["weekly_slope_lookback"])
    return {"Down": 1, "Up": -1, "Flat": 0}[t], f"Weekly dollar index {t}: {basis}", src("DXY")


def growth_outlook():
    u = fred("UNRATE")
    now, prev = u.iloc[-3:].mean(), u.iloc[-6:-3].mean()
    d = now - prev
    score = 1 if d >= 0.2 else (-1 if d <= -0.2 else 0)
    return score, f"Unemployment 3-mo avg {now:.2f}% vs prior 3-mo {prev:.2f}% ({d:+.2f}); rising = weakening", "FRED UNRATE"


def trade_balance():
    tb = fred("BOPGSTB")  # millions USD, negative = deficit
    now, prev = tb.iloc[-3:].mean(), tb.iloc[-6:-3].mean()
    rel = (now - prev) / abs(prev) if prev else 0
    score = 1 if rel <= -0.05 else (-1 if rel >= 0.05 else 0)
    return score, f"Trade balance 3-mo avg {now/1000:,.1f}bn vs prior {prev/1000:,.1f}bn ({rel:+.0%}); more negative = wider deficit", "FRED BOPGSTB"


def capital_flows():
    """Foreign net purchases of US Treasuries (TIC, via FRED), millions USD per month."""
    tic = fred("FORTREASNET69995")
    now, year = tic.iloc[-3:].mean(), tic.iloc[-12:].mean()
    if now < 0:
        score, why = 1, "foreigners net sellers (outflow)"
    elif now > year and now > 0:
        score, why = -1, "strong inflows, above the 12-month average"
    else:
        score, why = 0, "inflows near normal"
    basis = (f"Foreign net purchases of US Treasuries: 3-mo avg {now/1000:+,.1f}bn vs 12-mo avg {year/1000:+,.1f}bn "
             f"(to {period_label(tic.index[-1], 'M')}): {why}")
    return score, basis, "FRED FORTREASNET69995 (US Treasury TIC)"


GPR_URL = "https://www.matteoiacoviello.com/gpr_files/data_gpr_daily_recent.xls"


def gpr_daily() -> pd.Series:
    """Caldara-Iacoviello daily Geopolitical Risk index (updated Mondays)."""
    key = "GPR"
    if key not in _cache:
        r = requests.get(GPR_URL, headers=HTTP_HEADERS, timeout=60)
        r.raise_for_status()
        df = pd.read_excel(io.BytesIO(r.content))  # .xls needs the xlrd package
        s = pd.Series(pd.to_numeric(df["GPRD"], errors="coerce").values, index=pd.to_datetime(df["date"]))
        _cache[key] = s.dropna().sort_index()
    return _cache[key]


def _gpr_levels():
    g = gpr_daily()
    ma7 = g.rolling(7).mean()
    base = g.iloc[-365:].mean()
    return g, ma7.iloc[-1], ma7.iloc[-8], base


def geopolitics_trend():
    g, ma7, ma7_prev, base = _gpr_levels()
    ratio = ma7 / base
    if ratio >= 1.25 and ma7 > ma7_prev:
        score, why = 1, "escalating"
    elif ratio <= 0.90 and ma7 < ma7_prev:
        score, why = -1, "calming"
    else:
        score, why = 0, "near normal"
    basis = (f"Geopolitical Risk index 7-day avg {ma7:.0f} vs 1-year avg {base:.0f} ({ratio - 1:+.0%}), "
             f"a week earlier {ma7_prev:.0f} (to {g.index[-1].date()}): {why}")
    return score, basis, "Caldara-Iacoviello GPR index"


def geopolitical_shock():
    g, ma7, _, base = _gpr_levels()
    ratio = ma7 / base
    head = f"GPR 7-day avg {ratio - 1:+.0%} vs 1-year avg (to {g.index[-1].date()})"
    if ratio < 1.5:
        return 0, head + ": no shock", "Caldara-Iacoviello GPR index"
    gold, dxy = price("GOLD"), price("DXY")
    gc, dc = gold.iloc[-1] / gold.iloc[-6] - 1, dxy.iloc[-1] / dxy.iloc[-6] - 1
    if gc > 0:
        score, why = 1, "shock, money flowing to gold"
    elif dc > 0:
        score, why = -1, "shock, money flowing to the USD"
    else:
        score, why = 0, "shock, no clear flow"
    return score, f"{head}; 5-day gold {gc:+.1%}, DXY {dc:+.1%}: {why}", "GPR index, " + src("GOLD", "DXY")


FED_FEED = "https://www.federalreserve.gov/feeds/speeches.xml"
HAWKISH = ["inflation remains elevated", "inflation is too high", "upside risks to inflation", "upside risk to inflation",
           "further tightening", "additional tightening", "additional policy firming", "raise rates", "raise the policy rate",
           "rate increase", "rate hike", "higher for longer", "restrictive for longer", "remain restrictive",
           "not yet confident", "premature to cut", "too early to cut", "hold rates", "hold the policy rate",
           "inflation pressures", "persistent inflation", "policy tightening", "tighter policy"]
DOVISH = ["rate cut", "cut rates", "cutting rates", "lower rates", "lower the policy rate", "reduce the policy rate",
          "reducing the policy rate", "policy easing", "further easing", "less restrictive", "downside risks to employment",
          "labor market has weakened", "softening labor market", "labor market is cooling", "inflation has come down",
          "disinflation", "appropriate to reduce", "accommodative", "weaker growth"]
SPEECH_DAYS = 7


def _speech_text(url: str) -> str:
    import html as _html
    import re
    r = requests.get(url, headers=HTTP_HEADERS, timeout=30)
    r.raise_for_status()
    body = r.text
    start = body.find('id="article"')
    body = body[start:] if start >= 0 else body
    body = re.sub(r"(?is)<(script|style)[^>]*>.*?</\1>", " ", body)
    text = _html.unescape(re.sub(r"<[^>]+>", " ", body))
    text = text.split("Return to text")[0]  # drop footnotes
    return re.sub(r"\s+", " ", text).lower()


def fed_speech_tone(now: dt.datetime):
    """Net hawkish-minus-dovish phrase count across Fed Board speeches in the last 7 days.
    Returns (tone, latest speech time, basis); tone +1 hawkish (USD-positive), -1 dovish, 0 neutral/none."""
    import xml.etree.ElementTree as ElementTree
    from email.utils import parsedate_to_datetime
    r = requests.get(FED_FEED, headers=HTTP_HEADERS, timeout=30)
    r.raise_for_status()
    root = ElementTree.fromstring(r.content)
    cutoff = now - dt.timedelta(days=SPEECH_DAYS)
    parts, hawk, dove, latest = [], 0, 0, None
    for item in root.iter("item"):
        when = parsedate_to_datetime(item.findtext("pubDate")).astimezone(ET)
        if when < cutoff or when > now:
            continue
        title, link = item.findtext("title") or "", item.findtext("link") or ""
        text = _speech_text(link)
        h = sum(text.count(p) for p in HAWKISH)
        d = sum(text.count(p) for p in DOVISH)
        hawk, dove, latest = hawk + h, dove + d, max(latest or when, when)
        parts.append(f"{title.split(',')[0]} {when:%d %b} (hawkish {h}, dovish {d})")
    net = hawk - dove
    tone = 1 if net >= 3 else -1 if net <= -3 else 0
    label = {1: "hawkish", -1: "dovish", 0: "neutral"}[tone]
    if not parts:
        return 0, None, f"No Fed Board speeches in the last {SPEECH_DAYS} days"
    return tone, latest, (f"{len(parts)} speeches in {SPEECH_DAYS} days, net {net:+d} -> {label}: " + "; ".join(parts))


def price_tiebreaker():
    w = price("GOLD").resample("W-FRI").last().dropna()
    n = CFG["breakout_weeks"]
    structure = w.iloc[-(n + 4):-4]  # the range before the last month
    hi, lo, last, sma = structure.max(), structure.min(), w.iloc[-1], w.iloc[-n:].mean()
    if last > hi and last > sma:
        res = "Up"
    elif last < lo and last < sma:
        res = "Down"
    else:
        res = "None"
    return res, f"Gold weekly close {last:,.1f} vs prior {n}-week range {lo:,.1f}-{hi:,.1f}", src("GOLD")


# News Playbook actuals: label prefix -> (FRED series, transform, frequency, unit note)
def _mm(s):  # month-on-month %
    return (s.pct_change() * 100).dropna().round(1)


def _diff_k(s):  # change in thousands
    return s.diff().dropna().round(0)


ACTUALS = {
    "FOMC rate decision": ("DFEDTARU", lambda s: s, "D", "Fed funds upper bound, %"),
    "Non-Farm Payrolls": ("PAYEMS", _diff_k, "M", "jobs added, thousands"),
    "Unemployment rate": ("UNRATE", lambda s: s, "M", "%"),
    "CPI": (None, _mm, "M", "m/m %"),        # series from CFG
    "PCE price index": (None, _mm, "M", "m/m %"),
    "GDP": ("A191RL1Q225SBEA", lambda s: s, "Q", "q/q annualised %"),
    "Retail Sales": ("RSAFS", _mm, "M", "m/m %"),
    "UMich Consumer Sentiment": ("UMCSENT", lambda s: s, "M", "index (FRED lags the preliminary reading)"),
}


# --------------------------------------------------------------------------------------
# Workbook helpers
# --------------------------------------------------------------------------------------
class LayoutError(Exception):
    pass


def find_row(ws, col: str, prefix: str) -> int:
    for r in range(1, ws.max_row + 1):
        v = ws[f"{col}{r}"].value
        if isinstance(v, str) and v.strip().startswith(prefix):
            return r
    raise LayoutError(f"'{ws.title}': no row starting with '{prefix}' in column {col}")


class Writer:
    def __init__(self, wb, dry_run: bool):
        self.wb, self.dry, self.log = wb, dry_run, []
        self.stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M")

    def put(self, sheet: str, ref: str, value, item: str, basis: str, source: str):
        cell = self.wb[sheet][ref]
        if isinstance(cell.value, str) and cell.value.startswith("="):
            return  # never overwrite a formula
        old = cell.value
        if not self.dry:
            cell.value = value
            cell.fill = AUTO_FILL
            cell.comment = Comment(f"Auto-filled {self.stamp}\n{basis}\nSource: {source}", "updater")
        self.log.append((sheet, ref, item, old, value, basis, source))

    def skip(self, sheet: str, item: str, reason: str):
        self.log.append((sheet, "-", item, None, "SKIPPED", reason, ""))


def safe(w: Writer, sheet: str, item: str, fn):
    try:
        return fn()
    except LayoutError:
        raise
    except Exception as e:  # network / data problems: leave the cell alone
        w.skip(sheet, item, f"{type(e).__name__}: {e}")
        return None


# --------------------------------------------------------------------------------------
# Sheet updaters
# --------------------------------------------------------------------------------------
def update_correlation(wb, w):
    sh = "Correlation Check"
    ws = wb[sh]
    items = [
        ("US Dollar Index", "DXY"), ("AUD/USD", "AUDUSD"), ("NZD/USD", "NZDUSD"), ("USD/CHF", "USDCHF"),
        ("USD/CAD", "USDCAD"), ("EUR/USD", "EURUSD"), ("US 10-year Treasury yield", None), ("EUR/JPY", "EURJPY"),
    ]
    for label, name in items:
        row = find_row(ws, "A", label)
        get = (lambda n=name: price(n)) if name else (lambda: fred("DGS10"))
        res = safe(w, sh, label, lambda: trend(get(), CFG["sma_days"], CFG["slope_lookback"]))
        if res:
            w.put(sh, f"E{row}", res[0], label, res[1], src(name) if name else "FRED DGS10")


# --------------------------------------------------------------------------------------
# Forex Factory calendar (consensus forecasts + release times)
# --------------------------------------------------------------------------------------
FF_URL = "https://nfs.faireconomy.media/ff_calendar_thisweek.json"  # Forex Factory's weekly feed (this week only)
ET = ZoneInfo("America/New_York")
DATE_FMT = "%Y-%m-%d %H:%M ET"

# workbook label -> (Forex Factory title test, which period the release reports, reset window in days)
#   "prev_month": month before the release (NFP, CPI, PCE, retail)   "same_month": UMich (preliminary)
#   "prev_quarter": last completed quarter (GDP)                      "on_date": FOMC decision
FF_MAP = {
    "FOMC rate decision": (lambda t: t == "Federal Funds Rate", "on_date", 3),
    "Non-Farm Payrolls": (lambda t: t == "Non-Farm Employment Change", "prev_month", 2),
    "Unemployment rate": (lambda t: t == "Unemployment Rate", "prev_month", 2),
    "CPI": (lambda t: t == ("Core CPI m/m" if CFG["cpi_series"] == "CPILFESL" else "CPI m/m"), "prev_month", 3),
    "PCE price index": (lambda t: t == ("Core PCE Price Index m/m" if CFG["pce_series"] == "PCEPILFE"
                                        else "PCE Price Index m/m"), "prev_month", 3),
    "GDP": (lambda t: t.endswith("GDP q/q"), "prev_quarter", 1),
    "Retail Sales": (lambda t: t == "Retail Sales m/m", "prev_month", 1),
    "UMich Consumer Sentiment": (lambda t: "UoM Consumer Sentiment" in t, "same_month", 1),
}


def ff_calendar() -> list[dict]:
    r = requests.get(FF_URL, headers=HTTP_HEADERS, timeout=30)
    if r.status_code == 429:
        raise RuntimeError("Forex Factory limits how often its feed can be read; wait about 5 minutes and run again")
    r.raise_for_status()
    try:
        data = r.json()
    except ValueError:
        raise RuntimeError("Forex Factory refused the request (it limits how often the feed can be read; "
                           "wait a few minutes and run again)")
    return [e for e in data if e.get("country") == "USD"]


def ff_number(text) -> float | None:
    t = str(text or "").strip().replace(",", "").lstrip("<>")
    for suffix in ("%", "K", "M", "B"):
        t = t.removesuffix(suffix)
    try:
        return float(t)
    except ValueError:
        return None


def parse_release(v) -> dt.datetime | None:
    if isinstance(v, dt.datetime):
        return v.replace(tzinfo=ET) if v.tzinfo is None else v
    if isinstance(v, str):
        try:
            return dt.datetime.strptime(v, DATE_FMT).replace(tzinfo=ET)
        except ValueError:
            return None
    return None


def expected_period_ok(obs: pd.Timestamp, release: dt.datetime, rule: str) -> bool:
    rel = pd.Timestamp(release.astimezone(ET).date())
    if rule == "on_date":
        return obs >= rel
    if rule == "prev_quarter":
        return obs.to_period("Q") == rel.to_period("Q") - 1
    want = rel.to_period("M") - (1 if rule == "prev_month" else 0)
    return obs.to_period("M") == want


def _header(ws, ref, text, width):
    c = ws[ref]
    c.value = text
    c.fill, c.font = PatternFill("solid", fgColor="F4C2D4"), Font(bold=True, color="FFFFFF")
    c.alignment = Alignment(wrap_text=True)
    ws.column_dimensions[ref[0]].width = width


def update_actuals(wb, w, ff_events, now):
    """Consensus from Forex Factory, actual from FRED - only once the release has happened and FRED has it."""
    sh = "News Playbook"
    ws = wb[sh]
    if not w.dry:
        _header(ws, "L4", "Actual covers (auto)", 30)
        _header(ws, "M4", "Release time (auto)", 20)
    for label, (series, fn, freq, unit) in ACTUALS.items():
        row = find_row(ws, "A", label)
        sid = series or (CFG["cpi_series"] if label == "CPI" else CFG["pce_series"])
        test, rule, _ = FF_MAP[label]

        release = None
        if ff_events is not None:
            ev = next((e for e in ff_events if test(e.get("title", ""))), None)
            if ev:
                release = dt.datetime.fromisoformat(ev["date"]).astimezone(ET)
                w.put(sh, f"M{row}", release.strftime(DATE_FMT), f"{label} release", ev["title"], "Forex Factory")
                cons = ff_number(ev.get("forecast"))
                if cons is not None:
                    cons = int(cons) if cons.is_integer() else cons
                    w.put(sh, f"E{row}", cons, f"{label} consensus",
                          f"{ev['title']} forecast {ev.get('forecast')} (previous {ev.get('previous')})", "Forex Factory")
        if release is None:
            release = parse_release(ws[f"M{row}"].value)  # from an earlier run this week

        def calc(sid=sid, fn=fn):
            s = fn(fred(sid))
            return float(s.iloc[-1]), s.index[-1]

        res = safe(w, sh, label, calc)
        if not res:
            continue
        val, obs = res
        val = int(val) if float(val).is_integer() else val
        per = period_label(obs, freq)
        if release is not None and release > now:
            w.put(sh, f"F{row}", None, f"{label} actual", f"not released yet (due {release.strftime(DATE_FMT)})", "")
            w.put(sh, f"L{row}", f"awaiting release (FRED latest: {per})", f"{label} period", "", f"FRED {sid}")
        elif release is not None and not expected_period_ok(obs, release, rule):
            w.put(sh, f"F{row}", None, f"{label} actual", "FRED has not published the new figure yet", f"FRED {sid}")
            w.put(sh, f"L{row}", f"FRED not updated yet (latest: {per}) - run again later", f"{label} period", "",
                  f"FRED {sid}")
        else:
            w.put(sh, f"F{row}", val, f"{label} actual", f"{val} ({unit}), period {per}", f"FRED {sid}")
            w.put(sh, f"L{row}", per, f"{label} period", "period the actual refers to", f"FRED {sid}")


SPEECH_BASIS = ""


def update_fed_speeches(wb, w, now):
    """Fed speech tone into the News Playbook's speeches row: consensus 0, actual +1 hawkish / -1 dovish."""
    global SPEECH_BASIS
    sh = "News Playbook"
    ws = wb[sh]
    row = find_row(ws, "A", "Fed Chair")
    res = safe(w, sh, "Fed speech tone", lambda: fed_speech_tone(now))
    if not res:
        return
    tone, latest, basis = res
    SPEECH_BASIS = basis
    src_name = "Federal Reserve speeches feed"
    w.put(sh, f"E{row}", 0 if latest else None, "Fed speeches consensus", "neutral tone as the baseline", src_name)
    w.put(sh, f"F{row}", tone if latest else None, "Fed speech tone", basis, src_name)
    w.put(sh, f"L{row}", f"speeches in the last {SPEECH_DAYS} days", "Fed speeches period", "", src_name)
    w.put(sh, f"M{row}", latest.strftime(DATE_FMT) if latest else None, "Fed speeches latest", "", src_name)


def playbook_surprises(wb, now) -> dict[str, int | None]:
    """Gold score per release from consensus (E) vs actual (F): +1 gold-bullish, -1 bearish.
    None if there is no consensus/actual, or the release is older than its reset window (column M)."""
    ws = wb["News Playbook"]
    out = {}
    for label in ["FOMC rate decision", "Fed Chair", "Non-Farm Payrolls", "Unemployment rate", "CPI",
                  "PCE price index", "GDP", "Retail Sales", "UMich Consumer Sentiment"]:
        r = find_row(ws, "A", label)
        cons, act, usd_pos = ws[f"E{r}"].value, ws[f"F{r}"].value, ws[f"C{r}"].value
        release = parse_release(ws[f"M{r}"].value)
        window = FF_MAP[label][2] if label in FF_MAP else (SPEECH_DAYS if label == "Fed Chair" else None)
        if release is not None and window is not None and now - release > dt.timedelta(days=window):
            out[label] = None  # event has expired
            continue
        if not isinstance(cons, (int, float)) or not isinstance(act, (int, float)):
            out[label] = None
            continue
        diff = round(act - cons, 6)
        if diff == 0:
            out[label] = 0
        else:
            usd_stronger = (diff > 0) == (usd_pos == "Higher")
            out[label] = -1 if usd_stronger else 1
    return out


def update_scorecard(wb, w, surprises):
    sh = "Bias Scorecard"
    ws = wb[sh]
    simple = [
        ("USD trend", usd_trend_score),
        ("Fed policy expectations", fed_expectations),
        ("US inflation", inflation_score),
        ("US 10Y Treasury yield", ten_year_short),
        ("Risk sentiment", risk_sentiment),
        ("Gold's own trend", gold_own_trend),
    ]
    for label, fn in simple:
        row = find_row(ws, "A", label)
        res = safe(w, sh, label, fn)
        if res:
            w.put(sh, f"D{row}", res[0], label, res[1], res[2])
    # data surprises from the News Playbook
    row = find_row(ws, "A", "US economic data surprises")
    data_keys = ["Non-Farm Payrolls", "Unemployment rate", "CPI", "PCE price index", "GDP", "Retail Sales",
                 "UMich Consumer Sentiment"]
    vals = [surprises[k] for k in data_keys if surprises[k] is not None]
    net = sum(vals)
    basis = (f"{sum(v > 0 for v in vals)} releases USD-weaker vs {sum(v < 0 for v in vals)} USD-stronger "
             f"(from News Playbook consensus vs actual)" if vals else "no consensus entered in News Playbook")
    w.put(sh, f"D{row}", sign(net), "US economic data surprises", basis, "News Playbook")
    # COT
    row = find_row(ws, "A", "COT positioning")
    res = safe(w, sh, "COT positioning", cot_signal)
    if res:
        w.put(sh, f"D{row}", res[0], "COT positioning", res[2], res[3])
    # geopolitics
    row = find_row(ws, "A", "Geopolitical risk")
    res = safe(w, sh, "Geopolitical risk", geopolitics_trend)
    if res:
        w.put(sh, f"D{row}", res[0], "Geopolitical risk", res[1], res[2])


def update_resolver(wb, w, surprises):
    sh = "Conflict Resolver"
    ws = wb[sh]
    lt = [
        ("Fed rate cycle", fed_cycle),
        ("Real yield trend", real_yield_long),
        ("US dollar trend (weekly DXY)", weekly_dxy),
        ("Gold's own trend", gold_own_trend),
        ("Inflation trend", inflation_score),
        ("US 10Y nominal yield trend", ten_year_long),
        ("US growth outlook", growth_outlook),
        ("US trade balance", trade_balance),
    ]
    for label, fn in lt:
        row = find_row(ws, "B", label)
        res = safe(w, sh, label, fn)
        if res:
            w.put(sh, f"E{row}", res[0], label, res[1], res[2])
    row = find_row(ws, "B", "Capital flows")
    res = safe(w, sh, "Capital flows", capital_flows)
    if res:
        w.put(sh, f"E{row}", res[0], "Capital flows", res[1], res[2])

    row = find_row(ws, "B", "Price tie-breaker")
    res = safe(w, sh, "Price tie-breaker", price_tiebreaker)
    if res:
        w.put(sh, f"C{row}", res[0], "Price tie-breaker", res[1], res[2])

    row = find_row(ws, "B", "COT positioning")
    res = safe(w, sh, "COT label", cot_signal)
    if res:
        w.put(sh, f"C{row}", res[1], "COT positioning", res[2], res[3])

    # short-term events: from News Playbook surprises (no consensus -> 0 = event expired / not scored)
    def first(*keys):
        for k in keys:
            if surprises.get(k) not in (None, 0):
                return surprises[k]
        return 0

    events = {
        "FOMC decision": first("FOMC rate decision"),
        "CPI / PCE inflation": first("CPI", "PCE price index"),
        "Non-Farm Payrolls / unemployment": first("Non-Farm Payrolls", "Unemployment rate"),
        "GDP / Retail Sales / UMich": sign(sum(v for k in ("GDP", "Retail Sales", "UMich Consumer Sentiment")
                                               if (v := surprises.get(k)) is not None)),
        "Fed officials' speeches": first("Fed Chair"),
    }
    for label, score in events.items():
        row = find_row(ws, "B", label)
        if label.startswith("Fed officials") and SPEECH_BASIS:
            w.put(sh, f"E{row}", score, label, SPEECH_BASIS, "Federal Reserve speeches feed")
            continue
        w.put(sh, f"E{row}", score, label, "from News Playbook consensus vs actual (0 = none entered / in line)",
              "News Playbook")
    row = find_row(ws, "B", "Daily risk sentiment")
    res = safe(w, sh, "Daily risk sentiment", risk_sentiment)
    if res:
        w.put(sh, f"E{row}", res[0], "Daily risk sentiment", res[1], res[2])
    row = find_row(ws, "B", "Geopolitical shock")
    res = safe(w, sh, "Geopolitical shock", geopolitical_shock)
    if res:
        w.put(sh, f"E{row}", res[0], "Geopolitical shock", res[1], res[2])


def write_log(wb, w):
    name = "Data Log"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)
    ws["A1"] = f"Auto-fill log — {w.stamp}"
    ws["A1"].font = Font(bold=True, size=14, color="B8860B")
    ws["A2"] = "Green cells in the workbook were filled by update_xauusd_workbook.py (hover for the basis). SKIPPED rows were left unchanged."
    ws["A2"].font = Font(italic=True, color="595959")
    hdr = ["Sheet", "Cell", "Item", "Previous value", "New value", "Basis", "Source"]
    for c, h in enumerate(hdr, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.fill, cell.font = PatternFill("solid", fgColor="F4C2D4"), Font(bold=True, color="FFFFFF")
    for i, row in enumerate(w.log, 5):
        for c, v in enumerate(row, 1):
            ws.cell(row=i, column=c, value=v).alignment = Alignment(wrap_text=True, vertical="top")
    for col, wd in zip("ABCDEFG", [18, 7, 30, 14, 18, 70, 30]):
        ws.column_dimensions[col].width = wd
    ws.freeze_panes = "A5"
    ws.sheet_view.showGridLines = False


# --------------------------------------------------------------------------------------
def main(argv=None):
    p = argparse.ArgumentParser(description="Auto-fill the XAUUSD fundamentals workbook with live data.")
    p.add_argument("--file", default=str(Path(__file__).with_name("XAUUSD_Fundamental_to_Technical_Guide.xlsx")))
    p.add_argument("--dry-run", action="store_true", help="show changes, save nothing")
    p.add_argument("--no-actuals", action="store_true", help="leave News Playbook actuals alone")
    p.add_argument("--no-calendar", action="store_true", help="don't read consensus from Forex Factory")
    p.add_argument("--no-backup", action="store_true")
    a = p.parse_args(argv)

    path = Path(a.file)
    if not path.exists():
        sys.exit(f"Workbook not found: {path}")
    wb = load_workbook(path)
    w = Writer(wb, a.dry_run)

    try:
        now = dt.datetime.now(ET)
        update_correlation(wb, w)
        if not a.no_actuals:
            ff_events = None if a.no_calendar else safe(w, "News Playbook", "Forex Factory calendar", ff_calendar)
            update_actuals(wb, w, ff_events, now)
            update_fed_speeches(wb, w, now)
        surprises = playbook_surprises(wb, now)  # uses values just written (or existing ones)
        update_scorecard(wb, w, surprises)
        update_resolver(wb, w, surprises)
    except LayoutError as e:
        sys.exit(f"Workbook layout not recognised ({e}). Was a row renamed or deleted?")

    # console report
    filled = [x for x in w.log if x[4] != "SKIPPED"]
    skipped = [x for x in w.log if x[4] == "SKIPPED"]
    print(f"\n{'DRY RUN - ' if a.dry_run else ''}{len(filled)} cells filled, {len(skipped)} skipped\n")
    for sheet, ref, item, old, new, basis, _ in w.log:
        mark = "  -" if new == "SKIPPED" else "  +"
        print(f"{mark} {sheet:18} {ref:5} {item:34} {old!s:>10} -> {new!s:<18} {basis}")

    if a.dry_run:
        print("\nDry run: workbook not saved.")
        return
    if not a.no_backup:
        bak = path.with_name(f"{path.stem}.backup-{dt.datetime.now():%Y%m%d-%H%M%S}{path.suffix}")
        shutil.copy2(path, bak)
        print(f"\nBackup: {bak}")
    write_log(wb, w)
    wb.calculation.fullCalcOnLoad = True  # Excel recalculates every formula when the file opens
    try:
        wb.save(path)
    except PermissionError:
        sys.exit("Could not save: close the workbook in Excel and run again.")
    print(f"Saved: {path}\nOpen it in Excel to see the recalculated bias, action and position size.")


if __name__ == "__main__":
    main()
