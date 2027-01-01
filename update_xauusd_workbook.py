#!/usr/bin/env python3
"""
Auto-fill XAUUSD_Fundamental_to_Technical_Guide.xlsx with live market & economic data.

What it fills (yellow input cells):
  * Correlation Check  - Up / Down / Flat for USDX, AUD/USD, NZD/USD, USD/CHF, USD/CAD,
                         EUR/USD, US 10Y yield, EUR/JPY
  * Bias Scorecard     - every score except Geopolitical risk (manual) and Correlated pairs (formula)
  * News Playbook      - ACTUAL figures for the latest US releases (+ the period they cover).
                         CONSENSUS stays manual: type it from Forex Factory / Investing.com.
  * Conflict Resolver  - long-term factor scores, price tie-breaker, COT label, and the
                         short-term event scores (from the News Playbook surprises)
  * Data Log           - new sheet listing every value written, the numbers behind it and the source

Left for you: consensus forecasts, Fed-speech tone, geopolitics, capital flows (TIC), trade checklist.

Data sources (free, no API key):
  * FRED (St. Louis Fed)  - yields, real yields, Fed funds, CPI, PCE, jobs, GDP, retail sales, UMich, trade
  * Yahoo Finance         - DXY, gold futures, FX pairs, VIX  (via the yfinance package)
  * CFTC                  - Commitments of Traders, gold managed-money positions

Install once:
    pip install pandas requests yfinance openpyxl

Run (workbook in the same folder):
    python update_xauusd_workbook.py
    python update_xauusd_workbook.py --dry-run            # show what would change, save nothing
    python update_xauusd_workbook.py --file "C:/path/XAUUSD_Fundamental_to_Technical_Guide.xlsx"
    python update_xauusd_workbook.py --no-actuals         # don't touch News Playbook actuals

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
        r = requests.get(FRED_URL.format(series_id), headers=HTTP_HEADERS, timeout=30)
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


def yahoo(name: str) -> pd.Series:
    key = "YF:" + name
    if key not in _cache:
        import yfinance as yf  # imported here so --help works without it
        hist = yf.Ticker(YAHOO[name]).history(period="3y", auto_adjust=False)
        if hist.empty:
            raise RuntimeError(f"Yahoo Finance returned no data for {YAHOO[name]}")
        s = hist["Close"].dropna()
        if getattr(s.index, "tz", None) is not None:
            s.index = s.index.tz_localize(None)
        _cache[key] = s.sort_index()
    return _cache[key]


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
    t, basis = trend(yahoo("DXY"), CFG["sma_days"], CFG["slope_lookback"])
    return {"Down": 1, "Up": -1, "Flat": 0}[t], f"DXY {t}: {basis}", "Yahoo DX-Y.NYB"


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
    vix, gold, dxy = yahoo("VIX"), yahoo("GOLD"), yahoo("DXY")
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
    return score, basis, "Yahoo ^VIX, GC=F, DX-Y.NYB"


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
    w = yahoo("DXY").resample("W-FRI").last().dropna()
    t, basis = trend(w, CFG["weekly_sma"], CFG["weekly_slope_lookback"])
    return {"Down": 1, "Up": -1, "Flat": 0}[t], f"Weekly DXY {t}: {basis}", "Yahoo DX-Y.NYB"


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


def price_tiebreaker():
    w = yahoo("GOLD").resample("W-FRI").last().dropna()
    n = CFG["breakout_weeks"]
    structure = w.iloc[-(n + 4):-4]  # the range before the last month
    hi, lo, last, sma = structure.max(), structure.min(), w.iloc[-1], w.iloc[-n:].mean()
    if last > hi and last > sma:
        res = "Up"
    elif last < lo and last < sma:
        res = "Down"
    else:
        res = "None"
    return res, f"Gold weekly close {last:,.1f} vs prior {n}-week range {lo:,.1f}-{hi:,.1f}", "Yahoo GC=F"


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
        ("US Dollar Index", lambda: yahoo("DXY"), "Yahoo DX-Y.NYB"),
        ("AUD/USD", lambda: yahoo("AUDUSD"), "Yahoo AUDUSD=X"),
        ("NZD/USD", lambda: yahoo("NZDUSD"), "Yahoo NZDUSD=X"),
        ("USD/CHF", lambda: yahoo("USDCHF"), "Yahoo USDCHF=X"),
        ("USD/CAD", lambda: yahoo("USDCAD"), "Yahoo USDCAD=X"),
        ("EUR/USD", lambda: yahoo("EURUSD"), "Yahoo EURUSD=X"),
        ("US 10-year Treasury yield", lambda: fred("DGS10"), "FRED DGS10"),
        ("EUR/JPY", lambda: yahoo("EURJPY"), "Yahoo EURJPY=X"),
    ]
    for label, get, src in items:
        row = find_row(ws, "A", label)
        res = safe(w, sh, label, lambda: trend(get(), CFG["sma_days"], CFG["slope_lookback"]))
        if res:
            w.put(sh, f"E{row}", res[0], label, res[1], src)


def update_actuals(wb, w):
    sh = "News Playbook"
    ws = wb[sh]
    hdr = ws["L4"]
    if not w.dry:
        hdr.value = "Actual covers (auto)"
        hdr.fill, hdr.font = PatternFill("solid", fgColor="3A3A3A"), Font(bold=True, color="FFFFFF")
        hdr.alignment = Alignment(wrap_text=True)
        ws.column_dimensions["L"].width = 24
    for label, (series, fn, freq, unit) in ACTUALS.items():
        row = find_row(ws, "A", label)
        sid = series or (CFG["cpi_series"] if label == "CPI" else CFG["pce_series"])

        def calc(sid=sid, fn=fn, freq=freq):
            s = fn(fred(sid))
            return float(s.iloc[-1]), period_label(s.index[-1], freq)

        res = safe(w, sh, label, calc)
        if res:
            val, per = res
            val = int(val) if float(val).is_integer() else val
            w.put(sh, f"F{row}", val, f"{label} actual", f"{val} ({unit}), period {per}", f"FRED {sid}")
            w.put(sh, f"L{row}", per, f"{label} period", "period the actual refers to", f"FRED {sid}")


def playbook_surprises(wb) -> dict[str, int | None]:
    """Gold score per release from consensus (E) vs actual (F): +1 gold-bullish, -1 bearish, None if no consensus."""
    ws = wb["News Playbook"]
    out = {}
    for label in ["FOMC rate decision", "Fed Chair", "Non-Farm Payrolls", "Unemployment rate", "CPI",
                  "PCE price index", "GDP", "Retail Sales", "UMich Consumer Sentiment"]:
        r = find_row(ws, "A", label)
        cons, act, usd_pos = ws[f"E{r}"].value, ws[f"F{r}"].value, ws[f"C{r}"].value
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


def update_resolver(wb, w, surprises):
    sh = "Conflict Resolver"
    ws = wb[sh]
    lt = [
        ("Fed rate cycle", fed_cycle),
        ("Real yield trend", real_yield_long),
        ("US dollar trend (weekly DXY)", weekly_dxy),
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
    w.skip(sh, "Capital flows", "manual: check the monthly US Treasury TIC release")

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
        w.put(sh, f"E{row}", score, label, "from News Playbook consensus vs actual (0 = none entered / in line)",
              "News Playbook")
    row = find_row(ws, "B", "Daily risk sentiment")
    res = safe(w, sh, "Daily risk sentiment", risk_sentiment)
    if res:
        w.put(sh, f"E{row}", res[0], "Daily risk sentiment", res[1], res[2])
    w.skip(sh, "Geopolitical shock", "manual")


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
        cell.fill, cell.font = PatternFill("solid", fgColor="3A3A3A"), Font(bold=True, color="FFFFFF")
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
    p.add_argument("--no-backup", action="store_true")
    a = p.parse_args(argv)

    path = Path(a.file)
    if not path.exists():
        sys.exit(f"Workbook not found: {path}")
    wb = load_workbook(path)
    w = Writer(wb, a.dry_run)

    try:
        update_correlation(wb, w)
        if not a.no_actuals:
            update_actuals(wb, w)
        surprises = playbook_surprises(wb)  # uses actuals just written (or existing ones)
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
