#!/usr/bin/env python3
"""
Daily short-term trend tracker for XAUUSD.

Each run (after update_xauusd_workbook.py and export_dashboard_data.py):
  * measures gold's short-term trend: close, 1-day and 5-day change, 10-day and 20-day trend
    (price vs the average and the average's 5-day slope), and a combined short-term call
    (Up when both are up, Down when both are down, otherwise Mixed);
  * records that day's system readings beside it: short-term bias and what decided it, risk mood,
    long-term bias, action and position size;
  * keeps the full history in history/daily_tracker.csv (one row per market date; a rerun on the
    same date replaces that row). Price columns are recomputed for the last 60 trading days;
    bias columns exist only from the day the tracker started;
  * writes dashboard_data/tracker.json (last 60 days) and a "Daily Tracker" sheet in the workbook.

This tracker is for watching, not scoring: it does not change the bias.

    python daily_tracker.py
"""
import datetime as dt
import importlib.util
import json
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = Path(__file__).resolve().parent
WORKBOOK = HERE / "XAUUSD_Fundamental_to_Technical_Guide.xlsx"
DATA = HERE / "dashboard_data"
HISTORY = HERE / "history" / "daily_tracker.csv"
SHEET = "Daily Tracker"
DAYS = 60
SHORT, MID, SLOPE = 10, 20, 5

COLUMNS = ["date", "gold_close", "chg_1d_pct", "chg_5d_pct", "ma10", "ma20", "trend_10d", "trend_20d", "st_trend",
           "st_bias", "dominant_event", "risk_mood", "lt_bias", "action", "size_pct", "run_at"]
BIAS_COLS = ["st_bias", "dominant_event", "risk_mood", "lt_bias", "action", "size_pct", "run_at"]


def updater():
    spec = importlib.util.spec_from_file_location("updater", HERE / "update_xauusd_workbook.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def trend_series(s: pd.Series, n: int) -> tuple[pd.Series, pd.Series]:
    ma = s.rolling(n).mean()
    up = (s > ma) & (ma > ma.shift(SLOPE))
    down = (s < ma) & (ma < ma.shift(SLOPE))
    label = pd.Series("Flat", index=s.index).mask(up, "Up").mask(down, "Down")
    return label, ma


def price_rows(gold: pd.Series) -> pd.DataFrame:
    t10, ma10 = trend_series(gold, SHORT)
    t20, ma20 = trend_series(gold, MID)
    df = pd.DataFrame({
        "gold_close": gold.round(1),
        "chg_1d_pct": (gold.pct_change() * 100).round(2),
        "chg_5d_pct": (gold.pct_change(5) * 100).round(2),
        "ma10": ma10.round(1), "ma20": ma20.round(1),
        "trend_10d": t10, "trend_20d": t20,
    })
    df["st_trend"] = "Mixed"
    df.loc[(df.trend_10d == "Up") & (df.trend_20d == "Up"), "st_trend"] = "Up"
    df.loc[(df.trend_10d == "Down") & (df.trend_20d == "Down"), "st_trend"] = "Down"
    df = df.iloc[MID + SLOPE:].tail(DAYS)
    df.index = df.index.strftime("%Y-%m-%d")
    df.index.name = "date"
    return df


def todays_readings() -> dict:
    s = json.loads((DATA / "summary.json").read_text(encoding="utf-8"))["rows"][0]
    factors = json.loads((DATA / "factors.json").read_text(encoding="utf-8"))["rows"]
    risk = next((f["score"] for f in factors if str(f["factor"]).startswith("Daily risk sentiment")), None)
    return {
        "st_bias": s.get("st_bias"), "dominant_event": s.get("dominant_event"),
        "risk_mood": {1: "Into gold", -1: "Into USD", 0: "No clear flow"}.get(risk, None),
        "lt_bias": s.get("lt_bias"), "action": s.get("action"), "size_pct": s.get("size_pct"),
        "run_at": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
        "_data_date": s.get("data_date"),
    }


def merge_history(prices: pd.DataFrame, today: dict) -> pd.DataFrame:
    if HISTORY.exists():
        old = pd.read_csv(HISTORY, dtype=str).set_index("date")
    else:
        old = pd.DataFrame(columns=[c for c in COLUMNS if c != "date"]).rename_axis("date")
    hist = old.copy()
    for col in prices.columns:           # refresh price columns for the recent window
        if col not in hist.columns:
            hist[col] = None
    for date, row in prices.iterrows():
        for col in prices.columns:
            hist.loc[date, col] = row[col]
    date = today.pop("_data_date")
    if date in hist.index:
        for col, val in today.items():
            hist.loc[date, col] = val
    hist = hist.reindex(columns=[c for c in COLUMNS if c != "date"]).sort_index()
    return hist


def write_sheet(rows: pd.DataFrame):
    wb = load_workbook(WORKBOOK)
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    after = "Conflict Resolver"
    ws = wb.create_sheet(SHEET, wb.sheetnames.index(after) + 1 if after in wb.sheetnames else len(wb.sheetnames))
    ws["A1"] = "Daily short-term tracker — gold"
    ws["A1"].font = Font(bold=True, size=14, color="B8860B")
    ws["A2"] = (f"Newest first, last {DAYS} trading days. Trend: price vs its {SHORT}- and {MID}-day average and the "
                f"average's {SLOPE}-day slope; Up when both are up, Down when both are down. Bias columns start on the "
                "tracker's first day. For watching, not scoring.")
    ws["A2"].font = Font(italic=True, color="595959")
    hdr = ["Date", "Gold close", "1-day %", "5-day %", "10-day trend", "20-day trend", "Short-term trend",
           "Short-term bias", "Decided by", "Risk mood", "Long-term bias", "Action", "Size %"]
    keys = ["date", "gold_close", "chg_1d_pct", "chg_5d_pct", "trend_10d", "trend_20d", "st_trend", "st_bias",
            "dominant_event", "risk_mood", "lt_bias", "action", "size_pct"]
    line = Side(style="thin", color="EBB9CB")
    border = Border(left=line, right=line, top=line, bottom=line)
    tone = {"Up": "C6EFCE", "Bullish": "C6EFCE", "Down": "FFC7CE", "Bearish": "FFC7CE"}
    for c, h in enumerate(hdr, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.fill, cell.font, cell.border = PatternFill("solid", fgColor="F4C2D4"), Font(bold=True, color="FFFFFF"), border
    for i, (date, r) in enumerate(rows.iloc[::-1].iterrows()):
        for c, k in enumerate(keys, 1):
            v = date if k == "date" else r.get(k)
            if isinstance(v, float) and pd.isna(v):
                v = None
            if k in ("gold_close", "chg_1d_pct", "chg_5d_pct", "size_pct") and v not in (None, ""):
                v = float(v)
            cell = ws.cell(row=5 + i, column=c, value=v)
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=k in ("action", "dominant_event"))
            if isinstance(v, str) and v in tone:
                cell.fill = PatternFill("solid", fgColor=tone[v])
    for col, w in zip("ABCDEFGHIJKLM", [12, 11, 9, 9, 12, 12, 15, 14, 22, 14, 14, 30, 8]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "B5"
    ws.sheet_view.showGridLines = False
    wb.save(WORKBOOK)


def main():
    up = updater()
    gold = up.price("GOLD").dropna()
    prices = price_rows(gold)
    hist = merge_history(prices, todays_readings())
    HISTORY.parent.mkdir(exist_ok=True)
    hist.reset_index().to_csv(HISTORY, index=False)
    recent = hist.tail(DAYS)
    write_sheet(recent)
    code = Path(__file__).read_text(encoding="utf-8")
    out_rows = []
    for date, r in recent.iterrows():
        row = {"date": date}
        for k in COLUMNS[1:]:
            v = r.get(k)
            if isinstance(v, float) and pd.isna(v):
                v = None
            if k in ("gold_close", "chg_1d_pct", "chg_5d_pct", "ma10", "ma20", "size_pct") and v not in (None, ""):
                v = float(v)
            row[k] = v
        out_rows.append(row)
    meta = [{"label": "daily_tracker.py", "value": code, "type": "code", "lang": "python"},
            {"label": "Input", "value": "Gold daily closes (" + up.src("GOLD") + ") and dashboard_data/summary.json"}]
    (DATA / "tracker.json").write_text(json.dumps({"rows": out_rows, "meta": meta}, ensure_ascii=False, indent=1),
                                       encoding="utf-8")
    last = out_rows[-1]
    print(f"tracker: {len(hist)} days in history; {last['date']} gold {last['gold_close']} "
          f"10d {last['trend_10d']} 20d {last['trend_20d']} -> short-term trend {last['st_trend']}; "
          f"short-term bias {last.get('st_bias')}")


if __name__ == "__main__":
    main()
