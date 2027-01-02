#!/usr/bin/env python3
"""
Export the XAUUSD workbook's results as JSON files for the online dashboard.

Reads XAUUSD_Fundamental_to_Technical_Guide.xlsx (after update_xauusd_workbook.py has run),
recalculates it with LibreOffice so every formula has a value, and writes to dashboard_data/:
  summary.json       - the week's bias, action, position size and checks (one row; *_pct in percent)
  factors.json       - long-term and short-term factor scores with the reason for each
  correlations.json  - the intermarket confirmation table
  releases.json      - the News Playbook (consensus, actual, expected gold reaction)
  prices.json        - weekly closes of gold and the dollar index for the last two years

Each file is {"rows": [...], "meta": [...]}; meta carries this script's own text.
Needs LibreOffice (soffice) on the PATH, plus the updater's packages.

    python export_dashboard_data.py
"""
from __future__ import annotations

import datetime as dt
import importlib.util
import json
import math
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
WORKBOOK = HERE / "XAUUSD_Fundamental_to_Technical_Guide.xlsx"
OUT = HERE / "dashboard_data"


def recalculated(path: Path):
    """Open a LibreOffice-recalculated copy, so formula cells have values."""
    tmp = Path(tempfile.mkdtemp())
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", str(tmp), str(path)],
                   check=True, capture_output=True, timeout=180)
    return load_workbook(tmp / path.name, data_only=True)


def clean(v):
    if isinstance(v, float):
        if math.isnan(v) or math.isinf(v):
            return None
        return round(v, 6)
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat()
    return v


def pct(fraction, dp: int = 0):
    """A fraction as a percentage number (0.46 -> 46), for display."""
    return None if fraction is None else round(float(fraction) * 100, dp) + 0.0


def find_row(ws, col: str, prefix: str) -> int:
    for r in range(1, ws.max_row + 1):
        v = ws[f"{col}{r}"].value
        if isinstance(v, str) and v.strip().startswith(prefix):
            return r
    raise SystemExit(f"'{ws.title}': no row starting with '{prefix}' in column {col}")


def data_log(wb) -> dict[tuple[str, str], tuple[str, str]]:
    """(sheet, cell) -> (basis, source) from the updater's Data Log."""
    if "Data Log" not in wb.sheetnames:
        return {}
    ws = wb["Data Log"]
    out = {}
    for r in range(5, ws.max_row + 1):
        sheet, cell, basis, source = (ws[f"{c}{r}"].value for c in "ABFG")
        if sheet and cell and cell != "-":
            out[(sheet, cell)] = (basis or "", source or "")
    return out


def write(name: str, rows: list[dict], code: str):
    meta = [
        {"label": "export_dashboard_data.py", "value": code, "type": "code", "lang": "python"},
        {"label": "Input", "value": WORKBOOK.name},
    ]
    rows = [{k: clean(v) for k, v in r.items()} for r in rows]
    (OUT / name).write_text(json.dumps({"rows": rows, "meta": meta}, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"wrote {OUT / name} ({len(rows)} rows)")


def main():
    code = Path(__file__).read_text(encoding="utf-8")
    OUT.mkdir(exist_ok=True)
    raw = load_workbook(WORKBOOK)          # for the Data Log text
    wb = recalculated(WORKBOOK)            # for formula results
    log = data_log(raw)
    stamp = raw["Data Log"]["A1"].value.replace("Auto-fill log — ", "") if "Data Log" in raw.sheetnames else None

    cr, bs, cc, nb = wb["Conflict Resolver"], wb["Bias Scorecard"], wb["Correlation Check"], wb["News Playbook"]

    def c(label, col="C"):
        return cr[f"{col}{find_row(cr, 'B', label)}"].value

    # ---- prices (weekly closes), via the updater's own download code ----
    spec = importlib.util.spec_from_file_location("updater", HERE / "update_xauusd_workbook.py")
    up = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(up)
    gold = up.price("GOLD").resample("W-FRI").last().dropna()
    dxy = up.price("DXY").resample("W-FRI").last().dropna()
    both = gold.to_frame("gold").join(dxy.to_frame("dxy"), how="inner").iloc[-105:]
    price_rows = [{"week": d.strftime("%Y-%m-%d"), "gold": round(float(r.gold), 1), "dxy": round(float(r.dxy), 2)} for d, r in both.iterrows()]
    daily_gold, daily_dxy = up.price("GOLD"), up.price("DXY")
    write("prices.json", price_rows, code)

    # ---- summary (one row) ----
    sc_label = find_row(bs, "F", "Long-term score")
    summary = {
        "updated": stamp,
        "data_date": daily_gold.index[-1].strftime("%Y-%m-%d"),
        "gold_last": round(float(daily_gold.iloc[-1]), 1),
        "gold_5d_pct": pct(daily_gold.iloc[-1] / daily_gold.iloc[-6] - 1, 1),
        "dxy_last": round(float(daily_dxy.iloc[-1]), 2),
        "dxy_5d_pct": pct(daily_dxy.iloc[-1] / daily_dxy.iloc[-6] - 1, 1),
        "gold_source": up.src("GOLD"),
        "dxy_source": up.src("DXY"),
        "lt_bias": c("LONG-TERM BIAS"),
        "lt_score_pct": pct(c("Long-term weighted score")),
        "lt_why": c("Why"),
        "tier1_clash": c("Tier-1 clash?"),
        "price_tiebreaker": c("Price tie-breaker"),
        "cot": c("COT positioning, managed money"),
        "dominant_event": c("Dominant event"),
        "st_clash": c("Short-term clash?"),
        "st_bias": c("SHORT-TERM BIAS"),
        "direction": c("Trade direction"),
        "action": c("ACTION"),
        "size_pct": pct(c("Position size")),
        "cot_check": c("COT check"),
        "confirm_score": cc[f"G{find_row(cc, 'E', 'Net score')}"].value,
        "confirm_label": cc[f"F{find_row(cc, 'E', 'Confirmation')}"].value,
        "scorecard_pct": pct(bs[f"B{find_row(bs, 'A', 'Score %')}"].value),
        "scorecard_bias": bs[f"B{find_row(bs, 'A', 'FUNDAMENTAL BIAS')}"].value,
        "scorecard_lt_pct": pct(bs[f"G{sc_label}"].value),
        "scorecard_st_pct": pct(bs[f"G{sc_label + 1}"].value),
        "scorecard_clash": bs[f"G{sc_label + 2}"].value,
    }
    write("summary.json", [summary], code)

    # ---- factors (Conflict Resolver) ----
    factors = []
    lt_first = find_row(cr, "B", "Fed rate cycle")
    st_first = find_row(cr, "B", "FOMC decision")
    for first, n, term in ((lt_first, find_row(cr, "B", "US trade balance") - lt_first + 1, "Long-term"),
                           (st_first, find_row(cr, "B", "Daily risk sentiment") - st_first + 1, "Short-term")):
        for r in range(first, first + n):
            basis, source = log.get(("Conflict Resolver", f"E{r}"), ("", ""))
            factors.append({
                "factor": cr[f"B{r}"].value, "term": term, "rank": cr[f"A{r}"].value,
                "weight": cr[f"D{r}"].value, "score": cr[f"E{r}"].value,
                "lasts": cr[f"I{r}"].value, "basis": basis or "entered by hand", "source": source or "manual",
            })
    write("factors.json", factors, code)

    # ---- correlations ----
    corr = []
    for r in range(find_row(cc, "A", "US Dollar Index"), find_row(cc, "A", "EUR/JPY") + 1):
        basis, source = log.get(("Correlation Check", f"E{r}"), ("", ""))
        corr.append({
            "market": cc[f"A{r}"].value, "relationship": cc[f"B{r}"].value, "trend": cc[f"E{r}"].value,
            "implied": cc[f"F{r}"].value, "score": cc[f"G{r}"].value, "basis": basis, "source": source,
        })
    write("correlations.json", corr, code)

    # ---- releases (News Playbook) ----
    rel = []
    for r in range(find_row(nb, "A", "FOMC rate decision"), find_row(nb, "A", "UMich Consumer Sentiment") + 1):
        rel.append({
            "release": nb[f"A{r}"].value, "unit": nb[f"B{r}"].value, "impact": nb[f"D{r}"].value,
            "consensus": nb[f"E{r}"].value, "actual": nb[f"F{r}"].value,
            "surprise": nb[f"G{r}"].value if nb[f"G{r}"].value != "" else None,
            "usd_reaction": nb[f"H{r}"].value or None, "gold_bias": nb[f"I{r}"].value or None,
            "covers": nb[f"L{r}"].value, "release_time": nb[f"M{r}"].value,
        })
    write("releases.json", rel, code)


if __name__ == "__main__":
    sys.exit(main())
