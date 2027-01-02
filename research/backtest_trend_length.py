#!/usr/bin/env python3
"""
Backtest: which moving-average length makes the best intermarket confirmation signal for gold?

Rebuilds the workbook's Correlation Check rule for each length (20, 50, 100, 200 days):
  a market is Up if price > its N-day average AND the average is higher than 10 days earlier,
  Down if the reverse, otherwise Flat; each market scores +1 / -1 for gold according to its
  relationship (positive or inverse), and the net score across the 7 markets is the signal.
Only data available on each day is used. The signal is compared with gold's return over the
next 5, 20 and 60 trading days.

    python research/backtest_trend_length.py
Writes research/trend_length_results.md and research/trend_length_results.csv.
"""
from pathlib import Path

import numpy as np
import pandas as pd
import yfinance as yf

HERE = Path(__file__).resolve().parent
START = "2010-01-01"
LENGTHS = [20, 50, 100, 200]
SLOPE = 10
HORIZONS = {"1 week": 5, "1 month": 20, "1 quarter": 60}
# market -> (Yahoo ticker, +1 if it moves with gold, -1 if against)
MARKETS = {
    "Dollar index": ("DX-Y.NYB", -1), "AUD/USD": ("AUDUSD=X", 1), "NZD/USD": ("NZDUSD=X", 1),
    "USD/CHF": ("USDCHF=X", -1), "USD/CAD": ("USDCAD=X", -1), "EUR/USD": ("EURUSD=X", 1),
    "US 10-year yield": ("^TNX", -1),
}


def closes(ticker):
    h = yf.Ticker(ticker).history(start=START, auto_adjust=False, timeout=30)
    s = h["Close"].dropna()
    s.index = s.index.tz_localize(None).normalize()
    return s[~s.index.duplicated()]


def trend(s, n):
    ma = s.rolling(n).mean()
    up = (s > ma) & (ma > ma.shift(SLOPE))
    down = (s < ma) & (ma < ma.shift(SLOPE))
    return up.astype(int) - down.astype(int)


def main():
    gold = closes("GC=F")
    px = {k: closes(t).reindex(gold.index).ffill(limit=3) for k, (t, _) in MARKETS.items()}
    fwd = {h: gold.shift(-d) / gold - 1 for h, d in HORIZONS.items()}
    rows = []
    split = gold.index[len(gold) // 2]
    for n in LENGTHS:
        net = sum(trend(px[k], n) * sign for k, (_, sign) in MARKETS.items())
        valid = net.index[net.notna()][max(LENGTHS) + SLOPE:]
        net = net.loc[valid]
        flips = (np.sign(net).diff().fillna(0) != 0).sum() / (len(net) / 252)
        for h, r in fwd.items():
            df = pd.DataFrame({"net": net, "ret": r}).dropna()
            for period, part in (("all", df), ("first half", df[df.index < split]), ("second half", df[df.index >= split])):
                bull, bear = part[part.net >= 1], part[part.net <= -1]
                hits = ((bull.ret > 0).sum() + (bear.ret < 0).sum()) / max(1, len(bull) + len(bear))
                rows.append({
                    "ma_days": n, "horizon": h, "period": period, "days": len(part),
                    "signal_share": (len(bull) + len(bear)) / len(part),
                    "hit_rate": hits,
                    "avg_ret_bull": bull.ret.mean(), "avg_ret_bear": bear.ret.mean(),
                    "spread": bull.ret.mean() - bear.ret.mean(),
                    "rank_corr": part.net.rank().corr(part.ret.rank()),  # Spearman without scipy
                    "flips_per_year": flips,
                })
    # baselines
    base = []
    gtrend = trend(gold, 50)
    for h, r in fwd.items():
        df = pd.DataFrame({"t": gtrend, "ret": r}).dropna().iloc[max(LENGTHS) + SLOPE:]
        up, dn = df[df.t > 0], df[df.t < 0]
        base.append({"horizon": h, "gold_up_share": (df.ret > 0).mean(),
                     "own_trend_hit": ((up.ret > 0).sum() + (dn.ret < 0).sum()) / max(1, len(up) + len(dn)),
                     "own_trend_spread": up.ret.mean() - dn.ret.mean()})
    res = pd.DataFrame(rows)
    res.to_csv(HERE / "trend_length_results.csv", index=False)
    b = pd.DataFrame(base)

    def pct(x):
        return f"{x * 100:+.2f}%" if pd.notna(x) else "—"

    lines = [f"# Moving-average length for the intermarket check\n",
             f"Daily data {gold.index[0].date()} to {gold.index[-1].date()} (Yahoo Finance), "
             f"signal = net score of 7 markets (+1 or more bullish, −1 or less bearish), slope test {SLOPE} days.\n"]
    for h in HORIZONS:
        lines.append(f"\n## Gold over the next {h}\n")
        lines.append("| Average | Hit rate | Bullish avg | Bearish avg | Spread | Rank corr. | Spread 1st half | Spread 2nd half | Days with a signal | Flips a year |")
        lines.append("|---|---|---|---|---|---|---|---|---|---|")
        for n in LENGTHS:
            a = res[(res.ma_days == n) & (res.horizon == h) & (res.period == "all")].iloc[0]
            f1 = res[(res.ma_days == n) & (res.horizon == h) & (res.period == "first half")].iloc[0]
            f2 = res[(res.ma_days == n) & (res.horizon == h) & (res.period == "second half")].iloc[0]
            lines.append(f"| {n}-day | {a.hit_rate:.1%} | {pct(a.avg_ret_bull)} | {pct(a.avg_ret_bear)} | {pct(a.spread)} | "
                         f"{a.rank_corr:+.3f} | {pct(f1.spread)} | {pct(f2.spread)} | {a.signal_share:.0%} | {a.flips_per_year:.0f} |")
        bb = b[b.horizon == h].iloc[0]
        lines.append(f"\nBaselines: gold rose over the next {h} on {bb.gold_up_share:.1%} of days; "
                     f"gold's own 50-day trend: hit rate {bb.own_trend_hit:.1%}, spread {pct(bb.own_trend_spread)}.")
    (HERE / "trend_length_results.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("\n".join(lines))


if __name__ == "__main__":
    main()
