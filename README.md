# xauusd-fundamental-analysis-summary

An Excel playbook that turns the XAUUSD (gold) fundamentals from a forex fundamental-analysis course into a trading bias for technical analysis. It also includes a Python script that fills the workbook with live data.

## Files

| File | What it is |
|---|---|
| `XAUUSD_Fundamental_to_Technical_Guide.xlsx` | The workbook. Yellow cells are inputs; green cells were filled by the updater. |
| `update_xauusd_workbook.py` | Downloads data from FRED, Yahoo Finance and the CFTC and fills most input cells. Adds a **Data Log** sheet. |
| `build_workbook.py` | Rebuilds the workbook from scratch with sample inputs. **Overwrites** the workbook in this folder. |

## Workbook sheets

1. **Summary**: 9 fundamental drivers of gold, with how to use each on the chart.
2. **Short vs Long Term**: drivers split by how long their effect lasts.
3. **Driver Matrix**: 18 scenarios giving the effect on the USD, the XAUUSD bias and the chart action.
4. **Correlation Check**: USDX, AUD/USD, NZD/USD, USD/CHF, USD/CAD, EUR/USD, 10-year yield and EUR/JPY used to confirm a gold move.
5. **News Playbook**: US releases, consensus compared with actual, and the expected gold reaction.
6. **Bias Scorecard**: a weighted bias, with separate long-term and short-term scores.
7. **Conflict Resolver**: settles clashing signals by rank and price, and gives an action and position size.
8. **Trade Checklist**: yes/no checks before each trade.

Each sheet has Horizon and "How long the effect lasts" columns. Blue means short-term, orange long-term, and purple both.

## Updating with live data

```bash
pip install pandas requests yfinance openpyxl
```

```bash
python update_xauusd_workbook.py --dry-run
```

```bash
python update_xauusd_workbook.py
```

- Close the workbook in Excel first. A timestamped backup is saved before each update.
- No API keys are needed. The data comes from FRED, the CFTC Commitments of Traders report, and Yahoo Finance (via `yfinance`).
- You still enter these by hand: consensus forecasts (from Forex Factory or Investing.com), the tone of Fed speeches, geopolitics, capital flows (US Treasury TIC data) and the Trade Checklist.
- Before you enter a consensus, check that News Playbook column L (the period each Actual covers) matches the release the consensus is for.
- Thresholds and the choice of CPI or PCE series are set in the `CFG` block at the top of the script.

The live downloads have not been tested yet. The script's logic was tested on simulated data.

## Disclaimer

This is a personal study tool, not financial advice. The ranking, weights and thresholds are a suggested framework, not rules from the source course.
