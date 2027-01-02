# xauusd-fundamental-analysis-summary

An Excel playbook that turns the XAUUSD (gold) fundamentals from a forex fundamental-analysis course into a trading bias for technical analysis. It also includes a Python script that fills the workbook with live data.

## Files

| File | What it is |
|---|---|
| `XAUUSD_Fundamental_to_Technical_Guide.xlsx` | The workbook. Yellow cells are inputs; green cells were filled by the updater. |
| `update_xauusd_workbook.py` | Downloads data from FRED, Yahoo Finance and the CFTC and fills most input cells. Adds a **Data Log** sheet. |
| `build_workbook.py` | Rebuilds the workbook from scratch with sample inputs. **Overwrites** the workbook in this folder. |
| `horizon_guide.py` | Adds the **Horizon Guide** sheet (how long short-term and long-term mean, and each factor's window). `build_workbook.py` uses it; run it alone to add the sheet to an existing workbook. |
| `daily_tracker.py` | Daily short-term trend tracker: gold's close, 1- and 5-day change, 10- and 20-day trend and a combined call, beside the system's short-term bias. Keeps the history in `history/daily_tracker.csv`, writes the workbook's **Daily Tracker** sheet and `dashboard_data/tracker.json`. For watching; it does not change the bias. Run after `export_dashboard_data.py`. |
| `export_dashboard_data.py` | Recalculates the workbook with LibreOffice and writes its results to `dashboard_data/` as JSON for the online dashboard. |
| `build_public_page.py`, `public/` | Builds `public/index.html`, a page with the week's numbers built in, from `dashboard_data/` and `public/template.html`, and `public/workbook.json`, every workbook sheet (calculated values and colours) shown as tabs on the page. Needs LibreOffice. |
| `dashboard/index.html` | A copy of the online dashboard's page, kept for reference. The live page is stored with the dashboard itself. |

## Workbook sheets

1. **Summary**: 9 fundamental drivers of gold, with how to use each on the chart.
2. **Short vs Long Term**: drivers split by how long their effect lasts.
3. **Horizon Guide**: how long short-term and long-term mean, each factor's window, and which charts to read them on.
4. **Driver Matrix**: 18 scenarios giving the effect on the USD, the XAUUSD bias and the chart action.
5. **Correlation Check**: USDX, AUD/USD, NZD/USD, USD/CHF, USD/CAD, EUR/USD, 10-year yield and EUR/JPY used to confirm a gold move.
6. **News Playbook**: US releases, consensus compared with actual, and the expected gold reaction.
7. **Bias Scorecard**: a weighted bias, with separate long-term and short-term scores.
8. **Conflict Resolver**: settles clashing signals by rank and price, and gives an action and position size.
9. **Daily Tracker**: gold's short-term trend each trading day (10- and 20-day), beside the system's short-term bias. Newest first, last 60 days.
10. **Trade Checklist**: yes/no checks before each trade.
11. **Data Log**: every value the updater wrote, with the numbers behind it and the source.

A **Horizon Guide** sheet defines the two horizons: short-term is minutes to a few days (each event scored only for a set number of days), long-term is weeks to months, sometimes years. It lists each short-term factor's score window and each long-term factor's look-back period, and which chart timeframes to read them on. Each sheet also has Horizon and "How long the effect lasts" columns. Blue means short-term, orange long-term, and purple both.

## Online dashboard

A private dashboard shows the week's plan, the long-term and short-term bias, the intermarket check, the factor scores, the US releases and a two-year chart of gold against the dollar:
https://claude.ai/artifact/M8YFf1e5u7QbcsmZWftzCp

It is private to its owner until shared. A scheduled task updates the workbook every Sunday at 19:47 UTC, runs `export_dashboard_data.py`, uploads the results to the dashboard and pushes the workbook here.

### Website

The public page is also published with GitHub Pages at
https://shinjumy95.github.io/xauusd-fundamental-analysis-summary/
by `.github/workflows/pages.yml`, which redeploys `public/index.html` and `public/workbook.json` each time the scheduled updates push new versions. Pages must be enabled once under Settings → Pages → Source: GitHub Actions.

### Public page

A simpler copy with the week's numbers built in, readable without signing in to Claude once its public link is turned on (Share on the page):
https://claude.ai/artifact/UcB17Mv4wfvn183wjPAUxh

It also shows every sheet of the workbook as tabs (read-only, with calculated values). The scheduled tasks rebuild it with `build_public_page.py` and republish it. Anyone with the link can read everything on it, including every workbook sheet.

## Updating with live data

```bash
pip install pandas requests yfinance openpyxl xlrd
```

```bash
python update_xauusd_workbook.py --dry-run
```

```bash
python update_xauusd_workbook.py
```

- Close the workbook in Excel first. A timestamped backup is saved before each update.
- No API keys are needed. Data sources:
  - **FRED**: yields, real yields, Fed funds, CPI, PCE, jobs, GDP, retail sales, UMich, trade balance.
  - **Yahoo Finance** (via `yfinance`): DXY, gold, FX pairs, VIX. If Yahoo is blocked or rate-limited, FX, the dollar index and VIX come from FRED instead, and gold from Stooq.
  - **CFTC**: the gold Commitments of Traders report.
  - **Forex Factory** weekly calendar feed: consensus forecasts and release times for this week's US releases.
  - **Federal Reserve** speeches feed: Fed speech tone, scored as hawkish minus dovish phrases across the past 7 days of Board speeches (+3 or more is hawkish, −3 or less dovish). The counts for each speech are in the Data Log.
  - **Geopolitical Risk index** (Caldara and Iacoviello, matteoiacoviello.com): geopolitics. The 7-day average against its 1-year average: 25% or more above and rising is escalating; 10% or more below and falling is calming. A shock (50% or more above) is scored by where the money went that week.
  - **US Treasury TIC data** via FRED (`FORTREASNET69995`): capital flows. Foreign net selling of US Treasuries supports gold; strong buying supports the dollar.
- **Gold's own trend** (gold against its 50-day average, with a 10-day slope test) is a long-term factor in the Bias Scorecard (weight 1.5) and the Conflict Resolver (rank 4, tier 2). It was added after `research/backtest_trend_length.py` found it a better signal than the intermarket check, whose weight in the Bias Scorecard was halved to 0.5.
- How consensus and actuals are handled:
  - Consensus (column E) and release time (column M) come from Forex Factory. The feed covers the current week only, so run the script at the start of each week and again after each release.
  - The Actual (column F) is filled only after the release time has passed and FRED has published the new period. Column L shows the period, or why it is still waiting.
  - Each short-term score expires after its reset window: FOMC and CPI/PCE 3 days, NFP 2 days, others 1 day.
  - Forex Factory limits how often its feed can be read. If the script reports that, wait about 5 minutes and run it again.
- Only the Trade Checklist is left for you to fill in. Fed speech tone, geopolitics and capital flows are scored automatically (see above).
- Use `--no-calendar` to skip Forex Factory and type the consensus yourself, or `--no-actuals` to leave the News Playbook alone.
- Thresholds and the choice of CPI or PCE series are set in the `CFG` block at the top of the script.
- Tested live on 1 January 2027: every source answered. The Stooq gold backup is blocked from cloud servers but should work from a home connection.

## Disclaimer

This is a personal study tool, not financial advice. The ranking, weights and thresholds are a suggested framework, not rules from the source course.
