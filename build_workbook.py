"""Regenerates XAUUSD_Fundamental_to_Technical_Guide.xlsx from scratch (sample inputs included).
Run: pip install openpyxl && python build_workbook.py
WARNING: overwrites the workbook in this folder, including any data you entered."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule

from pathlib import Path
OUT = str(Path(__file__).resolve().parent / "XAUUSD_Fundamental_to_Technical_Guide.xlsx")
wb = Workbook()

GOLD = "B8860B"
HDR_FILL = PatternFill("solid", fgColor="F4C2D4")  # pastel pink header
HDR_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=14, color=GOLD)
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="EBB9CB")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
BULL = PatternFill("solid", fgColor="C6EFCE")
BEAR = PatternFill("solid", fgColor="FFC7CE")
NEUT = PatternFill("solid", fgColor="FCE8EF")


def table(ws, start_row, headers, rows, widths):
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.fill, cell.font, cell.border = HDR_FILL, HDR_FONT, BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for r, row in enumerate(rows, start_row + 1):
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.alignment, cell.border = WRAP, BORDER
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + i)].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)


def title(ws, text, sub):
    ws["A1"] = text
    ws["A1"].font = TITLE_FONT
    ws["A2"] = sub
    ws["A2"].font = Font(italic=True, color="595959")


def color_bias(ws, rng):
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("Bullish",{rng.split(":")[0]}))'], fill=BULL))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("Bearish",{rng.split(":")[0]}))'], fill=BEAR))


# ---------------- 1. Summary ----------------
ws = wb.active
ws.title = "Summary"
title(ws, "XAUUSD — Fundamental Analysis Summary",
      "Source: 'Forex Fundamental Analysis' course PDF (170 pp). Gold-specific content: Gold Correlation (pp. 86-88), Intermarket Cheat Sheet (p. 107), USA profile 'What moves the USD' (p. 113+), CHF/AUD/NZD profiles.")
rows = [
    ("1", "Gold vs. the US dollar (core rule)",
     "Usually when the dollar moves up, gold falls, and vice-versa. XAUUSD is priced in dollars, so USD strength = XAUUSD down.",
     "Read the USD trend first (US Dollar Index / USDX). Favour longs on XAUUSD when USDX is in a downtrend, shorts when USDX is in an uptrend.",
     "Gold Correlation p.86; Cheat Sheet p.107"),
    ("2", "Inflation / loss of dollar value",
     "'Whenever the dollar is at risk of losing its value due to inflation, investors turn to gold for safety.' Gold keeps its intrinsic value. Rising gold = dollar losing appeal.",
     "Hot US inflation (CPI / PCE) that is NOT met with a hawkish Fed → look for bullish breakouts / buy pullbacks to support.",
     "USA profile – 'The Gold Rush'"),
    ("3", "Interest rates & Fed expectations",
     "Expected Fed hikes raise demand for dollar assets (bullish USD); expected cuts push money away from the dollar. Fed speeches drop hints. Real rate = nominal rate − expected inflation.",
     "Hawkish Fed/rising rate expectations → bearish XAUUSD bias (sell rallies into resistance). Dovish Fed/cuts → bullish bias (buy dips into support).",
     "Interest Rates 101; Monetary Policy; USA profile"),
    ("4", "US bond yields",
     "Rising US 10-year Treasury yield is dollar-bullish; falling yield is dollar-bearish. Check WHY yields move: rate expectations vs. 'flight to safety'.",
     "Falling 10Y yields support XAUUSD upside; rising yields pressure it. Use a yield chart as a filter for gold trend trades.",
     "The 411 on Bonds p.91"),
    ("5", "Risk sentiment / safe-haven flows (nuance)",
     "Traditional logic: in economic unrest, investors dump USD for gold. BUT the course notes the dynamics changed – in a crisis investors often run to the dollar as a safe haven; the reverse happens on signs of growth. In risk-on phases money also flows into gold & commodities and out of the low-yielding USD.",
     "Do not assume 'crisis = buy gold'. Confirm with price: if USD rallies hard in a panic, gold can drop. Watch EUR/JPY & stock indices as a risk barometer.",
     "Gold Correlation p.86; NZD profile; EUR/JPY barometer p.105"),
    ("6", "Correlated currency pairs",
     "AUD/USD ~80% historical correlation with gold (Australia = 3rd largest producer). CHF ~80% correlation (≈25% of Swiss money gold-backed) → USD/CHF moves opposite gold. Gold up → NZD/USD up, USD/CAD down, EUR/USD up ('anti-dollars').",
     "Use these pairs as confirmation: a gold breakout is stronger when AUD/USD & EUR/USD break up and USD/CHF & USD/CAD break down. Divergence = caution.",
     "Gold Correlation p.86-88; Cheat Sheet p.107"),
    ("7", "US economic data & news trading",
     "US news is the biggest mover (USD in ~90% of FX trades). Key reports: NFP, GDP, Retail Sales, CPI, PCE, UMich Sentiment, FOMC. Price reacts to ACTUAL vs CONSENSUS, not the headline alone ('buy the rumour, sell the news').",
     "Avoid fresh entries right before high-impact releases (spread widening, slippage, whipsaws). Trade the breakout of the pre-news range or wait for a retest.",
     "News & Market Data; Trading the News pp.49-63"),
    ("8", "Positioning / sentiment (COT)",
     "The weekly COT report (Fridays) shows speculator net positions. Extreme net long or net short often precedes a reversal – 'if everyone is long, who is left to buy?'.",
     "Use COT extremes on gold/USD futures as a longer-term reversal warning; combine with TA reversal patterns, divergence or broken trendlines.",
     "COT Report pp.35-48"),
    ("9", "Geopolitics",
     "War, natural disasters, political unrest and elections are worth watching, though usually smaller impact than data & central banks.",
     "Expect volatility spikes and gaps; widen stops / reduce size around major geopolitical events.",
     "Trading the News"),
]
table(ws, 4, ["#", "Fundamental driver", "What the article says", "How to apply it to technical analysis on XAUUSD", "Where in the PDF"],
      rows, [4, 26, 60, 60, 26])
r = 4 + len(rows) + 2
ws.cell(row=r, column=2, value="Workflow").font = Font(bold=True, color=GOLD)
steps = [
    "1) Fundamentals set the BIAS (which direction to favour) – use the 'Bias Scorecard' sheet.",
    "2) Technicals set the TIMING – entries at support/resistance, breakouts, trendlines, patterns.",
    "3) Correlated pairs & USDX CONFIRM the move – see 'Correlation Check'.",
    "4) The economic calendar sets the RISK window – see 'News Playbook'.",
    "Note: the PDF is a general forex course; gold is covered mainly through its intermarket correlations. Rows 3-4 apply the article's USD rules to gold via the inverse gold/USD relationship it describes.",
]
for i, s in enumerate(steps):
    c = ws.cell(row=r + 1 + i, column=2, value=s)
    ws.merge_cells(start_row=r + 1 + i, start_column=2, end_row=r + 1 + i, end_column=5)
    c.alignment = Alignment(wrap_text=True)
    ws.row_dimensions[r + 1 + i].height = 30 if i == 4 else 16

# ---------------- 2. Driver Matrix ----------------
ws = wb.create_sheet("Driver Matrix")
title(ws, "Fundamental Event → XAUUSD Bias → Technical Action", "Scenario table: what to expect and how to trade it on the chart")
rows = [
    ("Fed rate decision / guidance", "Hawkish (hike or hike signalled)", "Bullish USD", "Bearish", "Sell rallies into resistance / broken support; target next support."),
    ("Fed rate decision / guidance", "Dovish (cut or cut signalled)", "Bearish USD", "Bullish", "Buy pullbacks to support / trendline; look for breakout above range highs."),
    ("US CPI / PCE inflation", "Above consensus, Fed seen staying behind the curve", "Dollar losing value", "Bullish", "Gold as inflation hedge: trade bullish breakouts after the release candle closes."),
    ("US CPI / PCE inflation", "Above consensus, markets price faster hikes", "Bullish USD", "Bearish", "Watch yields & USDX reaction first; sell failed breakouts."),
    ("US CPI / PCE inflation", "Below consensus", "Bearish USD (cuts more likely)", "Bullish", "Buy dips to support."),
    ("Non-Farm Payrolls (NFP)", "Better than consensus", "Bullish USD", "Bearish", "Wait for first 15-30 min whipsaw; trade break of the post-news range."),
    ("Non-Farm Payrolls (NFP)", "Worse than consensus", "Bearish USD", "Bullish", "Same – trade range breakout with stop beyond the opposite side."),
    ("GDP / Retail Sales / UMich", "Better than consensus", "Bullish USD", "Bearish", "Lower-impact; use to confirm existing trend rather than to reverse it."),
    ("GDP / Retail Sales / UMich", "Worse than consensus", "Bearish USD", "Bullish", "Same as above."),
    ("Any report", "In line with consensus", "Already priced in", "Neutral / possible reversal", "'Buy the rumour, sell the news' – watch for profit-taking against the pre-news move."),
    ("US 10-year Treasury yield", "Rising (rate expectations)", "Bullish USD", "Bearish", "Use rising yields as a filter to skip gold longs."),
    ("US 10-year Treasury yield", "Falling", "Bearish USD", "Bullish", "Supports buying gold breakouts / dips."),
    ("Global risk-off / crisis", "Investors flee to USD", "Bullish USD", "Bearish to mixed", "Do not pre-buy gold on fear alone; wait for price to confirm (higher low / breakout)."),
    ("Global risk-off / crisis", "Investors dump USD for gold (traditional)", "Bearish USD", "Bullish", "Confirm via USDX falling and USD/CHF falling."),
    ("Risk-on / strong commodity demand", "Money into gold & commodities, out of low-yield USD", "Bearish USD", "Bullish", "AUD/USD & NZD/USD rising confirm; trend-follow on gold."),
    ("COT positioning", "Speculators at extreme net long gold", "—", "Bearish reversal risk", "Tighten stops; look for bearish divergence / double top."),
    ("COT positioning", "Speculators at extreme net short gold", "—", "Bullish reversal risk", "Look for bullish divergence / double bottom."),
    ("Geopolitical shock", "War, unrest, elections, disasters", "Uncertain", "Volatile", "Reduce size, widen stops, avoid trading into gaps."),
]
table(ws, 4, ["Fundamental factor", "Outcome / scenario", "Effect on USD", "XAUUSD bias", "Technical action"],
      rows, [28, 40, 24, 22, 60])
color_bias(ws, f"D5:D{4+len(rows)}")

# ---------------- 3. Correlation Check ----------------
ws = wb.create_sheet("Correlation Check")
title(ws, "Intermarket Confirmation for XAUUSD", "Enter the current trend of each market (Up / Down / Flat). The sheet reads what it implies for gold.")
rows = [
    ("US Dollar Index (USDX)", "Inverse", "Gold usually falls when the dollar rises.", "Gold Correlation p.86"),
    ("AUD/USD", "Positive (~80% historically)", "Australia is the 3rd largest gold producer.", "p.86 / p.107"),
    ("NZD/USD", "Positive", "New Zealand is also a large gold producer.", "p.107"),
    ("USD/CHF", "Inverse (CHF ~80% corr. with gold)", "~25% of Swiss money backed by gold reserves.", "p.88 / CHF profile"),
    ("USD/CAD", "Inverse", "Canada is a major gold producer; gold up → CAD bought.", "p.107"),
    ("EUR/USD", "Positive", "Gold and euro both act as 'anti-dollars'.", "p.107"),
    ("US 10-year Treasury yield", "Inverse", "Rising yield is dollar-bullish.", "p.91"),
    ("EUR/JPY / stock indices (risk)", "Context only", "Risk barometer: falling = risk-off; check if USD or gold gets the safe-haven flow.", "p.105"),
]
hdr = ["Market", "Relationship to gold", "Why (from article)", "Source", "Current trend (enter)", "Implied for XAUUSD", "Score"]
table(ws, 4, hdr, rows, [30, 28, 50, 20, 18, 20, 8])
dv = DataValidation(type="list", formula1='"Up,Down,Flat"', allow_blank=True)
ws.add_data_validation(dv)
first, last = 5, 4 + len(rows)
for r in range(first, last + 1):
    e = ws.cell(row=r, column=5)
    e.fill = INPUT_FILL
    dv.add(e)
    rel = f"B{r}"
    ws.cell(row=r, column=7, value=(
        f'=IF(OR(E{r}="",E{r}="Flat",LEFT({rel},7)="Context"),0,'
        f'IF(LEFT({rel},8)="Positive",IF(E{r}="Up",1,-1),IF(E{r}="Up",-1,1)))'))
    ws.cell(row=r, column=6, value=(
        f'=IF(E{r}="","",IF(G{r}>0,"Bullish",IF(G{r}<0,"Bearish","Neutral")))'))
    for c in (6, 7):
        ws.cell(row=r, column=c).border = BORDER
# sample inputs
for r, v in zip(range(first, last + 1), ["Down", "Up", "Up", "Down", "Flat", "Up", "Down", "Flat"]):
    ws.cell(row=r, column=5, value=v)
tr = last + 2
ws.cell(row=tr, column=5, value="Net score").font = Font(bold=True)
ws.cell(row=tr, column=7, value=f"=SUM(G{first}:G{last})").font = Font(bold=True)
ws.cell(row=tr + 1, column=5, value="Confirmation").font = Font(bold=True)
ws.cell(row=tr + 1, column=6, value=f'=IF(G{tr}>=3,"Bullish – strong",IF(G{tr}>=1,"Bullish – weak",IF(G{tr}<=-3,"Bearish – strong",IF(G{tr}<=-1,"Bearish – weak","Mixed / no confirmation"))))').font = Font(bold=True)
ws.merge_cells(start_row=tr + 1, start_column=6, end_row=tr + 1, end_column=7)
color_bias(ws, f"F{first}:F{tr+1}")
ws.cell(row=tr + 3, column=1, value="Yellow cells are inputs (sample values shown). Score: +1 supports gold up, −1 supports gold down. Divergence between gold and these markets = lower-quality setup.").font = Font(italic=True, color="595959")

# ---------------- 4. News Playbook ----------------
ws = wb.create_sheet("News Playbook")
title(ws, "US High-Impact News — XAUUSD Playbook", "Price reacts to ACTUAL vs CONSENSUS. Enter forecast & actual to get the expected gold reaction.")
rows = [
    ("FOMC rate decision & statement", "Fed funds rate (%)", "Higher", "Very high"),
    ("Fed Chair / official speeches", "Tone (enter 1 hawkish, -1 dovish)", "Higher", "High"),
    ("Non-Farm Payrolls (NFP)", "Jobs added (k)", "Higher", "Very high"),
    ("Unemployment rate", "%", "Lower", "High"),
    ("CPI (headline / core)", "% m/m or y/y", "Higher", "Very high"),
    ("PCE price index (Fed's preferred)", "% m/m or y/y", "Higher", "High"),
    ("GDP", "% q/q annualised", "Higher", "Medium-high"),
    ("Retail Sales (headline / core)", "% m/m", "Higher", "Medium-high"),
    ("UMich Consumer Sentiment", "Index", "Higher", "Medium"),
]
hdr = ["Release", "Unit", "USD-positive if…", "Impact", "Consensus (enter)", "Actual (enter)", "Surprise", "USD reaction", "Expected XAUUSD bias"]
table(ws, 4, hdr, rows, [32, 26, 16, 13, 16, 14, 11, 16, 22])
first, last = 5, 4 + len(rows)
samples = [(None, None), (None, None), (180, 230), (4.1, 4.0), (None, None), (None, None), (None, None), (None, None), (None, None)]
for r, (f, a) in zip(range(first, last + 1), samples):
    for c, v in ((5, f), (6, a)):
        cell = ws.cell(row=r, column=c, value=v)
        cell.fill = INPUT_FILL
    ws.cell(row=r, column=7, value=f'=IF(OR(E{r}="",F{r}=""),"",ROUND(F{r}-E{r},4))')
    ws.cell(row=r, column=8, value=(
        f'=IF(G{r}="","",IF(G{r}=0,"As expected",IF((G{r}>0)=(C{r}="Higher"),"USD stronger","USD weaker")))'))
    ws.cell(row=r, column=9, value=(
        f'=IF(H{r}="","",IF(H{r}="As expected","Neutral (priced in)",IF(H{r}="USD stronger","Bearish","Bullish")))'))
    for c in (7, 8, 9):
        ws.cell(row=r, column=c).border = BORDER
color_bias(ws, f"I{first}:I{last}")
tips_r = last + 2
ws.cell(row=tips_r, column=1, value="News-trading rules from the article").font = Font(bold=True, color=GOLD)
tips = [
    "• Bigger gap between actual and consensus = bigger move; 'as expected' is usually already priced in.",
    "• 'Buy the rumour, sell the news': the pre-news move can reverse on release as big players take profit.",
    "• Dangers: spreads widen, slippage, platform 'lock-out', and whipsaws (first move often reverses).",
    "• Directional bias: trade in the direction of a clear surprise. Non-directional: mark the pre-news range and trade the breakout either way.",
    "• Always have a plan and a stop before the release. Inflation reports & central bank talk move gold most; also watch geopolitics and stock markets.",
]
for i, t in enumerate(tips):
    ws.cell(row=tips_r + 1 + i, column=1, value=t)
    ws.merge_cells(start_row=tips_r + 1 + i, start_column=1, end_row=tips_r + 1 + i, end_column=9)
ws.cell(row=tips_r + 7, column=1, value="Sample values entered for NFP and Unemployment; replace with your own. For speeches enter consensus 0 and actual +1 (hawkish) or −1 (dovish).").font = Font(italic=True, color="595959")

# ---------------- 5. Bias Scorecard ----------------
ws = wb.create_sheet("Bias Scorecard")
title(ws, "XAUUSD Weekly Fundamental Bias Scorecard", "Score each factor: +1 = supports gold UP, 0 = neutral, −1 = supports gold DOWN. Weights are editable.")
rows = [
    ("USD trend (USDX)", "USDX falling = +1, rising = −1", 2),
    ("Fed policy expectations", "Dovish / cuts = +1, hawkish / hikes = −1", 2),
    ("US inflation (CPI/PCE) vs target", "Rising inflation eroding USD = +1, cooling = −1", 1.5),
    ("US 10Y Treasury yield", "Falling = +1, rising = −1", 1.5),
    ("US economic data surprises", "Weaker than consensus = +1, stronger = −1", 1),
    ("Risk sentiment / safe-haven flow", "Flows into gold = +1, flows into USD = −1", 1),
    ("Correlated pairs (from Correlation Check)", "Auto: sign of net confirmation score (weight halved: backtest found little edge)", 0.5),
    ("COT positioning", "Extreme net short (contrarian) = +1, extreme net long = −1", 0.5),
    ("Geopolitical risk", "Escalating = +1 (watch USD bid), calming = −1", 0.5),
    ("Gold's own trend (50-day)", "Gold above its rising 50-day avg = +1; below its falling avg = −1", 1.5),
]
hdr = ["Factor", "How to score", "Weight", "Score (−1/0/+1)", "Weighted"]
table(ws, 4, hdr, rows, [38, 52, 10, 16, 12])
first, last = 5, 4 + len(rows)
dv = DataValidation(type="list", formula1='"-1,0,1"', allow_blank=True)
ws.add_data_validation(dv)
samples = [1, 1, 0, 1, 0, -1, None, 0, 0, 0]
for r, s in zip(range(first, last + 1), samples):
    ws.cell(row=r, column=3).fill = INPUT_FILL
    d = ws.cell(row=r, column=4)
    if r == first + 6:
        d.value = "=SIGN('Correlation Check'!G14)"
    else:
        d.value = s
        d.fill = INPUT_FILL
        dv.add(d)
    ws.cell(row=r, column=5, value=f"=C{r}*D{r}").border = BORDER
sr = last + 2
labels = [
    ("Total weighted score", f"=SUM(E{first}:E{last})"),
    ("Max possible", f"=SUM(C{first}:C{last})"),
    ("Score % (−100% to +100%)", f"=IF(B{sr+1}=0,0,B{sr}/B{sr+1})"),
    ("FUNDAMENTAL BIAS", f'=IF(B{sr+2}>=0.3,"Bullish XAUUSD",IF(B{sr+2}<=-0.3,"Bearish XAUUSD","Neutral / range"))'),
    ("Technical plan", f'=IF(B{sr+2}>=0.3,"Look for BUY setups only: buy dips to support, bullish breakouts, higher lows. Skip shorts.",IF(B{sr+2}<=-0.3,"Look for SELL setups only: sell rallies to resistance, bearish breakdowns, lower highs. Skip longs.","No strong bias: trade the range (buy support / sell resistance) with smaller size, or stand aside."))'),
]
for i, (lab, f) in enumerate(labels):
    ws.cell(row=sr + i, column=1, value=lab).font = Font(bold=True)
    c = ws.cell(row=sr + i, column=2, value=f)
    c.font = Font(bold=True)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    if i < 3:
        ws.merge_cells(start_row=sr + i, start_column=2, end_row=sr + i, end_column=2)
ws.cell(row=sr + 2, column=2).number_format = "0%"
ws.merge_cells(start_row=sr + 4, start_column=2, end_row=sr + 4, end_column=5)
ws.row_dimensions[sr + 4].height = 32
color_bias(ws, f"B{sr+3}:B{sr+3}")
ws.cell(row=sr + 6, column=1, value="Sample scores entered; replace weekly. The 'Correlated pairs' row is pulled automatically from the Correlation Check sheet. Bias threshold ±30% is a suggestion — adjust to taste.").font = Font(italic=True, color="595959")

# ---------------- 6. Trade Checklist ----------------
ws = wb.create_sheet("Trade Checklist")
title(ws, "Pre-Trade Checklist — Combining Fundamentals with Technicals", "Tick each item before entering an XAUUSD trade")
rows = [
    ("Fundamental", "Does the trade direction match the Bias Scorecard and the Conflict Resolver action (and am I using its position size)?"),
    ("Fundamental", "Is the USDX trend moving opposite to my gold trade direction?"),
    ("Fundamental", "Are US yields / Fed expectations supportive (falling for longs, rising for shorts)?"),
    ("Intermarket", "Do AUD/USD, EUR/USD, USD/CHF, USD/CAD confirm (Correlation Check ≥ +1 for longs / ≤ −1 for shorts)?"),
    ("Sentiment", "Is COT positioning NOT at an extreme in my trade direction?"),
    ("News risk", "No high-impact US release (FOMC, NFP, CPI, PCE) in the next few hours — or I have a news plan?"),
    ("Technical", "Entry at a clear level: support/resistance, trendline, breakout + retest?"),
    ("Technical", "Stop-loss placed beyond structure, sized for gold's volatility?"),
    ("Risk", "Max risk acceptable per my risk management rules (article: always ask 'What is my risk?')?"),
]
hdr = ["Category", "Check", "Done? (Y/N)"]
table(ws, 4, hdr, rows, [16, 95, 14])
first, last = 5, 4 + len(rows)
dv = DataValidation(type="list", formula1='"Y,N"', allow_blank=True)
ws.add_data_validation(dv)
for r in range(first, last + 1):
    c = ws.cell(row=r, column=3)
    c.fill = INPUT_FILL
    dv.add(c)
ws.cell(row=last + 2, column=2, value="Checks passed").font = Font(bold=True)
ws.cell(row=last + 2, column=3, value=f'=COUNTIF(C{first}:C{last},"Y")&" / {len(rows)}"').font = Font(bold=True)
ws.cell(row=last + 3, column=2, value="Decision").font = Font(bold=True)
ws.cell(row=last + 3, column=3, value=f'=IF(COUNTIF(C{first}:C{last},"Y")={len(rows)},"TAKE TRADE",IF(COUNTIF(C{first}:C{last},"Y")>={len(rows)-2},"Reduce size","SKIP"))').font = Font(bold=True)
ws.conditional_formatting.add(f"C{last+3}", CellIsRule(operator="equal", formula=['"TAKE TRADE"'], fill=BULL))
ws.conditional_formatting.add(f"C{last+3}", CellIsRule(operator="equal", formula=['"SKIP"'], fill=BEAR))

# ---------------- 7. Short vs Long Term ----------------
ws = wb.create_sheet("Short vs Long Term", 1)
title(ws, "XAUUSD Fundamentals — Short-Term vs Long-Term Effect",
      "Short-term = minutes to days (event-driven volatility). Long-term = weeks to months (sets the trend). Based on 'Long-term Market Movers' (pp. 20-22), 'Trading the News' and COT sections.")
ST_FILL = PatternFill("solid", fgColor="DDEBF7")
LT_FILL = PatternFill("solid", fgColor="FCE4D6")
hdr = ["Horizon", "Fundamental factor", "How long the effect lasts", "Effect on XAUUSD", "How to use on the chart", "Timeframe to use", "Source in PDF"]
st_rows = [
    ("SHORT-TERM", "Non-Farm Payrolls (NFP) & unemployment rate", "Minutes to 1-2 days",
     "Better than consensus → USD up, gold down. Worse → gold up. Big spikes and whipsaws are common.",
     "Don't enter just before release. Mark the pre-news range, trade the breakout or the retest after the first candles settle.", "M5 – H1", "Trading the News pp.49-63"),
    ("SHORT-TERM", "CPI / PCE inflation release (surprise vs consensus)", "Hours to a few days",
     "Surprise moves gold fast. Direction depends on whether the market expects the Fed to respond (hawkish = gold down).",
     "Wait for the release candle to close, then trade in the direction of the surprise with a stop beyond the candle.", "M15 – H4", "Trading the News; USA profile"),
    ("SHORT-TERM", "FOMC decision, statement & press conference", "Hours to days (can start a longer move)",
     "Surprise hawkish = gold down; surprise dovish = gold up. 'As expected' is often already priced in.",
     "Reduce size into the event; trade the post-FOMC breakout. If it shifts the rate path, move it to the long-term column.", "M15 – H4", "Monetary Policy; Trading the News"),
    ("SHORT-TERM", "Fed officials' speeches / hints", "Hours to a day",
     "Hawkish hints lift USD, pressure gold; dovish hints do the opposite.",
     "Expect spikes during speeches; avoid tight stops at those times.", "M5 – H1", "USA profile – 'Rumors on the Interest Rate Grapevine'"),
    ("SHORT-TERM", "GDP, Retail Sales, UMich Sentiment", "Minutes to 1 day",
     "Smaller moves than NFP/CPI; same logic: stronger US data = gold down.",
     "Use to confirm the existing trend rather than to call a reversal.", "M15 – H1", "News & Market Data; USA profile"),
    ("SHORT-TERM", "'Buy the rumour, sell the news' reaction", "Minutes to hours",
     "When data matches consensus, the move before the news can reverse as big players take profit.",
     "After an 'as expected' release, watch for reversal candles against the pre-news move.", "M5 – H1", "Trading the News"),
    ("SHORT-TERM", "Geopolitical shocks (war, unrest, elections, disasters)", "Hours to days (longer if the crisis persists)",
     "Volatility spikes. Gold may rise as a safe haven OR fall if investors rush into the USD.",
     "Reduce size, widen stops, don't trade into gaps; wait for price to confirm direction.", "H1 – D1", "Trading the News; Gold Correlation p.86"),
    ("SHORT-TERM", "Daily risk sentiment (stocks, EUR/JPY)", "Intraday to days",
     "Risk-off days can lift the USD; risk-on days can send money into gold & commodities.",
     "Check EUR/JPY / stock indices before intraday gold trades.", "M15 – H4", "EUR/JPY barometer p.105"),
]
lt_rows = [
    ("LONG-TERM", "Interest-rate cycle & Fed policy direction", "Months to years",
     "A hiking cycle supports the USD and weighs on gold; a cutting cycle weakens the USD and supports gold.",
     "Sets the main trend bias. Trade only in the direction of the D1/W1 trend that the rate cycle supports.", "D1 – W1", "Interest Rates 101; Monetary Policy"),
    ("LONG-TERM", "Inflation trend (vs central bank target)", "Months to years",
     "Persistent inflation eroding the dollar → investors turn to gold for safety (long-term gold bullish).",
     "Use as a structural bias; buy pullbacks to weekly support in an inflationary regime.", "D1 – W1", "USA profile – 'The Gold Rush'; Interest Rates 101"),
    ("LONG-TERM", "Real interest rate (nominal rate − expected inflation)", "Months",
     "Falling real rates make holding gold more attractive; rising real rates make it less attractive. (Applied to gold from the article's formula.)",
     "Use as a trend filter on the daily chart.", "D1 – W1", "Interest Rates 101 (formula)"),
    ("LONG-TERM", "US bond-yield trend & yield differentials", "Weeks to months",
     "A sustained rise in the US 10Y yield is dollar-bullish (gold bearish); sustained fall is gold-bullish. Money leaves US bonds when foreign yields rise faster.",
     "Compare the 10Y yield trend with gold's weekly trend; trade with them when they agree.", "D1 – W1", "411 on Bonds p.91; USA profile"),
    ("LONG-TERM", "US economic growth & outlook", "Months to years",
     "Strong US growth attracts investment into USD (gold bearish); weakening outlook weakens USD (gold bullish).",
     "Defines the broad regime; combine with trend structure (higher highs / lower lows) on the weekly chart.", "W1 – MN", "Long-term Market Movers p.20"),
    ("LONG-TERM", "Capital flows into / out of the US", "Months to years",
     "Positive US capital-flow balance raises USD demand (gold bearish); outflows weaken the USD (gold bullish).",
     "Background bias only; not a timing tool.", "W1 – MN", "Long-term Market Movers p.20; USA profile"),
    ("LONG-TERM", "US trade balance (deficit / surplus)", "Months to years",
     "Persistent US trade deficit tends to push the USD down over time (supportive for gold).",
     "Background bias only.", "W1 – MN", "Long-term Market Movers p.21"),
    ("LONG-TERM", "USD long-term trend (US Dollar Index)", "Months",
     "Gold's long-term trend usually runs opposite to the USDX trend.",
     "Draw trendlines on the weekly USDX; a USDX breakdown supports a gold breakout.", "D1 – W1", "US Dollar Index pp.73-84; Gold Correlation"),
    ("LONG-TERM", "COT positioning extremes", "Weeks to months (weekly data)",
     "Extreme net long or net short positioning often comes before a major reversal.",
     "Use for swing/position trades: combine with weekly reversal patterns or divergence.", "D1 – W1", "COT Report pp.35-48"),
    ("LONG-TERM", "Producer & reserve links (AUD, CHF, CAD, NZD)", "Ongoing (structural)",
     "Australia, Canada and NZ produce gold; ~25% of Swiss money is gold-backed. These links keep the correlations stable over time.",
     "Use correlated pairs' weekly trends to confirm gold's weekly trend.", "D1 – W1", "Gold Correlation pp.86-88; Cheat Sheet p.107"),
]
table(ws, 4, hdr, st_rows + lt_rows, [13, 36, 20, 48, 48, 12, 28])
for i in range(len(st_rows) + len(lt_rows)):
    r = 5 + i
    fill = ST_FILL if i < len(st_rows) else LT_FILL
    for c in range(1, 8):
        ws.cell(row=r, column=c).fill = fill
    ws.cell(row=r, column=1).font = Font(bold=True)
r = 5 + len(st_rows) + len(lt_rows) + 1
ws.cell(row=r, column=1, value="How to combine them").font = Font(bold=True, color=GOLD)
for i, t in enumerate([
    "1) LONG-TERM factors decide the main direction (trend bias) — read them on the Daily / Weekly chart.",
    "2) SHORT-TERM factors decide timing and risk — enter on H1/H4 pullbacks in the long-term direction, away from big news.",
    "3) A short-term news spike AGAINST the long-term trend is often a chance to enter WITH the trend at a better price, once it stalls at support/resistance.",
    "4) If a short-term event changes the long-term picture (e.g. a Fed pivot from hikes to cuts), update the long-term bias in the Bias Scorecard.",
]):
    ws.cell(row=r + 1 + i, column=1, value=t)
    ws.merge_cells(start_row=r + 1 + i, start_column=1, end_row=r + 1 + i, end_column=7)
ws.cell(row=r + 6, column=1, value="Blue rows = short-term, orange rows = long-term. Durations are typical guides, not fixed rules.").font = Font(italic=True, color="595959")

# ---------------- 8. Conflict Resolver ----------------
ws = wb.create_sheet("Conflict Resolver", 6)
title(ws, "Conflict Resolver — Long-Term vs Short-Term Bias",
      "Score long-term and short-term separately. Ranking + price tie-breaker settle clashes; the matrix turns the two biases into an action and position size.")
for col, w in zip("ABCDEFG", [7, 38, 52, 9, 12, 12, 30]):
    ws.column_dimensions[col].width = w
SEC_FONT = Font(bold=True, size=12, color=GOLD)
BOLD = Font(bold=True)


def hdr_row(r, labels):
    for c, h in enumerate(labels, 1):
        cell = ws.cell(row=r, column=c, value=h)
        cell.fill, cell.font, cell.border = HDR_FILL, HDR_FONT, BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center")


score_dv = DataValidation(type="list", formula1='"-1,0,1"', allow_blank=True)
ws.add_data_validation(score_dv)

# --- A. Long-term ---
ws.cell(row=4, column=1, value="A. LONG-TERM BIAS (sets direction) — review weekly").font = SEC_FONT
hdr_row(5, ["Rank", "Factor", "How to score (+1 = gold-bullish, −1 = gold-bearish, 0 = neutral)", "Weight", "Score", "Weighted", "Tier"])
lt = [
    (1, "Fed rate cycle", "Cutting / cuts priced in = +1; hiking / hikes priced in = −1", 3, 1, "Tier 1"),
    (2, "Real yield trend (10Y TIPS, FRED DFII10)", "Falling = +1; rising = −1. Settles inflation-vs-Fed clashes", 3, 1, "Tier 1"),
    (3, "US dollar trend (weekly DXY)", "DXY below falling 50-week avg = +1; above rising avg = −1", 2, -1, "Tier 1"),
    (4, "Gold's own trend (daily, 50-day)", "Gold above its rising 50-day avg = +1; below its falling avg = −1", 1.5, 0, "Tier 2"),
    (5, "Inflation trend vs 2% target", "Rising & Fed not reacting = +1; cooling or Fed hawkish = −1", 1.5, 1, "Tier 2"),
    (6, "US 10Y nominal yield trend", "Falling = +1; rising = −1", 1.5, 0, "Tier 2"),
    (7, "US growth outlook", "Weakening = +1; strengthening = −1", 1, 0, "Tier 3"),
    (8, "Capital flows into US (TIC data)", "Net outflows = +1; strong inflows = −1", 0.5, 0, "Tier 3"),
    (9, "US trade balance", "Widening deficit = +1; narrowing = −1", 0.5, 0, "Tier 3"),
]
r0 = 6
for i, (rk, f, how, w, s, tier) in enumerate(lt):
    r = r0 + i
    for c, v in enumerate([rk, f, how, w, s, None, tier], 1):
        cell = ws.cell(row=r, column=c, value=v)
        cell.border, cell.alignment = BORDER, WRAP
    ws.cell(row=r, column=4).fill = INPUT_FILL
    ws.cell(row=r, column=5).fill = INPUT_FILL
    score_dv.add(ws.cell(row=r, column=5))
    ws.cell(row=r, column=6, value=f"=D{r}*E{r}")
lt_last = r0 + len(lt) - 1
r = lt_last + 2
LT_CLASH, LT_TB, LT_PCT, LT_BIAS, LT_WHY, COT = r, r + 1, r + 2, r + 3, r + 4, r + 5
ws.cell(row=LT_CLASH, column=2, value="Tier-1 clash? (ranks 1-3 disagree)").font = BOLD
ws.cell(row=LT_CLASH, column=3, value=f'=IF(AND(COUNTIF(E{r0}:E{r0+2},1)>0,COUNTIF(E{r0}:E{r0+2},-1)>0),"YES – price tie-breaker decides","No")')
ws.cell(row=LT_TB, column=2, value="Price tie-breaker: weekly gold structure break (enter)").font = BOLD
tb = ws.cell(row=LT_TB, column=3, value="Up")
tb.fill = INPUT_FILL
tb_dv = DataValidation(type="list", formula1='"Up,Down,None"', allow_blank=True)
ws.add_data_validation(tb_dv)
tb_dv.add(tb)
ws.cell(row=LT_PCT, column=2, value="Long-term weighted score %").font = BOLD
c = ws.cell(row=LT_PCT, column=3, value=f"=IF(SUM(D{r0}:D{lt_last})=0,0,SUM(F{r0}:F{lt_last})/SUM(D{r0}:D{lt_last}))")
c.number_format = "0%"
c.alignment = Alignment(horizontal="left")
ws.cell(row=LT_BIAS, column=2, value="LONG-TERM BIAS").font = Font(bold=True, size=12)
ws.cell(row=LT_BIAS, column=3, value=(
    f'=IF(LEFT(C{LT_CLASH},3)="YES",IF(C{LT_TB}="Up","Bullish",IF(C{LT_TB}="Down","Bearish","Neutral")),'
    f'IF(C{LT_PCT}>=0.3,"Bullish",IF(C{LT_PCT}<=-0.3,"Bearish","Neutral")))')).font = Font(bold=True, size=12)
ws.cell(row=LT_WHY, column=2, value="Why").font = BOLD
ws.cell(row=LT_WHY, column=3, value=(
    f'=IF(LEFT(C{LT_CLASH},3)="YES",IF(C{LT_TB}="None","Top-tier factors clash and price has not broken out: stay neutral until it does.",'
    f'"Top-tier factors clash; weekly price break ("&C{LT_TB}&") decides the direction."),'
    f'IF(ABS(C{LT_PCT})<0.3,"Factors too mixed (score within ±30%): no long-term edge.","Weighted factors agree enough to set a direction."))'))
ws.cell(row=LT_WHY, column=3).alignment = WRAP
ws.row_dimensions[LT_WHY].height = 30
ws.cell(row=COT, column=2, value="COT positioning, managed money (enter) — warning only").font = BOLD
cot = ws.cell(row=COT, column=3, value="Normal")
cot.fill = INPUT_FILL
cot_dv = DataValidation(type="list", formula1='"Normal,Extreme net long,Extreme net short"', allow_blank=True)
ws.add_data_validation(cot_dv)
cot_dv.add(cot)
color_bias(ws, f"C{LT_BIAS}:C{LT_BIAS}")

# --- B. Short-term ---
s_hdr = COT + 2
ws.cell(row=s_hdr, column=1, value="B. SHORT-TERM BIAS (sets timing) — update after each event; reset to 0 after 1-3 days").font = SEC_FONT
hdr_row(s_hdr + 1, ["Rank", "Event (highest rank wins)", "How to score (vs consensus; 'as expected' = 0)", "Weight", "Score", "Active rank", "Note"])
st = [
    (1, "FOMC decision / statement / presser", "Dovish surprise = +1; hawkish surprise = −1", 5, 0),
    (2, "CPI / PCE inflation", "Cooler than consensus = +1; hotter = −1 (if Fed seen reacting)", 4, -1),
    (3, "Non-Farm Payrolls / unemployment", "Weaker than consensus = +1; stronger = −1", 3, 1),
    (4, "GDP / Retail Sales / UMich", "Weaker = +1; stronger = −1", 2, 0),
    (5, "Fed officials' speeches", "Dovish = +1; hawkish = −1", 1, 0),
    (6, "Geopolitical shock", "Money flowing to gold = +1; to USD = −1", 1, 0),
    (7, "Daily risk sentiment", "VIX up & gold up = +1; VIX up & DXY up = −1", 1, 0),
]
s0 = s_hdr + 2
for i, (rk, ev, how, w, s) in enumerate(st):
    r = s0 + i
    for c, v in enumerate([rk, ev, how, w, s], 1):
        cell = ws.cell(row=r, column=c, value=v)
        cell.border, cell.alignment = BORDER, WRAP
    ws.cell(row=r, column=5).fill = INPUT_FILL
    score_dv.add(ws.cell(row=r, column=5))
    ws.cell(row=r, column=6, value=f'=IF(AND(E{r}<>"",E{r}<>0),A{r},"")').border = BORDER
    ws.cell(row=r, column=7, value=f'=IF(F{r}="","",IF(F{r}=MIN($F${s0}:$F${s0+len(st)-1}),"◀ dominant","overridden"))').border = BORDER
s_last = s0 + len(st) - 1
r = s_last + 2
DOM, ST_CLASH, ST_BIAS = r, r + 1, r + 2
ws.cell(row=DOM, column=2, value="Dominant event").font = BOLD
ws.cell(row=DOM, column=3, value=f'=IF(MIN(F{s0}:F{s_last})=0,"None",INDEX(B{s0}:B{s_last},MATCH(MIN(F{s0}:F{s_last}),F{s0}:F{s_last},0)))')
ws.cell(row=ST_CLASH, column=2, value="Short-term clash?").font = BOLD
ws.cell(row=ST_CLASH, column=3, value=f'=IF(AND(COUNTIF(E{s0}:E{s_last},1)>0,COUNTIF(E{s0}:E{s_last},-1)>0),"YES – higher-ranked event overrides lower ones","No")')
ws.cell(row=ST_BIAS, column=2, value="SHORT-TERM BIAS").font = Font(bold=True, size=12)
ws.cell(row=ST_BIAS, column=3, value=(
    f'=IF(C{DOM}="None","Neutral",IF(INDEX(E{s0}:E{s_last},MATCH(MIN(F{s0}:F{s_last}),F{s0}:F{s_last},0))>0,"Bullish","Bearish"))')).font = Font(bold=True, size=12)
color_bias(ws, f"C{ST_BIAS}:C{ST_BIAS}")

# --- C. Decision ---
d_hdr = ST_BIAS + 2
ws.cell(row=d_hdr, column=1, value="C. DECISION (long-term sets direction, short-term sets entry)").font = SEC_FONT
DIR, ACT, SIZE, COTW = d_hdr + 1, d_hdr + 2, d_hdr + 3, d_hdr + 4
lk_start = COTW + 12  # lookup table location (below reference table)
combos = [
    ("Bullish", "Bullish", "BUY: breakouts and pullbacks", 1),
    ("Bullish", "Neutral", "BUY: pullbacks to support", 0.75),
    ("Bullish", "Bearish", "WAIT: let the drop stall at support, then buy", 0.5),
    ("Bearish", "Bearish", "SELL: breakdowns and rallies", 1),
    ("Bearish", "Neutral", "SELL: rallies to resistance", 0.75),
    ("Bearish", "Bullish", "WAIT: let the rally stall at resistance, then sell", 0.5),
    ("Neutral", "Bullish", "Intraday LONGS only, quick profits", 0.25),
    ("Neutral", "Bearish", "Intraday SHORTS only, quick profits", 0.25),
    ("Neutral", "Neutral", "STAND ASIDE (or small range trades)", 0),
]
lk_end = lk_start + len(combos)
key = f'C{LT_BIAS}&"|"&C{ST_BIAS}'
ws.cell(row=DIR, column=2, value="Trade direction").font = BOLD
ws.cell(row=DIR, column=3, value=f'=IF(C{LT_BIAS}<>"Neutral",C{LT_BIAS},C{ST_BIAS})')
ws.cell(row=ACT, column=2, value="ACTION").font = Font(bold=True, size=12)
ws.cell(row=ACT, column=3, value=f"=INDEX(D{lk_start+1}:D{lk_end},MATCH({key},A{lk_start+1}:A{lk_end},0))").font = Font(bold=True, size=12)
ws.cell(row=SIZE, column=2, value="Position size (% of normal)").font = BOLD
c = ws.cell(row=SIZE, column=3, value=f"=INDEX(E{lk_start+1}:E{lk_end},MATCH({key},A{lk_start+1}:A{lk_end},0))")
c.number_format = "0%"
c.font = Font(bold=True, size=12)
c.alignment = Alignment(horizontal="left")
ws.cell(row=COTW, column=2, value="COT check").font = BOLD
ws.cell(row=COTW, column=3, value=(
    f'=IF(OR(AND(C{COT}="Extreme net long",C{DIR}="Bullish"),AND(C{COT}="Extreme net short",C{DIR}="Bearish")),'
    f'"Crowded in your direction: do not chase, enter only deep pullbacks, tighten stops.",'
    f'IF(OR(AND(C{COT}="Extreme net long",C{DIR}="Bearish"),AND(C{COT}="Extreme net short",C{DIR}="Bullish")),'
    f'"Crowd is on the other side: supports a reversal in your favour.","No positioning warning."))'))
ws.cell(row=COTW, column=3).alignment = WRAP
ws.row_dimensions[COTW].height = 30
color_bias(ws, f"C{DIR}:C{DIR}")
for rr in (ACT, SIZE):
    ws.cell(row=rr, column=3).fill = PatternFill("solid", fgColor="FFF2CC")

# --- D. Reference: common clashes ---
ref = COTW + 2
ws.cell(row=ref, column=1, value="D. COMMON CLASHES AND HOW TO SETTLE THEM").font = SEC_FONT
hdr_row(ref + 1, ["", "Clash", "Resolution", "", "", "", ""])
clashes = [
    ("Inflation rising (bullish) vs Fed hiking (bearish)", "Check the real yield (rank 2). Fed outpacing inflation → real yield up → bearish; inflation outrunning the Fed → bullish."),
    ("Fed cutting (bullish) vs DXY rising (bearish)", "The dollar is relative (others may cut more / US growing faster). Tier-1 clash → follow the weekly price break."),
    ("Fundamentals bullish vs COT extreme net long", "Keep the bias; don't chase. Buy only deep pullbacks, tighten stops (see COT check)."),
    ("Crisis: gold and USD both safe havens", "Article: money often runs to the USD first. Score 'Geopolitical shock' by where price shows the flow went."),
    ("Strong NFP vs soft CPI in the same week", "Higher-ranked event wins: CPI (rank 2) beats NFP (rank 3)."),
    ("Mixed report (strong jobs, weak wages)", "Market usually follows the part the Fed cares about (inflation / wages). Wait 15-30 min, trade the range break."),
    ("Short-term bearish vs long-term bullish", "Treat the drop as a pullback: wait for support to hold, then buy at half size."),
]
for i, (a, b) in enumerate(clashes):
    rr = ref + 2 + i
    ws.cell(row=rr, column=2, value=a).alignment = WRAP
    cc = ws.cell(row=rr, column=3, value=b)
    cc.alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=7)
    ws.row_dimensions[rr].height = 32
    for col in range(2, 8):
        ws.cell(row=rr, column=col).border = BORDER
ref_end = ref + 2 + len(clashes) - 1
assert ref_end < lk_start - 1, (ref_end, lk_start)

# --- E. Lookup matrix ---
ws.cell(row=lk_start - 1, column=1, value="E. DECISION MATRIX (used by section C; bearish rows mirror bullish)").font = SEC_FONT
hdr_row(lk_start, ["Key", "Long-term bias", "Short-term bias", "Action", "Size", "", ""])
ws.column_dimensions["A"].width = 17
for i, (l, s, a, z) in enumerate(combos):
    rr = lk_start + 1 + i
    for col, v in enumerate([f"{l}|{s}", l, s, a, z], 1):
        cell = ws.cell(row=rr, column=col, value=v)
        cell.border = BORDER
    ws.cell(row=rr, column=5).number_format = "0%"
ws.cell(row=lk_end + 2, column=1, value="Sample inputs show a Tier-1 clash settled by price (long-term Bullish) and CPI overriding NFP (short-term Bearish) → wait for support, half size. Ranking, weights and ±30% threshold are a suggested framework, not rules from the PDF.").font = Font(italic=True, color="595959")
ws.freeze_panes = "A4"

# ---------------- Horizon / duration columns across sheets ----------------
from openpyxl.utils import get_column_letter
BOTH_FILL = PatternFill("solid", fgColor="E4DFEC")
ST, LT, BO = "Short-term", "Long-term", "Both"
HFILL = {ST: ST_FILL, LT: LT_FILL, BO: BOTH_FILL}


def add_horizon(sheet, hdr_r, first_r, data, col, headers=("Horizon", "How long the effect lasts"), widths=(13, 34)):
    """data: list of (horizon, duration) or horizon strings; writes into columns starting at col."""
    for j, h in enumerate(headers):
        cell = sheet.cell(row=hdr_r, column=col + j, value=h)
        cell.fill, cell.font, cell.border = HDR_FILL, HDR_FONT, BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        sheet.column_dimensions[get_column_letter(col + j)].width = widths[j]
    for i, row in enumerate(data):
        vals = row if isinstance(row, tuple) else (row,)
        for j, v in enumerate(vals):
            cell = sheet.cell(row=first_r + i, column=col + j, value=v)
            cell.border, cell.alignment = BORDER, WRAP
        hc = sheet.cell(row=first_r + i, column=col)
        hc.fill = HFILL[vals[0]]
        hc.font = BOLD


# Summary (A-E → F,G)
add_horizon(wb["Summary"], 4, 5, [
    (BO, "News days: hours–days. USD trend: weeks–months"),
    (BO, "Release: hours–2 days. Inflation trend: months–years"),
    (BO, "Decision / speech: hours–days. Rate cycle: months–years"),
    (LT, "Weeks–months (daily swings are noise)"),
    (ST, "Intraday–days; weeks if a crisis persists"),
    (LT, "Structural / ongoing; can break for days–weeks"),
    (ST, "Minutes–1-2 days"),
    (LT, "Weeks–months"),
    (ST, "Hours–days; longer if it escalates"),
], 6)

# Driver Matrix (A-E → F,G)
add_horizon(wb["Driver Matrix"], 4, 5, [
    (BO, "Hours–days; months if it shifts the rate path"),
    (BO, "Hours–days; months if it shifts the rate path"),
    (BO, "Hours–days; months if inflation persists"),
    (ST, "Hours–days; longer if the Fed follows through"),
    (ST, "Hours–days"),
    (ST, "Minutes–1-2 days"),
    (ST, "Minutes–1-2 days"),
    (ST, "Minutes–1 day"),
    (ST, "Minutes–1 day"),
    (ST, "Minutes–hours"),
    (LT, "Weeks–months"),
    (LT, "Weeks–months"),
    (ST, "Days–weeks, while the panic lasts"),
    (ST, "Days–weeks, while the panic lasts"),
    (LT, "Weeks–months"),
    (LT, "Weeks–months (until positioning unwinds)"),
    (LT, "Weeks–months (until positioning unwinds)"),
    (ST, "Hours–days; longer if it escalates"),
], 6)

# Correlation Check (A-G → H,I)
add_horizon(wb["Correlation Check"], 4, 5, [
    (BO, "Daily moves: intraday. Trend: weeks–months"),
    (LT, "Structural; can break for days–weeks"),
    (LT, "Structural; can break for days–weeks"),
    (LT, "Structural; can break for days–weeks"),
    (LT, "Structural; can break for days–weeks"),
    (LT, "Structural; can break for days–weeks"),
    (LT, "Weeks–months"),
    (ST, "Intraday–days"),
], 8)

# News Playbook (A-I → J,K)
add_horizon(wb["News Playbook"], 4, 5, [
    (BO, "Hours–days; months if the rate path changes"),
    (ST, "Hours–1 day"),
    (ST, "Minutes–1-2 days"),
    (ST, "Minutes–1-2 days"),
    (BO, "Hours–days; months if the trend persists"),
    (BO, "Hours–days; shapes the Fed path over months"),
    (ST, "Minutes–1 day; the trend feeds the long-term outlook"),
    (ST, "Minutes–1 day"),
    (ST, "Minutes–hours"),
], 10)

# Bias Scorecard (A-E → F,G) + long/short subtotals
bs = wb["Bias Scorecard"]
add_horizon(bs, 4, 5, [
    (LT, "Weeks–months"),
    (LT, "Months (re-priced at each FOMC)"),
    (LT, "Months–years"),
    (LT, "Weeks–months"),
    (ST, "Days"),
    (ST, "Days–weeks"),
    (LT, "Weeks (50-day trend rule)"),
    (LT, "Weeks–months"),
    (ST, "Days; longer if it escalates"),
    (LT, "Weeks (50-day trend rule)"),
], 6)
for k, (lab, hz) in enumerate([("Long-term score %", LT), ("Short-term score %", ST)]):
    rr = 15 + k
    bs.cell(row=rr, column=6, value=lab).font = BOLD
    c = bs.cell(row=rr, column=7, value=f'=IF(SUMIF(F5:F14,"{hz}",C5:C14)=0,0,SUMIF(F5:F14,"{hz}",E5:E14)/SUMIF(F5:F14,"{hz}",C5:C14))')
    c.number_format = "0%"
    c.font = BOLD
    c.alignment = Alignment(horizontal="left")
bs.cell(row=17, column=6, value="Long vs short clash?").font = BOLD
bs.cell(row=17, column=7, value='=IF(AND(ABS(G15)>=0.3,ABS(G16)>=0.3,G15*G16<0),"YES – use Conflict Resolver",IF(G15*G16<0,"Mild disagreement","No"))').font = BOLD

# Conflict Resolver (A-G → H), long-term rows 6-14, short-term rows s0..s_last
cr = wb["Conflict Resolver"]
add_horizon(cr, 5, r0, [(LT, d) for d in [
    "Months–years", "Weeks–months", "Weeks–months", "Weeks–months", "Months–years",
    "Weeks–months", "Months–years", "Months–years", "Months–years"]], 8,
    headers=("Horizon", "How long the effect lasts"), widths=(12, 30))
add_horizon(cr, s_hdr + 1, s0, [
    (BO, "Hours–days; months if the rate path shifts → also update long-term"),
    (ST, "Hours–days (reset after ~2-3 days)"),
    (ST, "Minutes–1-2 days (reset after ~2 days)"),
    (ST, "Minutes–1 day (reset next day)"),
    (ST, "Hours–1 day (reset next day)"),
    (ST, "Hours–days; longer if it escalates"),
    (ST, "Intraday–days"),
], 8, headers=("Horizon", "How long the effect lasts"), widths=(12, 30))

# Trade Checklist (A-C → D)
add_horizon(wb["Trade Checklist"], 4, 5, [LT, LT, LT, LT, LT, ST, ST, ST, BO], 4,
            headers=("Horizon",), widths=(13,))

# legend on each updated sheet
for name, rr in [("Summary", 2), ("Driver Matrix", 2), ("Correlation Check", 2), ("News Playbook", 2),
                 ("Bias Scorecard", 2), ("Conflict Resolver", 2), ("Trade Checklist", 2)]:
    sh = wb[name]
    sh.cell(row=3, column=1, value="Horizon colours: blue = Short-term (minutes–days), orange = Long-term (weeks–years), purple = Both (short spike that can change the long-term trend).").font = Font(italic=True, size=9, color="595959")

from horizon_guide import add_horizon_guide  # noqa: E402
add_horizon_guide(wb)

for s in wb.worksheets:
    s.sheet_view.showGridLines = False
wb.save(OUT)
print("saved", OUT)
