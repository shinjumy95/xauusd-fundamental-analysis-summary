#!/usr/bin/env python3
"""
Add (or replace) the "Horizon Guide" sheet: how long short-term and long-term mean in this system,
how long each short-term score counts, what period each long-term factor looks at, and how the
horizons map to chart timeframes.

build_workbook.py calls add_horizon_guide() when it builds a new workbook. To add the sheet to an
existing workbook without touching its data:

    python horizon_guide.py
"""
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

SHEET = "Horizon Guide"
GOLD = "B8860B"
HDR_FILL = PatternFill("solid", fgColor="F4C2D4")  # pastel pink header
HDR_FONT = Font(bold=True, color="FFFFFF")
ST_FILL = PatternFill("solid", fgColor="DDEBF7")   # blue = short-term (same as the other sheets)
LT_FILL = PatternFill("solid", fgColor="FCE4D6")   # orange = long-term
BOTH_FILL = PatternFill("solid", fgColor="E4DFEC")  # purple = both
_thin = Side(style="thin", color="EBB9CB")
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
WRAP = Alignment(wrap_text=True, vertical="top")

DEFINITIONS = [
    ("Short-term", "Minutes to a few days",
     "Event-driven moves: data releases, Fed decisions and speeches, risk mood, geopolitical shocks. "
     "Each event's score is dropped after a set number of days (table B).", "Sets the timing of entries"),
    ("Long-term", "Weeks to months, sometimes years",
     "Trends built up over weeks or months: the rate cycle, yields, the dollar trend, inflation, growth, "
     "flows and positioning (table C).", "Sets the direction of the trade"),
    ("Both", "A short-term spike that can change the long-term trend",
     "FOMC decisions, CPI / PCE inflation and the dollar trend. A surprise moves gold at once; if it changes "
     "the rate path or persists, it also shifts the long-term factors.", "Watch both columns"),
]

SHORT_TERM = [
    ("FOMC decision", "Hours to days (months if it changes the rate path)", "3 days"),
    ("CPI / PCE inflation", "Hours to days", "3 days"),
    ("Non-Farm Payrolls and unemployment", "Minutes to 1-2 days", "2 days"),
    ("GDP, retail sales, UMich sentiment", "Minutes to 1 day", "1 day"),
    ("Fed speeches", "Hours to a day", "7 days (the past week's speeches scored together)"),
    ("Daily risk mood", "Intraday to days", "Measured over the last 5 trading days"),
    ("Geopolitical shock", "Hours to days, longer if it escalates", "Measured over the last 7 days"),
]

LONG_TERM = [
    ("Fed rate cycle", "Rate changes over the last 6 months"),
    ("Real yields and 10-year yield", "Change over the last 3 months"),
    ("Dollar trend", "Weekly chart, 50-week average (about 1 year)"),
    ("Gold's own trend", "Daily chart, 50-day average and its 10-day slope"),
    ("Inflation trend", "Year-on-year rate compared with 3 months earlier"),
    ("Growth outlook and trade balance", "Last 3 months against the 3 months before"),
    ("Capital flows", "Last 3 months against the last 12 months"),
    ("Geopolitical risk", "Last 7 days against the last 1 year"),
    ("COT positioning", "Compared with the last 3 years"),
    ("Price tie-breaker", "Gold's weekly range over about 20 weeks"),
]

TRADING = [
    ("Long-term bias", "Daily and weekly charts", "Swing or position trades held for days to weeks"),
    ("Short-term bias", "15-minute to 4-hour charts", "Timing entries, or trades held for hours to a few days"),
    ("Both agree", "-", "Full size (see Conflict Resolver)"),
    ("Short-term against long-term", "-", "Treat the move as a pullback to enter on, at smaller size"),
]


def _table(ws, row, title, headers, rows, fills=None):
    ws.cell(row=row, column=1, value=title).font = Font(bold=True, size=12, color=GOLD)
    row += 1
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.fill, cell.font, cell.border = HDR_FILL, HDR_FONT, BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for i, r in enumerate(rows):
        for c, v in enumerate(r, 1):
            cell = ws.cell(row=row + 1 + i, column=c, value=v)
            cell.border, cell.alignment = BORDER, WRAP
        if fills:
            ws.cell(row=row + 1 + i, column=1).fill = fills[i]
            ws.cell(row=row + 1 + i, column=1).font = Font(bold=True)
    return row + len(rows) + 2


def add_horizon_guide(wb, after: str = "Short vs Long Term"):
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    index = wb.sheetnames.index(after) + 1 if after in wb.sheetnames else len(wb.sheetnames)
    ws = wb.create_sheet(SHEET, index)
    ws["A1"] = "How long is short-term and long-term?"
    ws["A1"].font = Font(bold=True, size=14, color=GOLD)
    ws["A2"] = ("The windows below are the ones the updater uses. Blue = short-term, orange = long-term, "
                "purple = both, as on the other sheets.")
    ws["A2"].font = Font(italic=True, color="595959")
    fills = {"Short-term": ST_FILL, "Long-term": LT_FILL, "Both": BOTH_FILL}
    r = _table(ws, 4, "A. The two horizons", ["Horizon", "How long", "What it covers", "Role"],
               DEFINITIONS, [fills[d[0]] for d in DEFINITIONS])
    r = _table(ws, r, "B. Short-term: how long each factor counts",
               ["Factor", "Effect usually lasts", "Score kept for"], SHORT_TERM, [ST_FILL] * len(SHORT_TERM))
    r = _table(ws, r, "C. Long-term: the period each factor looks at", ["Factor", "Looks at"],
               LONG_TERM, [LT_FILL] * len(LONG_TERM))
    _table(ws, r, "D. How this maps to your trading", ["Signal", "Read it on", "Use it for"], TRADING)
    for col, width in zip("ABCD", [34, 40, 60, 32]):
        ws.column_dimensions[col].width = width
    ws.sheet_view.showGridLines = False
    return ws


if __name__ == "__main__":
    path = Path(__file__).resolve().with_name("XAUUSD_Fundamental_to_Technical_Guide.xlsx")
    book = load_workbook(path)
    add_horizon_guide(book)
    book.save(path)
    print(f"Added '{SHEET}' to {path}")
