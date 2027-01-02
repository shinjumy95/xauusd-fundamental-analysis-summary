#!/usr/bin/env python3
"""
Build the public XAUUSD weekly page from dashboard_data/*.json and the workbook.

Writes:
  public/index.html     - the page, with this week's summary numbers built in
  public/workbook.json  - every sheet of the workbook (calculated values, fills, bold, merged cells),
                          which the page shows as tabs

Anyone with the page's link can read both files. Run after export_dashboard_data.py:

    python build_public_page.py
"""
import datetime as dt
import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from export_dashboard_data import recalculated

HERE = Path(__file__).resolve().parent
DATA = HERE / "dashboard_data"
TEMPLATE = HERE / "public" / "template.html"
OUT = HERE / "public" / "index.html"
WORKBOOK = HERE / "XAUUSD_Fundamental_to_Technical_Guide.xlsx"
WB_OUT = HERE / "public" / "workbook.json"

# only the fields the page shows: everything embedded is readable by every visitor
KEEP = {
    "summary": ["updated", "data_date", "gold_last", "gold_5d_pct", "dxy_last", "dxy_5d_pct", "lt_bias",
                "lt_score_pct", "st_bias", "dominant_event", "direction", "action", "size_pct", "cot_check",
                "confirm_score", "confirm_label"],
    "factors": ["factor", "term", "weight", "score", "lasts", "basis"],
    "correlations": ["market", "relationship", "trend", "implied"],
    "releases": ["release", "release_time", "consensus", "actual", "covers"],
    "prices": ["week", "gold", "dxy"],
    "tracker": ["date", "gold_close", "chg_1d_pct", "chg_5d_pct", "trend_10d", "trend_20d", "st_trend", "st_bias"],
}


def rows(name):
    data = json.loads((DATA / f"{name}.json").read_text(encoding="utf-8"))["rows"]
    return [{k: r.get(k) for k in KEEP[name]} for r in data]


# ---------------------------------------------------------------------------------------------
# Workbook -> JSON for the tabs
# ---------------------------------------------------------------------------------------------
def _color(c):
    """An ARGB/RGB colour from openpyxl as 'RRGGBB', or None."""
    rgb = getattr(c, "rgb", None) if c is not None else None
    if isinstance(rgb, str) and len(rgb) >= 6 and rgb.upper() not in ("00000000",):
        return rgb[-6:].upper()
    return None


def _text(value, number_format: str):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (dt.datetime, dt.date)):
        return value.strftime("%Y-%m-%d %H:%M") if isinstance(value, dt.datetime) and (value.hour or value.minute) \
            else value.strftime("%Y-%m-%d")
    if isinstance(value, (int, float)):
        if "%" in (number_format or ""):
            dp = number_format.split(".")[1].count("0") if "." in number_format else 0
            return f"{value * 100:.{dp}f}%"
        if isinstance(value, float):
            return f"{value:,.4f}".rstrip("0").rstrip(".") if abs(value) < 1e6 else f"{value:,.0f}"
        return f"{value:,}" if abs(value) >= 10000 else str(value)
    return str(value)


def workbook_sheets():
    styled = load_workbook(WORKBOOK)          # formulas and formatting
    values = recalculated(WORKBOOK)           # calculated values
    sheets = []
    for ws in styled.worksheets:
        vs = values[ws.title]
        merges = {}
        covered = set()
        for rng in ws.merged_cells.ranges:
            merges[(rng.min_row, rng.min_col)] = (rng.max_row - rng.min_row + 1, rng.max_col - rng.min_col + 1)
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, rng.max_col + 1):
                    if (r, c) != (rng.min_row, rng.min_col):
                        covered.add((r, c))
        # trim to the used area
        max_r = max_c = 0
        for row in ws.iter_rows():
            for c in row:
                v = vs.cell(row=c.row, column=c.column).value
                if v not in (None, "") or (c.fill is not None and c.fill.fill_type == "solid"):
                    max_r, max_c = max(max_r, c.row), max(max_c, c.column)
        grid = []
        for r in range(1, max_r + 1):
            line = []
            for c in range(1, max_c + 1):
                if (r, c) in covered:
                    line.append(0)  # part of a merged cell
                    continue
                cell = ws.cell(row=r, column=c)
                d = {}
                text = _text(vs.cell(row=r, column=c).value, cell.number_format)
                if text:
                    d["v"] = text
                    if isinstance(vs.cell(row=r, column=c).value, (int, float)):
                        d["n"] = 1
                if cell.fill is not None and cell.fill.fill_type == "solid":
                    f = _color(cell.fill.fgColor)
                    if f and f != "FFFFFF":
                        d["f"] = f
                if cell.font is not None:
                    if cell.font.bold:
                        d["b"] = 1
                    if cell.font.italic:
                        d["i"] = 1
                    col = _color(cell.font.color)
                    if col and col != "000000":
                        d["c"] = col
                    if cell.font.size and cell.font.size >= 12:
                        d["s"] = int(cell.font.size)
                if cell.border is not None and any(s is not None and s.style for s in
                                                    (cell.border.left, cell.border.right, cell.border.top,
                                                     cell.border.bottom)):
                    d["bd"] = 1
                if (r, c) in merges:
                    rs, cs = merges[(r, c)]
                    if rs > 1:
                        d["rs"] = rs
                    if cs > 1:
                        d["cs"] = cs
                line.append(d or None)
            # like Excel, let text spill over the empty cells to its right
            c = 0
            while c < len(line):
                d = line[c]
                if isinstance(d, dict) and d.get("v") and not d.get("n") and not d.get("cs") and not d.get("rs"):
                    span = 1
                    while c + span < len(line) and line[c + span] is None:
                        span += 1
                    if span > 1:
                        d["cs"] = span
                        for k in range(c + 1, c + span):
                            line[k] = 0
                    c += span
                else:
                    c += 1
            grid.append(line)
        widths = [round(ws.column_dimensions[get_column_letter(c)].width or 10) for c in range(1, max_c + 1)]
        sheets.append({"name": ws.title, "cols": widths, "rows": grid})
    return sheets


def main():
    data = {name: rows(name) for name in KEEP}
    data["summary"] = data["summary"][0]
    blob = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    OUT.write_text(TEMPLATE.read_text(encoding="utf-8").replace("__DATA__", blob), encoding="utf-8")
    print(f"wrote {OUT} ({OUT.stat().st_size:,} bytes)")
    WB_OUT.write_text(json.dumps({"sheets": workbook_sheets()}, ensure_ascii=False, separators=(",", ":")),
                      encoding="utf-8")
    print(f"wrote {WB_OUT} ({WB_OUT.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
