#!/usr/bin/env python3
"""
Build the public XAUUSD weekly page (public/index.html) from dashboard_data/*.json.

The page carries this week's numbers inside it, so anyone with its link can read it
without signing in. Run after export_dashboard_data.py:

    python build_public_page.py
"""
import json
from pathlib import Path

HERE = Path(__file__).resolve().parent
DATA = HERE / "dashboard_data"
TEMPLATE = HERE / "public" / "template.html"
OUT = HERE / "public" / "index.html"

# only the fields the page shows: everything embedded is readable by every visitor
KEEP = {
    "summary": ["updated", "data_date", "gold_last", "gold_5d_pct", "dxy_last", "dxy_5d_pct", "lt_bias",
                "lt_score_pct", "st_bias", "dominant_event", "direction", "action", "size_pct", "cot_check",
                "confirm_score", "confirm_label"],
    "factors": ["factor", "term", "weight", "score", "lasts", "basis"],
    "correlations": ["market", "relationship", "trend", "implied"],
    "releases": ["release", "release_time", "consensus", "actual", "covers"],
    "prices": ["week", "gold", "dxy"],
}


def rows(name):
    data = json.loads((DATA / f"{name}.json").read_text(encoding="utf-8"))["rows"]
    return [{k: r.get(k) for k in KEEP[name]} for r in data]


def main():
    data = {name: rows(name) for name in KEEP}
    data["summary"] = data["summary"][0]
    blob = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    OUT.write_text(TEMPLATE.read_text(encoding="utf-8").replace("__DATA__", blob), encoding="utf-8")
    print(f"wrote {OUT} ({OUT.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
