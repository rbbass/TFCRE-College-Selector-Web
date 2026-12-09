"""Rebuild the built-in DATA and PLANS arrays in index.html.

DATA comes from the departments spreadsheet; PLANS holds the BUILT_IN plan files in "College Plans",
each under the display name BUILT_IN gives it, whatever its Plan column says.

Usage: python tools/update_data.py ["Input Files/Departments and Attributes.xlsx"]
Requires openpyxl (pip install openpyxl).
"""
import csv
import io
import json
import re
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
SRC = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "Input Files" / "Departments and Attributes - AY26 Data.xlsx"
PLANS = ROOT / "College Plans"
PAGE = ROOT / "index.html"
# Built-in plans as {display name: file name in "College Plans" without "plan - " and ".csv"}, listed in
# this order under "Current working plan". The Model plans are shown in bold (FEATURED in index.html).
BUILT_IN = {
    "Model 1": "Model 1 - 12-4-26",
    "Model 2": "Model 2 - 12-4-26",
    "Model 3": "Model 3 - 12-4-26",
    "Model 4": "Model 4 - 12-4-26",
    "House Proposal": "House Proposal",
}


def cell(c):
    if c is None:
        return ""
    if isinstance(c, float):
        v = round(c, 6)
        return int(v) if v.is_integer() else v
    if isinstance(c, str):
        return " ".join(c.replace("\xa0", " ").split())
    return c


def put(page, name, end, body):
    page, n = re.subn(rf"const {name}=\[\r?\n.*?{end};\r?\n", lambda m: body, page, flags=re.S)
    if n != 1:
        sys.exit(f"Could not find the {name} array in index.html")
    return page


ws = openpyxl.load_workbook(SRC, data_only=True).worksheets[0]
# Columns A-M, minus column J (not used in the page). It was headed "Research Expenditures FY26" and is
# now "Awards Received, FY26"; either name is skipped. Later columns (NET, the two "Exp. per $1 Revenue"
# ratios and the notes) are not published.
SKIP = {"research expenditures fy26", "awards received, fy26"}
header = [cell(c) for c in next(ws.iter_rows(values_only=True, max_row=1, max_col=13))]
keep = [i for i, h in enumerate(header) if str(h).lower() not in SKIP]
rows = [[cell(r[i]) for i in keep]
        for r in ws.iter_rows(values_only=True, max_col=13)
        if any(c is not None and str(c).strip() for c in r)]



def plan_csv(name, stem):
    rows = list(csv.reader(io.StringIO((PLANS / f"plan - {stem}.csv").read_text(encoding="utf-8-sig"))))
    out = io.StringIO()
    csv.writer(out, lineterminator="\n").writerows([rows[0]] + [[name] + r[1:] for r in rows[1:] if any(r)])
    return out.getvalue()


csvs = [plan_csv(n, s) for n, s in BUILT_IN.items()]
tfcre = (ROOT / "Input Files" / "TFCRE-affinities.csv").read_text(encoding="utf-8-sig").replace("\r\n", "\n")

page = PAGE.read_text(encoding="utf-8")
page = put(page, "DATA", r"\]\]", "const DATA=[\n" + ",\n".join(json.dumps(r, ensure_ascii=False) for r in rows) + "];\n")
page = put(page, "PLANS", r"\]", "const PLANS=[\n" + ",\n".join(json.dumps(t, ensure_ascii=False) for t in csvs) + "];\n")
page = put(page, "TFCRE_AFF", r"\]", "const TFCRE_AFF=[\n" + json.dumps(tfcre, ensure_ascii=False) + "];\n")
PAGE.write_text(page, encoding="utf-8")
print(f"Wrote {len(rows) - 1} units from {SRC.name}, {len(csvs)} plans and {tfcre.count(chr(10)) - 1} TFCRE affinities into index.html")
