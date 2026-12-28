"""Builds the dummy packing sheet for testing printiq_status.py from dummy_job_sheet.json, next to it:

  python make_dummy_sheet.py          the Job numbers tab as Packing Sheets writes it now ("Job Series" on top)
  python make_dummy_sheet.py --old    as older packing sheets have it ("Series J488298" under each pack)

Laid out and coloured like matrix_engine.write_job_numbers_sheet: a job number in more than one pack is red with a
'Shared with' note in column B. Needs openpyxl (pip install openpyxl). Made-up workbook: open it in Excel to test.
"""
import argparse
import json
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = Path(__file__).resolve().parent
THIN = Side(style="thin", color="000000")
GRID = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
GREY, PINK, BLACK = (PatternFill("solid", fgColor=c) for c in ("F2F2F2", "FFC7CE", "000000"))
BIG, SMALL = Font(size=16, bold=True), Font(size=13, bold=True, italic=True)


def expand(entry):
    """'J488298-01..06' -> J488298-01 to J488298-06; anything else as written."""
    m = re.fullmatch(r"(J\d+)-(\d+)\.\.(\d+)", entry)
    if not m:
        return [entry]
    width = len(m.group(2))
    return [f"{m.group(1)}-{n:0{width}d}" for n in range(int(m.group(2)), int(m.group(3)) + 1)]


def by_series(jobs):
    """As Packing Sheets groups them: series in the order first seen, each sorted by number."""
    groups = {}
    for job in jobs:
        groups.setdefault(job.split("-")[0], []).append(job)
    return [(s, sorted(js, key=lambda j: int(j.split("-")[1]) if "-" in j else -1)) for s, js in groups.items()]


def divider(ws, row):
    for col in (1, 2):
        ws.cell(row=row, column=col).fill = BLACK
    ws.row_dimensions[row].height = 7.5


def build(packs, old_layout):
    wb = Workbook()
    wb.active.title = "Running Zones"
    wb.active["A1"] = "Dummy packing sheet: only the Job numbers tab is used by printiq_status.py"
    ws = wb.create_sheet("Job numbers")
    where = {}
    for pack in packs:
        for job in pack["jobs"]:
            where.setdefault(job, []).append(pack["header"])
    row = 1
    if not old_layout:
        series = list(dict.fromkeys(j.split("-")[0] for p in packs for j in p["jobs"]))
        listed = series[0] if len(series) == 1 else f"{', '.join(series[:-1])} & {series[-1]}"
        ws.cell(row=1, column=1, value="Job Series").font = BIG
        cell = ws.cell(row=2, column=1, value=listed)
        cell.font, cell.fill = SMALL, GREY
        for r in (1, 2):
            ws.cell(row=r, column=1).border = GRID
        divider(ws, 3)
        row = 4
    for pack in packs:
        top = row
        cell = ws.cell(row=row, column=1, value=pack["header"])
        cell.font, cell.alignment = BIG, Alignment(horizontal="left")
        row += 1
        for series, jobs in by_series(pack["jobs"]):
            if old_layout:
                cell = ws.cell(row=row, column=1, value=f"Series {series}")
                cell.font, cell.fill = SMALL, GREY
                row += 1
            for job in jobs:
                cell = ws.cell(row=row, column=1, value=job)
                cell.font, cell.alignment = BIG, Alignment(horizontal="center")
                others = [h for h in where[job] if h != pack["header"]]
                if others:
                    note = ws.cell(row=row, column=2, value=f"⚠ Shared with: {', '.join(others)}")
                    for c in (cell, note):
                        c.fill, c.font, c.border = PINK, Font(size=16, bold=True, color="9C0006"), GRID
                row += 1
        for r in range(top, row):
            ws.cell(row=r, column=1).border = GRID
        divider(ws, row)
        row += 1
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 46
    return wb


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--old", action="store_true", help='older layout: "Series ..." under each pack')
    a = ap.parse_args()
    spec = json.loads((HERE / "dummy_job_sheet.json").read_text(encoding="utf-8"))
    packs = [{"header": p["header"], "jobs": [j for e in p["jobs"] for j in expand(e)]} for p in spec["packs"]]
    name = spec["file_name"].replace(".xlsx", " (old layout).xlsx" if a.old else ".xlsx")
    build(packs, a.old).save(HERE / name)
    jobs = {j for p in packs for j in p["jobs"]}
    print(f"Made {name}: {len(jobs)} job numbers in {len(packs)} packs")


if __name__ == "__main__":
    main()
