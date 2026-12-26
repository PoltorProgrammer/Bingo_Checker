#!/usr/bin/env python3
"""
Bingo Checker - table data tool.

    python tools/build_tables.py              # data/tables.xlsx  ->  data/tables.json
    python tools/build_tables.py --check      # validate only, write nothing
    python tools/build_tables.py --export     # data/tables.json  ->  data/tables.xlsx
                                              # (refuses to overwrite an existing xlsx without --force)

Workbook layout (sheet "Tables"): every table is a block of
    row 1   : the table name in column A  (e.g. "Table 12"), nothing else on the row
    rows 2-10 : 9 rows x 10 numbers (columns A-J)
Blocks are separated by at least one blank row. Order in the sheet = order on the site.

Every table must contain each number from 1 to 90 exactly once; anything else is
reported as an error and no json is written.
"""

import argparse
import json
import os
import shutil
import sys
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("openpyxl is required:  pip install -r requirements.txt")

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "data" / "tables.xlsx"
JSON = ROOT / "data" / "tables.json"
SHEET = "Tables"

ROWS, COLS = 9, 10
MAX_NUMBER = 90
# Same sections as the site: (first row, last row, first col, last col), 0-based.
SECTIONS = [(0, 2, 0, 4), (0, 2, 5, 9), (3, 5, 0, 4), (3, 5, 5, 9), (6, 8, 0, 4), (6, 8, 5, 9)]
LIGHTER = {0, 3, 4}  # sections shaded lighter, as on the site


# --------------------------------------------------------------------------- xlsx -> data
def to_int(value):
    """Accept 12, 12.0 and "12"; return None for anything else."""
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return int(value) if float(value).is_integer() else None
    if isinstance(value, str) and value.strip().isdigit():
        return int(value.strip())
    return None


def read_tables(path):
    """Return (tables, errors). tables = [{"name": str, "data": [[int]*10]*9}]."""
    wb = load_workbook(path, data_only=True, read_only=True)
    if SHEET not in wb.sheetnames:
        return [], [f'sheet "{SHEET}" not found (sheets: {", ".join(wb.sheetnames)})']
    rows = [tuple(r[:COLS]) for r in wb[SHEET].iter_rows(values_only=True)]
    wb.close()

    tables, errors, i = [], [], 0
    while i < len(rows):
        row = rows[i]
        if all(c is None or str(c).strip() == "" for c in row):
            i += 1
            continue
        first = row[0]
        if to_int(first) is not None or not isinstance(first, str):
            errors.append(f"row {i + 1}: expected a table name here, found {first!r} "
                          f"(is the previous table longer than {ROWS} rows, or missing its name?)")
            i += 1
            continue
        name, start = first.strip(), i + 1
        grid = rows[i + 1:i + 1 + ROWS]
        i += 1 + ROWS
        if len(grid) < ROWS:
            errors.append(f'"{name}" (row {start}): only {len(grid)} rows follow, need {ROWS}')
            continue
        data, bad = [], False
        for r, line in enumerate(grid):
            nums = [to_int(c) for c in line]
            if None in nums:
                col = nums.index(None)
                errors.append(f'"{name}" (row {start + 1 + r}, col {get_column_letter(col + 1)}): '
                              f"not a whole number: {line[col]!r}")
                bad = True
            data.append(nums)
        if not bad:
            errors.extend(validate(name, start, data))
            tables.append({"name": name, "data": data})

    seen = {}
    for t in tables:
        if t["name"] in seen:
            errors.append(f'duplicate table name "{t["name"]}"')
        seen[t["name"]] = True
    if not tables and not errors:
        errors.append(f'no tables found in sheet "{SHEET}"')
    return tables, errors


def validate(name, start_row, data):
    errors = []
    flat = [n for row in data for n in row]
    out_of_range = sorted({n for n in flat if not 1 <= n <= MAX_NUMBER})
    if out_of_range:
        errors.append(f'"{name}" (row {start_row}): numbers outside 1-{MAX_NUMBER}: {out_of_range}')
    dups = sorted({n for n in flat if flat.count(n) > 1})
    missing = sorted(set(range(1, MAX_NUMBER + 1)) - set(flat))
    if dups:
        errors.append(f'"{name}" (row {start_row}): repeated numbers: {dups}')
    if missing:
        errors.append(f'"{name}" (row {start_row}): missing numbers: {missing}')
    return errors


# --------------------------------------------------------------------------- json
def dump_json(tables):
    """Stable, diff-friendly JSON: one table row per line."""
    out = ['{\n  "tables": [']
    for ti, t in enumerate(tables):
        out.append("    {")
        out.append(f'      "name": {json.dumps(t["name"])},')
        out.append('      "data": [')
        for ri, row in enumerate(t["data"]):
            out.append("        " + json.dumps(row) + ("," if ri < len(t["data"]) - 1 else ""))
        out.append("      ]")
        out.append("    }" + ("," if ti < len(tables) - 1 else ""))
    out.append("  ]\n}\n")
    return "\n".join(out)


# --------------------------------------------------------------------------- data -> xlsx
def write_block(ws, row, table):
    """Write one table (name row + 9 styled rows) starting at `row`."""
    thin = Side(style="thin", color="BBBBBB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    fills = {
        True: PatternFill("solid", fgColor="E6F3FF"),   # lighter section
        False: PatternFill("solid", fgColor="D0EBFF"),  # normal section
    }
    section_of = {}
    for s, (r0, r1, c0, c1) in enumerate(SECTIONS):
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                section_of[(r, c)] = s

    title = ws.cell(row=row, column=1, value=table["name"])
    title.font = Font(bold=True, size=12)
    for r, line in enumerate(table["data"]):
        for c, n in enumerate(line):
            cell = ws.cell(row=row + 1 + r, column=c + 1, value=n)
            cell.alignment = Alignment(horizontal="center")
            cell.border = border
            cell.fill = fills[section_of[(r, c)] in LIGHTER]


def export_xlsx(tables, path):
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET

    row = 1
    for t in tables:
        write_block(ws, row, t)
        row += ROWS + 2  # title + 9 rows + 1 blank
    for c in range(1, COLS + 1):
        ws.column_dimensions[get_column_letter(c)].width = 6

    help_ws = wb.create_sheet("How to use")
    for i, line in enumerate([
        "HOW TO EDIT THE TABLES",
        "",
        'Sheet "Tables": each table = a name row (column A only) + 9 rows x 10 numbers + a blank row.',
        "To add a table: use  'Add table.bat'  (fills the table from the first row), or copy an",
        "existing block, paste it at the bottom, and change the name and the numbers.",
        "The order in the sheet is the order on the site. Every table must contain 1-90 exactly once.",
        "",
        "AFTER EDITING",
        "Save and close Excel, then run:   python tools/build_tables.py",
        "That validates the tables and rewrites data/tables.json, which is what the website loads.",
        "Commit both data/tables.xlsx and data/tables.json.",
    ], 1):
        help_ws.cell(row=i, column=1, value=line)
    help_ws["A1"].font = Font(bold=True)
    help_ws["A8"].font = Font(bold=True)
    help_ws.column_dimensions["A"].width = 110

    wb.save(path)


def append_table(path, table):
    """Append one table block to the end of the Tables sheet of an existing workbook.

    Writes to a temp file first and keeps the previous version as <name>.bak, so a failure
    (e.g. the workbook is open in Excel -> PermissionError) never leaves a half-written file.
    Returns the sheet row where the block starts.
    """
    path = Path(path)
    wb = load_workbook(path)
    if SHEET not in wb.sheetnames:
        raise ValueError(f'sheet "{SHEET}" not found in {path.name}')
    ws = wb[SHEET]

    last = 0  # last row that holds a value (formatted-but-empty rows below are ignored)
    for r in range(ws.max_row, 0, -1):
        if any(ws.cell(row=r, column=c).value not in (None, "") for c in range(1, COLS + 1)):
            last = r
            break
    row = last + 2 if last else 1
    write_block(ws, row, table)

    tmp = path.with_name(path.stem + ".tmp" + path.suffix)
    try:
        wb.save(tmp)
        shutil.copy2(path, path.with_name(path.name + ".bak"))
        os.replace(tmp, path)
    finally:
        if tmp.exists():
            tmp.unlink()
    return row


def write_json(tables):
    """Write data/tables.json; returns False if it was already up to date."""
    text = dump_json(tables)
    if JSON.exists() and JSON.read_text(encoding="utf-8") == text:
        return False
    JSON.write_text(text, encoding="utf-8", newline="\n")
    return True


# --------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--check", action="store_true", help="validate the xlsx, write nothing")
    ap.add_argument("--export", action="store_true", help="write data/tables.xlsx from data/tables.json")
    ap.add_argument("--force", action="store_true", help="with --export: overwrite an existing xlsx")
    args = ap.parse_args()

    if args.export:
        if XLSX.exists() and not args.force:
            sys.exit(f"{XLSX.relative_to(ROOT)} already exists; use --force to overwrite it "
                     f"(this discards any edits not yet built into the json).")
        tables = json.loads(JSON.read_text(encoding="utf-8"))["tables"]
        errors = [e for i, t in enumerate(tables) for e in validate(t["name"], i, t["data"])]
        if errors:
            sys.exit("json is not valid:\n  " + "\n  ".join(errors))
        export_xlsx(tables, XLSX)
        print(f"Wrote {XLSX.relative_to(ROOT)} ({len(tables)} tables)")
        return

    if not XLSX.exists():
        sys.exit(f"{XLSX.relative_to(ROOT)} not found")
    tables, errors = read_tables(XLSX)
    if errors:
        print(f"{len(errors)} problem(s) in {XLSX.relative_to(ROOT)}:", file=sys.stderr)
        for e in errors:
            print("  - " + e, file=sys.stderr)
        sys.exit(1)

    if args.check:
        print(f"OK: {len(tables)} tables valid")
        return
    if write_json(tables):
        print(f"Wrote {JSON.relative_to(ROOT)} ({len(tables)} tables)")
    else:
        print(f"{JSON.relative_to(ROOT)} already up to date ({len(tables)} tables)")


if __name__ == "__main__":
    main()
