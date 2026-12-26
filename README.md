# Bingo Checker

[![Open the app](https://img.shields.io/badge/%E2%96%B6%20Open%20the%20app-GitHub%20Pages-2e9e55?style=for-the-badge&logo=github&logoColor=white)](https://poltorprogrammer.github.io/Bingo_Checker/)

Enter the numbers as they are called; the page highlights them on every table, ranks the
tables by how close they are to winning, and announces winning sections.
Called numbers are saved in the browser, so a refresh doesn't lose the game.

## Project layout

```
Open app.bat            double-click: starts a local server and opens the page in your browser
Add table.bat           double-click: window to create a table and append it to the workbook
index.html              the page
assets/
  css/style.css         styling
  js/app.js             all page logic
data/
  tables.xlsx           THE SOURCE OF TRUTH - edit the tables here
  tables.json           generated from tables.xlsx - this is what the page loads
tools/
  serve.py              local web server used by "Open app.bat"
  add_table.py          that window (tkinter)
  patterns.py           the auto-fill rules used by the window
  build_tables.py       tables.xlsx -> tables.json (with validation); also the Excel read/write code
requirements.txt        Python dependency (openpyxl)
```

## Adding a table (the quick way)

Double-click `Add table.bat` in the project folder (or `python tools/add_table.py`).

1. Choose a **Pattern** - or set the fill rule per column in the **Fill** row.
   - `+1` / `-1`: count up/down inside the column's decade (1-9, 11-19 ... and the tens 10-90),
     wrapping round - `+1` is the formula from the old Excel (19 -> 11, 90 -> 10).
   - `+10` / `-10`: step by ten inside the same last digit (1, 11, 21 ... 81, then back to 1).
   - `mix 1` / `mix 10`: same groups, rest of the column in random order (**Re-mix** reshuffles).
   - `hand`: no auto-fill.
2. Type the **first row**; the rest of the table fills in. (**Random first row** picks a valid one.)
3. Change any cell you like - it turns yellow and is kept when you change the first row.
   Empty it to go back to the automatic value; **Undo my edits** resets all of them.
   You can also paste a block copied from Excel into the grid.
4. Cells that are not 1-90 or are repeated turn red, and the status line lists what's missing.
   Once it says **OK**, press **Append to tables.xlsx**.

The button writes the table below the last one in `tables.xlsx` (the previous file is kept as
`tables.xlsx.bak`) and, unless you untick the box, refreshes `tables.json`. If Excel has the
workbook open you'll be asked to close it first.

## Editing the tables by hand

1. Open `data/tables.xlsx`, sheet **Tables**. Each table is a block: a name row, then
   9 rows x 10 numbers, then a blank row. Sheet order = order on the site.
   To add a table, copy a block to the bottom and change the name and numbers.
   Write plain numbers, not formulas - the build step reads the stored values.
2. Save, **close Excel**, then run:

   ```
   pip install -r requirements.txt     # first time only
   python tools/build_tables.py
   ```

   The script checks every table contains each number 1-90 exactly once and tells you the
   table, row and column of any problem. Nothing is written until everything is valid.
   Use `--check` to validate without writing.
3. Commit both `tables.xlsx` and `tables.json`.

Table colours (blue/red) alternate automatically by position; they aren't stored in the data.

## Running locally

Double-click `Open app.bat`: it starts a small local server and opens the page in your browser
(keep its window open while you use the page; close it to stop). Caching is off, so a normal
refresh shows your latest changes.

This is needed because the page loads `data/tables.json`, which browsers block when you
double-click `index.html` directly. (On GitHub Pages or any web host it just works.)

## Notes

- Sections (the six 3x5 blocks that can win) are defined in `assets/js/app.js`
  (`sectionsDefinition`) and mirrored in `tools/build_tables.py` for the Excel shading.
- `--export` regenerates `tables.xlsx` from `tables.json` (needs `--force` if the xlsx exists).
