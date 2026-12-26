#!/usr/bin/env python3
"""
Add a table to data/tables.xlsx.

    python tools/add_table.py        (or double-click  "Add table.bat" in the project folder)

1. Pick a pattern (or set the fill rule per column).
2. Type the numbers of the FIRST ROW - the rest of the table fills in by itself.
3. Overwrite any cell you like (it turns yellow and is kept); clear it to go back to auto.
4. When the status line says the table is valid, press "Append to tables.xlsx".

You can also paste a block copied from Excel (tab separated) into any cell.
The fill rules are in patterns.py; the workbook/JSON code is in build_tables.py.
"""

import os
import random
import re
import sys
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_tables as bt  # noqa: E402
import patterns as pt      # noqa: E402

FONT = ("Segoe UI", 12)
FONT_BOLD = ("Segoe UI", 12, "bold")
SMALL = ("Segoe UI", 9)

BG_SEED = "#ffffff"
BG_SECTION = {True: "#e6f3ff", False: "#d0ebff"}   # same shading as the site / the workbook
BG_MANUAL = "#fff1a8"
BG_BAD = "#ff9d9d"
LIGHTER = {0, 3, 4}


def section_of(r, c):
    for i, (r0, r1, c0, c1) in enumerate(bt.SECTIONS):
        if r0 <= r <= r1 and c0 <= c <= c1:
            return i


class App:
    LOCKED = ("Workbook is open",
              "tables.xlsx can't be read or written - it is probably open in Excel.\n"
              "Save and close it, then press the button again.")

    def __init__(self, root):
        self.root = root
        root.title("Add table - Bingo Checker")
        root.resizable(False, False)

        self.vars = [[tk.StringVar() for _ in range(pt.COLS)] for _ in range(pt.ROWS)]
        self.entries = [[None] * pt.COLS for _ in range(pt.ROWS)]
        self.modes = [tk.StringVar(value="+1") for _ in range(pt.COLS)]
        self.manual = set()            # (row, col) cells the user typed below the first row
        self.shuffle_seed = random.randrange(1 << 30)
        self.busy = False              # True while we write cells ourselves
        self.existing = []             # tables already in the workbook

        self.preset = tk.StringVar(value=next(iter(pt.PRESETS)))
        self.name = tk.StringVar()
        self.update_json = tk.BooleanVar(value=True)
        self.status = tk.StringVar()

        self._build_ui()
        self.reload_workbook_info()
        self.refresh()
        self.entries[0][0].focus_set()

    # ------------------------------------------------------------------ UI
    def _build_ui(self):
        pad = {"padx": 12}
        top = ttk.Frame(self.root)
        top.grid(row=0, column=0, sticky="ew", pady=(10, 4), **pad)
        ttk.Label(top, text="Pattern:").grid(row=0, column=0, sticky="w")
        box = ttk.Combobox(top, textvariable=self.preset, values=list(pt.PRESETS), state="readonly", width=40)
        box.grid(row=0, column=1, padx=(6, 18))
        box.bind("<<ComboboxSelected>>", lambda e: self.apply_preset())
        ttk.Label(top, text="Name:").grid(row=0, column=2, sticky="e")
        ttk.Entry(top, textvariable=self.name, width=14).grid(row=0, column=3, padx=6)
        self.name.trace_add("write", lambda *_: self.refresh())
        self.info = ttk.Label(top, foreground="#666")
        self.info.grid(row=0, column=4, padx=(10, 0))

        ttk.Label(
            self.root, foreground="#666", font=SMALL, justify="left",
            text="Fill per column:  +1 / -1 count up/down inside the decade (1-9, 11-19 ... tens 10-90, wrapping round)\n"
                 "+10 / -10 step by ten inside the same last digit (1, 11 ... 81)   -   mix = same group, random order   -   "
                 "hand = no auto-fill",
        ).grid(row=1, column=0, sticky="w", **pad)

        grid = ttk.Frame(self.root)
        grid.grid(row=2, column=0, pady=8, **pad)
        grid.columnconfigure(6, minsize=12)   # gap between the two halves
        for c in range(pt.COLS):
            gc = self._gcol(c)
            combo = ttk.Combobox(grid, textvariable=self.modes[c], values=pt.MODES, state="readonly", width=6)
            combo.grid(row=0, column=gc, padx=1, pady=(0, 6))
            combo.bind("<<ComboboxSelected>>", lambda e, c=c: self.on_mode_change(c))
        ttk.Label(grid, text="Fill:", foreground="#666").grid(row=0, column=0, sticky="e", padx=(0, 6))
        ttk.Label(grid, text="Type\nfirst row", font=SMALL, foreground="#1a55a0").grid(row=1, column=0, sticky="e", padx=(0, 6))

        for r in range(pt.ROWS):
            gr = self._grow(r)
            for c in range(pt.COLS):
                e = tk.Entry(
                    grid, textvariable=self.vars[r][c], width=4, justify="center",
                    font=FONT_BOLD if r == 0 else FONT, relief="solid", bd=1,
                    highlightthickness=2, highlightbackground="white", highlightcolor="#1a73e8",
                )
                e.grid(row=gr, column=self._gcol(c), padx=1, pady=1, ipady=3)
                self.entries[r][c] = e
                self.vars[r][c].trace_add("write", lambda *_a, r=r, c=c: self.on_cell(r, c))
                e.bind("<FocusIn>", lambda ev: ev.widget.after(1, ev.widget.select_range, 0, "end"))
                e.bind("<Return>", lambda ev, r=r, c=c: self.move(r + 1, c))
                e.bind("<Down>", lambda ev, r=r, c=c: self.move(r + 1, c))
                e.bind("<Up>", lambda ev, r=r, c=c: self.move(r - 1, c))
                e.bind("<<Paste>>", lambda ev, r=r, c=c: self.on_paste(r, c))
        grid.rowconfigure(self._grow(3) - 1, minsize=8)
        grid.rowconfigure(self._grow(6) - 1, minsize=8)

        self.status_label = ttk.Label(self.root, textvariable=self.status, font=("Segoe UI", 10, "bold"),
                                      wraplength=720, justify="left")
        self.status_label.grid(row=3, column=0, sticky="w", **pad)

        btns = ttk.Frame(self.root)
        btns.grid(row=4, column=0, sticky="ew", pady=(8, 12), **pad)
        ttk.Button(btns, text="Random first row", command=self.randomize_first_row).pack(side="left")
        ttk.Button(btns, text="Re-mix", command=self.remix).pack(side="left", padx=4)
        ttk.Button(btns, text="Undo my edits", command=self.reset_edits).pack(side="left")
        ttk.Button(btns, text="Clear all", command=self.clear_all).pack(side="left", padx=4)
        ttk.Button(btns, text="Open tables.xlsx", command=self.open_workbook).pack(side="left", padx=(16, 0))

        self.append_btn = ttk.Button(btns, text="Append to tables.xlsx", command=self.append)
        self.append_btn.pack(side="right")
        ttk.Checkbutton(btns, text="also update tables.json", variable=self.update_json).pack(side="right", padx=12)

    @staticmethod
    def _gcol(c):   # grid column: 0 = labels, then 5 columns, spacer, 5 columns
        return 1 + c + (1 if c >= 5 else 0)

    @staticmethod
    def _grow(r):   # grid row: 0 = fill modes, 1.. = table rows with a gap after rows 3 and 6
        return 1 + r + (1 if r >= 3 else 0) + (1 if r >= 6 else 0)

    # ------------------------------------------------------------------ helpers
    def seed(self, c):
        text = self.vars[0][c].get().strip()
        return int(text) if text.isdigit() else None

    def set_cell(self, r, c, text):
        self.busy = True
        try:
            self.vars[r][c].set(text)
        finally:
            self.busy = False

    def cells(self):
        return [[self.vars[r][c].get() for c in range(pt.COLS)] for r in range(pt.ROWS)]

    def move(self, r, c):
        r %= pt.ROWS
        self.entries[r][c].focus_set()
        return "break"

    # ------------------------------------------------------------------ auto-fill
    def regenerate(self, only=None):
        """Recompute the automatic cells (rows 2-9). Typed cells are left alone."""
        for c in range(pt.COLS) if only is None else [only]:
            mode = self.modes[c].get()
            if mode == "hand":
                continue
            col = pt.column(self.seed(c), mode, random.Random(self.shuffle_seed * 100 + c))
            for r in range(1, pt.ROWS):
                if (r, c) not in self.manual:
                    self.set_cell(r, c, str(col[r]) if col else "")

    def on_cell(self, r, c):
        if self.busy:
            return
        text = self.vars[r][c].get().strip()
        if r == 0:
            self.regenerate(only=c)
        elif self.modes[c].get() != "hand":
            if text:
                self.manual.add((r, c))
            else:                               # emptied: go back to the automatic value
                self.manual.discard((r, c))
                self.regenerate(only=c)
        self.refresh()

    def on_mode_change(self, c):
        self.regenerate(only=c)
        modes = {m.get() for m in self.modes}
        if len(modes) > 1:
            self.preset.set("Custom (mixed columns)")
        else:  # all columns equal again: show the matching preset name
            self.preset.set(next(p for p, m in pt.PRESETS.items() if m in modes))
        self.refresh()

    def apply_preset(self):
        mode = pt.PRESETS[self.preset.get()]
        for m in self.modes:
            m.set(mode)
        self.regenerate()
        self.refresh()

    def on_paste(self, r, c):
        """Pasting a block copied from Excel (tabs/newlines) spreads it over the grid."""
        try:
            text = self.root.clipboard_get()
        except tk.TclError:
            return None
        if "\t" not in text and "\n" not in text.strip():
            return None                         # a single value: normal paste
        lines = text.strip("\r\n").splitlines()
        for i, line in enumerate(lines):
            for j, value in enumerate(line.split("\t")):
                rr, cc = r + i, c + j
                if rr < pt.ROWS and cc < pt.COLS:
                    value = re.sub(r"\.0+$", "", value.strip())
                    self.set_cell(rr, cc, value)
                    if rr > 0 and self.modes[cc].get() != "hand":
                        (self.manual.add if value else self.manual.discard)((rr, cc))
        self.regenerate()
        self.refresh()
        return "break"

    # ------------------------------------------------------------------ display
    def refresh(self):
        invalid, duplicated, missing = pt.analyze(self.cells())
        for r in range(pt.ROWS):
            for c in range(pt.COLS):
                text = self.vars[r][c].get().strip()
                if (r, c) in invalid or (text.isdigit() and int(text) in duplicated):
                    bg = BG_BAD
                elif (r, c) in self.manual:
                    bg = BG_MANUAL
                elif r == 0:
                    bg = BG_SEED
                else:
                    bg = BG_SECTION[section_of(r, c) in LIGHTER]
                self.entries[r][c].configure(bg=bg)

        ok = not (invalid or duplicated or missing)
        empty = not invalid and len(missing) == pt.MAX_NUMBER
        problems = []
        if invalid:
            problems.append(f"{len(invalid)} cell(s) are not a whole number 1-90")
        if duplicated:
            problems.append("repeated: " + ", ".join(map(str, sorted(duplicated))))
        if missing:
            shown = ", ".join(map(str, missing[:14])) + (" ..." if len(missing) > 14 else "")
            problems.append(f"missing {len(missing)}: {shown}")

        if ok:
            self.status.set("OK - every number from 1 to 90 appears exactly once.")
        elif empty:
            self.status.set("Type the first row to start.")
        else:
            self.status.set("   |   ".join(problems))
        self.status_label.configure(foreground="#1b7f3a" if ok else "#666666" if empty else "#b00020")
        self.append_btn.configure(state="normal" if ok and self.name.get().strip() else "disabled")

    def reload_workbook_info(self):
        try:
            self.existing, errors = bt.read_tables(bt.XLSX)
        except OSError as e:  # missing file, or locked by another program
            self.existing, errors = [], [str(e)]
        numbers = [int(m.group(1)) for t in self.existing if (m := re.fullmatch(r"Table (\d+)", t["name"]))]
        self.name.set(f"Table {max(numbers) + 1}" if numbers else f"Table {len(self.existing)}")
        self.info.configure(text=f"tables.xlsx has {len(self.existing)} tables"
                                 + ("  (with problems!)" if errors else ""))

    # ------------------------------------------------------------------ buttons
    def randomize_first_row(self):
        self.manual.clear()                     # a new random table: forget earlier hand edits
        row = pt.random_first_row([m.get() for m in self.modes])
        for c, n in enumerate(row):
            self.set_cell(0, c, str(n))
        self.regenerate()
        self.refresh()

    def remix(self):
        self.shuffle_seed = random.randrange(1 << 30)
        self.regenerate()
        self.refresh()

    def reset_edits(self):
        self.manual.clear()
        self.regenerate()
        self.refresh()

    def clear_all(self):
        self.manual.clear()
        for r in range(pt.ROWS):
            for c in range(pt.COLS):
                self.set_cell(r, c, "")
        self.refresh()
        self.entries[0][0].focus_set()

    def open_workbook(self):
        if bt.XLSX.exists():
            os.startfile(bt.XLSX)  # Windows
        else:
            messagebox.showerror("Not found", f"{bt.XLSX} does not exist yet.\nRun:  python tools/build_tables.py --export")

    def append(self):
        name = self.name.get().strip()
        data = [[int(self.vars[r][c].get()) for c in range(pt.COLS)] for r in range(pt.ROWS)]
        try:
            existing, _errors = bt.read_tables(bt.XLSX)
        except FileNotFoundError:
            messagebox.showerror("Not found", f"{bt.XLSX} does not exist.\nCreate it with:  python tools/build_tables.py --export")
            return
        except PermissionError:
            messagebox.showerror(*self.LOCKED)
            return
        if any(t["name"] == name for t in existing):
            messagebox.showerror("Name already used", f'There is already a table called "{name}". Pick another name.')
            return
        twin = next((t["name"] for t in existing if t["data"] == data), None)
        if twin and not messagebox.askyesno(
                "Same numbers already there", f'This table is identical to "{twin}". Append it anyway?'):
            return

        try:
            row = bt.append_table(bt.XLSX, {"name": name, "data": data})
        except PermissionError:
            messagebox.showerror(*self.LOCKED)
            return
        except Exception as e:  # noqa: BLE001 - show anything unexpected instead of dying silently
            messagebox.showerror("Could not append", f"{type(e).__name__}: {e}")
            return

        msg = f'Appended "{name}" at row {row} of tables.xlsx.'
        if self.update_json.get():
            try:
                tables, errors = bt.read_tables(bt.XLSX)
                if errors:
                    msg += "\ntables.json NOT updated - the workbook has problems:\n  - " + "\n  - ".join(errors[:5])
                else:
                    bt.write_json(tables)
                    msg += f"\ntables.json updated ({len(tables)} tables)."
            except OSError as e:
                msg += f"\ntables.json NOT updated ({e}). The table itself was added; run build_tables.py later."
        self.reload_workbook_info()
        self.refresh()
        messagebox.showinfo("Done", msg)


def main():
    try:  # sharp text on high-DPI Windows screens
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:  # noqa: BLE001
        pass
    root = tk.Tk()
    ttk.Style().theme_use("vista" if "vista" in ttk.Style().theme_names() else "clam")
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
