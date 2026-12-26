"""
Fill rules for bingo tables (no GUI code, so it can be tested on its own).

A table is 9 rows x 10 columns holding 1..90 exactly once. In the tables we use, every
column is ONE GROUP of 9 numbers, walked in some order starting from the column's top cell.
There are two kinds of group:

    decade : 1-9, 11-19, 21-29 ... 81-89, and the "tens" 10,20,...,90
    units  : numbers with the same last digit: 1,11,...,81 / 2,12,...,82 / ... / 10,20,...,90

and a column mode says how to walk the group, starting at the number typed in the top cell:

    +1    decade group, counting up, wrapping round   (the old Excel formula: 19 -> 11, 90 -> 10)
    -1    decade group, counting down, wrapping round
    +10   units group, stepping up by 10, wrapping round  (81 -> 1)
    -10   units group, stepping down by 10, wrapping round
    mix 1 / mix 10   same groups, but the other 8 numbers in random order
    hand  no automatic fill
"""

import random
from collections import Counter

ROWS, COLS, MAX_NUMBER = 9, 10, 90

MODES = ["+1", "-1", "+10", "-10", "mix 1", "mix 10", "hand"]
KIND = {"+1": "decade", "-1": "decade", "mix 1": "decade",
        "+10": "units", "-10": "units", "mix 10": "units", "hand": "decade"}

# name shown in the pattern drop-down -> mode applied to every column
PRESETS = {
    "Decade, counting up  (like the old Excel)": "+1",
    "Decade, counting down": "-1",
    "Units, step +10": "+10",
    "Units, step -10": "-10",
    "Mixed order inside each decade": "mix 1",
    "Mixed order inside each units group": "mix 10",
    "By hand (no auto-fill)": "hand",
}


def valid_number(n):
    return isinstance(n, int) and 1 <= n <= MAX_NUMBER


def members(kind, n):
    """The 9 numbers of n's group, in natural (ascending) order."""
    if kind == "decade":
        if n % 10 == 0:
            return list(range(10, MAX_NUMBER + 1, 10))
        base = (n - 1) // 10 * 10
        return list(range(base + 1, base + 10))
    start = n % 10 or 10
    return list(range(start, MAX_NUMBER + 1, 10))


def column(seed, mode, rng=None):
    """The 9 numbers of a column starting with `seed`, or None if it can't be filled."""
    if mode == "hand" or not valid_number(seed):
        return None
    group = members(KIND[mode], seed)
    i = group.index(seed)
    if mode in ("+1", "+10"):
        return [group[(i + k) % 9] for k in range(9)]
    if mode in ("-1", "-10"):
        return [group[(i - k) % 9] for k in range(9)]
    rest = [n for n in group if n != seed]
    (rng or random).shuffle(rest)
    return [seed] + rest


def random_first_row(modes, rng=None):
    """10 top-row numbers from 10 different groups (so the table can be valid)."""
    rng = rng or random
    kinds = [KIND[m] for m in modes]
    kind = "units" if kinds.count("units") > len(kinds) / 2 else "decade"
    # one number from each of the 10 groups: ...
    reps = list(range(1, 90, 10)) + [10] if kind == "decade" else list(range(1, 10)) + [10]
    picks = [rng.choice(members(kind, r)) for r in reps]
    rng.shuffle(picks)
    return picks


def analyze(cells):
    """cells: 9x10 of strings. Returns (invalid, duplicated, missing) for display/validation.

    invalid    : set of (row, col) holding something that isn't a whole number 1-90
    duplicated : set of numbers that appear more than once
    missing    : sorted list of numbers 1-90 that don't appear
    """
    counts, invalid = Counter(), set()
    for r, row in enumerate(cells):
        for c, text in enumerate(row):
            text = text.strip()
            if not text:
                continue
            if text.isdigit() and valid_number(int(text)):
                counts[int(text)] += 1
            else:
                invalid.add((r, c))
    duplicated = {n for n, k in counts.items() if k > 1}
    missing = sorted(set(range(1, MAX_NUMBER + 1)) - set(counts))
    return invalid, duplicated, missing
