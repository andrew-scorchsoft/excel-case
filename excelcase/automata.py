"""Elementary cellular automata (Wolfram codes 0–255) and their pockets of reducibility.

Everything here has a direct Excel twin, which the Irreducible Tower case relies on:
  step       : new = BITAND(rule, 2^(4·L + 2·C + R)) > 0, with wrap-around neighbours
  checksum   : SUM of 1-based column numbers of lit cells (non-guessable answer format)
  lucas_lit  : Rule 90 from one cell; cell (t, x) lit iff t+x even and BITAND(k, t−k) = 0, k=(t+x)/2
  find_cycle : finite rings are eventually periodic, so detect (transient, period) and fast-forward
"""
from __future__ import annotations

from typing import Sequence

import numpy as np


def rule_table(rule: int) -> list[int]:
    """Output bit for neighbourhood value n = 4L+2C+R (0..7)."""
    return [(rule >> n) & 1 for n in range(8)]


def step(row: Sequence[int], rule: int, wrap: bool = True) -> list[int]:
    t = rule_table(rule)
    n = len(row)
    out = []
    for i in range(n):
        if wrap:
            L, R = row[(i - 1) % n], row[(i + 1) % n]
        else:
            L = row[i - 1] if i > 0 else 0
            R = row[i + 1] if i < n - 1 else 0
        out.append(t[4 * L + 2 * row[i] + R])
    return out


def run(row: Sequence[int], rule: int, floors: int, wrap: bool = True) -> list[list[int]]:
    """[floor 0 .. floor `floors`]."""
    rows = [list(row)]
    for _ in range(floors):
        rows.append(step(rows[-1], rule, wrap))
    return rows


def checksum(row: Sequence[int]) -> int:
    return sum(i + 1 for i, v in enumerate(row) if v)


def lucas_lit(t: int, x: int) -> bool:
    """Rule 90 grown from a single lit cell at x=0 on an unbounded row: is (floor t, offset x) lit?"""
    if abs(x) > t or (t + x) % 2:
        return False
    k = (t + x) // 2
    return (k & (t - k)) == 0


def find_cycle(row: Sequence[int], rule: int, limit: int = 100_000) -> tuple[int, int]:
    """(transient, period): floor `transient` is the first floor that recurs, every `period` floors."""
    seen = {tuple(row): 0}
    cur = list(row)
    for f in range(1, limit + 1):
        cur = step(cur, rule)
        key = tuple(cur)
        if key in seen:
            return seen[key], f - seen[key]
        seen[key] = f
    raise RuntimeError("no cycle within limit")


def floor_at(row: Sequence[int], rule: int, target: int) -> list[int]:
    """State at an astronomically high floor via cycle detection (exact)."""
    mu, lam = find_cycle(row, rule)
    n = target if target < mu else mu + (target - mu) % lam
    cur = list(row)
    for _ in range(n):
        cur = step(cur, rule)
    return cur


def is_free_flow_184(row: Sequence[int]) -> bool:
    """Rule 184 free flow: no car has a car directly in front (to its right, wrapping)."""
    n = len(row)
    return not any(row[i] and row[(i + 1) % n] for i in range(n))


def rotate(row: Sequence[int], k: int) -> list[int]:
    """Shift right by k (with wrap): new[i] = old[i-k]."""
    n = len(row)
    return [row[(i - k) % n] for i in range(n)]
