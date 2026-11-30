"""Running a live event safely (red-team finding: default seeds let anyone regenerate the key).

Rules for competition builds:
1. Seed with ``event_seed()``: 64 random bits, so brute-forcing seeds is hopeless.
2. Keep the generator code for event cases PRIVATE. With the public generator, a player could parse their own data
   and run the solvers on it, whatever the seed.
3. Ship only the player .xlsx. Keep .key.json and .solution.xlsx off any shared drive until the event ends.
"""
from __future__ import annotations

import secrets

PRACTICE_SEED_LIMIT = 2 ** 32


def event_seed() -> int:
    return secrets.randbits(64)


def seed_from_argv(argv, default: int) -> int:
    """`python examples/x.py` → default demo seed; `python examples/x.py 123` → 123; `... event` → secret seed."""
    if len(argv) > 1:
        return event_seed() if argv[1] == "event" else int(argv[1])
    return default
