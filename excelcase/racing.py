"""Deterministic kart-race engine for 'Grid Prix' style cases.

Rules are short, stated and synchronous (every racer decides from the START-of-tick state), so a
spreadsheet can model a race as a grid of ticks × racers. Every rule here appears verbatim on the case sheet.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Sequence

SURFACE_NAMES = {"r": "road", "S": "start", "s": "sand", "i": "ice", "b": "boost", "j": "ramp", "L": "landing"}


@dataclass(frozen=True)
class Racer:
    initial: str
    name: str
    icon: str
    top: int
    acc: int
    grip: int
    ability: str = ""          # BigWheels | Skater | Slipstreamer | Rocket | Hopper | ""

    def describe(self) -> str:
        return {"BigWheels": "Big Wheels: sand only slows them to 3 (not 2).",
                "Skater": "Skater: speeds up normally on ice.",
                "Slipstreamer": "Slipstreamer: slipstream gives +2 (not +1).",
                "Rocket": "Rocket: boost pads give top speed + 3 (not + 2).",
                "Hopper": "Hopper: jumps the ramp if their speed is 4 or more.",
                "": "No special ability."}[self.ability]


@dataclass
class Track:
    name: str
    rows: list[str]
    order: list[tuple[int, int]] = field(default_factory=list)     # loop cells, index 0 = start/finish
    surface: list[str] = field(default_factory=list)
    corner: list[bool] = field(default_factory=list)
    ramp: int | None = None
    landing: int | None = None

    def __post_init__(self):
        H, W = len(self.rows), len(self.rows[0])
        path = {(i, j) for i in range(H) for j in range(W) if self.rows[i][j] not in ".~"}
        nb = lambda c: [(c[0] + a, c[1] + b) for a, b in ((-1, 0), (1, 0), (0, -1), (0, 1)) if (c[0] + a, c[1] + b) in path]
        bad = [c for c in path if len(nb(c)) != 2]
        if bad:
            raise ValueError(f"{self.name}: track cells without exactly 2 neighbours: {bad}")
        start = next(c for c in path if self.rows[c[0]][c[1]] == "S")
        first = (start[0], start[1] + 1) if (start[0], start[1] + 1) in path else nb(start)[0]
        order = [start, first]
        while True:
            nxt = [c for c in nb(order[-1]) if c != order[-2]][0]
            if nxt == start:
                break
            order.append(nxt)
        if len(order) != len(path):
            raise ValueError(f"{self.name}: track is not a single loop")
        self.order = order
        self.surface = [self.rows[i][j] for i, j in order]
        n = len(order)
        self.corner = []
        for k in range(n):
            (a, b), (c, d), (e, f) = order[k - 1], order[k], order[(k + 1) % n]
            self.corner.append((c - a, d - b) != (e - c, f - d))
        self.ramp = next((k for k, s in enumerate(self.surface) if s == "j"), None)
        self.landing = next((k for k, s in enumerate(self.surface) if s == "L"), None)

    @property
    def n(self) -> int:
        return len(self.order)

    @property
    def jump(self) -> int | None:
        return None if self.ramp is None else (self.landing - self.ramp) % self.n


@dataclass
class RaceResult:
    order: list[str]
    finish_tick: dict[str, int]
    history: list[dict[str, tuple[int, int]]]      # per tick: initial -> (distance, speed) at END of tick


def race(track: Track, racers: Sequence[Racer], grid: Sequence[str], laps: int = 3, max_ticks: int = 400,
         slipstream: bool = True, synchronous: bool = True, ice_rule: bool = True, jumps: bool = True,
         rocket: bool = True, finished_leave: bool = True) -> RaceResult:
    """Simulate. The keyword switches exist to model player mistakes for the wrong-answer map."""
    by = {r.initial: r for r in racers}
    slot = {ini: k for k, ini in enumerate(grid)}
    d = {ini: -slot[ini] for ini in grid}          # pole on the line, others one cell further back each
    v = {ini: 0 for ini in grid}
    finish, history, goal = {}, [], laps * track.n
    for t in range(1, max_ticks + 1):
        start_d = dict(d)
        active = [ini for ini in grid if ini not in finish or not finished_leave]
        for ini in grid:
            if ini in finish:
                continue
            r = by[ini]
            src = start_d if synchronous else d
            c = d[ini] % track.n
            surf, corner = track.surface[c], track.corner[c]
            bonus = 0
            if slipstream and any(o != ini and 1 <= src[o] - d[ini] <= 2 for o in active):
                bonus = 2 if r.ability == "Slipstreamer" else 1
            if surf == "b":
                nv = r.top + (3 if (r.ability == "Rocket" and rocket) else 2)
            elif surf == "i" and ice_rule and r.ability != "Skater":
                nv = v[ini]
            else:
                nv = min(v[ini] + r.acc, r.top + bonus)
                if surf == "s":
                    nv = min(nv, 3 if r.ability == "BigWheels" else 2)
                if corner:
                    nv = min(nv, r.grip + 1)
            if surf == "j" and jumps and r.ability == "Hopper" and nv >= 4:
                d[ini] += track.jump
            else:
                d[ini] += nv
            v[ini] = nv
            if d[ini] >= goal:
                finish[ini] = t
        history.append({ini: (d[ini], v[ini]) for ini in grid})
        if len(finish) == len(grid):
            break
    order = sorted(grid, key=lambda ini: (finish.get(ini, 10 ** 9), -d[ini], slot[ini]))
    return RaceResult(order, finish, history)


POINTS = [10, 8, 6, 5, 4, 3, 2, 1]


def championship(results: Sequence[RaceResult]) -> list[tuple[str, int]]:
    pts, wins = {}, {}
    for res in results:
        for pos, ini in enumerate(res.order):
            pts[ini] = pts.get(ini, 0) + POINTS[pos]
        wins[res.order[0]] = wins.get(res.order[0], 0) + 1
    last = {ini: pos for pos, ini in enumerate(results[-1].order)}
    ranking = sorted(pts, key=lambda ini: (-pts[ini], -wins.get(ini, 0), last[ini]))
    return [(ini, pts[ini]) for ini in ranking]
