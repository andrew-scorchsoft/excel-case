"""Deterministic kart-race engine for 'Grid Prix' style cases - now with branching routes.

A track is a MAIN loop (cells 0..N-1, cell 0 = start/finish) plus SHORTCUTS: side routes that leave the
main loop at an entry cell and rejoin it at an exit cell. Each shortcut has a sign stating who takes it;
anyone who qualifies always does. So every racer has their own fixed lap ROUTE. Distances, corners and
the ramp are measured along that racer's own route; slipstream uses physical cells, so racers on
different routes still interact where routes share track.

Every rule appears verbatim on the case sheet, and the engine has switches for common player mistakes so the
wrong-answer map can prove each rule matters.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Callable, Sequence

POINTS = [10, 8, 6, 5, 4, 3, 2, 1]


def stats_from_build(engine: int, tyres: int, body: int) -> tuple[int, int, int]:
    """Kart build → (top speed, acceleration, grip). Floors create plateaus: some build points buy nothing."""
    return 2 + (2 * engine) // 3, 1 + body // 4, 1 + tyres // 2


def legal_builds(total: int = 10, lo: int = 1, hi: int = 8) -> list[tuple[int, int, int]]:
    return [(e, t, total - e - t) for e in range(lo, hi + 1) for t in range(lo, hi + 1) if lo <= total - e - t <= hi]


@dataclass(frozen=True)
class Racer:
    initial: str
    name: str
    icon: str
    top: int
    acc: int
    grip: int
    ability: str = ""          # BigWheels | Skater | Slipstreamer | Rocket | Hopper | ""
    build: tuple[int, int, int] | None = None     # (engine, tyres, body) when stats come from a build

    @classmethod
    def from_build(cls, initial, name, icon, build, ability=""):
        return cls(initial, name, icon, *stats_from_build(*build), ability, tuple(build))

    def describe(self) -> str:
        return {"BigWheels": "Big Wheels: on sand their speed limit is 3 (not 2).",
                "Skater": "Skater: ice is plain road for them (they speed up as usual; corner limits apply).",
                "Slipstreamer": "Slipstreamer: slipstream gives +2 top speed (not +1).",
                "Rocket": "Rocket: on a boost pad the new speed is top speed + 3 (not + 2).",
                "Hopper": "Hopper: the only one who can jump the lava (lava ramp rule, Level 2).",
                "": "No special ability."}[self.ability]


def polyline(points: Sequence[tuple[int, int]], closed: bool) -> list[tuple[int, int]]:
    """Cells visited walking straight (horizontal/vertical) between consecutive waypoints."""
    pts = list(points) + ([points[0]] if closed else [])
    out = [pts[0]]
    for (r0, c0), (r1, c1) in zip(pts, pts[1:]):
        if r0 != r1 and c0 != c1:
            raise ValueError(f"waypoints {(r0, c0)} → {(r1, c1)} are not in a straight line")
        dr, dc = (r1 > r0) - (r1 < r0), (c1 > c0) - (c1 < c0)
        r, c = r0, c0
        while (r, c) != (r1, c1):
            r, c = r + dr, c + dc
            out.append((r, c))
    return out[:-1] if closed else out


@dataclass
class Shortcut:
    key: str                                   # one letter, used in cell ids (A1, A2, ...)
    name: str
    waypoints: list[tuple[int, int]]           # first and last must be main-loop cells
    rule_text: str
    rule: Callable[[Racer], bool]
    surface: str = "r"                         # default surface of its cells
    cells: list[tuple[int, int]] = field(default_factory=list)
    surfaces: list[str] = field(default_factory=list)
    entry: int = -1
    exit: int = -1


@dataclass
class Track:
    name: str
    size: tuple[int, int]                      # (rows, cols) of the map
    main_waypoints: list[tuple[int, int]]
    shortcuts: list[Shortcut] = field(default_factory=list)
    patches: list[tuple[int, int, int, int, str]] = field(default_factory=list)   # (r1,c1,r2,c2,surface)
    ramp: tuple[int, int] | None = None
    landing: tuple[int, int] | None = None
    theme: str = "desert"

    def __post_init__(self):
        self.main = polyline(self.main_waypoints, closed=True)
        if len(set(self.main)) != len(self.main):
            raise ValueError(f"{self.name}: main loop crosses itself")
        idx = {c: k for k, c in enumerate(self.main)}
        self.main_surface = [self._patch(c, "r") for c in self.main]
        self.main_surface[0] = "S"
        if self.ramp:
            self.main_surface[idx[self.ramp]] = "j"
            self.main_surface[idx[self.landing]] = "L"
        used = set(self.main)
        for sc in self.shortcuts:
            path = polyline(sc.waypoints, closed=False)
            sc.entry, sc.exit = idx[path[0]], idx[path[-1]]
            sc.cells = path[1:-1]
            if used & set(sc.cells):
                raise ValueError(f"{self.name}/{sc.name}: shortcut overlaps other track")
            if not 0 < sc.entry < sc.exit:
                raise ValueError(f"{self.name}/{sc.name}: must leave and rejoin the main loop in lap order, after cell 0")
            used |= set(sc.cells)
            sc.surfaces = [self._patch(c, sc.surface) for c in sc.cells]
        spans = sorted((sc.entry, sc.exit) for sc in self.shortcuts)
        if any(a[1] > b[0] for a, b in zip(spans, spans[1:])):
            raise ValueError(f"{self.name}: shortcuts overlap along the lap")

    def _patch(self, cell, default):
        for r1, c1, r2, c2, s in self.patches:
            if r1 <= cell[0] <= r2 and c1 <= cell[1] <= c2:
                return s
        return default

    @property
    def n(self) -> int:
        return len(self.main)

    def cell_id(self, kind: str, k: int) -> str:
        return str(k) if kind == "M" else f"{kind}{k + 1}"

    def route(self, racer: Racer | None, use_shortcuts: bool = True) -> list[dict]:
        """The racer's lap: [{id, cell, surface, corner}] in driving order, starting at cell 0."""
        taken = {sc.entry: sc for sc in self.shortcuts if use_shortcuts and racer is not None and sc.rule(racer)}
        out, k = [], 0
        while k < self.n:
            out.append(dict(id=str(k), cell=self.main[k], surface=self.main_surface[k]))
            if k in taken:
                sc = taken[k]
                out += [dict(id=f"{sc.key}{j + 1}", cell=c, surface=s) for j, (c, s) in enumerate(zip(sc.cells, sc.surfaces))]
                k = sc.exit
                continue
            k += 1
        L = len(out)
        for j in range(L):
            (a, b), (c, d), (e, f) = out[j - 1]["cell"], out[j]["cell"], out[(j + 1) % L]["cell"]
            out[j]["corner"] = (c - a, d - b) != (e - c, f - d)
        return out

    def main_corners(self) -> list[int]:
        return [k for k, step in enumerate(self.route(None)) if step["corner"]]


@dataclass
class RaceResult:
    order: list[str]
    finish_tick: dict[str, int]
    history: list[dict[str, tuple[int, int]]]      # per tick: initial -> (distance, speed) at END of tick
    lap_length: dict[str, int]


def race(track: Track, racers: Sequence[Racer], grid: Sequence[str], laps: int = 3, max_ticks: int = 600,
         slipstream: bool = True, synchronous: bool = True, ice_rule: bool = True, jumps: bool = True,
         rocket: bool = True, shortcuts: bool = True, corners_mine: bool = True,
         route_as: dict[str, "Racer"] | None = None) -> RaceResult:
    """Simulate. Keyword switches model player mistakes for the wrong-answer map:
    corners_mine=False uses MAIN-loop corners even on shortcuts (a classic misreading)."""
    by = {r.initial: r for r in racers}
    slot = {ini: k for k, ini in enumerate(grid)}
    # route_as lets a mistake be modelled: routes chosen with OLD stats while racing with new ones
    routes = {ini: track.route((route_as or {}).get(ini, by[ini]), use_shortcuts=shortcuts) for ini in grid}
    if not corners_mine:
        main_corner = {str(k) for k in track.main_corners()}
        for rt in routes.values():
            for st in rt:
                st["corner"] = st["id"] in main_corner
    L = {ini: len(rt) for ini, rt in routes.items()}
    pos = {}
    for ini, rt in routes.items():
        pos[ini] = {"ramp": next((j for j, s in enumerate(rt) if s["surface"] == "j"), None),
                    "land": next((j for j, s in enumerate(rt) if s["surface"] == "L"), None)}
    d = {ini: -slot[ini] for ini in grid}
    v = {ini: 0 for ini in grid}
    finish, history = {}, []
    for t in range(1, max_ticks + 1):
        start_d = dict(d)
        # Who is still racing is also read at the START of the tick: a racer who crosses the line during this
        # tick still gives slipstream this tick, whatever their grid slot. (Reading `finish` live made the result
        # depend on the order the loop happens to visit racers in, which the case rules never mention.)
        gone_at_start = set(finish)
        for ini in grid:
            if ini in finish:
                continue
            r, rt, n = by[ini], routes[ini], L[ini]
            src = start_d if synchronous else d
            gone = gone_at_start if synchronous else finish
            here = rt[d[ini] % n]
            bonus = 0
            if slipstream:
                ahead = {rt[(d[ini] + 1) % n]["id"], rt[(d[ini] + 2) % n]["id"]}
                occupied = {routes[o][src[o] % L[o]]["id"] for o in grid if o != ini and o not in gone}
                if ahead & occupied:
                    bonus = 2 if r.ability == "Slipstreamer" else 1
            surf = here["surface"]
            if surf == "b":
                nv = r.top + (3 if (r.ability == "Rocket" and rocket) else 2)
            elif surf == "i" and ice_rule and r.ability != "Skater":
                nv = v[ini]
            else:
                nv = min(v[ini] + r.acc, r.top + bonus)
                if surf == "s":
                    nv = min(nv, 3 if r.ability == "BigWheels" else 2)
                if here["corner"]:
                    nv = min(nv, r.grip + 1)
            p = pos[ini]
            if surf == "j" and jumps and r.ability == "Hopper" and nv >= 4 and p["land"] is not None:
                d[ini] += (p["land"] - p["ramp"]) % n
            else:
                d[ini] += nv
            v[ini] = nv
            if d[ini] >= laps * n:
                finish[ini] = t
        history.append({ini: (d[ini], v[ini]) for ini in grid})
        if len(finish) == len(grid):
            break
    # same tick: whoever is further past the finish line (cells beyond 3 laps of THEIR route) first
    order = sorted(grid, key=lambda ini: (finish.get(ini, 10 ** 9), -(d[ini] - laps * L[ini]), slot[ini]))
    return RaceResult(order, finish, history, L)


def championship(results: Sequence[RaceResult]) -> list[tuple[str, int]]:
    pts, wins = {}, {}
    for res in results:
        for pos, ini in enumerate(res.order):
            pts[ini] = pts.get(ini, 0) + POINTS[pos]
        wins[res.order[0]] = wins.get(res.order[0], 0) + 1
    last = {ini: pos for pos, ini in enumerate(results[-1].order)}
    ranking = sorted(pts, key=lambda ini: (-pts[ini], -wins.get(ini, 0), last[ini]))
    return [(ini, pts[ini]) for ini in ranking]
