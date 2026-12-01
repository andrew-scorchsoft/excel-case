"""Example 1 - a visual grid case: "Shipwreck Cove".

Shows: terrain map painted from data with conditional formatting (so the codes
stay readable by formulas), icons layered on top, rulers, a legend, a walk
simulation, weighted costs, and a BFS shortest-path final level.

    python examples/treasure_map.py [seed]
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excelcase import Case, CaseBuilder, GridCanvas, Legend, generators as gen, sheets
from excelcase.grid import ICONS
from openpyxl.styles import Font

ROWS, COLS = 30, 30
CODES = {"deep": "D", "water": "W", "sand": "S", "grass": "G", "forest": "F", "mountain": "M", "snow": "M"}
COLOURS = {"D": "deep", "W": "water", "S": "sand", "G": "grass", "F": "forest", "M": "mountain"}
COST = {"S": 1, "G": 1, "F": 2, "W": 3, "M": 5, "D": 8, "*": 1}
GEM, CASTLE, START = ICONS["treasure"], ICONS["castle"], ICONS["start"]


def generate(seed: int) -> dict:
    """Retry islands until the data genuinely tests the rules: the edge rule (see _edge_matters), the Level 5
    tide (see _tide_matters) and the Level 6 live tide (see choose_live_tide). Every check is bounded, so an
    unlucky island is dropped after a few seconds instead of stalling the build."""
    for attempt in range(3000):
        d = _generate_once(gen.rng(seed * 1000 + attempt))
        if _edge_matters(d) and _tide_matters(d) and choose_live_tide(d, seed):
            return d
    raise RuntimeError("no island where the edge and both tides matter for this seed")


def _edge_matters(d) -> bool:
    """The log must run into the map edge at least once, so the 'blocked step' rules of Levels 2 and 3 are
    really tested (a walk that never touches the edge gives the same answers whatever you do there)."""
    return len(blocked_steps(d)) >= 1


def _tide_matters(d) -> bool:
    ei, ej = walk(d)[-1]
    if (ei, ej) in d["gems"]:            # expert: ending on a gem makes 'within 8' ambiguous to some; avoid it
        return False
    if not any(abs(i - ei) + abs(j - ej) == 8 for i, j in d["gems"]):         # tests '≤ 8' vs '< 8'
        return False
    near = [(i + 1) * 100 + j + 1 for i, j in d["gems"] if abs(i - ei) + abs(j - ej) <= 8]
    if len(near) < 2 or sum(near) < 650:  # L4Q1 must be a real sum, with enough answer space to carry the codex
        return False                      # (one nearby gem made validate fail with codex-small-space)
    if len({gem_checksum(d), gem_checksum(d, 7), gem_checksum(d, chebyshev=True)}) < 3:
        return False                      # each listed L4Q1 mistake must give its own wrong answer
    if gem_distance_total(d) == gem_distance_total(d, euclid=True):
        return False                      # same for L4Q2
    best = tide_bfs(d)[0]
    if best.get(d["castle"], 0) < 15:    # the castle should be a real journey (and reachable), not next door
        return False
    if best[d["castle"]] == gen.bfs(d["grid"], d["start"], lambda v: v not in ("M", "D")).get(d["castle"]):
        return False                     # the tide must change the castle route (L5's example, and L6 needs it)
    def total(**kw):
        b = tide_bfs(d, **kw)[0] if kw else best
        return sum(b.get(g, 0) for g in d["gems"])
    proper = total()
    variants = [total(use_tide=False), total(high=(0, 1)), total(wait=False)]
    return len({proper, *variants}) == 4 and abs(proper - variants[0]) >= 0.1 * proper


def _generate_once(r) -> dict:
    grid = [[CODES[t] for t in row] for row in gen.terrain(ROWS, COLS, r, scale=8)]
    land = ["S", "G", "F"]
    start = gen.scatter(grid, START, 1, r, allowed=["S", "G"])[0]
    gems = gen.scatter(grid, GEM, 25, r, allowed=land, avoid={start})
    castle = gen.scatter(grid, CASTLE, 1, r, allowed=["G", "F"], avoid={start, *gems})[0]
    moves = gen.walk_instructions(40, r, max_steps=4)
    d = dict(grid=grid, start=start, gems=gems, castle=castle, moves=moves)
    # L1Q2 square: its value must differ from the Excel-address twin on the Map sheet (top-left square sits at
    # sheet cell MAP_R0/MAP_C0), so reading the Excel cell instead of the ruler square is caught
    cands = [(i, j) for i in range(ROWS) for j in range(COLS)
             if 0 <= i - (MAP_R0 - 1) < ROWS and 0 <= j - (MAP_C0 - 1) < COLS and i >= MAP_R0 - 1 and j >= MAP_C0 - 1
             and terrain_at(d, i, j) != terrain_at(d, i - (MAP_R0 - 1), j - (MAP_C0 - 1))
             and terrain_at(d, i, j) != "*" and 5 <= i and 5 <= j]
    d["probe_sq"] = r.choice(cands)
    return d


def walk(d: dict, n: int | None = None) -> list[tuple[int, int]]:
    """Every cell visited (after each single step). Moves stop at the map edge."""
    (i, j), cells = d["start"], []
    for dirn, steps in d["moves"][:n]:
        di, dj = gen.DIRS[dirn]
        for _ in range(steps):
            ni, nj = i + di, j + dj
            if 0 <= ni < ROWS and 0 <= nj < COLS:
                i, j = ni, nj
            cells.append((i, j))
    return cells


def blocked_steps(d: dict, n: int | None = None) -> list[int]:
    """Indexes (into walk()) of the single steps that were blocked by the map edge."""
    cells = [d["start"], *walk(d, n)]
    return [k for k in range(len(cells) - 1) if cells[k + 1] == cells[k]]


def _n(n: int, noun: str) -> str:
    """'1 single step', '7 single steps'."""
    return f"{n} {noun}" + ("" if n == 1 else "s")


def _example_moves(d: dict) -> int:
    """How many log rows the worked examples of Levels 2 and 3 cover: at least 3 and at least 6 single steps,
    and, when the log hits the edge within its first 12 rows, far enough to include the first blocked step
    (so the example lets a player check their edge handling too)."""
    k = 3
    while len(walk(d, k)) < 6 and k < len(d["moves"]):
        k += 1
    for kk in range(k, 13):
        if blocked_steps(d, kk):
            return kk
    return k


def gem_checksum(d: dict, k: int = 8, chebyshev: bool = False) -> int:
    """L4Q1: sum of row×100 + column over the gems within distance k of the log's end square."""
    ei, ej = walk(d)[-1]
    dist = (lambda i, j: max(abs(i - ei), abs(j - ej))) if chebyshev else (lambda i, j: abs(i - ei) + abs(j - ej))
    return sum((i + 1) * 100 + (j + 1) for i, j in d["gems"] if dist(i, j) <= k)


def gem_distance_total(d: dict, euclid: bool = False) -> int:
    """L4Q2: total distance from ▶ to every gem (Manhattan; the Euclidean total, rounded, is a listed mistake)."""
    si, sj = d["start"]
    if euclid:
        return round(sum(((i - si) ** 2 + (j - sj) ** 2) ** 0.5 for i, j in d["gems"]))
    return sum(abs(i - si) + abs(j - sj) for i, j in d["gems"])


def targets_total(d: dict, first: dict) -> int:
    """Level 6 checksum from a {square: earliest arrival} table: castle + every gem, unreachable = 0."""
    return first.get(d["castle"], 0) + sum(first.get(g, 0) for g in d["gems"])


def label(pos) -> str:
    return f"{sheets.col(pos[1] + 1)}{pos[0] + 1}"


def terrain_at(d, i, j):
    v = d["grid"][i][j]
    return v if v in COST else "*"


TIDE_PERIOD, HIGH_TIDE = 4, (2, 3)
MAP_R0, MAP_C0 = 3, 2          # sheet row/column of map square A1 (GridCanvas top=3, left=2)


def tide_bfs(d, high=HIGH_TIDE, use_tide=True, wait=True):
    """Fewest steps with the tide rule. State = (row, col, step MOD 4). Each step moves N/S/E/W or waits.
    After step k with k MOD 4 in `high` it is high tide and you may not be on a W square. M and D are never allowed.
    Returns ({(i, j): fewest steps}, (dist, prev)) - first arrival at each square in any tide phase."""
    from collections import deque
    g = d["grid"]
    def ok(i, j, k):
        v = g[i][j]
        if v in ("M", "D"):
            return False
        if use_tide and v == "W" and k % TIDE_PERIOD in high:
            return False
        return True
    start = (*d["start"], 0)
    dist, prev, best = {start: 0}, {start: None}, {d["start"]: 0}
    q = deque([start])
    while q:
        i, j, par = q.popleft()
        k = dist[(i, j, par)] + 1
        for di, dj in ((((0, 0),) if wait else ()) + tuple(gen.DIRS.values())):
            a, b = i + di, j + dj
            nxt = (a, b, k % TIDE_PERIOD)
            if 0 <= a < ROWS and 0 <= b < COLS and nxt not in dist and ok(a, b, k):
                dist[nxt], prev[nxt] = k, (i, j, par)
                best.setdefault((a, b), k)
                q.append(nxt)
    return best, (dist, prev)


def tide_path(d, goal):
    best, (dist, prev) = tide_bfs(d)
    ends = [s for s in dist if s[:2] == goal]
    if not ends:
        return []
    cur = min(ends, key=lambda s: dist[s])
    path = []
    while cur is not None:
        path.append(cur); cur = prev[cur]
    return path[::-1]


# ---- Level 6: the LIVE tide (follows the real event clock) -------------------------------------------
LIVE_PERIOD = 35                      # water height repeats every 35 minutes (5 × 7)
LIVE_WINDOW = 180                     # departure minutes the key covers (a 3-hour event)


def depth_map(d) -> list[list[int]]:
    """Depth of each water square = steps (through water) to the nearest dry square, capped at 3. Deep water D = 9."""
    from collections import deque
    g = d["grid"]
    dep = [[0] * COLS for _ in range(ROWS)]
    q = deque()
    for i in range(ROWS):
        for j in range(COLS):
            if g[i][j] in ("W", "D"):
                dep[i][j] = None
                if any(0 <= i + a < ROWS and 0 <= j + b < COLS and g[i + a][j + b] not in ("W", "D")
                       for a, b in gen.DIRS.values()):
                    dep[i][j] = 1
                    q.append((i, j))
    while q:
        i, j = q.popleft()
        for a, b in gen.DIRS.values():
            x, y = i + a, j + b
            if 0 <= x < ROWS and 0 <= y < COLS and dep[x][y] is None:
                dep[x][y] = dep[i][j] + 1
                q.append((x, y))
    return [[9 if g[i][j] == "D" else min(3, dep[i][j] or 3) if g[i][j] == "W" else 0 for j in range(COLS)]
            for i in range(ROWS)]


def live_height(d, m: int) -> int:
    return d["tideA"][m % 5] + d["tideB"][m % 7]


def live_ok(d, dep, i, j, m) -> bool:
    v = d["grid"][i][j]
    if v in ("M", "D"):
        return False
    if v == "W":
        return dep[i][j] <= 3 - live_height(d, m)
    return True


def live_masks(d, dep=None) -> list[int]:
    """For each minute phase p = m MOD 35: the walkable squares as one big integer (bit i*COLS + j)."""
    dep = dep or depth_map(d)
    return [sum(1 << (i * COLS + j) for i in range(ROWS) for j in range(COLS) if live_ok(d, dep, i, j, p))
            for p in range(LIVE_PERIOD)]


_NOT_COL0 = sum(1 << (i * COLS + j) for i in range(ROWS) for j in range(1, COLS))
_NOT_COLN = sum(1 << (i * COLS + j) for i in range(ROWS) for j in range(COLS - 1))
_ALL = (1 << (ROWS * COLS)) - 1


def live_first(d, D: int, dep=None, masks: list[int] | None = None) -> dict:
    """{square: earliest event minute you can stand on it}, leaving ▶ at minute D. Steps or waits take one minute
    each; after every minute you must be on a square that is walkable at that minute.

    Literal minute-by-minute simulation of the set of squares you could be standing on (kept as a bitmask, so a
    whole minute is five shifts). It stops when that set equals the set 35 minutes earlier: the tide repeats
    every 35 minutes, so from then on nothing new can ever be reached. Exact, with no time horizon."""
    masks = masks or live_masks(d, dep)
    si, sj = d["start"]
    cur = 1 << (si * COLS + sj)
    seen, first, m, history = cur, {d["start"]: D}, D, []
    while True:
        history.append(cur)
        if len(history) > LIVE_PERIOD and history[-1 - LIVE_PERIOD] == cur:
            return first
        m += 1
        cur = (cur | ((cur << 1) & _NOT_COL0) | ((cur >> 1) & _NOT_COLN) | ((cur << COLS) & _ALL) | (cur >> COLS)) \
            & masks[m % LIVE_PERIOD]
        new = cur & ~seen
        seen |= cur
        while new:
            low = new & -new
            first[divmod(low.bit_length() - 1, COLS)] = m
            new ^= low


def live_arrival(d, D: int, dep=None, masks=None) -> int | None:
    return live_first(d, D, dep, masks).get(d["castle"])


def live_checksum(d, D: int, dep=None, masks=None) -> int:
    """Castle arrival minute + earliest minute at every gem (unreachable gems count 0)."""
    return targets_total(d, live_first(d, D, dep, masks))


def choose_live_tide(d, seed: int, max_tables: int = 4) -> bool:
    """Pick the two tide tables so the departure minute genuinely matters (travel time varies with D).
    Returns False when the first ``max_tables`` usable table pairs do not manage it, which means this island's
    castle route barely touches the water: the caller then moves on to another island. (This used to try 300
    pairs and then raise, which took a quarter of an hour and killed the build for about one seed in three.)"""
    r = gen.rng(seed * 31 + 7)
    dep = depth_map(d)
    tried = 0
    for _ in range(300):
        d["tideA"] = [r.choice([0, 1]) for _ in range(5)]
        d["tideB"] = [r.choice([0, 1, 2]) for _ in range(7)]
        hs = [live_height(d, m) for m in range(LIVE_PERIOD)]
        if min(hs) != 0 or max(hs) != 3:
            continue
        tried += 1
        if tried > max_tables:
            break
        masks = live_masks(d, dep)
        firsts = [live_first(d, D, dep, masks) for D in range(LIVE_PERIOD)]
        travel = [f.get(d["castle"]) for f in firsts]
        if None in travel:
            continue
        travel = [t - D for D, t in enumerate(travel)]
        sums = {targets_total(d, f) for f in firsts}
        if not (len(set(travel)) >= 5 and max(travel) - min(travel) >= 6 and len(sums) >= LIVE_PERIOD - 3):
            continue
        mistakes = {targets_total(d, tide_bfs(d)[0]),           # L6Q1's listed mistakes must each give their own
                    targets_total(d, gen.bfs(d["grid"], d["start"], lambda v: v not in ("M", "D")))}   # wrong answer
        if len(mistakes | {targets_total(d, firsts[0])}) == 3:
            d["live_travel"] = travel
            return True
    return False


def make_case(seed: int = 7) -> Case:
    d = generate(seed)                    # also picks the Level 6 tide tables (d["tideA"], d["tideB"])
    case = Case(
        title="Shipwreck Cove", tagline="Chart the island. Find the gems. Reach the castle.",
        seed=seed, time_limit_minutes=45,
        objective="Read the island map, replay your old log to see where you went, then find the fastest way to "
                  "the gems and the castle while the tide rises and falls (in the last level, on the real clock).",
        hook="You wake on a beach with no memory, holding a soggy log in your own handwriting. "
             "Apparently you've been here before.",
        story=("The storm took the ship, the crew and most of your memory. It left you a map and a captain's log, "
               "and the log is written in YOUR handwriting: 40 moves made across this island, by you, before the "
               "wreck. Somewhere on the island, someone has lit a fire in an old castle.\n\n"
               "The Map sheet is the island, one square per cell, each coded by terrain (D deep water, W shallow "
               "water, S sand, G grass, F forest, M mountain). Icons mark where you woke ▶, the gems 💎 scattered "
               "inland, and the castle 🏰. The Log sheet lists your forgotten moves."),
        mission=["Survey the island using the terrain codes on the Map sheet (Level 1).",
                 "Replay your own log, move by move from ▶, to find out where you went before the storm (Level 2).",
                 "Work out what that walk cost you and how far away the gems are (Levels 3 and 4).",
                 "Find the fewest turns to reach each gem while the tide comes and goes (Level 5).",
                 "Do it again on the real clock, for the castle and every gem (Level 6)."],
        rules=["Squares are named by the map's rulers (e.g. C7 = column C, row 7), not by Excel cell addresses. "
               "The 30×30 map is the named range Map, so square C7 is INDEX(Map, 7, 3).",
               "Every map cell holds one terrain letter, hidden under its colour (click a cell to see it), or an "
               "icon: ▶ where you start, 💎 a gem, 🏰 the castle."],
        epilogue=("The castle is empty, but warm. On the library table lies a second chart, of a mountain riddled "
                  "with tunnels, and three words underlined: LOOK UP, LOOKOUT. "
                  "To be continued in Shipwreck Cove II: The Hollow Mountain."))
    case.ctx.data.update(d)

    l1 = case.level(1, "Survey", "Use the Map sheet's terrain codes to answer two warm-up questions.",
                    rules=["Terrain codes: D deep water, W shallow water, S sand, G grass, F forest, M mountain. "
                           "Count with COUNTIF over Map (the rulers and legend sit outside it).",
                           "An icon square holds its icon in place of a letter. Icons only ever sit on land, so "
                           "they are never water."],
                    story_beat="Dawn. Before you go anywhere, you need to know where the sea ends and the island begins.",
                    breadcrumb="Half-buried in the sand by your feet: your own log, the ink still running.")
    l1.q("L1Q1", "How many of the map's 900 squares are water of either kind (D or W)?",
         lambda c: sum(v in ("D", "W") for row in c["grid"] for v in row),
         excel_formula='COUNTIF(Map,"D")+COUNTIF(Map,"W")',
         explanation="Count both water codes over the whole Map range (the icons are not water).",
         example="the top row (row 1) contains "
                 f"{sum(v in ('D', 'W') for v in d['grid'][0])} water squares.")
    pi_, pj_ = d["probe_sq"]
    # worked example for L1Q2: a terrain letter (not an icon) that changes if row and column are swapped
    EX1 = next(((i, j) for i in range(4, ROWS) for j in range(1, 4)
                if terrain_at(d, i, j) != "*" and terrain_at(d, j, i) not in ("*", d["grid"][i][j])
                and (i, j) != (pi_, pj_)), (0, 1))
    PQ = label((pi_, pj_))
    l1.q("L1Q2", f"What terrain code is at square {PQ}?", lambda c: c["grid"][pi_][pj_], answer_type="text",
         excel_formula=f"INDEX(Map,{pi_ + 1},{pj_ + 1})",
         example=f"square {label(EX1)} (column {sheets.col(EX1[1] + 1)}, row {EX1[0] + 1}) is "
                 f"'{d['grid'][EX1[0]][EX1[1]]}', read with INDEX(Map, {EX1[0] + 1}, {EX1[1] + 1}).",
         explanation=f"{PQ} is ruler row {pi_ + 1}, column {pj_ + 1}, so read INDEX(Map, {pi_ + 1}, {pj_ + 1}). "
                     "The sheet cell with that name holds a different square.",
         misreadings={"read the Excel cell, not the ruler square": lambda c: terrain_at(
             c.data, pi_ - (MAP_R0 - 1), pj_ - (MAP_C0 - 1))})

    l2 = case.level(2, "The log", "Replay the 40 moves on the Log sheet, starting at ▶.",
                    rules=["Each Log row is one move. Heading N is up the map, S down, E right, W left (compass W, "
                           "nothing to do with W water). Steps is how many squares you go in that direction, one "
                           "square per step.",
                           "Terrain never stops this walk: past-you waded and climbed straight across everything.",
                           "The map edge does. A step that would take you off the map is used up, but you stay where "
                           "you are, so a move that runs into the edge simply ends there."],
                    story_beat="Forty moves in your own scrawl. Past-you clearly knew where they were going. Present-you does not.",
                    breadcrumb="Your boots are full of sand and your legs are screaming. What did past-you put them through?")
    EXM = _example_moves(d)               # a short prefix of the log that already runs into the edge, if one exists
    l2.q("L2Q1", "After all 40 moves of the log, which square are you on? (ruler coordinates, e.g. C7)", lambda c: label(walk(c.data)[-1]),
         answer_type="text",
         example=f"you start on {label(d['start'])}. After the first {EXM} moves you are on {label(walk(d, EXM)[-1])}"
                 + (f" (the map edge blocked {len(blocked_steps(d, EXM))} of their steps)."
                    if blocked_steps(d, EXM) else "."),
         explanation=lambda c: (f"Start at ▶ ({label(c['start'])}). Each move is a straight line, so clamping the "
                                f"end of each move to rows 1–30 and columns 1–30 is the same as clamping every "
                                f"step. The route ends at {label(walk(c.data)[-1])}; see the Route sheet."),
         solution_formula=('LET(dr,SWITCH(Log[Heading],"N",-1,"S",1,0),dc,SWITCH(Log[Heading],"E",1,"W",-1,0),'
                           'p,REDUCE(HSTACK(r0,c0),SEQUENCE(ROWS(Log)),LAMBDA(p,i,HSTACK('
                           'MIN(30,MAX(1,INDEX(p,1)+INDEX(dr,i)*INDEX(Log[Steps],i))),'
                           'MIN(30,MAX(1,INDEX(p,2)+INDEX(dc,i)*INDEX(Log[Steps],i)))))),'
                           'SUBSTITUTE(ADDRESS(1,INDEX(p,2),4),"1","")&INDEX(p,1))   // r0,c0 = position of ▶'))

    l3 = case.level(3, "Weary legs", "Price every single step of your Level 2 walk.",
                    rules=["Every single step costs the energy of the square it lands on: S, G and icon squares "
                           "(▶ 💎 🏰) 1; F 2; W 3; M 5; D 8. Standing on ▶ at the start costs nothing.",
                           "A step blocked at the edge (Level 2) is still paid for: you pay again for the square "
                           "you are standing on."],
                    story_beat="The quartermaster kept an energy ledger for every sailor. Old habits: tot up your own.",
                    breadcrumb="Where the log ends, the old gem-compass on your belt starts to tick.")
    l3.q("L3Q1", "What is the total energy spent over the whole log (add up every single step of all 40 moves)?",
         lambda c: sum(COST[terrain_at(c.data, i, j)] for i, j in walk(c.data)),
         example=(f"the first {EXM} moves are {_n(len(walk(d, EXM)), 'single step')}"
                  + (f" ({len(blocked_steps(d, EXM))} of them blocked by the edge)" if blocked_steps(d, EXM) else "")
                  + f" and cost {sum(COST[terrain_at(d, i, j)] for i, j in walk(d, EXM))} energy in total."),
         misreadings={"blocked steps cost nothing": lambda c: sum(
             COST[terrain_at(c.data, i, j)] for k, (i, j) in enumerate(walk(c.data))
             if k not in set(blocked_steps(c.data)))},
         explanation=("Expand the log into single steps and price the square entered by each one. A step "
                      "blocked at the edge re-enters the same square and is still paid for. The Route sheet "
                      "lists the cost of every move."))

    l4 = case.level(4, "Gem radar", "Measure how far the gems 💎 are.",
                    rules=["Distance between two squares = rows apart + columns apart (Manhattan distance), e.g. "
                           "C7 to E4 is 3 + 2 = 5. Terrain does not matter here.",
                           f"A gem is a Map cell holding the 💎 character; there are {len(d['gems'])}. To match it in "
                           f"a formula, copy the character from a gem cell or the Map legend: COUNTIF(Map, \"💎\") "
                           f"gives {len(d['gems'])}."],
                    story_beat="The compass only senses gems within a few squares. Past-you was standing on a fortune.",
                    breadcrumb="From the ridge you see it plainly now: smoke rising from the castle. Someone is home.")
    near_sum = lambda c: gem_checksum(c.data)
    l4.q("L4Q1", "Gem checksum: take every gem at distance 8 or less from the square where the log ends (your L2Q1 "
                 "answer) and add up row × 100 + column number for those gems. Ruler numbers: row 7 is 7; column A "
                 "is 1, B is 2, … AD is 30.", near_sum,
         example="a gem on square C7 would add 7×100 + 3 = 703.",
         explanation=lambda c: f"From the Level 2 end square {label(walk(c.data)[-1])}, keep the 💎 with "
                               "|Δrow|+|Δcol| ≤ 8 and add their row×100+column codes.",
         solution_formula='SUM((Map="💎")*((ABS(ROW(Map)-ROW(EndCell))+ABS(COLUMN(Map)-COLUMN(EndCell)))<=8)*'
                          '((ROW(Map)-ROW(Map)+ROW(Map)-ROW(INDEX(Map,1,1))+1)*100+COLUMN(Map)-COLUMN(INDEX(Map,1,1))+1))',
         misreadings={"distance < 8 instead of ≤ 8": lambda c: gem_checksum(c.data, 7),
                      "Chebyshev (king-move) distance": lambda c: gem_checksum(c.data, chebyshev=True)})
    total_dist = lambda c: gem_distance_total(c.data)
    l4.q("L4Q2", f"Add up the distances from ▶ to every gem on the island (all {len(d['gems'])} of them).", total_dist,
         example="a gem 3 rows up and 4 columns left of ▶ is at distance 7.",
         explanation="One array formula: SUM over the 💎 cells of ABS(Δrow)+ABS(Δcol) from ▶.",
         misreadings={"straight-line (Euclidean) distance, rounded": lambda c: gem_distance_total(c.data, euclid=True)})

    l5 = case.level(5, "Low tide", "Find the fewest turns it takes to get from ▶ to each gem while the tide comes "
                    "and goes.\n\n"
                    "Tip: the tide makes time part of where you are. The same square at a different point of the "
                    "4-turn tide cycle is a different situation, so search over (square, turn number MOD 4), not "
                    "over squares alone.",
                    rules=["Time now passes in turns, numbered 1, 2, 3, … In each turn you either step one square "
                           "N, S, E or W, or wait where you are. You are on ▶ before turn 1. This is a new walk: "
                           "forget the log and the energy costs.",
                           "You may never enter mountains (M) or deep water (D), or leave the map. Sand, grass, "
                           "forest and icon squares are always fine.",
                           "Shallow water (W) depends on the tide. Turns 2, 3, 6, 7, 10, 11, … (turn number MOD 4 = "
                           "2 or 3, where MOD is the remainder after dividing) are HIGH TIDE: you must not be on a "
                           "W square when such a turn ends. When any other turn ends (1, 4, 5, 8, 9, …) you may be "
                           "on W.",
                           "The fewest turns to a square = the number of the earliest turn that can end on it. "
                           "Waiting turns count."],
                    story_beat="The tide rolls in and out as you walk. Shallow water is a road one moment "
                               "and a trap the next.",
                    breadcrumb="Then the clock on the castle tower starts to chime, and the sea begins to follow it.")
    tide = lambda c: tide_bfs(c.data)[0]
    l5.q("L5Q1", f"Work out the fewest turns from ▶ to each of the {len(d['gems'])} gems (each gem on its own, always "
                 "starting from ▶ before turn 1), then add those numbers up. A gem that can never be reached "
                 "counts 0.",
         lambda c: sum(tide(c).get(g, 0) for g in c["gems"]),
         example=f"under the tide rule the fewest turns from ▶ to the castle 🏰 is {tide_bfs(d)[0].get(d['castle'], 'unreachable')} "
                 f"(if W were always allowed it would be {gen.bfs(d['grid'], d['start'], lambda v: v not in ('M', 'D')).get(d['castle'])}).",
         explanation=("Breadth-first search over (square, tide phase) states: the same square at different points in the "
                      "4-step tide cycle are different states, and waiting is a move (sometimes the fastest way across "
                      "a channel is to wait for low tide). A plain BFS LAMBDA gives the wrong numbers because it "
                      "ignores time. In Excel, keep one 0/1 'reached' grid per tide phase and REDUCE over k = 1…n, "
                      "growing phase k MOD 4 from phase (k−1) MOD 4 and masking W at high tide."),
         misreadings={"tide ignored (plain BFS)": lambda c: sum(tide_bfs(c.data, use_tide=False)[0].get(g, 0) for g in c["gems"]),
                      "tide phase shifted (high after steps 0,1 MOD 4)": lambda c: sum(tide_bfs(c.data, high=(0, 1))[0].get(g, 0) for g in c["gems"]),
                      "no waiting allowed": lambda c: sum(tide_bfs(c.data, wait=False)[0].get(g, 0) for g in c["gems"])})

    # ---------------- L6: the live tide ----------------
    dep = depth_map(d)
    masks = live_masks(d, dep)
    table = {D: live_checksum(d, D, dep, masks) for D in range(LIVE_WINDOW)}
    castle_at = {D: live_arrival(d, D, dep, masks) for D in (0, 3, 13)}
    case.ctx.extra["live_table"] = table
    _keys = {q.solve(case.ctx) for q in case.questions}          # never quote a number that is another answer
    EXD = next(D for D in range(3, LIVE_PERIOD) if table[D] not in _keys)
    l6 = case.level(6, "Live tide",
                    "The tide now follows the real clock. Work out the earliest minute you can reach the castle and "
                    "each gem: first leaving ▶ at minute 0, then leaving at a minute that you choose.",
                    rules=["Time is now in event minutes (minute 0 = the event start). Level 5's 4-turn tide no "
                           "longer applies. The clock on the Live Tide sheet only shows the island right now: your "
                           "answers never depend on it.",
                           "Water height at minute m = the TideA value under (m MOD 5) + the TideB value under "
                           "(m MOD 7), from 0 to 3. Both tables are on the Live Tide sheet, numbered from 0, so in "
                           "Excel: INDEX(TideA, MOD(m,5)+1) + INDEX(TideB, MOD(m,7)+1).",
                           "The Live Tide sheet's map (named range Depths) is the Map with every W replaced by that "
                           "square's depth, 1 to 3. At minute m a shallow-water square is walkable only if its "
                           "depth ≤ 3 − water height at minute m. Deep water and mountains are never walkable; "
                           "sand, grass, forest and icon squares always are.",
                           "You are on ▶ at your departure minute. Every minute you step one square N, S, E or W, "
                           "or wait (waiting on ▶ is fine). A step or wait that begins at minute m ends at minute "
                           "m + 1, and the square you are on then must be walkable at minute m + 1."],
                    story_beat="Smoke from the castle is thinning. Down on the beach the sea breathes in and out "
                               "with the clock on the wall: a channel that is a road now may be a river in five minutes.")
    l6.q("L6Q1", "Warm-up: leave ▶ at event minute 0. Live-tide checksum = the earliest event minute at which you "
                 f"can be standing on the castle + the same for each of the {len(d['gems'])} gems (every target on "
                 "its own, always leaving ▶ at minute 0; a gem you can never reach counts 0).",
         lambda c: table[0],
         example=(f"leaving at minute 0 you can first stand on the castle at minute {castle_at[0]}; leaving at minute 13 "
                  f"you get there at minute {castle_at[13]} (the minute on the clock, not the minutes walked). "
                  f"Leaving at minute {EXD}, the whole checksum is {table[EXD]}."),
         explanation=lambda c: (f"Search over (square, minute MOD 35): the water height repeats every 35 minutes, so "
                                f"the same square at a different point of that cycle is a different state. Record the "
                                f"first minute you reach each square. Leaving at 0 the castle is reached at minute "
                                f"{castle_at[0]} and the checksum is {table[0]}. The Level 5 search needs two changes: "
                                "a 35-minute cycle instead of 4, and depth-dependent water."),
         misreadings={"Level 5's 4-turn tide instead of the live tide": lambda c: targets_total(c.data, tide_bfs(c.data)[0]),
                      "water height ignored (all shallow water walkable)": lambda c: targets_total(
                          c.data, gen.bfs(c["grid"], c["start"], lambda v: v not in ("M", "D")))})
    DEF_D = 40
    l6.q("L6Q2", "Now leave ▶ at your own departure minute D (the yellow box just above this one). What is the "
                 "live-tide checksum, worked out exactly as in L6Q1 but leaving at minute D? This answer gets no ✔ "
                 "on the sheet because it depends on D, so test your method on L6Q1 and its example first.",
         lambda c: table[DEF_D],
         dynamic=dict(param="departure minute D",
                      prompt="your departure minute D, a whole number from 0 to 179, and type it in the yellow box "
                             "on this row. At a live event D must not be earlier than the event minute at which "
                             "you hand in your file (you cannot set off before you have finished planning), or "
                             "L6Q2 scores 0. Practising on your own: any D from 0 to 179 will do.",
                      default=DEF_D, table=table, rule="D ≥ minute handed in"),
         explanation=lambda c: ("Travel time depends on when you leave: over one 35-minute cycle it ranges from "
                                f"{min(d['live_travel'])} to {max(d['live_travel'])} minutes. A general search that takes "
                                f"D as an input answers any departure (e.g. D = {DEF_D} → checksum {table[DEF_D]})."),
         points=0)

    b = case.level(99, "Cartographer", "One for the map nerds: a column-by-column count.", bonus=True, points=40)
    b.q("B1", "Which column of the map (ruler letter, A to AD) holds the most forest (F) cells? If several "
              "columns tie, give the leftmost.",
        lambda c: sheets.col(1 + max(range(COLS), key=lambda j: (sum(c['grid'][i][j] == 'F' for i in range(ROWS)), -j))),
        answer_type="text", explanation="Count F in each column (BYCOL + COUNTIF) and take the first maximum.",
        answer_format="column letter(s), e.g. C or AB",     # the automatic hint would give away the letter count
        example=f"column A holds {_n(sum(d['grid'][i][0] == 'F' for i in range(ROWS)), 'F cell')} "
                f"and column B holds {sum(d['grid'][i][1] == 'F' for i in range(ROWS))}.",
        solution_formula='INDEX(CHAR(64+SEQUENCE(1,26)),XMATCH(MAX(BYCOL(Map,LAMBDA(c,COUNTIF(c,"F")))),BYCOL(Map,LAMBDA(c,COUNTIF(c,"F")))))   // A..Z only; extend for AA..AD')
    case.cast = [("🧭", "You", "a cartographer with no memory and a soggy log"),
                 ("📜", "Past-you", "whoever wrote that log, and clearly knew the island"),
                 ("🏰", "The castle", "someone has lit a fire in it")]
    case.glossary = {"Square": "one map position, named by the rulers, e.g. C7 = column C, row 7.",
                     "Icon square": "a square holding ▶ (start), 💎 (gem) or 🏰 (castle) in place of a terrain letter. "
                                    "Always land.",
                     "Move / step": "a move is one row of the Log; a step is one square of it (a move of 3 steps "
                                    "goes 3 squares).",
                     "Manhattan distance": "rows apart + columns apart: the steps needed if you can only go N/S/E/W.",
                     "Checksum": "one number that sums up many (e.g. add up row×100 + column), so it can't be guessed.",
                     "Turn (Level 5)": "one unit of time: a single step or a wait.",
                     "MOD": "the remainder after dividing, e.g. 10 MOD 4 = 2. In Excel: MOD(10, 4).",
                     "Tide cycle": "the tide repeats: every 4 turns in Level 5, every 35 minutes (5 × 7) in Level 6.",
                     "Event minute (Level 6)": "whole minutes since the event started; the start is minute 0.",
                     "Departure minute D": "the event minute at which you leave ▶ in L6Q2. You choose it."}
    case.codex = ("L4Q1", "L", 1, 6)          # a big answer space (L5Q1 was only ~440 plausible values)
    case.icon, case.accent = "🧭", "0E6E6E"
    case.finale = 'All answers in. The castle door creaks open, and the fire is still warm.'
    for _lv in case.levels:
        _lv.skills = {1: ['lookup'], 2: ['simulation'], 3: ['simulation', 'pricing'], 4: ['2D arrays', 'checksums'], 5: ['search over time'], 6: ['live clock', 'general search'], 99: ['counting']}.get(_lv.number, [])
    case.design_notes = {
        "Concept": ("A first, friendly visual case: a treasure island drawn in cells. Each level adds one idea "
                    "(lookup → simulation → weighted sum → distance → search) on the same map, so the formulas build up."),
        "Intended approach": [
            "L1: COUNTIF / INDEX on the named Map range. Warms up the coordinate system.",
            "L2: turn the log into one position per move (REDUCE or a running helper column), clamped to the map.",
            "L3: expand moves into single steps and price each square entered: the first time per-step detail matters.",
            "L4: distance over a 2D array (ROW/COLUMN arithmetic on the whole map), reported as a checksum.",
            "L5: breadth-first search over (square, tide) states. Time is part of the state, which breaks a stock BFS LAMBDA.",
            "L6: the same search with two changes: a 35-minute cycle (minute MOD 35) instead of 4 turns, and water "
            "that is walkable by depth. Written to take the departure minute as an input, it answers L6Q1 (D = 0) "
            "and L6Q2 (the player's own D) alike.",
        ],
        "Why it's designed this way": [
            "The map holds terrain *codes* coloured by conditional formatting, not paint, so it is both a picture and "
            "data. Players can see the island and still compute on it.",
            "Icons sit on top of the codes as their own terrain ('*'), so 'what is under the gem?' never comes up.",
            "Walking off the map is a deliberate edge case with an explicit rule, the kind of tie-break real "
            "cases are decided on.",
            "Every early level has a worked example, so players can check their formula before using it on the whole log.",
            "Level points rise roughly 1:2:3:4:5:6, so each of the two search levels (L5, L6) is worth about as "
            "much as the first three levels combined.",
            "The generator only accepts islands where the log runs into the map edge at least once, the tide "
            "changes the castle route, and the live tide makes the departure minute matter, so every rule on the "
            "Case sheet is tested by the data.",
        ],
        "Traps & alternative routes": [
            "Clamping only at the end of the whole log (instead of per move) gives a wrong L2.",
            "Counting a blocked step as free gives a wrong L3; the rules say it still costs energy.",
            "Panel review (v1.0 rubric) found the original L5 was a stock BFS (finished in seconds with a library LAMBDA) "
            "and that L4 answers were guessable or could be read off the map. Fixes: the tide rule (time-dependent "
            "search, waiting allowed), and checksums/aggregates over all gems for L4 and L5. The generator only "
            "accepts islands where ignoring the tide, shifting its phase or forbidding waits all change the answer.",
        ],
        "Fair difficulty": [
            "Everything needed is on screen: terrain codes, costs, edge behaviour and the coordinate system are "
            "spelled out, and L1–L4 each come with a worked example to check against.",
            "Difficulty comes from execution, not hidden rules: replaying 40 moves without an off-by-one, pricing "
            "every single step, and finally a search that has to loop until done.",
            "The amnesia story gives a reason to replay the log (it's your own past) and the castle smoke gives "
            "a reason to want the last level.",
        ],
        "Difficulty curve": "L1–L2 everyone · L3–L4 confident users · L5–L6 LAMBDA users · Bonus is quick if you know BYCOL.",
    }
    return case


def build(seed: int = 7, outdir: str | Path = "out/treasure_map"):
    case = make_case(seed)
    d = case.ctx.data
    b = CaseBuilder(case)

    ws = b.data_sheet("Map", gridlines=False, tab_colour="548235")
    canvas = GridCanvas(ws, ROWS, COLS, top=3, left=2, cell_size=2.9)
    ws.cell(1, 2, "Shipwreck Cove – survey map").font = Font(bold=True, size=14)
    for i in range(ROWS):
        for j in range(COLS):
            canvas.cell(i, j).value = d["grid"][i][j]
    canvas.conditional_colours(COLOURS, hide_values=True)
    for i, j in [*d["gems"], d["start"], d["castle"]]:
        canvas.paint(i, j, "sand")
    canvas.outline()
    canvas.name(b.wb, "Map")
    lg = Legend()
    for code, t in COLOURS.items():
        lg.add(f"{code}  {t}", fill_hex=t)
    lg.add("start", START).add("gem", GEM).add("castle", CASTLE)
    canvas.legend(lg)
    note_col = 2 + COLS + 1                # the legend's column, below the legend
    notes = [("How to read this map", True),
             ("• Every map cell holds one letter (D, W, S, G, F or M), hidden under its colour.", False),
             ("   Click a cell to see it in the formula bar. Formulas read the letter.", False),
             ("• An icon cell holds the icon itself (▶, 💎 or 🏰) in place of a letter. Icons sit on land.", False),
             ("• Squares are named by the grey rulers: A to AD across, 1 to 30 down.", False),
             ("   These are not Excel's own column letters and row numbers.", False),
             ("• The 30×30 map (without rulers) is the named range Map: square C7 is INDEX(Map, 7, 3).", False)]
    for k, (text, head) in enumerate(notes):
        ws.cell(4 + len(lg.entries) + 1 + k, note_col, text).font = Font(bold=head, size=11 if head else 9,
                                                                        color="000000" if head else "595959")

    log = b.data_sheet("Log", tab_colour="1F4E78")
    sheets.set_widths(log, {1: 4, 2: 8, 3: 12, 4: 10})
    sheets.write_table(log, 2, 2, ["Move", "Heading", "Steps"],
                       [(k + 1, dirn, n) for k, (dirn, n) in enumerate(d["moves"])], name="Log")
    log.cell(1, 2, "Captain's log").font = Font(bold=True, size=14)
    for k, (text, head) in enumerate([
            ("How to read the log (Level 2)", True),
            (f"• {len(d['moves'])} moves, made in this order, starting on ▶ (see the Map sheet).", False),
            ("• Heading: N = up the map, S = down, E = right, W = left.", False),
            ("• Steps: how many squares to go in that direction, one square per step.", False),
            ("• This is the Excel table Log: Log[Heading], Log[Steps].", False)]):
        log.cell(2 + k, 6, text).font = Font(bold=head, size=11 if head else 9, color="000000" if head else "595959")

    # --- Live Tide: the island right now, driven by the real clock (NOW()) ---
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Protection
    from excelcase.styles import fill as _fill
    lt = b.data_sheet("Live Tide", gridlines=False, tab_colour="00B0F0")
    lt.cell(1, 2, "LIVE TIDE – the island right now (Level 6). Press F9 (or edit any cell) to refresh the clock.") \
        .font = Font(bold=True, size=13)
    sheets.set_widths(lt, {1: 2, 2: 2.9})
    V, L = 33, 34                         # value column (AG) and label column (AH), right of the map
    small = Font(italic=True, size=9, color="595959")
    for k, lab in enumerate(["← Event start time: type it here as hh:mm, e.g. 14:00. The organiser announces it; "
                             "practising on your own, type the time you began.",
                             "Event minute now (stays 0 until a start time is typed)",
                             "Water height now (0–3)"]):
        lt.cell(3 + k, L, lab).font = Font(bold=True)
    st = lt.cell(3, V)
    sheets.input_cells(lt, "AG3", "time", title="Event start time",
                       prompt="The time the event (or your practice run) started, e.g. 14:00. The event minute "
                              "and water height update from it.")
    st.fill = _fill("FFF2CC")
    st.protection = Protection(locked=False)
    # +0.000001 minute: without it the minute can read one too low for an instant at an exact minute boundary
    lt.cell(4, V, '=IF(ISNUMBER(AG3),INT(MOD(MOD(NOW(),1)-AG3,1)*1440+0.000001),0)')
    lt.cell(5, V, '=INDEX(TideA,MOD(AG4,5)+1)+INDEX(TideB,MOD(AG4,7)+1)')
    for rr in (4, 5):
        lt.cell(rr, V).font = Font(bold=True, size=14, color="1F4E79")
    sheets.add_name(b.wb, "EventStart", lt, "$AG$3")
    sheets.add_name(b.wb, "MinuteNow", lt, "$AG$4")
    sheets.add_name(b.wb, "HeightNow", lt, "$AG$5")
    lt.column_dimensions["AG"].width = 12
    lt.cell(7, V, "Tide tables").font = Font(bold=True, size=12)
    lt.cell(7, L + 1, "water height at minute m = the TideA value under (m MOD 5) + the TideB value under "
                      "(m MOD 7)").font = small
    lt.cell(8, V, "m MOD 5 ="); lt.cell(10, V, "m MOD 7 =")
    for k in range(5):
        lt.cell(8, L + k, k).font = Font(color="7F7F7F"); lt.cell(9, L + k, d["tideA"][k])
    for k in range(7):
        lt.cell(10, L + k, k).font = Font(color="7F7F7F"); lt.cell(11, L + k, d["tideB"][k])
    lt.cell(9, V, "TideA").font = Font(bold=True); lt.cell(11, V, "TideB").font = Font(bold=True)
    sheets.add_name(b.wb, "TideA", lt, "$AH$9:$AL$9")
    sheets.add_name(b.wb, "TideB", lt, "$AH$11:$AN$11")
    EXM_ = 9                              # worked example minute (9 MOD 5 = 4, 9 MOD 7 = 2: two different columns)
    lt.cell(12, V, f"Example: minute {EXM_} → {EXM_} MOD 5 = {EXM_ % 5} gives TideA {d['tideA'][EXM_ % 5]}, "
                   f"{EXM_} MOD 7 = {EXM_ % 7} gives TideB {d['tideB'][EXM_ % 7]}, so the water height is "
                   f"{live_height(d, EXM_)}. Both named ranges are numbered from 0: "
                   "INDEX(TideA, MOD(m,5)+1) + INDEX(TideB, MOD(m,7)+1).").font = small
    lt.cell(14, V, "Coming up").font = Font(bold=True, size=12)
    lt.cell(15, V, "Minute").font = Font(bold=True); lt.cell(15, L, "Height").font = Font(bold=True)
    lt.cell(15, V).alignment = lt.cell(15, L).alignment = Alignment(horizontal="right")
    for k in range(12):
        lt.cell(16 + k, V, f'=MinuteNow+{k}')
        lt.cell(16 + k, L, f'=INDEX(TideA,MOD(AG{16 + k},5)+1)+INDEX(TideB,MOD(AG{16 + k},7)+1)')
    from openpyxl.formatting.rule import ColorScaleRule
    lt.conditional_formatting.add("AH16:AH27", ColorScaleRule(start_type="num", start_value=0, start_color="DDEBF7",
                                                              end_type="num", end_value=3, end_color="5B9BD5"))
    for k, text in enumerate([
            "How to read the map on the left (it is the named range Depths)",
            "• A number is a shallow-water square (W on the Map sheet) and is its depth, 1 to 3.",
            "• Pale with a dark number: you can walk on it at this minute. Navy with a white number: flooded at this minute.",
            "• Solid blue with no number is deep water (the cell holds D): never walkable. Grey is mountain (M): never walkable.",
            "• Sand, grass, forest and the icons ▶ 💎 🏰 are as on the Map sheet and are always walkable.",
            "• The colours only show the minute in the box above. For any other minute, use the tide tables."]):
        lt.cell(29 + k, V, text).font = Font(bold=True, size=11) if k == 0 else small
    dep = depth_map(d)
    cv = GridCanvas(lt, ROWS, COLS, top=3, left=2, cell_size=2.9)
    terrain = {code: t for code, t in COLOURS.items() if code not in ("W", "D")}
    for i in range(ROWS):
        for j in range(COLS):
            v = d["grid"][i][j]
            c = cv.cell(i, j)
            c.value = dep[i][j] if v == "W" else v
            if v == "W":                  # depth numbers are small; icons and terrain keep the canvas default
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.font = Font(size=7, bold=True)
    tl = cv.a1(0, 0)
    rng = cv.range.replace("$", "")
    lt.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(ISNUMBER({tl}),{tl}<=3-HeightNow)'],
                                                   fill=_fill("CFE8F3"), font=Font(color="1F4E79"), stopIfTrue=True))
    lt.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER({tl})'],
                                                   fill=_fill("1F4E79"), font=Font(color="FFFFFF"), stopIfTrue=True))
    cv.conditional_colours({**terrain, "D": "deep"}, hide_values=True)
    for i, j in [*d["gems"], d["start"], d["castle"]]:
        cv.paint(i, j, "sand")
    cv.outline()
    cv.name(b.wb, "Depths")

    @b.solution
    def route_sheet(b: CaseBuilder):
        ws = b.solution_sheet("Route", "Left map: the captain's log replayed step by step with arrows, ending at "
                              "the red ✖ (L2, L3, L4). Right map: one shortest path from ▶ to the castle (L5). "
                              "The table gives each move's end square and energy, so a player can find where "
                              "their own replay went wrong.", gridlines=False)
        ws.cell(1, 2, "Worked solution – left: the captain's log route (L2/L3). Right: low-tide distances (L5).") \
            .font = Font(bold=True, size=13)
        static = {code: t for code, t in COLOURS.items()}
        icons = {START: START, GEM: GEM, CASTLE: CASTLE}
        left_map = GridCanvas(ws, ROWS, COLS, top=4, left=2, cell_size=2.9)
        right_map = GridCanvas(ws, ROWS, COLS, top=4, left=COLS + 5, cell_size=2.9)
        for cv in (left_map, right_map):
            cv.from_matrix(d["grid"], colours=lambda v: static.get(v, "sand"), icons=lambda v: icons.get(v))
            cv.outline()
        steps = [d["start"], *walk(d)]
        left_map.path(steps, colour="F4B183", arrows=True)
        end = steps[-1]
        left_map.paint(*d["start"], "start", START)
        left_map.paint(*end, "danger", "✖", "FFFFFF", bold=True)
        tp = tide_path(d, d["castle"])
        for i, j, par in tp[1:-1]:
            right_map.paint(i, j, "B4A7D6", "•", "000000", bold=True)
        best = tide_bfs(d)[0]
        for g in d["gems"]:
            right_map.paint(*g, "FFC000", best.get(g, "–"), "000000", bold=True, size=8)
        right_map.paint(*d["start"], "start", START)
        right_map.paint(*d["castle"], "goal", CASTLE)
        bfs = tp
        ws.cell(2, 2, f"Route ends at {label(end)}").font = Font(bold=True, color="C00000")
        ws.cell(2, COLS + 5, f"Low-tide path to the castle: {len(bfs) - 1} steps. Gold numbers = tide steps to each gem (L5).").font = Font(bold=True, color="7030A0")
        # move-by-move working
        rows, (i, j), total = [], d["start"], 0
        for k, (dirn, n) in enumerate(d["moves"], start=1):
            cells = walk(d, k)[len(walk(d, k - 1)):]
            cost = sum(COST[terrain_at(d, a, bb)] for a, bb in cells)
            total += cost
            rows.append((k, dirn, n, label(cells[-1]), cost, total))
        tl = 2 * COLS + 7                     # right of both maps
        ws.cell(3, tl, "Captain's log, move by move").font = Font(bold=True, size=12)
        sheets.set_widths(ws, {tl + k: 8 for k in range(6)})
        sheets.write_table(ws, 4, tl, ["Move", "Dir", "Steps", "Ends on", "Energy", "Total"], rows,
                           name="RouteWorking", as_excel_table=False)

    @b.solution
    def live_sheet(b: CaseBuilder):
        ws = b.solution_sheet("Live tide answers", "Level 6 for every departure minute D from 0 to 179: castle arrival "
                              "minute and the live-tide checksum. The organiser grades L6Q2 by looking up the "
                              "player's chosen D here (and checks D is not earlier than the hand-in minute).")
        sheets.set_widths(ws, {1: 2, 2: 12, 3: 16, 4: 16})
        table = case.ctx.extra["live_table"]
        dep_ = depth_map(d)
        masks_ = live_masks(d, dep_)
        rows = [(D, live_arrival(d, D, dep_, masks_), table[D]) for D in range(LIVE_WINDOW)]
        sheets.write_table(ws, 2, 2, ["Departure D", "Castle minute", "Checksum"], rows, name="SolLive")
        ws.freeze_panes = "B3"

    paths = b.save(Path(outdir) / "shipwreck_cove.xlsx")
    return b, paths


if __name__ == "__main__":
    from excelcase import render, validate
    from excelcase.event import seed_from_argv
    seed = seed_from_argv(sys.argv, 7)
    builder, paths = build(seed)
    print(validate.full_check(builder, paths, make_case=make_case))
    out = Path(paths["player"]).parent
    render.render_sheet(paths["player"], out / "map.png", sheet="Map", scale=2)
    render.render_sheet(paths["player"], out / "case.png", sheet="Case", cell_range="A1:K45", scale=1.5)
    render.render_sheet(paths["solution"], out / "solution_route.png", sheet="Route", cell_range="A1:BL34", scale=1.5)
    render.render_sheet(paths["solution"], out / "solution_case.png", sheet="Case", cell_range="A1:L60", scale=1.2)
    render.render_sheet(paths["solution"], out / "solution_key.png", sheet="Answer Key", scale=1.3)
    print({k: str(v) for k, v in paths.items()})
