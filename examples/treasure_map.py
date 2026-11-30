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
    """Retry islands until the data genuinely tests the tide rule (see _tide_matters)."""
    for attempt in range(200):
        d = _generate_once(gen.rng(seed * 1000 + attempt))
        if _tide_matters(d):
            return d
    raise RuntimeError("no island where the tide matters for this seed")


def _tide_matters(d) -> bool:
    def total(**kw):
        best = tide_bfs(d, **kw)[0]
        return sum(best.get(g, 0) for g in d["gems"]), d["castle"] in best
    proper, castle_ok = total()
    variants = [total(use_tide=False)[0], total(high=(0, 1))[0], total(wait=False)[0]]
    ei, ej = walk(d)[-1]
    on_boundary = any(abs(i - ei) + abs(j - ej) == 8 for i, j in d["gems"])   # tests '≤ 8' vs '< 8'
    if tide_bfs(d)[0].get(d["castle"], 0) < 15:    # the castle should be a real journey, not next door
        return False
    if (ei, ej) in d["gems"]:            # expert: ending on a gem makes 'within 8' ambiguous to some; avoid it
        return False
    return (castle_ok and len({proper, *variants}) == 4
            and abs(proper - variants[0]) >= 0.1 * proper and on_boundary)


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


def make_case(seed: int = 7) -> Case:
    d = generate(seed)
    case = Case(
        title="Shipwreck Cove", tagline="Chart the island. Find the gems. Reach the castle.",
        seed=seed,
        hook="You wake on a beach with no memory, holding a soggy log in your own handwriting. "
             "Apparently you've been here before.",
        story=("The storm took the ship, the crew and most of your memory. It left you a map and a captain's log, "
               "and the log is written in YOUR handwriting: 40 moves made across this island, by you, before the "
               "wreck. Somewhere on the island, someone has lit a fire in an old castle.\n\n"
               "The Map sheet is the island, one square per cell, each coded by terrain (D deep water, W water, "
               "S sand, G grass, F forest, M mountain). Icons mark where you woke ▶, the gems 💎 scattered inland, "
               "and the castle 🏰. The Log sheet lists your forgotten moves."),
        mission=["Survey the island using the terrain codes on the Map sheet.",
                 "Replay your own log, move by move from ▶, to find out where you went before the storm.",
                 "Work out what that walk cost you and which gems were within reach.",
                 "Find the quickest way to the castle on foot."],
        rules=["Map coordinates use the rulers: columns A..AD, rows 1..30 (e.g. C7), not the Excel cell address "
               "(the map doesn't start at the sheet's A1). Easiest: INDEX(Map, row, column), e.g. C7 = INDEX(Map, 7, 3).",
               "The map grid itself is the named range Map (30×30). Use it for counts: the legend and rulers "
               "on the Map sheet also contain letters and icons.",
               "In the Log, Heading N is up, S is down, E is right, W is left (compass W, nothing to do with W water).",
               "A move that would leave the map stops at the edge. Each blocked step still counts as taken and still "
               "costs the energy of the square you're standing on (Level 3).",
               "Icon squares count as their own terrain code '*' with movement cost 1."],
        epilogue=("The castle is empty, but warm. On the library table lies a second chart, of a mountain riddled "
                  "with tunnels, and three words underlined: LOOK UP, LOOKOUT. "
                  "To be continued in Shipwreck Cove II: The Hollow Mountain."))
    case.ctx.data.update(d)

    l1 = case.level(1, "Survey", "Use the Map sheet's terrain codes to answer two warm-up questions.",
                    story_beat="Dawn. Before you go anywhere, you need to know where the sea ends and the island begins.",
                    breadcrumb="Half-buried in the sand by your feet: your own log, the ink still running.")
    l1.q("L1Q1", "How many squares are water of either kind (D or W)?",
         lambda c: sum(v in ("D", "W") for row in c["grid"] for v in row),
         excel_formula='COUNTIF(Map,"D")+COUNTIF(Map,"W")',
         explanation="Count both water codes over the whole Map range (the icons are not water).",
         example="the top row (row 1) contains "
                 f"{sum(v in ('D', 'W') for v in d['grid'][0])} water squares.")
    pi_, pj_ = d["probe_sq"]
    PQ = label((pi_, pj_))
    l1.q("L1Q2", f"What terrain code is at square {PQ}?", lambda c: c["grid"][pi_][pj_], answer_type="text",
         excel_formula=f"INDEX(Map,{pi_ + 1},{pj_ + 1})", example=f"square A1 is '{d['grid'][0][0]}'.",
         explanation=f"{PQ} is ruler row {pi_ + 1}, column {pj_ + 1}, so read INDEX(Map, {pi_ + 1}, {pj_ + 1}). "
                     "The sheet cell with that name holds a different square.",
         misreadings={"read the Excel cell, not the ruler square": lambda c: terrain_at(
             c.data, pi_ - (MAP_R0 - 1), pj_ - (MAP_C0 - 1))})

    l2 = case.level(2, "The log", "Replay the moves from the captain's log, starting at ▶. Each move is checked "
                    "step by step: if a step would leave the map you stay put, and the rest of that move's steps are "
                    "spent standing at the edge.",
                    story_beat="Forty moves in your own scrawl. Past-you clearly knew where they were going. Present-you does not.",
                    breadcrumb="Your boots are full of sand and your legs are screaming. What did past-you put them through?")
    l2.q("L2Q1", "After all 40 moves of the log, which square are you on? (ruler coordinates, e.g. C7)", lambda c: label(walk(c.data)[-1]),
         answer_type="text", example=f"after the first 3 moves you are on {label(walk(d, 3)[-1])}.",
         explanation=lambda c: (f"Start at ▶ ({label(c['start'])}). Each move is a straight line, so clamping the "
                                f"end of each move to rows 1–30 and columns 1–30 is the same as clamping every "
                                f"step. The route ends at {label(walk(c.data)[-1])}; see the Route sheet."),
         solution_formula=('LET(dr,SWITCH(Log[Heading],"N",-1,"S",1,0),dc,SWITCH(Log[Heading],"E",1,"W",-1,0),'
                           'p,REDUCE(HSTACK(r0,c0),SEQUENCE(ROWS(Log)),LAMBDA(p,i,HSTACK('
                           'MIN(30,MAX(1,INDEX(p,1)+INDEX(dr,i)*INDEX(Log[Steps],i))),'
                           'MIN(30,MAX(1,INDEX(p,2)+INDEX(dc,i)*INDEX(Log[Steps],i)))))),'
                           'SUBSTITUTE(ADDRESS(1,INDEX(p,2),4),"1","")&INDEX(p,1))   // r0,c0 = position of ▶'))

    l3 = case.level(3, "Weary legs", "Entering a square costs energy: S/G/* 1, F 2, W 3, M 5, D 8.",
                    story_beat="The quartermaster kept an energy ledger for every sailor. Old habits: tot up your own.",
                    breadcrumb="Where the log ends, the old gem-compass on your belt starts to tick.")
    l3.q("L3Q1", "What is the total energy spent over the whole log (every single step)?",
         lambda c: sum(COST[terrain_at(c.data, i, j)] for i, j in walk(c.data)),
         example=(f"the first log row ({d['moves'][0][0]} {d['moves'][0][1]}, i.e. {d['moves'][0][1]} single steps) "
                  f"costs {sum(COST[terrain_at(d, i, j)] for i, j in walk(d, 1))} energy."),
         explanation=("Expand the log into single steps and price the square entered by each one. A step "
                      "blocked at the edge re-enters the same square and is still paid for. The Route sheet "
                      "lists the cost of every move."))

    l4 = case.level(4, "Gem radar", "Distance is Manhattan distance |Δrow| + |Δcol|.",
                    story_beat="The compass only senses gems within a few squares. Past-you was standing on a fortune.",
                    breadcrumb="From the ridge you see it plainly now: smoke rising from the castle. Someone is home.")
    def near_sum(c, k=8):
        ei, ej = walk(c.data)[-1]
        return sum((i + 1) * 100 + (j + 1) for i, j in c["gems"] if abs(i - ei) + abs(j - ej) <= k)
    l4.q("L4Q1", "Gem checksum: add up row×100 + column (ruler numbers, so A = 1) for every gem within distance 8 of "
                 "where the log ends (that end square itself is distance 0).", near_sum,
         example="a gem on square C7 would add 7×100 + 3 = 703.",
         explanation=lambda c: f"From the Level 2 end square {label(walk(c.data)[-1])}, keep the 💎 with "
                               "|Δrow|+|Δcol| ≤ 8 and add their row×100+column codes.",
         solution_formula='SUM((Map="💎")*((ABS(ROW(Map)-ROW(EndCell))+ABS(COLUMN(Map)-COLUMN(EndCell)))<=8)*'
                          '((ROW(Map)-ROW(Map)+ROW(Map)-ROW(INDEX(Map,1,1))+1)*100+COLUMN(Map)-COLUMN(INDEX(Map,1,1))+1))',
         misreadings={"distance < 8 instead of ≤ 8": lambda c: near_sum(c, 7),
                      "Chebyshev (king-move) distance": lambda c: sum(
                          (i + 1) * 100 + (j + 1) for i, j in c["gems"]
                          if max(abs(i - walk(c.data)[-1][0]), abs(j - walk(c.data)[-1][1])) <= 8)})
    total_dist = lambda c: sum(abs(i - c["start"][0]) + abs(j - c["start"][1]) for i, j in c["gems"])
    l4.q("L4Q2", "Add up the distances from ▶ to every gem on the island.", total_dist,
         example="a gem 3 rows up and 4 columns left of ▶ is at distance 7.",
         explanation="One array formula: SUM over the 💎 cells of ABS(Δrow)+ABS(Δcol) from ▶.",
         misreadings={"straight-line (Euclidean) distance, rounded": lambda c: round(sum(
             ((i - c["start"][0]) ** 2 + (j - c["start"][1]) ** 2) ** 0.5 for i, j in c["gems"]))})

    l5 = case.level(5, "Low tide", "Find walking times with the tide rule. You step N/S/E/W or wait where you are; "
                    "every step or wait takes 1 step of time. Mountains (M) and deep water (D) are never allowed. "
                    "The tide runs in a 4-step cycle: right after steps 2, 3, 6, 7, 10, 11, … (step number MOD 4 = 2 or 3) "
                    "it is HIGH TIDE and you must not be standing on shallow water (W). After every other step it is "
                    "low tide and W is fine. You start on ▶ at time 0 (low tide).\n\n"
                    "Tip: the tide makes time part of where you are. The same square at a different point of the "
                    "4-step cycle (step MOD 4) is a different situation, so search over (square, step MOD 4).",
                    story_beat="The tide rolls in and out with every step you take. Shallow water is a road one moment "
                               "and a trap the next.")
    tide = lambda c: tide_bfs(c.data)[0]
    l5.q("L5Q1", "Add up the fewest steps from ▶ to every gem under the tide rule. Count any unreachable gem as 0.",
         lambda c: sum(tide(c).get(g, 0) for g in c["gems"]),
         example=f"under the tide rule the castle is {tide_bfs(d)[0].get(d['castle'], 'unreachable')} steps from ▶ "
                 f"(without the tide it would be {gen.bfs(d['grid'], d['start'], lambda v: v not in ('M', 'D')).get(d['castle'])}).",
         explanation=("Breadth-first search over (square, tide phase) states: the same square at different points in the "
                      "4-step tide cycle are different states, and waiting is a move (sometimes the fastest way across "
                      "a channel is to wait for low tide). A plain BFS LAMBDA gives the wrong numbers because it "
                      "ignores time. In Excel, keep one 0/1 'reached' grid per tide phase and REDUCE over k = 1…n, "
                      "growing phase k MOD 4 from phase (k−1) MOD 4 and masking W at high tide."),
         misreadings={"tide ignored (plain BFS)": lambda c: sum(tide_bfs(c.data, use_tide=False)[0].get(g, 0) for g in c["gems"]),
                      "tide phase shifted (high after steps 0,1 MOD 4)": lambda c: sum(tide_bfs(c.data, high=(0, 1))[0].get(g, 0) for g in c["gems"]),
                      "no waiting allowed": lambda c: sum(tide_bfs(c.data, wait=False)[0].get(g, 0) for g in c["gems"])})

    b = case.level(99, "Cartographer", "One for the map nerds: a column-by-column count.", bonus=True, points=40)
    b.q("B1", "Which column letter contains the most forest (F) squares? (ties: leftmost)",
        lambda c: sheets.col(1 + max(range(COLS), key=lambda j: (sum(c['grid'][i][j] == 'F' for i in range(ROWS)), -j))),
        answer_type="text", explanation="Count F in each column (BYCOL + COUNTIF) and take the first maximum.",
        solution_formula='INDEX(CHAR(64+SEQUENCE(1,26)),XMATCH(MAX(BYCOL(Map,LAMBDA(c,COUNTIF(c,"F")))),BYCOL(Map,LAMBDA(c,COUNTIF(c,"F")))))   // A..Z only; extend for AA..AD')
    case.cast = [("🧭", "You", "a cartographer with no memory and a soggy log"),
                 ("📜", "Past-you", "whoever wrote that log, and clearly knew the island"),
                 ("🏰", "The castle", "someone has lit a fire in it")]
    case.glossary = {"Square / cell": "one map position, named by the rulers, e.g. C7 = column C, row 7.",
                     "Manhattan distance": "|rows apart| + |columns apart|: steps if you can only move N/S/E/W.",
                     "Checksum": "one number that sums up many (e.g. add up row×100 + column), so it can't be guessed.",
                     "MOD 4": "the remainder after dividing by 4 (used for the tide cycle)."}
    case.codex = ("L4Q1", "L", 1, 6)          # a big answer space (L5Q1 was only ~440 plausible values)
    case.icon, case.accent = "🧭", "0E6E6E"
    case.finale = 'All answers in. The castle door creaks open, and the fire is still warm.'
    for _lv in case.levels:
        _lv.skills = {1: ['lookup'], 2: ['simulation'], 3: ['simulation', 'pricing'], 4: ['2D arrays', 'checksums'], 5: ['search over time'], 99: ['counting']}.get(_lv.number, [])
    case.design_notes = {
        "Concept": ("A first, friendly visual case: a treasure island drawn in cells. Each level adds one idea "
                    "(lookup → simulation → weighted sum → distance → search) on the same map, so the formulas build up."),
        "Intended approach": [
            "L1: COUNTIF / INDEX on the named Map range. Warms up the coordinate system.",
            "L2: turn the log into one position per move (REDUCE or a running helper column), clamped to the map.",
            "L3: expand moves into single steps and price each square entered: the first time per-step detail matters.",
            "L4: distance over a 2D array (ROW/COLUMN arithmetic on the whole map), reported as a checksum.",
            "L5: breadth-first search over (square, tide) states. Time is part of the state, which breaks a stock BFS LAMBDA.",
        ],
        "Why it's designed this way": [
            "The map holds terrain *codes* coloured by conditional formatting, not paint, so it is both a picture and "
            "data. Players can see the island and still compute on it.",
            "Icons sit on top of the codes as their own terrain ('*'), so 'what is under the gem?' never comes up.",
            "Walking off the map is a deliberate edge case with an explicit rule, the kind of tie-break real "
            "cases are decided on.",
            "Every early level has a worked example, so players can check their formula before using it on the whole log.",
            "Level points rise 1:2:3:4:5, so finishing L5 is worth more than the first three levels combined.",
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
        "Difficulty curve": "L1–L2 everyone · L3–L4 confident users · L5 LAMBDA users · Bonus is quick if you know BYCOL.",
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

    log = b.data_sheet("Log", tab_colour="1F4E78")
    sheets.set_widths(log, {1: 2, 2: 8, 3: 12, 4: 10})
    sheets.write_table(log, 2, 2, ["Move", "Heading", "Steps"],
                       [(k + 1, dirn, n) for k, (dirn, n) in enumerate(d["moves"])], name="Log")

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
