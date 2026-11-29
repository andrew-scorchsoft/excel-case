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
    r = gen.rng(seed)
    grid = [[CODES[t] for t in row] for row in gen.terrain(ROWS, COLS, r, scale=8)]
    land = ["S", "G", "F"]
    start = gen.scatter(grid, START, 1, r, allowed=["S", "G"])[0]
    gems = gen.scatter(grid, GEM, 25, r, allowed=land, avoid={start})
    castle = gen.scatter(grid, CASTLE, 1, r, allowed=["G", "F"], avoid={start, *gems})[0]
    moves = gen.walk_instructions(40, r, max_steps=4)
    return dict(grid=grid, start=start, gems=gems, castle=castle, moves=moves)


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


def make_case(seed: int = 7) -> Case:
    d = generate(seed)
    case = Case(
        title="Shipwreck Cove", tagline="Chart the island. Find the gems. Reach the castle.",
        seed=seed, author="excelcase demo",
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
        rules=["Map coordinates use the rulers: columns A..AD, rows 1..30 (e.g. C7).",
               "N is up, S is down, E is right, W is left.",
               "A move that would leave the map stops at the edge (the step still counts as taken).",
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
    l1.q("L1Q2", "What terrain code is at square Q12?", lambda c: c["grid"][11][16], answer_type="text",
         excel_formula="INDEX(Map,12,17)", example=f"square A1 is '{d['grid'][0][0]}'.",
         explanation="Q is the 17th column of the map, so read row 12, column 17 of the Map range.")

    l2 = case.level(2, "The log", "Replay the moves from the captain's log, starting at ▶.",
                    story_beat="Forty moves in your own scrawl. Past-you clearly knew where they were going. Present-you does not.",
                    breadcrumb="Your boots are full of sand and your legs are screaming. What did past-you put them through?")
    l2.q("L2Q1", "After all 40 moves of the log, which square are you on?", lambda c: label(walk(c.data)[-1]),
         answer_type="text", example=f"after the first 3 moves you are on {label(walk(d, 3)[-1])}.",
         explanation=lambda c: (f"Start at ▶ ({label(c['start'])}). Each move is a straight line, so clamping the "
                                f"end of each move to rows 1–30 and columns 1–30 is the same as clamping every "
                                f"step. The route ends at {label(walk(c.data)[-1])}; see the Route sheet."),
         solution_formula=('LET(dr,SWITCH(Log[Direction],"N",-1,"S",1,0),dc,SWITCH(Log[Direction],"E",1,"W",-1,0),'
                           'p,REDUCE(HSTACK(r0,c0),SEQUENCE(ROWS(Log)),LAMBDA(p,i,HSTACK('
                           'MIN(30,MAX(1,INDEX(p,1)+INDEX(dr,i)*INDEX(Log[Steps],i))),'
                           'MIN(30,MAX(1,INDEX(p,2)+INDEX(dc,i)*INDEX(Log[Steps],i)))))),'
                           'SUBSTITUTE(ADDRESS(1,INDEX(p,2),4),"1","")&INDEX(p,1))   // r0,c0 = position of ▶'))

    l3 = case.level(3, "Weary legs", "Entering a square costs energy: S/G/* 1, F 2, W 3, M 5, D 8.",
                    story_beat="The quartermaster kept an energy ledger for every sailor. Old habits: tot up your own.",
                    breadcrumb="Where the log ends, the old gem-compass on your belt starts to tick.")
    l3.q("L3Q1", "What is the total energy spent over the whole log (every single step)?",
         lambda c: sum(COST[terrain_at(c.data, i, j)] for i, j in walk(c.data)),
         example=f"the first move costs {sum(COST[terrain_at(d, i, j)] for i, j in walk(d, 1))} energy.",
         explanation=("Expand the log into single steps and price the square entered by each one. A step "
                      "blocked at the edge re-enters the same square and is still paid for. The Route sheet "
                      "lists the cost of every move."))

    l4 = case.level(4, "Gem radar", "Distance is Manhattan distance |Δrow| + |Δcol|.",
                    story_beat="The compass only senses gems within a few squares. Past-you was standing on a fortune.",
                    breadcrumb="From the ridge you see it plainly now: smoke rising from the castle. Someone is home.")
    def near(c, k=6):
        ei, ej = walk(c.data)[-1]
        return sum(abs(i - ei) + abs(j - ej) <= k for i, j in c["gems"])
    l4.q("L4Q1", "How many gems are within distance 6 of where the log ends?", near,
         explanation=lambda c: f"From the Level 2 end square {label(walk(c.data)[-1])}, test |Δrow|+|Δcol| ≤ 6 for every 💎.",
         solution_formula='SUM((Map="💎")*((ABS(ROW(Map)-ROW(EndCell))+ABS(COLUMN(Map)-COLUMN(EndCell)))<=6))')
    l4.q("L4Q2", "Which gem square is closest to ▶? (ties: lowest row, then lowest column)",
         lambda c: label(min(c["gems"], key=lambda g: (abs(g[0] - c["start"][0]) + abs(g[1] - c["start"][1]), g))),
         answer_type="text",
         explanation="Score each 💎 as distance×10000 + row×100 + column, so the tie-breaks are built in, and take the minimum.")

    l5 = case.level(5, "Path to the castle", "Find the fewest steps from ▶ to 🏰. You can step N/S/E/W. "
                    "Mountains (M) and deep water (D) are impassable.",
                    story_beat="Night is coming. You need the shortest walk to that fire, not the scenic route.")
    def shortest(c):
        dist = gen.bfs(c["grid"], c["start"], lambda v: v not in ("M", "D"))
        return dist.get(c["castle"], -1)
    l5.q("L5Q1", "What is the fewest number of steps from ▶ to 🏰? (answer -1 if unreachable)", shortest,
         explanation=("Breadth-first search: round k marks every passable square next to a square reached in "
                      "round k−1. The answer is the round in which 🏰 is first reached. In Excel, a REDUCE "
                      "over k = 1…n grows a 0/1 'reached' grid with shifted copies (DROP/VSTACK/HSTACK). "
                      "One shortest path is drawn on the Route sheet."))

    b = case.level(99, "Cartographer", "One for the map nerds: a column-by-column count.", bonus=True, points=50)
    b.q("B1", "Which column letter contains the most forest (F) squares? (ties: leftmost)",
        lambda c: sheets.col(1 + max(range(COLS), key=lambda j: (sum(c['grid'][i][j] == 'F' for i in range(ROWS)), -j))),
        answer_type="text", explanation="Count F in each column (BYCOL + COUNTIF) and take the first maximum.",
        solution_formula='INDEX(CHAR(64+SEQUENCE(1,26)),XMATCH(MAX(BYCOL(Map,LAMBDA(c,COUNTIF(c,"F")))),BYCOL(Map,LAMBDA(c,COUNTIF(c,"F")))))   // A..Z only; extend for AA..AD')
    case.design_notes = {
        "Concept": ("A first, friendly visual case: a treasure island drawn in cells. Each level adds one idea "
                    "(lookup → simulation → weighted sum → distance → search) on the same map, so the formulas build up."),
        "Intended approach": [
            "L1: COUNTIF / INDEX on the named Map range. Warms up the coordinate system.",
            "L2: turn the log into one position per move (REDUCE or a running helper column), clamped to the map.",
            "L3: expand moves into single steps and price each square entered: the first time per-step detail matters.",
            "L4: distance over a 2D array (ROW/COLUMN arithmetic on the whole map), with tie-breaks.",
            "L5: breadth-first search, the first level where a loop-until-done LAMBDA is needed.",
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
            "L5 can be done by hand on a 30×30 map, but it is slow. Players with a BFS LAMBDA ready finish in seconds; "
            "the sequel (Hollow Mountain) is designed to break exactly that LAMBDA.",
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
    sheets.write_table(log, 2, 2, ["Move", "Direction", "Steps"],
                       [(k + 1, dirn, n) for k, (dirn, n) in enumerate(d["moves"])], name="Log")

    @b.solution
    def route_sheet(b: CaseBuilder):
        ws = b.solution_sheet("Route", "Left map: the captain's log replayed step by step with arrows, ending at "
                              "the red ✖ (L2, L3, L4). Right map: one shortest path from ▶ to the castle (L5). "
                              "The table gives each move's end square and energy, so a player can find where "
                              "their own replay went wrong.", gridlines=False)
        ws.cell(1, 2, "Worked solution – left: the captain's log route (L2/L3). Right: a shortest path to the castle (L5).") \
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
        bfs = gen.bfs_path(d["grid"], d["start"], d["castle"], lambda v: v not in ("M", "D"))
        for i, j in bfs[1:-1]:
            right_map.paint(i, j, "B4A7D6", "•", "000000", bold=True)
        right_map.paint(*d["start"], "start", START)
        right_map.paint(*d["castle"], "goal", CASTLE)
        ws.cell(2, 2, f"Route ends at {label(end)}").font = Font(bold=True, color="C00000")
        ws.cell(2, COLS + 5, f"Shortest path: {len(bfs) - 1} steps").font = Font(bold=True, color="7030A0")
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
    seed = int(sys.argv[1]) if len(sys.argv) > 1 else 7
    builder, paths = build(seed)
    print(validate.full_check(builder, paths, make_case=make_case))
    out = Path(paths["player"]).parent
    render.render_sheet(paths["player"], out / "map.png", sheet="Map", scale=2)
    render.render_sheet(paths["player"], out / "case.png", sheet="Case", cell_range="A1:K45", scale=1.5)
    render.render_sheet(paths["solution"], out / "solution_route.png", sheet="Route", cell_range="A1:BL34", scale=1.5)
    render.render_sheet(paths["solution"], out / "solution_case.png", sheet="Case", cell_range="A1:L60", scale=1.2)
    render.render_sheet(paths["solution"], out / "solution_key.png", sheet="Answer Key", scale=1.3)
    print({k: str(v) for k, v in paths.items()})
