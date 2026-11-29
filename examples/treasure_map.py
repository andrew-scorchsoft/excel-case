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
    case = Case(title="Shipwreck Cove", tagline="Chart the island. Find the gems. Reach the castle.",
                seed=seed, author="excelcase demo",
                story=("You wash up on an uncharted island. The ship's last surviving map is on the "
                       "Map sheet; each square is coded by terrain (D deep water, W water, S sand, "
                       "G grass, F forest, M mountain). Icons mark your landing point ▶, gems 💎 and "
                       "the castle 🏰.\n\nThe captain's log on the Log sheet lists the moves you made "
                       "before the storm wiped your memory."),
                rules=["Map coordinates use the rulers: columns A..AD, rows 1..30 (e.g. C7).",
                       "N is up, S is down, E is right, W is left.",
                       "A move that would leave the map stops at the edge (the step still counts as taken).",
                       "Icon squares count as their own terrain code '*' with movement cost 1."])
    case.ctx.data.update(d)

    l1 = case.level(1, "Survey", "Get to know the map.")
    l1.q("L1Q1", "How many squares are water of either kind (D or W)?",
         lambda c: sum(v in ("D", "W") for row in c["grid"] for v in row),
         excel_formula='COUNTIF(Map,"D")+COUNTIF(Map,"W")',
         example="the top row (row 1) contains "
                 f"{sum(v in ('D', 'W') for v in d['grid'][0])} water squares.")
    l1.q("L1Q2", "What terrain code is at square Q12?", lambda c: c["grid"][11][16], answer_type="text",
         excel_formula="INDEX(Map,12,17)", example=f"square A1 is '{d['grid'][0][0]}'.")

    l2 = case.level(2, "The log", "Replay the moves from the captain's log, starting at ▶.")
    l2.q("L2Q1", "After all 40 moves of the log, which square are you on?", lambda c: label(walk(c.data)[-1]),
         answer_type="text", example=f"after the first 3 moves you are on {label(walk(d, 3)[-1])}.")

    l3 = case.level(3, "Weary legs", "Entering a square costs energy: S/G/* 1, F 2, W 3, M 5, D 8.")
    l3.q("L3Q1", "What is the total energy spent over the whole log (every single step)?",
         lambda c: sum(COST[terrain_at(c.data, i, j)] for i, j in walk(c.data)),
         example=f"the first move costs {sum(COST[terrain_at(d, i, j)] for i, j in walk(d, 1))} energy.")

    l4 = case.level(4, "Gem radar", "Distance is Manhattan distance |Δrow| + |Δcol|.")
    def near(c, k=6):
        ei, ej = walk(c.data)[-1]
        return sum(abs(i - ei) + abs(j - ej) <= k for i, j in c["gems"])
    l4.q("L4Q1", "How many gems are within distance 6 of where the log ends?", near)
    l4.q("L4Q2", "Which gem square is closest to ▶? (ties: lowest row, then lowest column)",
         lambda c: label(min(c["gems"], key=lambda g: (abs(g[0] - c["start"][0]) + abs(g[1] - c["start"][1]), g))),
         answer_type="text")

    l5 = case.level(5, "Path to the castle", "You can step N/S/E/W. Mountains (M) and deep water (D) are impassable.")
    def shortest(c):
        dist = gen.bfs(c["grid"], c["start"], lambda v: v not in ("M", "D"))
        return dist.get(c["castle"], -1)
    l5.q("L5Q1", "What is the fewest number of steps from ▶ to 🏰? (answer -1 if unreachable)", shortest)

    b = case.level(99, "Cartographer", "One for the map nerds.", bonus=True, points=50)
    b.q("B1", "Which column letter contains the most forest (F) squares? (ties: leftmost)",
        lambda c: sheets.col(1 + max(range(COLS), key=lambda j: (sum(c['grid'][i][j] == 'F' for i in range(ROWS)), -j))),
        answer_type="text")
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
    print({k: str(v) for k, v in paths.items()})
