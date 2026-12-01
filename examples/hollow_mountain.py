"""Example 4 - "Shipwreck Cove II: The Hollow Mountain" (sequel to treasure_map.py).

Part 1 breaks grid-BFS habits: altitude with climbing costs and a max climb
(so it's weighted, not BFS), a second cave *layer* joined by mouths, and one-way
hidden passages that jump anywhere (so it's a general directed graph).

Part 2 is a 3D voxel viewport: players implement a camera projection with
clipping. From each vantage point the crystal cloud spells a word, but only at
that vantage's yaw. The yaw is derived from the Part 1 route cost, so the
viewport doubles as a self-check: a wrong route cost points the camera at
noise. The three words are then transposed into the vault code.

    python examples/hollow_mountain.py [seed]
"""
from __future__ import annotations

import sys
from dataclasses import replace
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import numpy as np
from openpyxl.styles import Alignment, Border, Font
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.worksheet.datavalidation import DataValidation

from excelcase import Case, CaseBuilder, GridCanvas, Legend, generators as gen, sheets
from excelcase.styles import fill, side
from excelcase.voxels import Camera, EXCEL_STEPS, anamorphic_scene, animate, check_scene, image, text_bitmap

N = 24
MAX_CLIMB, MOUTH_COST = 2, 2
MIN_CUT_OFF = 6                     # land squares (besides the lookouts) that the climb rule or the sea must cut off
WORDS = ["PEARL", "CORAL", "GHOST", "TIDES", "RAVEN", "STORM", "BONES", "CROWN", "SKULL", "CHEST",
         "PLANK", "SABER", "FLINT", "REEFS", "SWORD", "GOLDS", "MOONS", "WAVES", "DUNES", "BLADE"]
# words must not occur in the story/rules text (the leak validator checks this)
TEST_WORD = "AHOY"
BASE_CAM = Camera()
HELPERS, HELPER_COL = ["X1", "Z1", "Y2", "D"], 9      # spare working columns I–L on the Crystals sheet
PITCH_LO, PITCH_HI = 5, 25          # the real tilt is somewhere in here; players find it by tilting the camera
# Two camera settings with published check values. (0, 0) shows the test word but every sin is 0 there, so a
# camera with a wrong sign, a missing RADIANS or the wrong rotation order still passes it. The second setting
# exercises all of that; its pitch lies outside PITCH_LO..PITCH_HI, so it can never be a word's view.
CHECK_VIEWS = [(0, 0), (30, 40)]


def lab(i, j):
    return f"{sheets.col(j + 1)}{i + 1}"


# ---- the graph: literally the movement rules on the Case sheet ------------------------
def neighbours_factory(d, surface_only=False, use_passages=True, unit=False):
    alt, cave, mouths, passages = d["alt"], d["cave"], set(d["mouths"]), d["passages"]
    out_pass = {}
    for p in passages:
        out_pass.setdefault(p["from"], []).append(p)

    def nb(node):
        layer, i, j = node
        for di, dj in gen.DIRS.values():
            a, b = i + di, j + dj
            if not (0 <= a < N and 0 <= b < N):
                continue
            if layer == "S":
                if alt[a][b] >= 1 and abs(alt[a][b] - alt[i][j]) <= MAX_CLIMB:
                    yield ("S", a, b), 1 if unit else 1 + 2 * max(0, alt[a][b] - alt[i][j]), "walk"
            elif not surface_only and cave[a][b] == "." and cave[i][j] == ".":
                yield ("C", a, b), 1, "cave"
        if surface_only:
            return
        if (i, j) in mouths:
            yield ("C" if layer == "S" else "S", i, j), 1 if unit else MOUTH_COST, "mouth"
        if use_passages:
            for p in out_pass.get(node, []):
                yield p["to"], 1 if unit else p["cost"], f"passage {p['id']}"
    return nb


def route(d, goal, **kw):
    dist, prev = gen.dijkstra(("S", *d["start"]), neighbours_factory(d, **kw))
    return dist.get(goal), gen.path_to(prev, goal) if goal in dist else []


def grand_tour(d, fixed=None):
    """Cheapest walk from the start visiting all three lookouts (any order unless `fixed`)."""
    from itertools import permutations
    pts = {"S0": ("S", *d["start"]), **{n: ("S", *v) for n, v in zip("ABC", d["vantages"])}}
    dist = {k: gen.dijkstra(node, neighbours_factory(d))[0] for k, node in pts.items()}
    best, best_order = float("inf"), None
    for order in ([fixed] if fixed else permutations("ABC")):
        cost, cur = 0, "S0"
        for nxt in order:
            cost += dist[cur].get(pts[nxt], float("inf")); cur = nxt
        if cost < best:
            best, best_order = cost, order
    return best, best_order


# ---- generation -------------------------------------------------------------------------
def _try_generate(r) -> dict | None:
    v = gen.value_noise(N, N, r, scale=6)
    flat = sorted(x for row in v for x in row)
    sea, top = flat[int(0.12 * len(flat))], flat[-1]
    alt = [[0 if x <= sea else 1 + int(round((x - sea) / (top - sea) * 8)) for x in row] for row in v]
    cells = [(i, j) for i in range(N) for j in range(N)]
    starts = [(i, j) for i, j in cells if 1 <= alt[i][j] <= 3]
    if not starts:
        return None
    start = r.choice(starts)
    d = dict(alt=alt, start=start, cave=[["#"] * N for _ in range(N)], mouths=[], passages=[])
    surf_reach = gen.dijkstra(("S", *start), neighbours_factory(d, surface_only=True))[0]
    if len(surf_reach) < 120:
        return None
    # vantages: raised pillars - unreachable by climbing
    cand = [(i, j) for i, j in cells if alt[i][j] >= 5 and 1 <= i < N - 1 and 1 <= j < N - 1
            and abs(i - start[0]) + abs(j - start[1]) >= 8]
    r.shuffle(cand)
    vant = []
    for c in cand:
        if all(abs(c[0] - o[0]) + abs(c[1] - o[1]) >= 8 for o in vant):
            vant.append(c)
        if len(vant) == 3:
            break
    if len(vant) < 3:
        return None
    for i, j in vant:
        alt[i][j] = max(alt[a][b] for a, b in [(i - 1, j), (i + 1, j), (i, j - 1), (i, j + 1)]) + 3
    # the pillars change the map, so work out again what can be reached on foot (the well, the near mouth and
    # the passages below must use the final map, or the well could end up cut off behind a pillar)
    surf_reach = gen.dijkstra(("S", *start), neighbours_factory(d, surface_only=True))[0]
    # L2Q1 must test the flood fill: on most islands every land square except the lookouts is reachable, so the
    # answer was "land − 3" (503 on most seeds) and a COUNTIF got it. Demand some squares that really are cut off.
    land = sum(x >= 1 for row in alt for x in row)
    if land - 3 - len(surf_reach) < MIN_CUT_OFF:
        return None
    # caves: braided maze on odd cells
    blocks = gen.maze_to_blocks(gen.maze(11, 11, r, braid=0.25))
    cave = [["." if i < 23 and j < 23 and blocks[i][j] == 0 else "#" for j in range(N)] for i in range(N)]
    def carve_to_maze(i, j):
        ti, tj = min(i - (i % 2 == 0), 21), min(j - (j % 2 == 0), 21)
        ti, tj = max(ti, 1), max(tj, 1)
        a, b = i, j
        cave[a][b] = "."
        while a != ti:
            a += 1 if ti > a else -1; cave[a][b] = "."
        while b != tj:
            b += 1 if tj > b else -1; cave[a][b] = "."
    va, vb, vc = vant
    carve_to_maze(*va)
    d["cave"] = cave
    # mouths: one at vantage A, the closest open-cave square the hiker can walk to, plus decoys
    reach = sorted((dist, n[1:]) for n, dist in surf_reach.items() if cave[n[1]][n[2]] == "." and n[1:] != start)
    if not reach:
        return None
    near_mouth = reach[min(len(reach) - 1, r.randrange(3, 10))][1]
    others = [(i, j) for i, j in cells if cave[i][j] == "." and alt[i][j] >= 1 and (i, j) not in vant
              and (i, j) != near_mouth and (i, j) != start]
    mouths = [va, near_mouth, *r.sample(others, 3)]
    d["mouths"] = mouths
    # hidden passages (one-way)
    cave_open = [(i, j) for i, j in cells if cave[i][j] == "."]
    surf_land = [(i, j) for i, j in cells if alt[i][j] >= 1 and (i, j) not in vant]
    P = [
        dict(frm=("C", *r.choice(cave_open)), to=("S", *vb), cost=r.randint(3, 6)),        # only way to B
        dict(frm=("S", *va), to=("S", *vc), cost=r.randint(4, 8)),                         # only way to C
        dict(frm=("S", *r.choice(list(n[1:] for n in surf_reach))), to=("S", *r.choice(surf_land)), cost=3),
        dict(frm=("S", *vc), to=("S", *start), cost=1),                                    # escape hatch
        dict(frm=("S", *vb), to=("S", *va), cost=40),                                      # pricey decoy
        dict(frm=("S", *r.choice(surf_land)), to=("C", *r.choice(cave_open)), cost=2),
        dict(frm=("C", *r.choice(cave_open)), to=("S", *r.choice(surf_land)), cost=2),
    ]
    r.shuffle(P)
    d["passages"] = [dict(id=f"P{k + 1}", **{"from": p["frm"], "to": p["to"], "cost": p["cost"]}) for k, p in enumerate(P)]
    # the well: a surface-only target with a meaningful climb
    well_c = [n for n, c in surf_reach.items() if c >= 15 and n[1:] not in mouths]
    if not well_c:
        return None
    d["well"] = r.choice(sorted(well_c))[1:]
    d["vantages"] = vant
    costs = [route(d, ("S", *v))[0] for v in vant]
    if None in costs or len(set(costs)) < 3 or min(costs) < 10:
        return None
    # require that unit-cost thinking (plain BFS) picks a worse route for at least one vantage
    worse = False
    for v in vant:
        _, hop_path = route(d, ("S", *v), unit=True)
        nb = neighbours_factory(d)
        weighted = 0
        for (node, _), (nxt, _) in zip(hop_path, hop_path[1:]):
            weighted += min(c for m, c, _ in nb(node) if m == nxt)
        worse |= weighted > route(d, ("S", *v))[0]
    if not worse:
        return None
    d["costs"] = costs
    # the listed mistakes must give wrong answers (the validator makes "mistake = key" an error)
    unit = gen.dijkstra(("S", *start), neighbours_factory(d, surface_only=True, unit=True))[0]
    on_foot = [("S", *d["well"])] + [("S", *m) for m in mouths if ("S", *m) in surf_reach]
    if sum(surf_reach[t] for t in on_foot) == sum(unit[t] for t in on_foot):
        return None
    tour, fixed_abc = grand_tour(d)[0], grand_tour(d, fixed=("A", "B", "C"))[0]
    if len({tour, fixed_abc, sum(costs)}) < 3:
        return None
    return d


def generate(seed: int) -> dict:
    for attempt in range(500):
        r = gen.rng(seed * 7919 + attempt)
        d = _try_generate(r)
        if d:
            break
    else:
        raise RuntimeError("no valid island for this seed")
    # Part 2: the crystal cloud
    va, vb, vc = d["vantages"]
    full = gen.dijkstra(("S", *d["start"]), neighbours_factory(d))[0]
    hop = gen.dijkstra(("S", *d["start"]), neighbours_factory(d, unit=True))[0]
    key = d["costs"][0] * d["costs"][1] * d["costs"][2]
    # Red-herring word triples (sweep cheat). Gamer round 2: herrings planted at the keys of common mistakes
    # leaked the true costs (herring key = (A−2)·B·C …), and fixed yaw bands told real from fake. Now herring
    # keys are random and every triple (real or fake) uses the same bearings, so a sweep finds four equally
    # plausible triples and only the routing says which is real.
    def random_keys(n):
        ks, seen = [], {key % 2520}
        while len(ks) < n:
            k2 = r.randint(1000, 99999)
            if k2 % 2520 not in seen and all(min(abs((k2 - s_) % 360), abs((s_ - k2) % 360)) >= 20 for s_ in [key, *ks]):
                ks.append(k2); seen.add(k2 % 2520)
        return ks
    for attempt in range(160):
        n_herring = max(1, 3 - attempt // 50)          # 3 herring triples, then fewer if the scene is crowded
        wrong_keys = random_keys(n_herring)
        c0, g1, g2 = r.randrange(360), r.randint(100, 140), r.randint(100, 140)
        corrections = [c0, (c0 + g1) % 360, (c0 + g1 + g2) % 360]
        tilts = [r.randrange(21) for _ in range(3)]
        yaws = [(key + c) % 360 for c in corrections]
        pitches = [5 + (key + t) % 21 for t in tilts]
        words = r.sample(WORDS, 3)
        cams = [replace(BASE_CAM, yaw=y, pitch=p) for y, p in zip(yaws, pitches)]
        spare = [w for w in WORDS if w not in words]
        r.shuffle(spare)
        herrings = []
        for k2 in wrong_keys[:n_herring]:
            cams2 = [replace(BASE_CAM, yaw=(k2 + c) % 360, pitch=5 + (k2 + t) % 21) for c, t in zip(corrections, tilts)]
            herrings.append((k2, cams2, [spare.pop() for _ in range(3)]))
        views = [(BASE_CAM, TEST_WORD), *zip(cams, words), *[v for _, c2, ws in herrings for v in zip(c2, ws)]]
        try:
            voxels = anamorphic_scene(views, r, n_noise=1600, n_decoys_per_view=80, noise_radius=(7.5, 12.5))
        except RuntimeError:
            continue
        if not check_scene(voxels, views) and not _false_words(voxels, cams):
            break
    else:
        raise RuntimeError("could not build a crystal scene for this seed")
    # every camera angle depends on ONE key = costA·costB·costC (panel fix: no per-cost leak)
    d.update(cams=cams, words=words, key=key, corrections=corrections, tilts=tilts, herrings=herrings, voxels=voxels)
    key = list(range(1, 6)); r.shuffle(key)
    d["vault_key"] = key
    return d


def letter_rows(cam: Camera = BASE_CAM) -> tuple[int, int]:
    """First and last screen row (1-based) that a word occupies: the 7-row font, centred."""
    top = (cam.H - 7) // 2 + 1
    return top, top + 6


def clean_frame(img) -> bool:
    """What the Case sheet tells players to look for: letters in the middle rows, every other row dark."""
    lo, hi = letter_rows()
    return bool(img[lo - 1:hi].sum() >= 30 and img[:lo - 1].sum() == 0 and img[hi:].sum() == 0)


def _false_words(P, cams) -> list:
    """The pitch is FOUND by tilting the camera at the right yaw: no other pitch 5–25 may show a legible word,
    or a frame as clean as the real one (players are told the right pitch is the only clean one)."""
    bad = []
    bitmaps = [text_bitmap(w, BASE_CAM.W, BASE_CAM.H) for w in [*WORDS, TEST_WORD]]
    for cam in cams:
        for p in range(PITCH_LO, PITCH_HI + 1):
            if p == cam.pitch:
                continue
            img = replace(cam, pitch=p).render(np.asarray(P, dtype=float))
            if clean_frame(img):
                bad.append((cam.yaw, p))
            for bm in bitmaps:
                inter, union = int((img & bm).sum()), int((img | bm).sum())
                if union and inter / union > 0.5:
                    bad.append((cam.yaw, p))
    return bad


def camera_checks(P) -> list[dict]:
    """Check values for CHECK_VIEWS, computed exactly as the Level 5 rules read: for crystal 1 and for the first
    crystal that is visible at that setting, plus the number of visible crystals."""
    import math
    out = []
    for yaw, pitch in CHECK_VIEWS:
        cam = replace(BASE_CAM, yaw=yaw, pitch=pitch)
        u, v, dd, vis = cam.project(P)
        cy, sy = math.cos(math.radians(yaw)), math.sin(math.radians(yaw))
        cp, sp = math.cos(math.radians(pitch)), math.sin(math.radians(pitch))
        ids = [0] + ([int(np.argmax(vis))] if vis.any() and int(np.argmax(vis)) != 0 else [])
        rows = []
        for k in ids:
            X, Y, Z = (float(t) for t in P[k])
            z1 = X * sy + Z * cy
            rows.append(dict(id=k + 1, X1=X * cy - Z * sy, Z1=z1, Y2=Y * cp - z1 * sp, D=float(dd[k]),
                             U=int(u[k]), V=int(v[k]), Vis=int(vis[k])))
        out.append(dict(yaw=yaw, pitch=pitch, visible=int(vis.sum()), rows=rows))
    return out


def vault_code(words, key):
    return "".join(words[row][k - 1] for k in key for row in range(3))


# ---- the case ---------------------------------------------------------------------------
def make_case(seed: int = 21) -> Case:
    d = generate(seed)
    alt = d["alt"]
    va, vb, vc = d["vantages"]
    surf_only = gen.dijkstra(("S", *d["start"]), neighbours_factory(d, surface_only=True))[0]
    full = gen.dijkstra(("S", *d["start"]), neighbours_factory(d))[0]
    first_cave = min(c for n, c in full.items() if n[0] == "C")
    no_pass = gen.dijkstra(("S", *d["start"]), neighbours_factory(d, use_passages=False))[0]
    P3 = np.asarray(d["voxels"], dtype=float)
    d["checks"] = camera_checks(P3)
    row_lo, row_hi = letter_rows()

    case = Case(
        title="Shipwreck Cove II: The Hollow Mountain", seed=seed,
        tagline="Climb, delve, slip through hidden passages – then look up.",
        hook="Three lookouts. Three words hidden in a cloud of crystals. You only see them if you stand in "
             "the right place and look exactly the right way.",
        objective="Find the cheapest routes across a mountain map to three lookouts, then build a small 3D camera "
                  "in Excel and read the word the crystals spell from each lookout.",
        mission=["Read the Hollow Mountain's altitude map and find what you can reach on foot.",
                 "Find the cheapest routes to the three lookouts using every way of moving in the rules: walking, "
                 "caves, cave mouths and hidden passages.",
                 "Build the crystal camera: fill in U, V and Vis on the Crystals sheet so the Viewport draws what a "
                 "lookout would see.",
                 "Point the camera from each lookout (the angle comes from your three route costs), read the three "
                 "words, and combine them into the vault code."],
        epilogue=("The vault swings open on a single sheet of paper, a spreadsheet printout titled 'Season 2'. "
                  "Everyone who got this far gets a mention in the credits."),
        story=("The castle's library held a second chart: the Hollow Mountain, riddled with caves and secret "
               "tunnels. Three lookouts ring the mountain. Legend says that from each one, the crystals "
               "embedded in the rock spell a word, but only if you look in exactly the right direction.\n\n"
               "Surface sheet: altitude of every square (0 = sea). Caves sheet: the cave layer under the same "
               "squares ('.' open, '#' rock). Journal sheet: places, cave mouths, hidden passages, lookout "
               "bearings and the vault key. Crystals sheet: 3D positions of every crystal. Viewport sheet: a "
               "ready-made screen that lights a pixel for each crystal *you* project onto it."),
        rules=[
            "Squares are named by the grey rulers on the maps: column letter A–X, then row number 1–24. These are "
            "not Excel cell addresses: square C7 is INDEX(Alt, 7, 3), which sits in Excel cell D9 of the Surface "
            "sheet. The Caves sheet uses the same squares.",
            "The Journal lists the places: ▶ (where you start), the old well and lookouts A, B and C. They are "
            "outlined on the Surface map.",
        ])
    case.ctx.data.update(d)

    l1 = case.level(1, "Contours", "Read the altitude map on the Surface sheet.", points=60,
                    rules=["The Surface sheet (named range Alt) gives each square's altitude in metres; 0 is sea."],
                    story_beat="The chart from the castle library matches the mountain in front of you, contour for contour.",
                    breadcrumb="The lookouts sit on sheer pillars. Ropes would help. You don't have any.")
    l1.q("L1Q1", "What is the altitude of lookout A?", lambda c: alt[va[0]][va[1]],
         excel_formula=f"INDEX(Alt,{va[0] + 1},{va[1] + 1})",
         example=f"▶ (square {lab(*d['start'])}) is at altitude {alt[d['start'][0]][d['start'][1]]}; the old well "
                 f"(square {lab(*d['well'])}) is at altitude {alt[d['well'][0]][d['well'][1]]}.",
         explanation="Look up lookout A's square in the Journal, then INDEX the Surface grid.")
    l1.q("L1Q2", "How many squares of the Surface map are at altitude 7 or more?", lambda c: sum(x >= 7 for row in alt for x in row),
         excel_formula='COUNTIF(Alt,">=7")', explanation="COUNTIF over the altitude grid.")

    l2 = case.level(2, "Climbing", "Surface only for this level: walk from ▶ with the climb rule below. No caves and "
                    "no passages yet.\n\n"
                    "Tip: work in rounds on a 24×24 grid. Reachable: mark ▶, then each round also mark every square "
                    "you may step onto from a marked neighbour; stop when a round adds nothing. Cheapest cost: put 0 "
                    "on ▶ and a huge number (say 9999) on every other square, then each round set cost = MIN(own cost, "
                    "each neighbour's cost + the cost of stepping from that neighbour onto this square); stop when "
                    "nothing changes.", points=120,
                    rules=["A step moves you one square north, south, east or west (up, down, left or right on the "
                           "map). No diagonal steps, and you cannot leave the map.",
                           "You may step onto a square only if its altitude is 1 or more (not sea) and it is at most "
                           f"{MAX_CLIMB} metres higher or lower than the square you are on.",
                           "Cost of a step = 1 + 2 × (metres you go up). Level and downhill steps cost 1. Example: "
                           "stepping from altitude 3 up to 5 costs 1 + 2×2 = 5; from 5 down to 3 costs 1.",
                           "The cost of a route is the sum of its steps. Cheapest means the smallest total cost, "
                           "which is often not the fewest steps."],
                    story_beat="Climbing is hard work: every metre up costs 2 extra. Going down is easy.",
                    breadcrumb="At the bottom of the old well: a draught of cold air from somewhere far below.")
    # worked example for the flood fill: the map row where the climb rule (or the sea) cuts off the most land
    def _row_stats(i):
        land = sum(alt[i][j] >= 1 for j in range(N))
        return land, sum(("S", i, j) in surf_only for j in range(N))
    ex_row = max(range(N), key=lambda i: (_row_stats(i)[0] - _row_stats(i)[1], -i))
    ex_land, ex_reach = _row_stats(ex_row)
    l2.q("L2Q1", "How many squares of the Surface map can you reach from ▶ on foot? Count ▶ itself.",
         lambda c: len(surf_only),
         explanation=("Flood fill with the climb rule: repeatedly add neighbours whose altitude is ≥ 1 and differs "
                      "by ≤ 2 from a reached square, until nothing changes. Unit costs are fine here; weights "
                      "only matter in L2Q2."),
         misreadings={"every land square (climb rule ignored)": lambda c: sum(x >= 1 for row in alt for x in row),
                      "every land square except the three lookouts": lambda c: sum(x >= 1 for row in alt for x in row) - 3},
         example=f"map row {ex_row + 1} has {ex_land} land square{'s' if ex_land != 1 else ''} (altitude 1 or more); "
                 f"you can reach {ex_reach} of them.")
    well = ("S", *d["well"])
    targets = [well] + [("S", *m) for m in sorted(d["mouths"]) if ("S", *m) in surf_only]
    l2.q("L2Q2", f"Add up the cheapest surface-only costs from ▶ to the old well (square {lab(*d['well'])}) and to "
                 "each cave mouth listed in the Journal that you can reach on foot. The cost to a mouth is the cost "
                 "to stand on its square (you do not go in). A mouth you cannot reach on foot adds nothing.",
         lambda c: sum(surf_only[t] for t in targets),
         example=f"the cheapest surface-only cost from ▶ to the old well alone is {surf_only[well]}, and "
                 f"{len(targets) - 1} of the {len(d['mouths'])} cave mouths can be reached on foot.",
         misreadings={"step counts instead of costs (plain BFS)": lambda c: sum(
             gen.dijkstra(("S", *d["start"]), neighbours_factory(d, surface_only=True, unit=True))[0][t] for t in targets)},
         explanation=("Weighted shortest path (Dijkstra, or Bellman-Ford sweeps). BFS step counts are wrong "
                      "because climbing costs extra. In Excel: hold a 24×24 cost grid and REDUCE over sweeps, "
                      "each taking MIN(current, shifted neighbour + step cost) in four directions until stable. "
                      "That is min-plus (tropical) matrix relaxation."),
         solution_formula=("REDUCE(init, SEQUENCE(60), LAMBDA(g, k, MIN4(g, RELAX(g,\"N\"), RELAX(g,\"S\"), "
                           "RELAX(g,\"E\"), RELAX(g,\"W\"))))   // RELAX shifts g one square and adds the step cost, "
                           "or 1E9 where the climb is illegal"))

    l3 = case.level(3, "Underground", "Find the fastest (cheapest) route from ▶ to lookout A. From now on you may also "
                    "use the caves, cave mouths and hidden passages.",
                    points=180,
                    rules=["Under the map lies a cave layer (Caves sheet, named range Cave): '.' is open cave, '#' is "
                           "solid rock. Underground, a step north, south, east or west between two open squares costs "
                           "1. Altitude does not matter there.",
                           "Cave mouth (listed in the Journal, purple outline): on that square you can switch between "
                           f"the surface and the cave below it, in either direction, for a cost of {MOUTH_COST}.",
                           "Hidden passage (Journal): takes you from its From square on its From layer straight to its "
                           "To square on its To layer for the listed cost. One-way only: never from To back to From.",
                           "Mouths and passages ignore the climb rule. Surface steps still follow the Level 2 rules.",
                           "Fastest route = smallest total cost, using any mix of these moves. You have reached a "
                           "lookout only when you stand on its square on the SURFACE, not in the cave beneath it."],
                    story_beat="The mountain is hollow. Lookout A's pillar has a shaft running straight down into the caves.",
                    breadcrumb="Scratched on the cave wall: a list of passages that only go one way. Someone mapped these before you.")
    l3.q("L3Q1", "What is the fastest route cost from ▶ to lookout A?", lambda c: d["costs"][0], answer_space=90,
         example=f"the cheapest cost from ▶ to any square of the cave layer is {first_cave}.",
         explanation=lambda c: (f"Lookout A is a pillar: every neighbour is ≥3 lower, so you can't climb it. The "
                                "only way up is the cave mouth on its own square. Model two 24×24 layers (surface, "
                                f"cave) and relax both, plus mouth links. Fastest = {d['costs'][0]}. Route on the Route sheet."))

    # worked example that needs a hidden passage (if this island has such a square), else caves, else the well
    def _l4_example():
        pool = [n for n in full if n[0] == "S" and n[1:] not in d["vantages"] and n != ("S", *d["start"])]
        via_passage = [n for n in pool if full[n] < no_pass.get(n, float("inf"))]
        via_cave = [n for n in pool if full[n] < surf_only.get(n, float("inf"))]
        for group, how in ((via_passage, "its fastest route uses a hidden passage"),
                           (via_cave, "its fastest route goes through the caves")):
            if group:
                n = min(group, key=lambda n: (full[n], n))
                foot = f"on foot alone: {surf_only[n]}" if n in surf_only else "on foot alone it cannot be reached"
                return (f"with every kind of move, the fastest cost from ▶ to surface square {lab(*n[1:])} is "
                        f"{full[n]} ({foot}; {how}).")
        return (f"with every kind of move, the fastest cost from ▶ to the old well is {full[('S', *d['well'])]} "
                f"(on foot alone: {surf_only[('S', *d['well'])]}).")
    l4 = case.level(4, "Secret ways", "Find the fastest routes from ▶ to lookouts B and C. Every kind of move from "
                    "Level 3 is allowed.", points=240,
                    rules=["Self-check: the Journal's surveyor's tally shows MOD(A + 2×B + 3×C, 7), where A, B and C "
                           "are the true fastest costs from ▶ to lookouts A, B and C. If your three costs give a "
                           "different remainder, at least one of them is wrong."],
                    story_beat="Lookouts B and C have no shafts: they can only be reached through the one-way passages.",
                    breadcrumb="Standing on all three lookouts, you notice the crystals in the rock face glinting, "
                               "almost like letters...")
    l4.q("L4Q1", "What is the fastest route cost from ▶ to lookout B?", lambda c: d["costs"][1], answer_space=90,
         explanation=lambda c: (f"B is also a pillar with no mouth. The only way in is a one-way passage from the caves. "
                                f"Passages are arbitrary directed edges, so a grid-shift relaxation needs an extra step "
                                f"per sweep: for each passage, To = MIN(To, From + cost). Fastest = {d['costs'][1]}."),
         example=_l4_example())
    l4.q("L4Q2", "What is the fastest route cost from ▶ to lookout C?", lambda c: d["costs"][2], answer_space=90,
         explanation=lambda c: (f"C can only be reached by a passage that starts on lookout A, so this route chains "
                                f"L3's route and that passage. Fastest = {d['costs'][2]}."))

    l5 = case.level(5, "The lookouts", story_beat="Legend says the crystals were placed so that each word appears from "
                    "one exact spot and one exact angle. Look from anywhere else and you see glitter.",
                    rules=["Yaw turns the camera left or right and pitch tilts it up or down, both in degrees. Type "
                           "them into the two yellow cells on the Viewport sheet (named CAM_YAW and CAM_PITCH). The "
                           "other camera numbers (R, F, NEAR, FAR, W, H, CX, CY) are listed under them.",
                           "For every crystal (X, Y, Z on the Crystals sheet): X1 = X·cos(yaw) − Z·sin(yaw);  "
                           "Z1 = X·sin(yaw) + Z·cos(yaw);  Y2 = Y·cos(pitch) − Z1·sin(pitch);  depth D = R + "
                           "Y·sin(pitch) + Z1·cos(pitch). Excel's COS and SIN work in radians, so write "
                           "COS(RADIANS(yaw)) and so on.",
                           "Screen column U = ROUND(F·X1/D, 0) + CX;  screen row V = CY − ROUND(F·Y2/D, 0). Vis = 1 if "
                           "NEAR ≤ D ≤ FAR and 1 ≤ U ≤ W and 1 ≤ V ≤ H, otherwise 0. Fill the yellow U, V and Vis "
                           "columns for every crystal: the Viewport then lights each pixel that holds at least one "
                           "visible crystal.",
                           "Test before you trust it: the Crystals sheet lists the values your camera must give at two "
                           "test settings.",
                           "Lookout key = (fastest cost to A) × (fastest cost to B) × (fastest cost to C), your "
                           "answers to L3Q1, L4Q1 and L4Q2. A lookout's yaw = MOD(key + its Bearing, 360); the "
                           "bearings are in the Journal.",
                           f"The pitch was never written down. With the yaw set, try pitch {PITCH_LO}, {PITCH_LO + 1}, "
                           f"{PITCH_LO + 2} … {PITCH_HI} (whole degrees). At exactly one pitch the screen is clean: "
                           f"five block letters in screen rows {row_lo}–{row_hi} and every other pixel dark. A degree "
                           "off, the letters smear and stray dots appear. If no pitch is clean, re-check your three "
                           "route costs."],
                    description="Build the crystal camera on the Crystals sheet and test it. Then, for each lookout, "
                    f"type its yaw on the Viewport sheet and try every pitch from {PITCH_LO} to {PITCH_HI} until five "
                    "clean letters appear. Last, build the vault code.", points=400)
    for k, name in enumerate("ABC"):
        l5.q(f"L5Q{k + 1}", f"Which 5-letter word do you see from lookout {name}?",
             (lambda kk: lambda c: d["words"][kk])(k), answer_type="text",
             example=(f"with yaw 0 and pitch 0 the Viewport must show the 4-letter test word {TEST_WORD}, and its "
                      f"Visible count must be {d['checks'][0]['visible']}.") if k == 0 else None,
             points=100,
             misreadings={f"red-herring triple (key {k2})": (lambda ws, kk: lambda c: ws[kk])(ws, k)
                          for k2, _, ws in d["herrings"]},
             explanation=(lambda kk, nm: lambda c: (
                 f"Key = {d['costs'][0]}×{d['costs'][1]}×{d['costs'][2]} = {d['key']}. Yaw = MOD({d['key']} + "
                 f"{d['corrections'][kk]}, 360) = {d['cams'][kk].yaw:g}°. Tilting through pitch {PITCH_LO}–{PITCH_HI} at that "
                 f"yaw, the word appears only at pitch {d['cams'][kk].pitch:g}°. Without the NEAR/FAR test, decoy crystals on the same sight-lines flood "
                 f"the screen. If any route cost is wrong, every lookout faces noise, or worse, one of the red-herring "
                 f"word triples. See the Lookout sheet."))(k, name))

    l5.q("L5Q4", "Write the three words under each other as a 3×5 block of letters: lookout A's word in the top row, "
                 "B's in the middle, C's at the bottom. The Journal's vault key lists the five column numbers in the "
                 "order to take them. Take each column in that order and read it from top to bottom. What is the "
                 "15-letter code?",
         lambda c: vault_code(d["words"], d["vault_key"]), answer_type="text", points=100,
         example=f"with words ABCDE / FGHIJ / KLMNO and vault key 3-1-2-4-5 the code is "
                 f"{vault_code(['ABCDE', 'FGHIJ', 'KLMNO'], [3, 1, 2, 4, 5])} (column 3 first: C, H, M; then column 1: "
                 "A, F, K; and so on).",
         explanation=lambda c: (f"Block rows: {' / '.join(d['words'])}. Key {'-'.join(map(str, d['vault_key']))}. "
                                f"Code = {vault_code(d['words'], d['vault_key'])}. In Excel: TEXTJOIN of "
                                "INDEX(block, {1;2;3}, key) column by column, i.e. TOCOL(CHOOSECOLS(block, key), , TRUE)."),
         solution_formula='CONCAT(TOCOL(CHOOSECOLS(MID(words,SEQUENCE(1,5),1),key),,TRUE))')

    b = case.level(99, "Grand tour", "Plan one trip from ▶ that visits all three lookouts.", bonus=True, points=60,
                   rules=["You visit a lookout by standing on its square on the surface. Every kind of move from Level 3 "
                          "is allowed, one-way passages stay one-way, and you may pass through a square (even ▶) more "
                          "than once."])
    tour, order = grand_tour(d)
    b.q("B1", "Starting from ▶, what is the smallest total cost of one trip that visits all three lookouts, in "
              "whichever order is cheapest? The trip ends on the last lookout you visit; you do not have to return.",
        lambda c: tour,
        example=f"visiting them in the fixed order A, then B, then C would cost "
                f"{grand_tour(d, fixed=('A', 'B', 'C'))[0]}; another order is cheaper.",
        explanation=lambda c: (f"Run the shortest-path engine from ▶ and from each lookout (4 runs), then try all 6 "
                               f"orders. Best order {'→'.join(order)} costs {tour}. Note that passages are one-way, "
                               f"so A→B and B→A differ."),
        misreadings={"visit in order A, B, C": lambda c: grand_tour(d, fixed=("A", "B", "C"))[0],
                     "sum of the three separate fastest costs": lambda c: sum(d["costs"])})

    case.cast = [("🧭", "You", "back from Shipwreck Cove with the castle's second chart"),
                 ("🔭", "The three lookouts", "pillars too steep to climb"),
                 ("💎", "The crystals", "glitter, unless you look from exactly the right spot")]
    case.glossary = {"Altitude": "the number in each Surface square: its height in metres (0 = sea).",
                     "Square": "one cell of the 24×24 map, named by the rulers: column letter, then row number.",
                     "Lookout": "one of the three pillar tops A, B and C (red outline on the Surface map).",
                     "Cave mouth": "a square where you can switch between the surface and the cave layer below.",
                     "Hidden passage": "a one-way tunnel from one listed square to another; you can only travel From → To.",
                     "Cost": "what a move takes out of you. Route cost = the sum of the costs of its moves.",
                     "Crystal": "a point in 3D space: one row of X, Y, Z on the Crystals sheet.",
                     "Viewport": "the 33×11 screen of cells on the Viewport sheet; each cell is one pixel.",
                     "Yaw / pitch": "turning the camera left-right / tilting it up-down, in degrees.",
                     "Bearing": "a number of degrees listed for each lookout in the Journal; it goes into the yaw formula.",
                     "Depth D / NEAR..FAR": "D is how far a crystal is in front of the camera; only crystals with D "
                                            "between NEAR and FAR are drawn."}
    case.codex = ("L5Q4", "B", 4, 6)
    case.icon, case.accent = "🏔️", "385723"
    case.finale = "All answers in. The vault swings open on a sheet titled 'Season 2'."
    for _lv in case.levels:
        _lv.par_minutes = {5: 10}.get(_lv.number)
        _lv.skills = {1: ['lookup'], 2: ['weighted search'], 3: ['two-layer graph'], 4: ['directed edges'], 5: ['3D projection', 'transposition'], 99: ['tour planning']}.get(_lv.number, [])
    case.design_notes = {
        "Concept": ("A sequel that uses the Shipwreck Cove map skills, then breaks the usual assumptions behind "
                    "grid pathfinding (flat, unweighted, 2D, local moves) and adds a 3D viewport that only shows "
                    "its secret if the camera maths is exactly right."),
        "Intended approach": [
            "Levels 1–2: read the heightmap, flood fill with a climb rule, then a weighted surface path.",
            "Levels 3–4: turn the world into a graph with two layers (surface and cave), mouth links and one-way passages, "
            "and run a weighted shortest path. In Excel the practical shape is Bellman-Ford: a cost grid per "
            "layer, REDUCE over sweeps, neighbour shifts plus a passage-relaxation step.",
            "Level 5: implement the camera (7 helper columns), point it with the key rule, read three words, then a "
            "small transposition opens the vault (folded into L5 after the panel found a 285-point L6 too cheap).",
        ],
        "Why it's designed this way": [
            "Weights break BFS: the generator only accepts islands where the fewest-steps route costs more than the "
            "cheapest route to at least one lookout, so a pre-made BFS LAMBDA gives a wrong answer.",
            "Layers break 2D: the lookouts are pillars (≥3 above every neighbour), so no surface-only algorithm can "
            "reach them however clever it is. You have to model the cave layer.",
            "Passages break locality: one-way jumps aren't neighbour shifts, so a grid relaxation must be extended "
            "with an edge list. That's the conceptual leap from grid to graph.",
            "The viewport is a self-check: every angle comes from the product of the three route costs, so the "
            "words appear only if Levels 3–4 are all right. Players get feedback without seeing the answer, and "
            "because the check is all-or-nothing it can't be inverted to leak individual costs.",
            "The clipping slab makes the camera all-or-nothing: decoy crystals sit on the same sight-lines but just "
            "outside NEAR..FAR, so skipping clipping, swapping the rotation order or using banker's rounding "
            "leaves the screen unreadable. The slab is placed in front of the origin on purpose; points near "
            "the origin are at depth ≈ R from every angle and couldn't be hidden.",
            "A known test view (AHOY at yaw 0) lets players debug the camera before trusting their route costs. At "
            "yaw 0 and pitch 0 every sine is 0, so a camera with a wrong sign, a missing RADIANS or the wrong rotation "
            "order still draws AHOY. The Crystals sheet therefore also lists check values at yaw 30, pitch 40, which "
            "only a fully correct camera reproduces. Without it a player facing noise at a lookout cannot tell a "
            "camera bug from a wrong route cost.",
            "The flood fill in L2Q1 is tested by construction: the generator only accepts islands where at least "
            f"{MIN_CUT_OFF} land squares besides the lookouts are cut off (by cliffs or sea). Before that, most seeds "
            "gave 'all land minus the three lookouts' (503), so a COUNTIF answered it and the answer repeated "
            "across seeds.",
        ],
        "Traps & alternative routes": [
            "Exploration (playtest feedback: 'is finding where to look spoon-fed?'): the route key fixes each "
            "lookout's yaw, but the tilt is smudged out of the Journal. Players tilt the live Viewport through pitch "
            "5–25 and watch for the moment glitter becomes a word, so the reveal is something they discover. The "
            "generator rejects scenes where any other tilt at that yaw shows a legible word.",
            "Tester round (sweep cheat): an automated yaw/pitch sweep scored by lit pixels found all three words "
            "without routing. Fix: two red-herring triples at the angles of the two most common mistakes (cave "
            "arrival at A; step counts instead of costs). Each is fully self-consistent, so a sweeper sees three "
            "candidate triples and must do the routes to choose. Noise now fills the same distance band as the "
            "words (no radius tell), and the tally only reveals (A+2B+3C) MOD 7. Round 2 (gamer): herrings at mistake keys leaked the true "
            "costs and fixed yaw bands told real from fake, so herring keys are now random and every triple shares "
            "the same bearings: a sweep finds four look-alike triples and only the routing picks the real one.",
            "Exploration vs. leaks (panel fix): in v1 each yaw was 10×cost + a published correction, so a yaw sweep "
            "gave back the exact route costs and leaked L3–L4. Now all six angles come from ONE key = costA·costB·costC: "
            "a sweep can only reveal the key MOD 360 and MOD 21, never an individual cost, and a blind search must "
            "cover yaw × pitch (about 7,500 settings per lookout) because a word is only legible within about ±1°.",
            "Excel's ROUND rounds halves away from zero, while Python and some hand methods use banker's rounding. "
            "The generator uses Excel's rule.",
            "The 40-cost passage from B to A and the passages into dead-end caves are decoys.",
            "B1 (grand tour) replaces the v1 'count the passages' bonus, which was guessable (0–5) and not unique "
            "when routes tied.",
        ],
        "Fair difficulty": [
            "The mission lists all four jobs in plain words, and every movement rule, camera formula and constant "
            "is on the Case or Viewport sheet. There are no secret mechanics.",
            "Levels state their scope explicitly ('surface only' in L2, 'everything counts' from L3), because an "
            "ambiguous scope would make the case hard by obscurity rather than skill.",
            "Debugging aids are built in: worked examples, the AHOY test view, camera check values at a second "
            "setting, the surveyor's tally, and the viewport itself as a self-check on route costs.",
            "The tilt search has a stated stopping rule: the right pitch is the only one with five letters in "
            "screen rows 3–9 and every other pixel dark. The generator rejects scenes where another pitch at the "
            "right yaw is that clean, because one degree off the word is still readable but shifted and smeared.",
            "The difficulty comes from execution: modelling two layers and one-way edges in a spreadsheet, and "
            "getting seven chained camera formulas exactly right.",
            "Story continuity (the castle chart from part I, BERTHA-Q's crystal survey, the 'Season 2' vault) "
            "gives players a reason to come back.",
        ],
        "Difficulty curve": "L1–2 under 5 min · L3 needs the 2-layer model · L4 needs edges · L5 needs 3D maths and ends with "
                            "the vault · Bonus: a 6-order tour over 4 shortest-path runs (a real tie-breaker).",
        "Research background": [
            "Shortest paths as min-plus (tropical) matrix relaxation: Bellman-Ford. Each sweep is one tropical matrix product.",
            "Anamorphic and 'shadow art' sculptures: geometry that only reads from one viewpoint (Mitra & Pauly, Shadow Art, 2009).",
            "Pinhole camera model with near/far clipping planes, as in every 3D graphics pipeline.",
        ],
    }
    return case


# ---- workbook ----------------------------------------------------------------------------
ALT_SCALE = dict(start=(1, "A9D08E"), mid=(6, "C9A66B"), end=(12, "FFFFFF"))
MARK = {"start": "00B050", "vantage": "C00000", "mouth": "7030A0", "well": "0070C0"}


def thick(cell, colour):
    s = side(colour, "thick")
    cell.border = Border(left=s, right=s, top=s, bottom=s)


def outline_legend(cv, entries, first_row):
    """Legend rows for the coloured outlines: a swatch cell with the thick border, then its meaning."""
    col_ = cv.left + cv.cols + 1
    for k, (colour, text) in enumerate(entries):
        thick(cv.ws.cell(first_row + k, col_), colour)
        cv.ws.cell(first_row + k, col_ + 1, text).font = Font(size=10)


def paint_surface(ws, d, top=3, left=2):
    cv = GridCanvas(ws, N, N, top=top, left=left, cell_size=3.2, font_size=9)
    for i in range(N):
        for j in range(N):
            cv.cell(i, j).value = d["alt"][i][j]
    cv.conditional_colours({0: "deep"}, hide_values=True)
    cv.colour_scale(ALT_SCALE["start"], ALT_SCALE["end"], ALT_SCALE["mid"])
    for (i, j) in d["mouths"]:
        thick(cv.cell(i, j), MARK["mouth"])
    for (i, j) in d["vantages"]:
        thick(cv.cell(i, j), MARK["vantage"]); cv.cell(i, j).font = Font(bold=True, size=9)
    thick(cv.cell(*d["start"]), MARK["start"])
    thick(cv.cell(*d["well"]), MARK["well"])
    return cv


def paint_caves(ws, d, top=3, left=2):
    cv = GridCanvas(ws, N, N, top=top, left=left, cell_size=3.2, font_size=9)
    for i in range(N):
        for j in range(N):
            cv.cell(i, j).value = d["cave"][i][j]
    cv.conditional_colours({"#": "404040", ".": "F8CBAD"}, hide_values=True)
    for (i, j) in d["mouths"]:
        thick(cv.cell(i, j), MARK["mouth"])
    return cv


def build(seed: int = 21, outdir: str | Path = "out/hollow_mountain"):
    case = make_case(seed)
    d = case.ctx.data
    b = CaseBuilder(case)
    va, vb, vc = d["vantages"]

    ws = b.data_sheet("Surface", gridlines=False, tab_colour="548235")
    ws.cell(1, 2, "Altitude of each square in metres (0 = sea). Outlined squares: see the legend.") \
        .font = Font(bold=True, size=12)
    cv = paint_surface(ws, d)
    cv.name(b.wb, "Alt")
    lg = Legend().add("sea (0)", fill_hex="deep").add("low (1)", fill_hex="A9D08E").add("mid (6)", fill_hex="C9A66B") \
        .add("high (12)", fill_hex="FFFFFF")
    cv.legend(lg)
    ws.cell(9, cv.left + cv.cols + 1, "Outlines").font = Font(bold=True)
    outline_legend(cv, [(MARK["start"], "▶ start"), (MARK["vantage"], "lookout A, B or C (Journal)"),
                        (MARK["mouth"], "cave mouth"), (MARK["well"], "old well")], 10)
    ws.column_dimensions[sheets.col(cv.left + cv.cols + 2)].width = 26

    cs = b.data_sheet("Caves", gridlines=False, tab_colour="7F6000")
    cs.cell(1, 2, "Cave layer under the same squares as the Surface map. Each cell holds '.' (open) or '#' (rock).") \
        .font = Font(bold=True, size=12)
    ccv = paint_caves(cs, d)
    ccv.name(b.wb, "Cave")
    ccv.legend(Legend().add("open cave  '.'", fill_hex="F8CBAD").add("solid rock  '#'", fill_hex="404040"))
    outline_legend(ccv, [(MARK["mouth"], "cave mouth")], 7)

    note = Font(italic=True, size=9, color="595959")
    jn = b.data_sheet("Journal", tab_colour="BF8F00")
    sheets.set_widths(jn, {1: 2, 2: 14, 3: 10, 4: 3, 5: 11, 6: 13, 7: 9, 8: 11, 9: 9, 10: 8, 11: 3,
                           12: 11, 13: 11, 14: 17, 15: 8})
    jn.cell(1, 2, "Journal: places, cave mouths, hidden passages, lookout bearings and the vault key").font = Font(bold=True, size=12)
    jn.cell(2, 2, "Squares are named by the map rulers: column letter, then row number (C7 = column C, row 7), "
                  "the same on the Surface and Caves sheets.").font = note
    top = 5
    for cc, text in ((2, "Places"), (5, "Hidden passages (one-way: From → To only)"), (12, "Lookouts (for the Level 5 camera)")):
        jn.cell(top - 1, cc, text).font = Font(bold=True)
    sheets.write_table(jn, top, 2, ["Place", "Square"],
                       [("Start ▶", lab(*d["start"])), ("Old well", lab(*d["well"])),
                        ("Lookout A", lab(*va)), ("Lookout B", lab(*vb)), ("Lookout C", lab(*vc))], name="Places")
    jn.cell(top + 7, 2, f"Cave mouths (cost {MOUTH_COST})").font = Font(bold=True)
    sheets.write_table(jn, top + 8, 2, ["Cave mouth"], [(lab(*m),) for m in sorted(d["mouths"])], name="Mouths")
    lay = {"S": "Surface", "C": "Cave"}
    sheets.write_table(jn, top, 5, ["Passage", "From layer", "From", "To layer", "To", "Cost"],
                       [(p["id"], lay[p["from"][0]], lab(*p["from"][1:]), lay[p["to"][0]], lab(*p["to"][1:]), p["cost"])
                        for p in d["passages"]], name="Passages")
    sheets.write_table(jn, top, 12, ["Lookout", "Bearing", "Pitch"],
                       [(n, corr, f"smudged ({PITCH_LO}–{PITCH_HI})") for n, corr in zip("ABC", d["corrections"])], name="Lookouts")
    jn.cell(top + 4, 12, "Bearings are in degrees: yaw = MOD(key + Bearing, 360).").font = note
    jn.cell(top + 6, 12, "Vault key (for the last question of Level 5)").font = Font(bold=True)
    jn.cell(top + 7, 12, "-".join(map(str, d["vault_key"]))).font = Font(bold=True, size=12)
    jn.cell(top + 8, 12, "The five column numbers, in the order to take them.").font = note
    jn.cell(top + 10, 12, "Surveyor's tally (self-check for Levels 3–4)").font = Font(bold=True)
    jn.cell(top + 11, 12, f"MOD(A + 2×B + 3×C, 7) = {(d['costs'][0] + 2 * d['costs'][1] + 3 * d['costs'][2]) % 7}") \
        .font = Font(bold=True, size=12)
    jn.cell(top + 12, 12, "A, B, C = the fastest costs from ▶ to lookouts A, B, C.").font = note

    # crystals: data + empty yellow columns for the player's camera + spare grey working columns + check values
    cr = b.data_sheet("Crystals", tab_colour="00B0F0")
    sheets.set_widths(cr, {1: 2, 2: 7, 3: 9, 4: 9, 5: 9, 6: 7, 7: 7, 8: 6, 9: 11, 10: 11, 11: 11, 12: 11, 13: 3,
                           14: 6, 15: 6, 16: 8, 17: 10, 18: 10, 19: 10, 20: 10, 21: 5, 22: 5, 23: 5, 24: 9})
    P = d["voxels"]
    n = len(P)
    cr.cell(1, 2, f"Fill the yellow columns, rows 3–{2 + n} (Level 5 rules)").font = Font(bold=True, size=10)
    cr.cell(1, HELPER_COL, "Spare columns for your working").font = note
    sheets.write_table(cr, 2, 2, ["ID", "X", "Y", "Z", "U", "V", "Vis"],
                       [(k + 1, *map(float, p), None, None, None) for k, p in enumerate(P)], as_excel_table=False)
    for k, h in enumerate(HELPERS):
        c = cr.cell(2, HELPER_COL + k, h)
        c.font, c.fill, c.alignment = Font(bold=True, color="FFFFFF"), fill("7F7F7F"), Alignment(horizontal="center")
    yellow, grey = fill("FFF2CC"), fill("F2F2F2")
    for rr in range(3, 3 + n):
        for cc in (6, 7, 8):
            cr.cell(rr, cc).fill = yellow
        for cc in range(HELPER_COL, HELPER_COL + len(HELPERS)):
            cr.cell(rr, cc).fill = grey
    sheets.input_cells(cr, f"F3:G{2 + n}", "whole", title="Pixel U / V", strict=False,
                       prompt="Whole-number screen column (U) or screen row (V) from the Level 5 camera formulas.")
    sheets.input_cells(cr, f"H3:H{2 + n}", "binary", title="Visible?", strict=False,
                       prompt="The number 1 if the crystal is visible (NEAR ≤ D ≤ FAR and on the screen), else 0. "
                              "Not TRUE/FALSE.")
    for nm, cc in (("VOX_X", 3), ("VOX_Y", 4), ("VOX_Z", 5), ("VOX_U", 6), ("VOX_V", 7), ("VOX_VIS", 8)):
        sheets.add_name(b.wb, nm, cr, f"${sheets.col(cc)}$3:${sheets.col(cc)}${2 + n}")
    cr.freeze_panes = "C3"
    ck = 14                                              # check values, clear of the working columns
    cr.cell(1, ck, "Check your camera: with this yaw and pitch on the Viewport sheet, these crystals must give "
                   "exactly these values.").font = Font(bold=True, size=10)
    check_rows = [(v["yaw"], v["pitch"], row["id"], round(row["X1"], 4), round(row["Z1"], 4), round(row["Y2"], 4),
                   round(row["D"], 4), row["U"], row["V"], row["Vis"], v["visible"])
                  for v in d["checks"] for row in v["rows"]]
    sheets.write_table(cr, 2, ck, ["Yaw", "Pitch", "Crystal", *HELPERS, "U", "V", "Vis", "Visible"], check_rows,
                       as_excel_table=False, number_formats={h: "0.0000" for h in HELPERS})
    cr.cell(4 + len(check_rows), ck, "Visible = the count the Viewport sheet must show at that setting.").font = note
    cr.cell(5 + len(check_rows), ck, f"Yaw 0, pitch 0 also spells the test word {TEST_WORD} on the Viewport; the second "
                                     "setting shows only scattered dots.").font = note

    # viewport: camera cells + formula-driven pixel grid
    vp = b.data_sheet("Viewport", gridlines=False, tab_colour="000000")
    cam = BASE_CAM
    vp.cell(1, 2, "VIEWPORT: the camera's screen. Type the yaw and pitch (degrees) into the two yellow cells.").font = Font(bold=True, size=13)
    status = vp.cell(2, 2, '=IF(COUNT(VOX_U)=0,"The screen stays dark until you fill U, V and Vis on the Crystals sheet.",'
                           'IF(SUMPRODUCT(--ISLOGICAL(VOX_VIS))>0,"Vis must be the number 1 or 0, not TRUE/FALSE: use IF(...,1,0).",'
                           'IF(COUNT(VOX_VIS)<ROWS(VOX_VIS),"Some crystals have no Vis value yet: fill every row.","")))')
    status.font = Font(italic=True, color="C00000")
    consts = [("Yaw", "CAM_YAW", 0, True), ("Pitch", "CAM_PITCH", 0, True), ("R", "CAM_R", cam.R, False),
              ("F", "CAM_F", cam.F, False), ("NEAR", "CAM_NEAR", cam.near, False), ("FAR", "CAM_FAR", cam.far, False),
              ("W", "VP_W", cam.W, False), ("H", "VP_H", cam.H, False), ("CX", "VP_CX", cam.CX, False),
              ("CY", "VP_CY", cam.CY, False)]
    for k, (label_, nm, val, editable) in enumerate(consts):
        rr = 3 + k
        vp.cell(rr, 2, label_).font = Font(bold=True)
        c = vp.cell(rr, 3, val)
        if editable:
            c.fill, c.border = fill("FFF2CC"), Border(left=side("BF8F00"), right=side("BF8F00"), top=side("BF8F00"), bottom=side("BF8F00"))
        sheets.add_name(b.wb, nm, vp, f"$C${rr}")
    sheets.input_cells(vp, "C3", "decimal", title="Yaw (degrees)", lo=-360, hi=360,
                       prompt="Turns the camera left/right, in degrees. For a lookout: MOD(key + Bearing, 360).")
    sheets.input_cells(vp, "C4", "decimal", title="Pitch (degrees)", lo=-90, hi=90,
                       prompt=f"Tilts the camera up/down, in degrees. For a lookout try {PITCH_LO}, {PITCH_LO + 1}, … "
                              f"{PITCH_HI} until the screen is clean.")
    vp.cell(13, 2, "Visible").font = Font(bold=True)
    vp.cell(13, 3, "=SUM(VOX_VIS)")
    sheets.set_widths(vp, {1: 2, 2: 7, 3: 8, 4: 3})
    top, left = 4, 6
    for u in range(1, cam.W + 1):
        h = vp.cell(top - 1, left + u - 1, u); h.font = Font(size=7, color="A6A6A6"); h.alignment = Alignment(horizontal="center")
        vp.column_dimensions[sheets.col(left + u - 1)].width = 2.4
    for v in range(1, cam.H + 1):
        h = vp.cell(top + v - 1, left - 1, v); h.font = Font(size=7, color="A6A6A6")
        vp.row_dimensions[top + v - 1].height = 16
        for u in range(1, cam.W + 1):
            cl = sheets.col(left + u - 1)
            vp.cell(top + v - 1, left + u - 1,
                    f"=IF(COUNTIFS(VOX_U,{cl}${top - 1},VOX_V,${sheets.col(left - 1)}{top + v - 1},VOX_VIS,1)>0,1,0)")
    pix = f"{sheets.col(left)}{top}:{sheets.col(left + cam.W - 1)}{top + cam.H - 1}"
    from openpyxl.formatting.rule import CellIsRule
    vp.conditional_formatting.add(pix, CellIsRule(operator="equal", formula=["1"], fill=fill("39FF78"), font=Font(color="39FF78")))
    vp.conditional_formatting.add(pix, CellIsRule(operator="equal", formula=["0"], fill=fill("101820"), font=Font(color="101820")))
    sheets.add_name(b.wb, "VIEWPORT", vp, f"${sheets.col(left)}${top}:${sheets.col(left + cam.W - 1)}${top + cam.H - 1}")
    c0, c1 = d["checks"]
    lo_row, hi_row = letter_rows()
    for k, text in enumerate([
            "How the screen works: the pixel in column U, row V (grey rulers) turns green when at least one crystal has "
            "that U and V with Vis = 1.  Visible = how many crystals have Vis = 1.",
            f"Test 1: yaw {c0['yaw']}, pitch {c0['pitch']} → the screen reads {TEST_WORD} and Visible = {c0['visible']}.   "
            f"Test 2: yaw {c1['yaw']}, pitch {c1['pitch']} → scattered dots and Visible = {c1['visible']}.   "
            "Check values for single crystals: Crystals sheet, columns N–X.",
            f"A lookout's word: five block letters in screen rows {lo_row}–{hi_row}, every other pixel dark. Stray dots "
            "or letters in other rows mean the pitch is a degree or two off.",
            "Names you can use in formulas (cells C3:C12, top to bottom): CAM_YAW, CAM_PITCH, CAM_R, CAM_F, CAM_NEAR, "
            "CAM_FAR, VP_W, VP_H, VP_CX, VP_CY.",
            "Tip: Developer ▸ Insert ▸ Spin Button linked to C4 steps the pitch one degree per click."]):
        vp.cell(top + cam.H + 1 + k, 2, text).font = Font(size=10, color="404040", italic=(k == 4))

    # ---------------- worked solution ----------------
    @b.solution
    def worked(b: CaseBuilder):
        # 1. camera formulas live in the solution's Crystals sheet (the spare working columns)
        cx1, cz1, cy2, cd = (sheets.col(HELPER_COL + k) for k in range(4))
        for rr in range(3, 3 + n):
            X, Y, Z = f"$C{rr}", f"$D{rr}", f"$E{rr}"
            cr.cell(rr, HELPER_COL, f"={X}*COS(RADIANS(CAM_YAW))-{Z}*SIN(RADIANS(CAM_YAW))")
            cr.cell(rr, HELPER_COL + 1, f"={X}*SIN(RADIANS(CAM_YAW))+{Z}*COS(RADIANS(CAM_YAW))")
            cr.cell(rr, HELPER_COL + 2, f"={Y}*COS(RADIANS(CAM_PITCH))-{cz1}{rr}*SIN(RADIANS(CAM_PITCH))")
            cr.cell(rr, HELPER_COL + 3, f"=CAM_R+{Y}*SIN(RADIANS(CAM_PITCH))+{cz1}{rr}*COS(RADIANS(CAM_PITCH))")
            cr.cell(rr, 6, f"=ROUND(CAM_F*{cx1}{rr}/{cd}{rr},0)+VP_CX")
            cr.cell(rr, 7, f"=VP_CY-ROUND(CAM_F*{cy2}{rr}/{cd}{rr},0)")
            cr.cell(rr, 8, f"=IF(AND({cd}{rr}>=CAM_NEAR,{cd}{rr}<=CAM_FAR,F{rr}>=1,F{rr}<=VP_W,G{rr}>=1,G{rr}<=VP_H),1,0)")
        cr.cell(1, 2).value = "Solution: the camera formulas are filled in (working columns I–L feed U, V, Vis)."
        cr.cell(1, 2).font = Font(bold=True, color="C00000")
        vp["C3"].value, vp["C4"].value = d["cams"][0].yaw, d["cams"][0].pitch
        vp.cell(top + cam.H + 7, 2, "Solution: camera set to lookout A. Try lookout B / C yaw & pitch from the Lookout sheet.") \
            .font = Font(bold=True, color="C00000")

        # 2. routes
        rs = b.solution_sheet("Route", "The fastest routes to lookouts A, B and C, drawn on the surface and cave "
                              "layers with a step-by-step cost table. Use it to check route costs and see where "
                              "mouths and passages are used.", gridlines=False)
        rs.cell(1, 2, "Fastest routes: letters mark the squares each route uses (A red, B blue, C purple; shared squares dark, e.g. 'AC')").font = Font(bold=True, size=12)
        rs.cell(2, 2, "Surface").font = Font(bold=True); rs.cell(2, N + 5, "Caves").font = Font(bold=True)
        s_cv, c_cv = paint_surface(rs, d, top=4, left=2), paint_caves(rs, d, top=4, left=N + 5)
        colours = {"A": "C00000", "B": "0070C0", "C": "7030A0"}
        rows = []
        for name, v, cost in zip("ABC", d["vantages"], d["costs"]):
            _, path = route(d, ("S", *v))
            nb = neighbours_factory(d)
            cum = 0
            for k, (node, labl) in enumerate(path):
                step = 0 if k == 0 else min(c for m, c, l in nb(path[k - 1][0]) if m == node and l == labl)
                cum += step
                rows.append((name, k, "Surface" if node[0] == "S" else "Cave", lab(*node[1:]), labl or "start", step, cum))
                canvas = s_cv if node[0] == "S" else c_cv
                cell = canvas.cell(*node[1:])
                prior = cell.value if isinstance(cell.value, str) and set(cell.value) <= set("ABC") else ""
                if name not in prior:
                    cell.value = prior + name           # shared squares read e.g. "AC"
                cell.font = Font(bold=True, color="FFFFFF", size=8 if len(cell.value) > 1 else 9)
                cell.fill = fill(colours[cell.value[0]] if len(cell.value) == 1 else "404040")
        # CF would hide the letters on painted squares, so the route maps use static fills
        rs.conditional_formatting = ConditionalFormattingList()
        for i in range(N):
            for j in range(N):
                for canvas, grid in ((s_cv, d["alt"]), (c_cv, d["cave"])):
                    cell = canvas.cell(i, j)
                    if not (isinstance(cell.value, str) and cell.value and set(cell.value) <= set("ABC")):
                        if canvas is s_cv:
                            a = grid[i][j]
                            cell.fill = fill("2E75B6") if a == 0 else fill(_scale_hex(a))
                        else:
                            cell.fill = fill("404040" if grid[i][j] == "#" else "F8CBAD")
                            cell.font = Font(color="404040" if grid[i][j] == "#" else "F8CBAD", size=9)
        tl = 2 * N + 8
        sheets.set_widths(rs, {tl: 8, tl + 1: 6, tl + 2: 9, tl + 3: 8, tl + 4: 13, tl + 5: 6, tl + 6: 7})
        sheets.write_table(rs, 4, tl, ["Lookout", "Step", "Layer", "Square", "Move", "Cost", "Total"], rows,
                           name="SolRoutes")

        # 3. lookout gallery
        lk = b.solution_sheet("Lookout", "What the viewport shows from each lookout once the camera is right, "
                              "plus the same lookout-A view without NEAR/FAR clipping, which shows why clipping "
                              "matters. Every view is computed with the exact rules players implement.",
                              gridlines=False)
        lk.cell(1, 2, "Viewport from each lookout (computed with the case's camera rules)").font = Font(bold=True, size=12)
        sheets.set_widths(lk, {1: 2})
        views = [("Test view", BASE_CAM, TEST_WORD, True)] + \
                [(f"Lookout {nm}", cam_, w, True) for nm, cam_, w in zip("ABC", d["cams"], d["words"])] + \
                [("Lookout A, NO clipping", d["cams"][0], "(unreadable)", False)] + \
                [(f"RED HERRING (key {k2}) {nm}", cam_, w, True) for k2, cams2, ws in d["herrings"]
                 for nm, cam_, w in zip("ABC", cams2, ws)]
        row0 = 3
        for title, cam_, word, clip in views:
            lk.cell(row0, 2, f"{title}:  yaw {cam_.yaw:g}°, pitch {cam_.pitch:g}°  →  {word}").font = Font(bold=True)
            img = cam_.render(P, clip=clip)
            g = GridCanvas(lk, cam_.H, cam_.W, top=row0 + 1, left=2, cell_size=1.6, rulers=None, gridlines=False)
            for i in range(cam_.H):
                for j in range(cam_.W):
                    g.paint(i, j, "39FF78" if img[i, j] else "101820")
            row0 += cam_.H + 3

    paths = b.save(Path(outdir) / "hollow_mountain.xlsx")
    return b, paths


def _scale_hex(a: int) -> str:
    """Static version of the altitude colour scale (for the solution route maps)."""
    (x0, c0), (x1, c1), (x2, c2) = ALT_SCALE["start"], ALT_SCALE["mid"], ALT_SCALE["end"]
    def mix(ca, cb, f):
        ca = [int(ca[k:k + 2], 16) for k in (0, 2, 4)]; cb = [int(cb[k:k + 2], 16) for k in (0, 2, 4)]
        return "".join(f"{int(p + (q - p) * f):02X}" for p, q in zip(ca, cb))
    if a <= x1:
        return mix(c0, c1, max(0, (a - x0) / (x1 - x0)))
    return mix(c1, c2, min(1, (a - x1) / (x2 - x1)))


if __name__ == "__main__":
    from excelcase import render, validate
    from excelcase.event import seed_from_argv
    seed = seed_from_argv(sys.argv, 21)
    builder, paths = build(seed)
    d = builder.case.ctx.data
    print(validate.full_check(builder, paths, make_case=make_case, formulas=False))
    out = Path(paths["player"]).parent
    render.render_sheet(paths["player"], out / "surface.png", sheet="Surface", cell_range="A1:AE27", scale=1.5)
    render.render_sheet(paths["player"], out / "caves.png", sheet="Caves", cell_range="A1:Z27", scale=1.5)
    render.render_sheet(paths["solution"], out / "solution_route.png", sheet="Route", scale=1.2)
    render.render_sheet(paths["solution"], out / "solution_lookout.png", sheet="Lookout", scale=1.6)
    render.render_sheet(paths["solution"], out / "solution_design.png", sheet="Design Notes", scale=1.1)
    animate(d["voxels"], replace(d["cams"][0]), list(range(0, 360, 4)), out / "orbit.gif", px=8)
    print({k: v["answer"] for k, v in builder.case.answer_key().items()})
