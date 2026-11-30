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
WORDS = ["PEARL", "CORAL", "GHOST", "TIDES", "RAVEN", "STORM", "BONES", "CROWN", "SKULL", "CHEST",
         "PLANK", "SABER", "FLINT", "REEFS", "SWORD", "GOLDS", "MOONS", "WAVES", "DUNES", "BLADE"]
# words must not occur in the story/rules text (the leak validator checks this)
TEST_WORD = "AHOY"
BASE_CAM = Camera()
PITCH_LO, PITCH_HI = 5, 25          # the real tilt is somewhere in here; players find it by tilting the camera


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
              and (i, j) != near_mouth]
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


def _false_words(P, cams) -> list:
    """The pitch is now FOUND by tilting the camera at the right yaw: no other pitch 5–25 may show a legible word."""
    bad = []
    bitmaps = [text_bitmap(w, BASE_CAM.W, BASE_CAM.H) for w in [*WORDS, TEST_WORD]]
    for cam in cams:
        for p in range(PITCH_LO, PITCH_HI + 1):
            if p == cam.pitch:
                continue
            img = replace(cam, pitch=p).render(np.asarray(P, dtype=float))
            for bm in bitmaps:
                inter, union = int((img & bm).sum()), int((img | bm).sum())
                if union and inter / union > 0.5:
                    bad.append((cam.yaw, p))
    return bad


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
    route_c = route(d, ("S", *vc))[1]

    case = Case(
        title="Shipwreck Cove II: The Hollow Mountain", seed=seed,
        tagline="Climb, delve, slip through hidden passages – then look up.",
        hook="Three lookouts. Three words hidden in a cloud of crystals. You only see them if you stand in "
             "the right place and look exactly the right way.",
        mission=["Read the Hollow Mountain's altitude map and find what you can reach on foot.",
                 "Find the fastest routes to the three lookouts using every way of moving in the rules: walking, "
                 "caves, cave mouths and hidden passages.",
                 "Build the crystal camera: fill in U, V and Vis on the Crystals sheet so the Viewport draws what a "
                 "lookout would see.",
                 "Point the camera from each lookout (its yaw comes from your route cost), read the three words, "
                 "and combine them into the vault code."],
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
            "Squares use the rulers (columns A–X, rows 1–24), not Excel addresses: square C7 is INDEX(Alt, 7, 3). "
            "Places (▶, the well, lookouts A–C) are listed in the Journal.",
        ])
    case.ctx.data.update(d)

    l1 = case.level(1, "Contours", "Read the altitude map on the Surface sheet.", points=60,
                    rules=["The Surface sheet (named range Alt) gives each square's altitude in metres; 0 is sea."],
                    story_beat="The chart from the castle library matches the mountain in front of you, contour for contour.",
                    breadcrumb="The lookouts sit on sheer pillars. Ropes would help. You don't have any.")
    l1.q("L1Q1", "What is the altitude of lookout A?", lambda c: alt[va[0]][va[1]],
         excel_formula=f"INDEX(Alt,{va[0] + 1},{va[1] + 1})", example=f"▶ is at altitude {alt[d['start'][0]][d['start'][1]]}.",
         explanation="Look up lookout A's square in the Journal, then INDEX the Surface grid.")
    l1.q("L1Q2", "How many surface squares are at altitude 7 or more?", lambda c: sum(x >= 7 for row in alt for x in row),
         excel_formula='COUNTIF(Alt,">=7")', explanation="COUNTIF over the altitude grid.")

    l2 = case.level(2, "Climbing", "Surface only for this level: walking with the climb rule, no caves, no passages.\n\n"
                    "Tip: grow it in rounds. Reachable: start with ▶, then each round add every square next to a "
                    "reachable one that you may step onto, until a round adds nothing. Cheapest cost: start at 0 on ▶ "
                    "and blank elsewhere, then each round set cost = MIN(own cost, neighbour's cost + step cost) "
                    "until nothing changes.", points=120,
                    rules=[f"Surface move N/S/E/W: allowed onto altitude ≥ 1 if the altitude changes by at most {MAX_CLIMB}.",
                           "Cost of a move = 1 + 2 × (metres climbed). Going down or staying level costs 1."],
                    story_beat="Climbing is hard work: every metre up costs double. Going down is easy.",
                    breadcrumb="At the bottom of the old well: a draught of cold air from somewhere far below.")
    l2.q("L2Q1", "How many surface squares can you reach from ▶ (including ▶)?", lambda c: len(surf_only),
         explanation=("Flood fill with the climb rule: repeatedly add neighbours whose altitude is ≥ 1 and differs "
                      "by ≤ 2 from a reached square, until nothing changes. Unit costs are fine here; weights "
                      "only matter in L2Q2."),
         example=f"there are {sum(1 for n in surf_only if abs(n[1] - d['start'][0]) + abs(n[2] - d['start'][1]) <= 1)} "
                 f"reachable squares within 1 step of ▶ (including ▶).")
    well = ("S", *d["well"])
    targets = [well] + [("S", *m) for m in sorted(d["mouths"]) if ("S", *m) in surf_only]
    l2.q("L2Q2", f"Add up the cheapest surface-only costs from ▶ to the old well ({lab(*d['well'])}) and to every "
                 "cave mouth you can reach on foot (Journal). Not every mouth can be reached on foot.",
         lambda c: sum(surf_only[t] for t in targets),
         example=f"the cheapest surface-only cost to the old well alone is {surf_only[well]}.",
         misreadings={"step counts instead of costs (plain BFS)": lambda c: sum(
             gen.dijkstra(("S", *d["start"]), neighbours_factory(d, surface_only=True, unit=True))[0][t] for t in targets)},
         explanation=("Weighted shortest path (Dijkstra, or Bellman-Ford sweeps). BFS step counts are wrong "
                      "because climbing costs extra. In Excel: hold a 24×24 cost grid and REDUCE over sweeps, "
                      "each taking MIN(current, shifted neighbour + step cost) in four directions until stable. "
                      "That is min-plus (tropical) matrix relaxation."),
         solution_formula=("REDUCE(init, SEQUENCE(60), LAMBDA(g, k, MIN4(g, RELAX(g,\"N\"), RELAX(g,\"S\"), "
                           "RELAX(g,\"E\"), RELAX(g,\"W\"))))   // RELAX shifts g one square and adds the step cost, "
                           "or 1E9 where the climb is illegal"))

    l3 = case.level(3, "Underground", "Find the fastest route to lookout A, now using caves and secret passages too.",
                    points=180,
                    rules=["Cave move N/S/E/W between two open '.' squares (Caves sheet, named range Cave): cost 1. "
                           "Altitude doesn't matter underground.",
                           f"Cave mouth (Journal): switch between surface and cave on the same square, either way, cost {MOUTH_COST}.",
                           "Hidden passage (Journal): one-way, from its From square/layer to its To square/layer, at its cost.",
                           "Fastest route = smallest total cost using any mix of surface moves, cave moves, mouths and "
                           "passages. You reach a lookout when you stand on its square on the SURFACE."],
                    story_beat="The mountain is hollow. Lookout A's pillar has a shaft running straight down into the caves.",
                    breadcrumb="Scratched on the cave wall: a list of passages that only go one way. Someone mapped these before you.")
    l3.q("L3Q1", "What is the fastest route cost from ▶ to lookout A?", lambda c: d["costs"][0], answer_space=90,
         example=f"the cheapest way to get underground at all costs {first_cave}.",
         explanation=lambda c: (f"Lookout A is a pillar: every neighbour is ≥3 lower, so you can't climb it. The "
                                "only way up is the cave mouth on its own square. Model two 24×24 layers (surface, "
                                f"cave) and relax both, plus mouth links. Fastest = {d['costs'][0]}. Route on the Route sheet."))

    l4 = case.level(4, "Secret ways", "Find the fastest routes to lookouts B and C (everything counts).", points=240,
                    story_beat="Lookouts B and C have no shafts: they can only be reached through the one-way passages.",
                    breadcrumb="Standing on all three lookouts, you notice the crystals in the rock face glinting, "
                               "almost like letters...")
    l4.q("L4Q1", "What is the fastest route cost from ▶ to lookout B?", lambda c: d["costs"][1], answer_space=90,
         explanation=lambda c: (f"B is also a pillar with no mouth. The only way in is a one-way passage from the caves. "
                                f"Passages are arbitrary directed edges, so a grid-shift relaxation needs an extra step "
                                f"per sweep: for each passage, To = MIN(To, From + cost). Fastest = {d['costs'][1]}."),
         example=f"using everything, the old well costs {full[well]} (surface only: {surf_only[well]}).")
    l4.q("L4Q2", "What is the fastest route cost from ▶ to lookout C?", lambda c: d["costs"][2], answer_space=90,
         explanation=lambda c: (f"C can only be reached by a passage that starts on lookout A, so this route chains "
                                f"L3's route and that passage. Fastest = {d['costs'][2]}."))

    l5 = case.level(5, "The lookouts", story_beat="Legend says the crystals were placed so that each word appears from "
                    "one exact spot and one exact angle. Look from anywhere else and you see glitter.",
                    rules=["Lookout key = (fastest cost to A) × (fastest cost to B) × (fastest cost to C). The Journal's "
                           "surveyor's tally ((A + 2·B + 3·C) MOD 7) is a quick check on your three costs.",
                           "Each lookout's yaw = MOD(key + its bearing, 360); bearings are in the Journal. The tilt "
                           f"(pitch) was never written down: each word hides between {PITCH_LO}° and {PITCH_HI}° (whole degrees).",
                           "Camera: X1 = X·cos(yaw) − Z·sin(yaw);  Z1 = X·sin(yaw) + Z·cos(yaw);  Y2 = Y·cos(pitch) − "
                           "Z1·sin(pitch);  D = R + Y·sin(pitch) + Z1·cos(pitch). Angles are in degrees.",
                           "Pixel: U = ROUND(F·X1/D, 0) + CX;  V = CY − ROUND(F·Y2/D, 0). A crystal is visible only if "
                           "NEAR ≤ D ≤ FAR and 1 ≤ U ≤ W, 1 ≤ V ≤ H. Constants are on the Viewport sheet.",
                           "Fill the yellow U, V and Vis (1/0) columns on the Crystals sheet; the Viewport lights up by "
                           "itself. Set the yaw, then tilt until glitter snaps into a word."],
                    description="Build the camera on the Crystals sheet. For each lookout, set the yaw from the key rule, "
                    f"then tilt the camera (pitch {PITCH_LO}–{PITCH_HI}) until a 5-letter word snaps into focus. Then open "
                    "the vault.", points=400)
    for k, name in enumerate("ABC"):
        l5.q(f"L5Q{k + 1}", f"Which word do you see from lookout {name}?", (lambda kk: lambda c: d["words"][kk])(k),
             answer_type="text",
             example="with yaw 0 and pitch 0 the viewport must read AHOY; use it to test your camera." if k == 0 else None,
             points=100,
             misreadings={f"red-herring triple (key {k2})": (lambda ws, kk: lambda c: ws[kk])(ws, k)
                          for k2, _, ws in d["herrings"]},
             explanation=(lambda kk, nm: lambda c: (
                 f"Key = {d['costs'][0]}×{d['costs'][1]}×{d['costs'][2]} = {d['key']}. Yaw = MOD({d['key']} + "
                 f"{d['corrections'][kk]}, 360) = {d['cams'][kk].yaw:g}°. Tilting through pitch {PITCH_LO}–{PITCH_HI} at that "
                 f"yaw, the word appears only at pitch {d['cams'][kk].pitch:g}°. Without the NEAR/FAR test, decoy crystals on the same sight-lines flood "
                 f"the screen. If any route cost is wrong, every lookout faces noise, or worse, one of the red-herring "
                 f"word triples. See the Lookout sheet."))(k, name))

    l5.q("L5Q4", "Write the three words as rows (A, B, C) of a 3×5 block of letters. Read the block column by column "
                 "(each column top to bottom), taking the columns in the order of the Journal's vault key. What is "
                 "the 15-letter code?",
         lambda c: vault_code(d["words"], d["vault_key"]), answer_type="text", points=100,
         example="with words ABCDE / FGHIJ / KLMNO and key 3-1-2-4-5 the code starts CHMAFK… (key digit k = take column k next)",
         explanation=lambda c: (f"Block rows: {' / '.join(d['words'])}. Key {'-'.join(map(str, d['vault_key']))}. "
                                f"Code = {vault_code(d['words'], d['vault_key'])}. In Excel: TEXTJOIN of "
                                "INDEX(block, {1;2;3}, key) column by column, i.e. TOCOL(CHOOSECOLS(block, key), , TRUE)."),
         solution_formula='CONCAT(TOCOL(CHOOSECOLS(MID(words,SEQUENCE(1,5),1),key),,TRUE))')

    b = case.level(99, "Grand tour", "Plan a tour of all three lookouts (a real tie-breaker).", bonus=True, points=60)
    tour, order = grand_tour(d)
    b.q("B1", "Starting from ▶, what is the cheapest total cost of visiting all three lookouts, in any order? "
              "(The tour ends at the last lookout; passages and caves allowed.)", lambda c: tour,
        explanation=lambda c: (f"Run the shortest-path engine from ▶ and from each lookout (4 runs), then try all 6 "
                               f"orders. Best order {'→'.join(order)} costs {tour}. Note that passages are one-way, "
                               f"so A→B and B→A differ."),
        misreadings={"visit in order A, B, C": lambda c: grand_tour(d, fixed=("A", "B", "C"))[0],
                     "sum of the three separate fastest costs": lambda c: sum(d["costs"])})

    case.cast = [("🧭", "You", "back from Shipwreck Cove with the castle's second chart"),
                 ("🔭", "The three lookouts", "pillars too steep to climb"),
                 ("💎", "The crystals", "glitter, unless you look from exactly the right spot")]
    case.glossary = {"Altitude": "the number in each Surface square (0 = sea).",
                     "Cave mouth": "a square where you can switch between the surface and the cave layer below.",
                     "One-way passage": "a tunnel you can only travel in its listed direction.",
                     "Yaw / pitch": "turning the camera left-right / tilting it up-down, in degrees.",
                     "Clipping (NEAR..FAR)": "the camera only sees crystals at a depth between NEAR and FAR."}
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
            "A known test view (AHOY at yaw 0) lets players debug the camera before trusting their route costs.",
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
            "Debugging aids are built in: worked examples, the AHOY test view, and the viewport itself as a "
            "self-check on route costs.",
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
    ws.cell(1, 2, "Altitude map (0 = sea).  Borders: ▶ green · lookouts red · cave mouths purple · well blue") \
        .font = Font(bold=True, size=12)
    cv = paint_surface(ws, d)
    cv.name(b.wb, "Alt")
    lg = Legend().add("sea (0)", fill_hex="deep").add("low (1)", fill_hex="A9D08E").add("mid (6)", fill_hex="C9A66B") \
        .add("high (12)", fill_hex="FFFFFF")
    cv.legend(lg)

    cs = b.data_sheet("Caves", gridlines=False, tab_colour="7F6000")
    cs.cell(1, 2, "Cave layer under the same squares ('.' open, '#' rock). Purple = cave mouth.").font = Font(bold=True, size=12)
    paint_caves(cs, d).name(b.wb, "Cave")

    jn = b.data_sheet("Journal", tab_colour="BF8F00")
    sheets.set_widths(jn, {1: 2, 2: 12, 3: 10, 4: 3, 5: 8, 6: 11, 7: 9, 8: 11, 9: 9, 10: 7, 11: 3,
                           12: 10, 13: 10, 14: 8, 15: 14})
    sheets.write_table(jn, 2, 2, ["Place", "Square"],
                       [("Start ▶", lab(*d["start"])), ("Old well", lab(*d["well"])),
                        ("Lookout A", lab(*va)), ("Lookout B", lab(*vb)), ("Lookout C", lab(*vc))], name="Places")
    sheets.write_table(jn, 10, 2, ["Cave mouth"], [(lab(*m),) for m in sorted(d["mouths"])], name="Mouths")
    lay = {"S": "Surface", "C": "Cave"}
    sheets.write_table(jn, 2, 5, ["Passage", "From layer", "From", "To layer", "To", "Cost"],
                       [(p["id"], lay[p["from"][0]], lab(*p["from"][1:]), lay[p["to"][0]], lab(*p["to"][1:]), p["cost"])
                        for p in d["passages"]], name="Passages")
    sheets.write_table(jn, 2, 12, ["Lookout", "Bearing", "Tilt"],
                       [(n, corr, "smudged") for n, corr in zip("ABC", d["corrections"])], name="Lookouts")
    jn.cell(10, 12, "Surveyor's tally (checkpoint)").font = Font(bold=True)
    jn.cell(11, 12, "(A + 2×B + 3×C) MOD 7:")
    jn.cell(11, 15, (d["costs"][0] + 2 * d["costs"][1] + 3 * d["costs"][2]) % 7)
    jn.cell(8, 12, "Vault key").font = Font(bold=True)
    jn.cell(8, 13, "-".join(map(str, d["vault_key"])))

    # crystals: data + empty yellow columns for the player's camera
    cr = b.data_sheet("Crystals", tab_colour="00B0F0")
    sheets.set_widths(cr, {1: 2, 2: 7, 3: 9, 4: 9, 5: 9, 6: 7, 7: 7, 8: 6})
    P = d["voxels"]
    n = len(P)
    sheets.write_table(cr, 2, 2, ["ID", "X", "Y", "Z", "U", "V", "Vis"],
                       [(k + 1, *map(float, p), None, None, None) for k, p in enumerate(P)], as_excel_table=False)
    for rr in range(3, 3 + n):
        for cc in (6, 7, 8):
            cr.cell(rr, cc).fill = fill("FFF2CC")
    sheets.input_cells(cr, f"F3:G{2 + n}", "whole", title="Pixel U / V", strict=False,
                       prompt="Whole-number pixel column (U) or row (V) from the camera formulas.")
    sheets.input_cells(cr, f"H3:H{2 + n}", "binary", title="Visible?", strict=False,
                       prompt="1 if the crystal is visible on screen (NEAR ≤ D ≤ FAR and on the screen), else 0.")
    for nm, cc in (("VOX_X", 3), ("VOX_Y", 4), ("VOX_Z", 5), ("VOX_U", 6), ("VOX_V", 7), ("VOX_VIS", 8)):
        sheets.add_name(b.wb, nm, cr, f"${sheets.col(cc)}$3:${sheets.col(cc)}${2 + n}")
    cr.freeze_panes = "C3"
    u_, v_, d_, vis_ = BASE_CAM.project(np.array(P[:1], dtype=float))
    cr.cell(2, 10, "Check your camera (yaw 0, pitch 0):").font = Font(bold=True)
    cr.cell(3, 10, f"crystal 1 → D = {float(d_[0]):.4f}, U = {int(u_[0])}, V = {int(v_[0])}, Vis = {int(vis_[0])}")
    cr.cell(4, 10, "The Viewport counts how many crystals your Vis column shows.").font = Font(italic=True, color="7F7F7F")

    # viewport: camera cells + formula-driven pixel grid
    vp = b.data_sheet("Viewport", gridlines=False, tab_colour="000000")
    cam = BASE_CAM
    vp.cell(1, 2, "VIEWPORT – change Yaw (and Pitch) to walk the camera around the crystals").font = Font(bold=True, size=13)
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
                       prompt="Turn the camera left/right, in degrees: MOD(key + bearing, 360) for a lookout.")
    sheets.input_cells(vp, "C4", "decimal", title="Pitch (degrees)", lo=-90, hi=90,
                       prompt="Tilt the camera up/down, in degrees. The words hide between 5 and 25.")
    vp.cell(13, 2, "Visible").font = Font(bold=True)
    vp.cell(13, 3, "=SUM(VOX_VIS)")
    vp.cell(14, 2, "Tip: in Excel, Developer ▸ Insert ▸ Scroll Bar linked to C3 lets you orbit smoothly.") \
        .font = Font(italic=True, size=9, color="7F7F7F")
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

    # ---------------- worked solution ----------------
    @b.solution
    def worked(b: CaseBuilder):
        # 1. camera formulas live in the solution's Crystals sheet
        heads = ["X1", "Z1", "Y2", "D"]
        for k, h in enumerate(heads):
            c = cr.cell(2, 10 + k, h); c.font = Font(bold=True, color="FFFFFF"); c.fill = fill("C00000")
        for rr in range(3, 3 + n):
            X, Y, Z = f"$C{rr}", f"$D{rr}", f"$E{rr}"
            cr.cell(rr, 10, f"={X}*COS(RADIANS(CAM_YAW))-{Z}*SIN(RADIANS(CAM_YAW))")
            cr.cell(rr, 11, f"={X}*SIN(RADIANS(CAM_YAW))+{Z}*COS(RADIANS(CAM_YAW))")
            cr.cell(rr, 12, f"={Y}*COS(RADIANS(CAM_PITCH))-K{rr}*SIN(RADIANS(CAM_PITCH))")
            cr.cell(rr, 13, f"=CAM_R+{Y}*SIN(RADIANS(CAM_PITCH))+K{rr}*COS(RADIANS(CAM_PITCH))")
            cr.cell(rr, 6, f"=ROUND(CAM_F*J{rr}/M{rr},0)+VP_CX")
            cr.cell(rr, 7, f"=VP_CY-ROUND(CAM_F*L{rr}/M{rr},0)")
            cr.cell(rr, 8, f"=IF(AND(M{rr}>=CAM_NEAR,M{rr}<=CAM_FAR,F{rr}>=1,F{rr}<=VP_W,G{rr}>=1,G{rr}<=VP_H),1,0)")
        cr.cell(1, 10, "Solution: camera helper columns (red) feed U, V, Vis").font = Font(bold=True, color="C00000")
        vp["C3"].value, vp["C4"].value = d["cams"][0].yaw, d["cams"][0].pitch
        vp.cell(16, 2, "Solution: camera set to lookout A. Try lookout B / C yaw & pitch from the Lookout sheet.") \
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
