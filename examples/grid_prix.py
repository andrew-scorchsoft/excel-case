"""Example 6 - "Grid Prix": a kart-racing championship (genre-inspired, all-original characters).

Three visual tracks with different surfaces, eight racers with stats and abilities, and short,
stated, deterministic rules. Players must predict every race's finishing order and the
championship. Easy to understand, hard to do: racers interact through slipstreaming, so the
race can't be solved one racer at a time - you have to simulate the whole field tick by tick.

    python examples/grid_prix.py [seed]
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Font

from excelcase import Case, CaseBuilder, GridCanvas, Legend, generators as gen, sheets
from excelcase.racing import POINTS, Racer, Shortcut, Track, championship, legal_builds, race, stats_from_build
from excelcase.styles import fill

LAPS = 3
# Racer identities are fixed; their STATS come from a seeded kart build (Engine, Tyres, Body; sum 10, each 1–8)
# through the stated formulas in excelcase.racing.stats_from_build.
SPECS = [("T", "Tank", "🐢", "BigWheels"), ("B", "Blaze", "🦊", ""), ("P", "Pip", "🐧", "Skater"),
         ("Z", "Zip", "🐇", ""), ("I", "Inka", "🐙", "Slipstreamer"), ("R", "Rex", "🦖", "Rocket"),
         ("K", "Kip", "🦘", "Hopper"), ("M", "Moss", "🐻", "")]
LEGAL = legal_builds()
COMMISSIONED = "Z"                    # Part B: the commissioner may rebuild this racer
RACERS: list[Racer] = []
BY: dict[str, Racer] = {}


# Identity templates (each racer's 'style'); the generator nudges them a little per seed so every season differs
TEMPLATES = [(3, 4, 3), (6, 1, 3), (5, 2, 3), (8, 1, 1), (5, 4, 1), (6, 3, 1), (5, 2, 3), (6, 3, 1)]


def tweak(build, r, moves=2):
    """Move up to `moves` single build points between attributes (staying legal)."""
    b = list(build)
    for _ in range(moves):
        if r.random() < 0.5:
            i, j = r.sample(range(3), 2)
            if b[i] > 1 and b[j] < 8:
                b[i] -= 1; b[j] += 1
    return tuple(b)


def set_roster(builds):
    """(Re)build the global roster from builds. Every helper reads RACERS/BY at call time."""
    global RACERS, BY
    RACERS = [Racer.from_build(ini, name, icon, b, ab) for (ini, name, icon, ab), b in zip(SPECS, builds)]
    BY = {r.initial: r for r in RACERS}
    return RACERS


set_roster(TEMPLATES)
BIG_WHEELS = lambda r: r.ability == "BigWheels"
# Later tracks have more routes: Dune 1 shortcut, Glacier 2, Volcano 3 + the lava jump.
TRACKS = [
    Track("Dune Loop", (14, 26),
          [(2, 4), (2, 21), (11, 21), (11, 15), (6, 15), (6, 10), (11, 10), (11, 4)],
          shortcuts=[Shortcut("A", "Dune Cut", [(11, 15), (11, 10)], "Big Wheels only (deep sand)", BIG_WHEELS, surface="s")],
          patches=[(2, 9, 2, 12, "s"), (5, 21, 7, 21, "s"), (8, 4, 9, 4, "s")], theme="desert"),
    Track("Glacier Ring", (15, 26),
          [(2, 3), (2, 10), (6, 10), (6, 15), (2, 15), (2, 22), (12, 22), (12, 17), (9, 17), (9, 8), (12, 8), (12, 3)],
          shortcuts=[Shortcut("A", "Ice Bridge", [(2, 10), (2, 15)], "Skaters only (sheer ice)",
                              lambda r: r.ability == "Skater", surface="i"),
                     Shortcut("B", "Snow Tunnel", [(12, 17), (12, 8)], "grip 3 or more (tight walls)", lambda r: r.grip >= 3)],
          patches=[(6, 11, 6, 14, "i"), (2, 22, 8, 22, "i"), (9, 10, 9, 14, "i"), (12, 20, 12, 20, "b"), (7, 3, 7, 3, "b")],
          theme="glacier"),
    Track("Volcano Leap", (15, 26),
          [(3, 2), (3, 8), (6, 8), (6, 12), (3, 12), (3, 24), (6, 24), (6, 20), (10, 20), (10, 24), (13, 24), (13, 17),
           (9, 17), (9, 11), (13, 11), (13, 2)],
          shortcuts=[Shortcut("A", "Cinder Path", [(3, 8), (3, 12)], "Big Wheels only (loose cinders)", BIG_WHEELS, surface="s"),
                     Shortcut("B", "Boost Alley", [(3, 15), (1, 15), (1, 22), (3, 22)], "Rockets only (longer, but boosted)",
                              lambda r: r.ability == "Rocket"),
                     Shortcut("C", "Magma Tunnel", [(6, 24), (10, 24)], "top speed 5 or less (low roof)", lambda r: r.top <= 5)],
          patches=[(1, 17, 1, 17, "b"), (1, 20, 1, 20, "b"), (3, 4, 3, 4, "b"), (13, 5, 13, 8, "s")],
          ramp=(11, 17), landing=(11, 11), theme="volcano"),
]
TILE = {"r": "A6A6A6", "S": "FFFFFF", "s": "F4D58D", "i": "7FB2E0", "b": "FFC000", "j": "C55A11", "L": "C55A11"}
THEMES = {   # background shades, scenery, water/lava colour
    "desert": dict(ground=("E9CF95", "E2C483"), decor=["🌵", "🌴", "🪨", "🐪", "🌵"], pool=("5B9BD5", "4A8AC4"), pool_icon="🌴"),
    "glacier": dict(ground=("F7FAFD", "E9F1F9"), decor=["🌲", "❄", "⛄", "🏔", "🌲"], pool=("1F4E79", "2E5E8C"), pool_icon="🐧"),
    "volcano": dict(ground=("4E3F3A", "443632"), decor=["🪨", "🔥", "🌋", "🪨", "💨"], pool=("E2470F", "C00000"), pool_icon="🔥"),
}
POOLS = {"Dune Loop": (7, 11, 10, 14), "Glacier Ring": (3, 11, 5, 14), "Volcano Leap": (10, 12, 12, 16)}
MISTAKES = {   # per track: the mistakes that matter there (the wrong-answer map requires each to change the result)
    "Dune Loop": {"no slipstream": dict(slipstream=False), "racers move one at a time": dict(synchronous=False),
                  "shortcuts ignored": dict(shortcuts=False)},
    "Glacier Ring": {"no slipstream": dict(slipstream=False), "racers move one at a time": dict(synchronous=False),
                     "ice treated like road": dict(ice_rule=False), "shortcuts ignored": dict(shortcuts=False),
                     "corners taken from the main loop even on a shortcut": dict(corners_mine=False)},
    "Volcano Leap": {"no slipstream": dict(slipstream=False), "racers move one at a time": dict(synchronous=False),
                     "Kip never jumps": dict(jumps=False), "Rocket ability ignored": dict(rocket=False),
                     "shortcuts ignored": dict(shortcuts=False)},
}


def run_all(grids, racers=None, **kw):
    return [race(t, racers or RACERS, g, LAPS, **kw) for t, g in zip(TRACKS, grids)]


def generate(seed: int) -> dict:
    """Pick start grids so the season is interesting and every rule is actually tested."""
    for attempt in range(4000):
        r = gen.rng(seed * 10_000 + attempt)
        set_roster([tweak(t, r) for t in TEMPLATES])
        grids = [r.sample([x.initial for x in RACERS], len(RACERS)) for _ in TRACKS]
        res = run_all(grids)
        winners = {x.order[0] for x in res}
        champ = championship(res)
        if len(winners) < 3 or champ[0][1] - champ[1][1] > 3:
            continue
        # the championship tie-break must actually decide something
        slot3 = {ini: k for k, ini in enumerate(grids[2])}
        alt = [ini for ini, p in sorted(champ, key=lambda ip: (-ip[1], slot3[ip[0]]))]
        if alt == [ini for ini, _ in champ]:
            continue
        ok = True
        for t, g, rr in zip(TRACKS, grids, res):
            orders = {"".join(rr.order)}
            for kw in MISTAKES[t.name].values():
                o = "".join(race(t, RACERS, g, LAPS, **kw).order)
                if o in orders:
                    ok = False; break
                orders.add(o)
            if not ok:
                break
        if ok:
            # Part B must be interesting: re-tuning really can balance the season, the best build isn't the
            # current one, and forgetting to recompute routes after a re-tune changes the result
            table = commissioner_table(grids)
            current = BY[COMMISSIONED].build
            if min(table.values()) >= table[current] or len(set(table.values())) < 4:
                continue
            if sum(commissioner_table(grids, recompute_routes=False).values()) == sum(table.values()):
                continue
            # `racers` is this season's roster. Everything in make_case()/build() reads it from here, never from
            # the RACERS/BY globals: those are overwritten by the next generate() call (the validator's determinism
            # check builds other seeds), and solvers are evaluated lazily, long after that has happened.
            return dict(grids=grids, results=res, champ=champ, table=table, racers=list(RACERS),
                        builds={x.initial: x.build for x in RACERS})
    raise RuntimeError("no interesting season for this seed")


def season_with(build, grids, recompute_routes=True, racers=None):
    """Championship if the commissioned racer had this build (everyone else unchanged)."""
    base = list(racers or RACERS)
    old = next(x for x in base if x.initial == COMMISSIONED)
    field = [Racer.from_build(x.initial, x.name, x.icon, build, x.ability) if x.initial == COMMISSIONED else x
             for x in base]
    route_as = None if recompute_routes else {COMMISSIONED: old}
    res = [race(t, field, g, LAPS, route_as=route_as) for t, g in zip(TRACKS, grids)]
    return championship(res)


def spread(champ):
    return champ[0][1] - champ[-1][1]


def commissioner_table(grids, racers=None, **kw):
    """{build: spread} for all legal builds of the commissioned racer (dedupes identical stat lines)."""
    cache, out = {}, {}
    for b in LEGAL:
        st = stats_from_build(*b)
        if st not in cache:
            cache[st] = spread(season_with(b, grids, racers=racers, **kw))
        out[b] = cache[st]
    return out


def best_build(table):
    code = lambda b: b[0] * 100 + b[1] * 10 + b[2]
    b = min(table, key=lambda bb: (table[bb], code(bb)))
    return b, table[b], 1000 * table[b] + code(b)


def time_trial(track, racers=None):
    return {x.initial: race(track, [x], [x.initial], LAPS).finish_tick[x.initial] for x in (racers or RACERS)}


def jump_ticks(res, ini):
    """Ticks on which this racer's d moved by something other than their speed, i.e. lava jumps: [(tick, d before, d after)]."""
    out, prev = [], None
    for t, snap in enumerate(res.history, start=1):
        dist, speed = snap[ini]
        if prev is not None and dist - prev != speed and dist != prev:
            out.append((t, prev, dist))
        prev = dist
    return out


def lead_log(res):
    """Σ tick × racer number (1–8 in roster order) for every tick on which the lead changes hands."""
    num = {x.initial: k + 1 for k, x in enumerate(RACERS)}
    leader, total, grid = None, 0, list(res.history[0].keys())
    for t, snap in enumerate(res.history, start=1):
        best = max(snap.values(), key=lambda dv: dv[0])[0]
        tops = [ini for ini in grid if snap[ini][0] == best]
        new = leader if leader in tops else tops[0]
        if leader is not None and new != leader:
            total += t * num[new]
        leader = new
    return total


def make_case(seed: int = 5) -> Case:
    d = generate(seed)
    grids, res, champ = d["grids"], d["results"], d["champ"]
    # This season's roster, captured once. Solvers, examples and misreadings below run lazily (some of them after
    # the validator has generated other seeds), so they must never read the RACERS / BY module globals.
    racers = list(d["racers"])
    by = {x.initial: x for x in racers}
    dune, glacier, volcano = TRACKS
    ramp_cell, land_cell = volcano.main.index(volcano.ramp), volcano.main.index(volcano.landing)
    # Format example for finishing orders: the Racers-sheet order (reversed if that happens to be a real answer),
    # so the example can never look like, or give away, one of this season's results.
    real = {"".join(rr.order) for rr in res} | {"".join(ini for ini, _ in champ)}
    eg = [x for x in racers] if "".join(x.initial for x in racers) not in real else racers[::-1]
    roster_order = "".join(x.initial for x in eg)
    grid_txt = lambda k: "-".join(grids[k])
    case = Case(
        title="Grid Prix", seed=seed, time_limit_minutes=75,
        tagline="Three tracks. Eight racers. One championship. Predict it before the lights go green.",
        objective="Simulate a three-race kart championship tick by tick: predict the exact finishing order of every "
                  "race, the final standings, and the kart re-tune that makes the season closest.",
        hook="The bookies have closed. The only way to know who wins the Grid Prix is to run the whole "
             "championship in your head (or in your spreadsheet) tick by tick.",
        story=("Welcome to the Grid Prix, the most chaotic kart championship in the valley. Eight racers, each with "
               "their own strengths and one special trick, race three laps on each of three very different tracks: the "
               "sandy Dune Loop, the slippery Glacier Ring and the Volcano Leap, where one racer can jump the lava.\n\n"
               "You're the championship's official predictor. Before every race the organisers give you the track, the "
               "racers' karts and the starting grid (the line-up at the start). Your job is to say exactly how each race "
               "finishes, and who lifts the trophy. The Tracks sheet shows every track cell by cell, with signposts at "
               "the shortcuts. The Track data sheet lists every cell (number, row, column, surface), the Shortcuts "
               "sheet says who takes each shortcut, the Racers sheet has everyone's kart build and trick, and the "
               "Grids sheet has the starting line-ups."),
        mission=["Work out every racer's stats from their kart build, then read the tracks: the corners, the special "
                 "surfaces and each racer's route (who takes which shortcut).",
                 "Time each racer alone (a time trial) to learn how fast they are on each track.",
                 "Predict the full finishing order of all three races, with every racer on track together.",
                 "Add up the championship points and predict the final standings.",
                 "PART B, the Commissioner's Cup: re-tune one racer's kart to make the season as balanced as possible."],
        rules=[
            "Sheets: Tracks = each track drawn cell by cell. Track data = the same cells as a table (cell number, map "
            "row, map column, surface) for your formulas. Shortcuts = who takes each shortcut. Racers = each racer's "
            "number (#), initial, kart build and special trick. Grids = the starting line-up of each race.",
            f"Every time trial and race is {LAPS} laps. A lap is one full trip round a racer's own route, from cell 0 "
            "back to cell 0.",
        ],
        epilogue=("As the champion lifts the trophy, a hooded figure on a tortoise-drawn cart hands you an envelope: "
                  "'Next season: reverse grids, rain, and a racer who can drive backwards.'"))
    case.ctx.data.update(d)
    order_fmt = "8 initials, winner first"

    l1 = case.level(1, "Track walk", "Work out each racer's stats from their kart build, find the corners of the "
                    "tracks, and work out every racer's route.", points=80,
                    rules=["Kart builds (Racers sheet): 10 build points split between Engine, Tyres and Body. Top speed "
                           "= 2 + INT(2 × Engine / 3); acceleration = 1 + INT(Body / 4); grip = 1 + INT(Tyres / 2). "
                           "INT rounds down.",
                           "Main loop: cells 0, 1, 2, … in driving order. Cell 0 is the start/finish line; the last "
                           "cell leads back to it.",
                           "Shortcuts (Shortcuts sheet): a racer who fits a shortcut's 'Who takes it' sign ALWAYS takes "
                           "it: main loop up to and including the 'Leaves at' cell, then the shortcut's own cells (A1, "
                           "A2, …), then on from the 'Rejoins at' cell. Nobody else may use it. So each racer has one "
                           "fixed route per track; lap length L = the number of cells on it.",
                           "A corner is a cell where YOUR route turns (the step in and the step out point in different "
                           "directions). A fork where you turn onto or off a shortcut is a corner for you; a main-loop "
                           "turn that your route goes straight through, or skips, is not."],
                    story_beat="Every good predictor walks the tracks first. Where are the corners? Where is the sand? "
                               "And who is allowed through which shortcut?",
                    breadcrumb="Corners cap speed by grip, sand caps everyone. Time to see what that means for each racer.")
    cs = lambda t: sum(t.main_corners())
    l1.q("L1Q1", "Dune Loop: add up the cell numbers of all the corners on the MAIN loop (ignore the shortcut).",
         lambda c: cs(dune),
         example=f"Volcano Leap's main-loop corners are cells {', '.join(map(str, volcano.main_corners()))}, adding up "
                 f"to {cs(volcano)}." + (" (Cell 0 counts: the loop turns there.)" if 0 in volcano.main_corners() else ""),
         explanation="Walk the main loop in cell order. A corner is a cell where the step in and the step out point "
                     "different ways: with Row/Col from Track data, corner ⇔ (Δrow, Δcol) in ≠ (Δrow, Δcol) out.",
         misreadings={"counting from cell 1": lambda c: cs(dune) + len(dune.main_corners())})
    code_of = lambda x: x.top * 100 + x.acc * 10 + x.grip
    statcode = sum((k + 1) * code_of(x) for k, x in enumerate(racers))
    r0 = racers[0]
    l1.q("L1Q2", "Stats checksum: for each racer work out top speed × 100 + acceleration × 10 + grip from their build, "
                 "multiply it by their racer number (# column, Racers sheet) and add up all eight.", lambda c: statcode,
         example=f"{r0.name} is racer #1. Build {'-'.join(map(str, r0.build))} (Engine-Tyres-Body) gives top speed "
                 f"{r0.top}, acceleration {r0.acc}, grip {r0.grip}, so {r0.name} adds 1 × {code_of(r0)}.",
         explanation="Apply the three build formulas row by row (INT rounds down).",
         misreadings={"ROUND instead of INT": lambda c: sum((k + 1) * ((2 + round(2 * x.build[0] / 3)) * 100 +
                      (1 + round(x.build[2] / 4)) * 10 + (1 + round(x.build[1] / 2))) for k, x in enumerate(racers))})
    lap_sum = lambda t: sum((k + 1) * len(t.route(x)) for k, x in enumerate(racers))
    dsc = dune.shortcuts[0]
    dune_taker = next(x for x in racers if dsc.rule(x))
    dune_other = next(x for x in racers if not dsc.rule(x))
    l1.q("L1Q3", "Glacier Ring: work out each racer's lap length (the number of cells on their own route), multiply it "
                 "by their racer number (#) and add up all eight.", lambda c: lap_sum(glacier),
         example=f"on the Dune Loop, {dune_taker.name} takes the {dsc.name}: {dune.n} main-loop cells − the "
                 f"{dsc.exit - dsc.entry - 1} skipped (cells {dsc.entry + 1} to {dsc.exit - 1}) + {len(dsc.cells)} "
                 f"shortcut cells = a lap of {len(dune.route(dune_taker))}. {dune_other.name} stays on the main loop: "
                 f"{len(dune.route(dune_other))}.",
         explanation=lambda c: "Glacier laps: " + ", ".join(f"{x.name} {len(glacier.route(x))}" for x in racers) + ".",
         misreadings={"shortcuts ignored": lambda c: sum((k + 1) * glacier.n for k in range(8)),
                      "everyone who qualifies for ANY shortcut takes all of them": lambda c: sum(
                          (k + 1) * (glacier.n - sum(sc.exit - sc.entry - 1 - len(sc.cells) for sc in glacier.shortcuts)
                                     if any(sc.rule(x) for sc in glacier.shortcuts) else glacier.n)
                          for k, x in enumerate(racers))})

    l2 = case.level(2, "Time trials", f"Simulate each racer driving {LAPS} laps alone (nobody else on the track), "
                    "starting on cell 0 with d = 0 and v = 0, and find the tick on which they finish.", points=110,
                    rules=["Time moves in ticks: tick 1, tick 2, … Each racer has a distance d (cells driven along "
                           "their own route) and a speed v (cells per tick). They are on step MOD(d, L) of their "
                           "route, where step 0 is cell 0.",
                           "Each tick, get the new speed from the cell the racer is on BEFORE moving. Use the first "
                           "line that applies: (1) BOOST pad: new speed = top speed + 2. (2) ICE: new speed = old "
                           "speed, even on an icy corner. (3) Any other cell: new speed = v + acceleration, but at "
                           "most top speed; then at most 2 on SAND, and at most grip + 1 on a CORNER (both limits on "
                           "a sandy corner).",
                           "Then move: d goes up by the new speed. Cells you pass over on the way do nothing.",
                           "Tricks (Trick column, Racers sheet) each change one step, e.g. a Skater skips step (2): "
                           "for them ice is plain road, corner limit included.",
                           f"Lava ramp (Volcano Leap, cell {ramp_cell}): a Hopper who is ON the ramp cell before moving, "
                           f"with a new speed of 4 or more, jumps to the landing cell ({land_cell}) instead of moving "
                           f"normally: d goes up by {land_cell - ramp_cell}, v is the new speed. In every other case "
                           "ramp and landing are plain road.",
                           f"A racer finishes on the first tick that ends with d ≥ {LAPS} × L."],
                    story_beat="Alone on the track, a racer's true pace shows. Who is quick on sand? Who loves corners?",
                    breadcrumb="Time trials are tidy. Races are not: put eight karts together and they start "
                               "slipstreaming, tucking in behind each other for extra speed.")
    tt_d, tt_v = time_trial(dune, racers), time_trial(volcano, racers)
    solo = lambda t, x: race(t, [x], [x.initial], LAPS)
    trace = "; ".join(f"after tick {k + 1}: v = {snap[r0.initial][1]}, d = {snap[r0.initial][0]}"
                      for k, snap in enumerate(solo(dune, r0).history[:5]))
    l2.q("L2Q1", "Dune Loop time trials: add up all eight racers' finishing ticks.", lambda c: sum(tt_d.values()),
         example=f"{r0.name} {r0.icon} alone on the Dune Loop: {trace}. {r0.name} finishes on tick {tt_d[r0.initial]}.",
         explanation=lambda c: f"Simulate each racer alone. Finishing ticks: {tt_d}.")
    zx = by[COMMISSIONED]
    hoppers = [x for x in racers if x.ability == "Hopper"]
    solo_jumps = {x.name: len(jump_ticks(solo(volcano, x), x.initial)) for x in hoppers}
    l2.q("L2Q2", "Volcano Leap time trials: add up all eight racers' finishing ticks.", lambda c: sum(tt_v.values()),
         example=f"{zx.name} {zx.icon} finishes the Volcano Leap time trial on tick {tt_v[zx.initial]}.",
         explanation=lambda c: f"Finishing ticks: {tt_v}. Lava jumps made alone: {solo_jumps} (a Hopper only jumps when "
                               "a tick starts exactly on the ramp cell with new speed 4+; in a race, slipstream "
                               "changes where and how fast they arrive).")

    def race_q(level, k, track, points=0):
        rr = res[k]
        at = lambda tick, ini: rr.history[tick - 1][ini][0]
        ranked = sorted(rr.history[19], key=lambda i: -rr.history[19][i][0])      # stable: grid order on equal d
        first, last = grids[k][0], grids[k][-1]
        checks = (f"checkpoints for your simulator: after tick 5, {by[first].name} (slot 1) is at d = {at(5, first)}; "
                  f"after tick 10, {by[last].name} (slot 8) is at d = {at(10, last)}; after tick 20, "
                  f"{by[ranked[2]].name} is at d = {at(20, ranked[2])} and {by[ranked[5]].name} at d = {at(20, ranked[5])}.")
        if track.ramp:                                   # the jump is the oddest rule: give it its own checkpoint
            for x in racers:
                jt = jump_ticks(rr, x.initial) if x.ability == "Hopper" else []
                if jt:
                    checks += (f" {x.name}'s first lava jump is on tick {jt[0][0]}: d goes from {jt[0][1]} to "
                               f"{jt[0][2]}.")
        level.q(f"L{level.number}Q1", f"{track.name}: in what order do the eight racers finish? Type their initials, "
                                      "winner first.", lambda c: "".join(rr.order),
                points=points,
                answer_type="text", answer_format=order_fmt, answer_space=40320,
                example=checks,
                explanation=lambda c: (f"Simulate all eight together (a ticks × racers grid, every cell reading the "
                                       f"previous tick's row). Winner {by[rr.order[0]].name} on tick "
                                       f"{rr.finish_tick[rr.order[0]]}. See the replay on the Race replays sheet."),
                misreadings={name: (lambda kw: lambda c: "".join(race(track, racers, grids[k], LAPS, **kw).order))(kw)
                             for name, kw in MISTAKES[track.name].items()})

    l3 = case.level(3, "Race 1: Dune Loop", "Now all eight race together on the Dune Loop: find the order they finish "
                    f"in. Starting grid (the line-up at the start): {grid_txt(0)}, slot 1 first.",
                    points=140,
                    rules=["Every tick, ALL racers work out their new speed from where everyone is at the START of the "
                           "tick, then all move at once. Racers never block each other and may share a cell.",
                           "Start: slot 1 of the grid is on cell 0 (d = 0), slot 2 one cell behind (d = −1), … slot "
                           "8 seven behind (d = −7); everyone has v = 0. d = −1 is the last cell of your route, d = −2 "
                           "the one before it: MOD(d, L) gives exactly that.",
                           "Slipstream (a tow from a kart in front): if at the start of the tick another racer who has "
                           "not finished is on one of the next two cells of your route (the same square of the map, "
                           "whatever their lap or route), your top speed in step (3) is 1 higher for that tick. It "
                           "adds nothing to a boost.",
                           f"A finished racer (d ≥ {LAPS} × L) is off the track from the next tick on: no more "
                           "slipstream from them. Finishing order: earlier finishing tick first; same tick → further "
                           f"past the line first (larger d − {LAPS} × L); still level → lower grid slot number first.",
                           f"Answer with the eight initials (Racers sheet), winner first, no spaces: {roster_order} "
                           f"would mean {eg[0].name} won and {eg[-1].name} came last."],
                    story_beat="Lights out on the dunes. Sand everywhere and eight karts nose to tail.",
                    breadcrumb="The Glacier Ring is next. On ice, nobody can brake.")
    race_q(l3, 0, dune)
    l4 = case.level(4, "Race 2: Glacier Ring", "All eight race on the Glacier Ring: find the order they finish in. No "
                    "new rules, but the ice rule (Level 2, step 2) now matters. Starting grid: "
                    f"{grid_txt(1)}, slot 1 first.", points=170,
                    story_beat="On ice you keep whatever speed you came in with, even into a corner. Pip the "
                               "penguin is the only one who can still speed up.",
                    breadcrumb="One race left. Kip has been practising jumps over the lava all week.")
    race_q(l4, 1, glacier)
    l5 = case.level(5, "Race 3 & the title", "Find the finishing order of Race 3 on the Volcano Leap (starting grid: "
                    f"{grid_txt(2)}, slot 1 first). Then add up the points from all three races to get the final "
                    "championship standings.", points=250,
                    rules=["Race 3 has no new race rules: boost pads and the lava ramp (Level 2) now come into play.",
                           f"Points in each race: {', '.join(map(str, POINTS))} for 1st to 8th. A racer's championship "
                           "total = their points from all three races.",
                           "Standings: higher total first. Equal totals → more race wins first; still equal → the "
                           "better finishing place in Race 3 (Volcano Leap) first."],
                    story_beat="Boost pads, a lava lake, one kangaroo with no fear, and the trophy on the line.",
                    breadcrumb="The trophy is lifted. Then the league calls: 'next season must be closer. Can you fix it?'")
    race_q(l5, 2, volcano, points=140)

    standings = "".join(ini for ini, _ in champ)
    l6 = l5
    l6.q("L5Q2", "What are the final championship standings? Type the eight initials, champion first.",
         lambda c: standings,
         answer_type="text", answer_format="8 initials, champion first", answer_space=40320,
         explanation=lambda c: "Points: " + ", ".join(f"{by[i].name} {p}" for i, p in champ) + ". Ties: more wins, then "
                               "better Volcano Leap finish.",
         points=70, misreadings={"ties broken by grid slot instead of wins": lambda c: "".join(
             ini for ini, _ in sorted(champ, key=lambda ip: (-ip[1], grids[2].index(ip[0]))))})
    l6.q("L5Q3", "Points checksum: multiply each racer's championship total by their place in the final standings "
                 "(1 for the champion, … 8 for last) and add up all eight.",
         lambda c: sum((k + 1) * p for k, (_, p) in enumerate(champ)),
         example="if the totals in standings order were 25, 20, 18, …, the checksum would start 1 × 25 + 2 × 20 + "
                 "3 × 18 + …",
         explanation="SUMPRODUCT(SEQUENCE(8), sorted points).", points=40)

    # ---------------- PART B: the Commissioner's Cup ----------------
    table, zb = d["table"], by[COMMISSIONED]
    bb, bspread, bcode = best_build(table)
    his = "no special ability" if not zb.ability else f"the {zb.describe().split(':')[0]} ability"
    l6 = case.level(6, "Part B: the Commissioner's Cup",
                    f"Re-tune {zb.name}'s kart: re-run the season for each of the 36 legal builds and measure how "
                    "close each one is.", points=250,
                    rules=[f"Only {zb.name}'s Engine, Tyres and Body change. A legal build: the three add up to 10 and "
                           "each is 1–8; all 36 are listed on the Commissioner sheet. Everything else is as in Part A: "
                           f"the tracks, the starting grids, the other seven karts, and {zb.name} still has {his}.",
                           f"For each build: work out {zb.name}'s new stats (Level 1), work out {zb.name}'s routes "
                           "again (shortcut signs test stats, so the route and its corners can change), re-run all "
                           "three races and total the points as in Level 5.",
                           "A build's SPREAD = the champion's championship total − the last-placed racer's total. "
                           "A smaller spread means a closer season."],
                    story_beat=f"Fans are bored of runaway champions. {zb.name} {zb.icon} volunteers to be re-tuned, "
                               "and the commissioner wants to see every option before choosing.",
                    breadcrumb="")
    import dataclasses as _dc

    def _routes(b_):
        t_, a_, g_ = stats_from_build(*b_)
        x_ = _dc.replace(zb, top=t_, acc=a_, grip=g_, build=tuple(b_))
        return [len(tr.route(x_)) for tr in TRACKS]
    fmt_b = lambda b_: "-".join(map(str, b_))
    # two worked examples besides the current build: one that keeps today's routes, one that changes them
    # (never a build that reaches the smallest spread: that would hand over L6Q2)
    same = next((b_ for b_ in LEGAL if b_ != zb.build and _routes(b_) == _routes(zb.build) and table[b_] != bspread
                 and stats_from_build(*b_) != stats_from_build(*zb.build)), None)
    moved = next((b_ for b_ in LEGAL if _routes(b_) != _routes(zb.build) and table[b_] != bspread), None)
    ex6 = f"{zb.name}'s current build {fmt_b(zb.build)} gives a spread of {table[zb.build]}"
    if same:
        ex6 += f"; build {fmt_b(same)} gives {table[same]} ({zb.name}'s routes stay the same)"
    if moved:
        ex6 += (f"; build {fmt_b(moved)} gives {table[moved]} (careful: with these stats {zb.name} takes different "
                "shortcuts)")
    l6.q("L6Q1", f"Add up the spreads of all 36 legal builds for {zb.name}.", lambda c: sum(table.values()),
         example=ex6 + ".",
         explanation=lambda c: (f"Make the Part A simulator depend on {zb.name}'s stats, then sweep the builds (an Excel "
                                "Data Table works well). Insight: the 36 builds give only "
                                f"{len({stats_from_build(*b) for b in LEGAL})} distinct stat lines (INT plateaus), so "
                                "only that many seasons need simulating. Re-derive the shortcut routes for every build."),
         misreadings={"routes not recomputed after the re-tune": lambda c: sum(
             commissioner_table(grids, racers=racers, recompute_routes=False).values())})
    l6.q("L6Q2", "Best build = the one with the smallest spread. Report 1000 × that spread + the build's code (Engine "
                 "× 100 + Tyres × 10 + Body). If several builds share the smallest spread, use the one with the "
                 "smallest code.", lambda c: bcode,
         example="a smallest spread of 7 reached by build 4-3-3 would be reported as 7433.",
         explanation=lambda c: f"The best build is {'-'.join(map(str, bb))} with spread {bspread}.",
         misreadings={"largest spread instead of smallest": lambda c: (lambda b: 1000 * table[b] + b[0] * 100 + b[1] * 10 + b[2])(
             max(table, key=lambda x: (table[x], -(x[0] * 100 + x[1] * 10 + x[2]))))})

    b = case.level(99, "Lap one", "From your Race 3 (Volcano Leap) simulation: on which tick does each racer complete "
                   "their first lap?", bonus=True, points=60)
    lap1 = lambda rr, ini: next(t for t, snap in enumerate(rr.history, start=1) if snap[ini][0] >= rr.lap_length[ini])
    lap2 = lambda rr: sum((k + 1) * lap1(rr, x.initial) for k, x in enumerate(racers))
    g1 = grids[0]
    b.q("B1", "Race 3: for each racer find the first tick that ends with d ≥ L (their own lap length), so lap 1 is "
              "done. Multiply that tick by their racer number (#) and add up all eight.", lambda c: lap2(res[2]),
        example=f"in Race 1 (Dune Loop) {by[g1[0]].name} (slot 1) completes lap 1 on tick {lap1(res[0], g1[0])} and "
                f"{by[g1[-1]].name} (slot 8, who started at d = −7) on tick {lap1(res[0], g1[-1])}.",
        explanation="From the Race 3 replay grid: per racer, XMATCH the first tick with d ≥ lap length, then SUMPRODUCT.")

    case.cast = [(x.icon, x.name, x.describe().split(":")[0] if x.ability else "all-rounder") for x in racers]
    case.glossary = {"Tick": "one step of time; every racer works out a new speed, then everyone moves at once.",
                     "Lap": "one full trip round your own route, from cell 0 back to cell 0. Every race is 3 laps.",
                     "Route / lap length (L)": "the cells you actually drive in one lap (shortcuts included), and how "
                                               "many of them there are.",
                     "Corner": "a cell where your route changes direction.",
                     "Kart build / stats": "Engine, Tyres and Body points (Racers sheet); they give top speed, grip and "
                                           "acceleration through the Level 1 formulas.",
                     "Time trial": "one racer driving the laps alone.",
                     "Starting grid / slot": "the line-up at the start. Slot 1 is on the line, slot 2 one cell behind, "
                                             "and so on.",
                     "Slipstream": "a tow from a kart just ahead of you: +1 top speed for that tick.",
                     "Finishing order": f"the 8 initials from winner to last, e.g. {roster_order}.",
                     "Checksum": "one number built from many values, so a single answer box can check them all.",
                     "Spread (Part B)": "the champion's points minus the last-placed racer's points."}
    case.codex = ("L5Q2", "A", 6, 6)
    case.icon, case.accent = "🏁", "C00000"
    case.finale = 'All answers in. The chequered flag waves over a perfectly balanced season.'
    for _lv in case.levels:
        _lv.skills = {1: ['geometry', 'build formulas'], 2: ['one-racer sim'], 3: ['full sim'], 4: ['full sim', 'ice'], 5: ['full sim', 'standings'], 6: ['optimisation'], 99: ['replay analysis']}.get(_lv.number, [])
    case.design_notes = {
        "Concept": ("A kart-racing championship in a spreadsheet: three visually distinct tracks, eight characters "
                    "with stats and one trick each, and races you must predict exactly. Genre-inspired, with "
                    "all-original names, characters and rules."),
        "Intended approach": [
            "L1: derive corners from the track geometry (direction change) and each racer's route from the shortcut signs.",
            "L2: a one-racer simulation (tick rows, distance and speed), copied for each racer: learn the rules safely.",
            "L3–L5: the real model, a ticks × racers grid where every cell reads the whole previous row "
            "(slipstream needs everyone's positions). Same engine for all three tracks.",
            "L5 also needs points, sorting and the tie-breaks (worth less than the races themselves).",
        ],
        "Why it's designed this way": [
            "Interaction is the difficulty: slipstream couples the racers, so you can't solve a race one racer at a "
            "time. The time trials (L2) are the safe on-ramp before that.",
            "Simultaneous updates are stated loudly, because 'move one at a time' is the classic simulation bug. "
            "The wrong-answer map checks it changes every race's order.",
            "Later tracks have more routes (Dune 1 shortcut, Glacier 2, Volcano 3 plus the lava jump), so route-building "
            "grows with the case. Shortcut signs use stats or abilities, so every racer's route is fixed and checkable.",
            "Each track tests a different rule: sand and Big Wheels (Dune), ice momentum and the Skater (Glacier), "
            "boosts, Rocket and the Hopper's jump (Volcano). The generator only accepts start grids where every "
            "listed mistake changes that race's order, the three races have three different winners, and the title "
            "is decided by at most 3 points.",
            "Answers are full finishing orders (8! = 40,320 possibilities) or checksums, so guessing 'who wins' "
            "earns nothing.",
        ],
        "Fair difficulty": [
            "Every rule is stated on the Case sheet with no hidden physics. Ties, start positions, "
            "finishers leaving and the championship tie-break are all stated.",
            "Checkpoints: one racer's first five solo ticks and finishing tick, three distances per race (after "
            "ticks 5, 10 and 20), and the tick and distances of the first lava jump in Race 3.",
            "Solvable with nothing but the sheet. It's hard because simulating eight interacting racers correctly "
            "against the clock is hard, not because anything is hidden.",
        ],
        "Traps & alternative routes": [
            "Moving racers one at a time (each seeing others' new positions) gives a different order in every race.",
            "Forgetting that ice also overrides corners, that finishers stop giving slipstream, or that only "
            "Hoppers can use the ramp.",
            "No closed-form shortcut exists; this is an honest simulation case. Its difficulty is execution plus modelling.",
        ],
        "Difficulty curve": "L1 track reading · L2 one-racer sim · L3 full sim · L4–L5 same engine, nastier rules, then the title.",
    }
    return case


# ---- workbook --------------------------------------------------------------------------------
def track_tiles(track, seed=0):
    """Everything needed to draw a track: {(r, c): dict(fill, icon, kind, label, sc)}. Shared by the
    workbook drawing and the GIF renderer so they always match."""
    import random
    th = THEMES[track.theme]
    rnd = random.Random(f"{track.name}-{seed}")
    H, W = track.size
    tiles = {}
    track_cells = set(track.main) | {c for sc in track.shortcuts for c in sc.cells}
    near = {(r + a, c + b) for r, c in track_cells for a in (-1, 0, 1) for b in (-1, 0, 1)}
    pr1, pc1, pr2, pc2 = POOLS[track.name]
    for r in range(H):
        for c in range(W):
            if pr1 <= r <= pr2 and pc1 <= c <= pc2:
                tiles[(r, c)] = dict(fill=th["pool"][(r + c) % 2], icon=th["pool_icon"] if (r * 7 + c) % 5 == 0 else None, kind="pool")
            else:
                icon = rnd.choice(th["decor"]) if (r, c) not in near and rnd.random() < 0.16 else None
                tiles[(r, c)] = dict(fill=th["ground"][rnd.random() < 0.35], icon=icon, kind="ground")
    corners = set(track.main_corners())
    for k, (cell, surf) in enumerate(zip(track.main, track.main_surface)):
        icon = {"S": "🏁"}.get(surf)          # special tiles keep their number visible; colour shows the surface
        tiles[cell] = dict(fill=TILE[surf], icon=icon, label=k, kind="main", corner=k in corners)
    for sc in track.shortcuts:
        for j, (cell, surf) in enumerate(zip(sc.cells, sc.surfaces)):
            tiles[cell] = dict(fill=TILE[surf], icon=None, label=f"{sc.key}{j + 1}", kind="short", sc=sc.key)
        # signpost: a free scenery cell next to the entry cell
        er, ec = track.main[sc.entry]
        for a, b in ((-1, -1), (-1, 1), (1, -1), (1, 1), (0, -1), (-1, 0), (0, 1), (1, 0)):
            cell = (er + a, ec + b)
            if 0 <= cell[0] < H and 0 <= cell[1] < W and cell not in track_cells and tiles[cell]["kind"] == "ground":
                tiles[cell] = dict(fill="FFE699", icon=None, label=sc.key, kind="sign")
                break
    # grandstand + start grid boxes behind the line
    sr, sc0 = track.main[0]
    for c in range(max(0, sc0 - 1), min(W, sc0 + 7)):
        if sr - 2 >= 0 and (sr - 2, c) not in track_cells:
            tiles[(sr - 2, c)] = dict(fill="595959", icon="👥", kind="stand")
    for k in range(1, 8):
        cell = track.main[-k]
        tiles[cell]["grid_box"] = True
    if track.ramp:
        for c in range(min(track.ramp[1], track.landing[1]) + 1, max(track.ramp[1], track.landing[1])):
            tiles[(track.ramp[0], c)] = dict(fill="FF6600" if c % 2 else "E2470F", icon="🔥", kind="pool")
    return tiles


def note(ws, row, text, last_col, first_col=2, size=10):
    """A wrapped, merged note line on a data sheet (long single cells run off the screen). Returns the next row."""
    style = dict(font=Font(size=size, color="404040"), alignment=Alignment(wrap_text=True, vertical="top"))
    return sheets.write_paragraph(ws, row, first_col, text, last_col - first_col + 1, style=style, line_height=13.5)


def draw_track(ws, track, top, left):
    from openpyxl.styles import Border
    from excelcase.styles import side
    H, W = track.size
    cv = GridCanvas(ws, H, W, top=top, left=left, cell_size=2.6, rulers="num", ruler_origin=1, font_size=7,
                    gridlines=False)
    for (r, c), t in track_tiles(track).items():
        cell = cv.cell(r, c)
        cell.fill = fill(t["fill"])
        if t["kind"] in ("main", "short"):
            label = t["icon"] or t["label"]
            dark = track.theme == "volcano" and False
            cell.value = label
            cell.font = Font(size=6 if not t["icon"] else 9, bold=t["kind"] == "short",
                             color="5B2C87" if t["kind"] == "short" else "1A1A1A")
            if t["kind"] == "short":
                s_ = side("7030A0", "mediumDashed")
                cell.border = Border(left=s_, right=s_, top=s_, bottom=s_)
            elif t.get("corner"):
                s_ = side("C00000", "medium")
                cell.border = Border(left=s_, right=s_, top=s_, bottom=s_)
            else:                                     # every track cell gets a crisp edge
                s_ = side("FFFFFF" if t.get("grid_box") else "404040", "thin")
                cell.border = Border(left=s_, right=s_, top=s_, bottom=s_)
        elif t["kind"] == "sign":
            cell.value = t["label"]
            cell.font = Font(size=9, bold=True, color="7030A0")
            s_ = side("7030A0", "medium")
            cell.border = Border(left=s_, right=s_, top=s_, bottom=s_)
        elif t.get("icon"):
            cell.value = t["icon"]
            cell.font = Font(size=9)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    cv.outline("262626", "thick")
    return cv


def build(seed: int = 5, outdir: str | Path = "out/grid_prix"):
    case = make_case(seed)
    d = case.ctx.data
    racers = d["racers"]                      # this season's roster (never the RACERS/BY globals: see generate())
    by = {x.initial: x for x in racers}
    b = CaseBuilder(case)
    from openpyxl.styles import Border
    from excelcase.styles import side

    ts = b.data_sheet("Tracks", gridlines=False, tab_colour="548235")
    ts.cell(1, 2, "THE TRACKS – drive the numbers in order: 🏁 is cell 0, then 1, 2, 3, … and round to 🏁 "
                  "again.").font = Font(bold=True, size=12)
    ts.cell(2, 2, "Purple dashed cells = a shortcut (A1, A2, …); the purple letter beside the fork is its sign. Red "
                  "outline = a corner of the main loop.").font = Font(size=10, color="404040")
    ts.cell(3, 2, "Every cell is also listed on the Track data sheet (cell number, Row, Col, surface), ready for "
                  "formulas.").font = Font(size=10, color="404040")
    blurbs = {"Dune Loop": "Sand everywhere. One shortcut: deep sand, Big Wheels only.",
              "Glacier Ring": "Ice keeps your speed, even in corners. Two shortcuts: an ice bridge and a snow tunnel.",
              "Volcano Leap": "Three shortcuts, boost pads, and a lava jump only a Hopper can make."}
    row = 5
    first_cv = None
    for t in TRACKS:
        ts.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3 + t.size[1] - 1)
        hdr = ts.cell(row, 2, f"{t.name}  ·  main loop {t.n} cells  ·  {len(t.shortcuts)} shortcut"
                              f"{'s' if len(t.shortcuts) != 1 else ''}{'  ·  lava jump' if t.ramp else ''}")
        hdr.font = Font(bold=True, size=12, color="FFFFFF")
        hdr.fill = fill({"desert": "BF8F00", "glacier": "2F75B5", "volcano": "C00000"}[t.theme])
        ts.cell(row + 1, 2, blurbs[t.name]).font = Font(italic=True, size=9, color="595959")
        cv = draw_track(ts, t, row + 3, 3)
        first_cv = first_cv or cv
        # sign board to the right of each map
        sb = 3 + t.size[1] + 1
        ts.cell(row + 3, sb, "Signs: who takes each shortcut (always)").font = Font(bold=True)
        for k, sc in enumerate(t.shortcuts):
            ts.cell(row + 4 + k, sb, sc.key).font = Font(bold=True, color="7030A0")
            ts.cell(row + 4 + k, sb + 1, f"{sc.name}: {sc.rule_text}").font = Font(size=10)
        if t.ramp:
            ts.cell(row + 5 + len(t.shortcuts), sb + 1,
                    f"Lava jump (Hoppers only): ramp = cell {t.main.index(t.ramp)}, landing = cell "
                    f"{t.main.index(t.landing)}").font = Font(size=10)
        row += t.size[0] + 5
    sb = 3 + max(t.size[1] for t in TRACKS) + 1
    ts.column_dimensions[sheets.col(sb)].width = 3
    ts.column_dimensions[sheets.col(sb + 1)].width = 50
    # The legend sits beside the FIRST map (under its sign board), where a player meets it straight away. Swatches
    # show exactly what the map shows: surface cells keep their cell number, so the swatches carry no icons.
    lg = Legend().add("road", fill_hex=TILE["r"]).add("sand", fill_hex=TILE["s"]).add("ice", fill_hex=TILE["i"]) \
        .add("boost pad", fill_hex=TILE["b"]).add("lava ramp and landing cell (Volcano Leap)", fill_hex=TILE["j"]) \
        .add("start / finish line = cell 0", "🏁", TILE["S"]) \
        .add("corner of the main loop (red outline)", "", "FFFFFF").add("shortcut cell (purple, dashed)", "A1", "FFFFFF") \
        .add("shortcut sign, placed beside the fork", "A", "FFE699")
    lrow = 5 + 3 + len(TRACKS[0].shortcuts) + 2
    first_cv.legend(lg, top=lrow, left=sb, label_width=50)
    ts.cell(lrow + 1 + len(lg.entries), sb + 1, "Scenery (cacti, trees, crowd, lava…) is decoration only.") \
        .font = Font(italic=True, size=9, color="595959")
    for k, (style, colour) in enumerate([(None, None)] * 6 + [("medium", "C00000"), ("mediumDashed", "7030A0"), ("medium", "7030A0")]):
        if style:
            s_ = side(colour, style)
            ts.cell(lrow + 1 + k, sb).border = Border(left=s_, right=s_, top=s_, bottom=s_)
        if k >= 7:
            ts.cell(lrow + 1 + k, sb).font = Font(size=7, bold=True, color="5B2C87" if k == 7 else "7030A0")

    td = b.data_sheet("Track data", tab_colour="A9D08E")
    td.cell(1, 2, "TRACK DATA – every cell of every track as a table, so formulas can walk a route.") \
        .font = Font(bold=True, size=12)
    notes = ["Cell: 0, 1, 2, … = the main loop in driving order (after the last one comes cell 0 again). A1, A2, … "
             "(B1, …) = shortcut cells in driving order, listed below the main loop.",
             "Row / Col: where the cell is on that track's map on the Tracks sheet (the small numbers along the map's "
             "top and left edges). Cells that follow each other on a route are always side by side on the map.",
             "Surface: start = start/finish line · r = road · s = sand · i = ice · b = boost pad · j = lava ramp · "
             "L = landing cell. (start, and j and L unless a Hopper jumps, behave like road.)",
             "Table names: " + ", ".join(t.name.replace(" ", "") for t in TRACKS) + "."]
    for k, t in enumerate(TRACKS):                            # widths first: the notes wrap to them
        left = 2 + k * 6
        sheets.set_widths(td, {left: 6, left + 1: 6, left + 2: 6, left + 3: 9, left + 4: 4, left + 5: 4})
    nr = 2
    for line in notes:
        nr = note(td, nr, line, 17)
    top_td = nr + 1
    for k, t in enumerate(TRACKS):
        left = 2 + k * 6
        td.cell(top_td, left, t.name).font = Font(bold=True)
        rows = [(cid, r + 1, c + 1, {"S": "start"}.get(s_, s_)) for cid, (r, c), s_ in
                [(k2, cell, s2) for k2, (cell, s2) in enumerate(zip(t.main, t.main_surface))] +
                [(f"{sc.key}{j + 1}", cell, s2) for sc in t.shortcuts for j, (cell, s2) in enumerate(zip(sc.cells, sc.surfaces))]]
        sheets.write_table(td, top_td + 1, left, ["Cell", "Row", "Col", "Surface"], rows, name=t.name.replace(" ", ""))
        for rr in range(top_td + 2, top_td + 2 + len(rows)):      # numbers and A1-style ids line up in one column
            td.cell(rr, left).alignment = Alignment(horizontal="center")
    td.freeze_panes = td.cell(top_td + 2, 1)

    sh = b.data_sheet("Shortcuts", tab_colour="7030A0")
    sheets.set_widths(sh, {1: 2, 2: 14, 3: 6, 4: 15, 5: 16, 6: 17, 7: 40})
    sh.cell(1, 2, "SHORTCUTS – who takes each one, and where it leaves and rejoins the main loop.").font = Font(bold=True, size=12)
    sheets.write_table(sh, 3, 2, ["Track", "Sign", "Shortcut", "Leaves at cell", "Rejoins at cell", "Who takes it (always)"],
                       [(t.name, sc.key, sc.name, sc.entry, sc.exit, sc.rule_text) for t in TRACKS for sc in t.shortcuts],
                       name="Shortcuts")
    nrow = 5 + sum(len(t.shortcuts) for t in TRACKS)
    ex_t, ex_sc = TRACKS[0], TRACKS[0].shortcuts[0]
    sh_notes = [
        f"How to read it: on the {ex_t.name}, a racer who fits sign {ex_sc.key} drives … {ex_sc.entry - 1}, {ex_sc.entry}, "
        f"{ex_sc.key}1, … {ex_sc.key}{len(ex_sc.cells)}, {ex_sc.exit}, {ex_sc.exit + 1}, … and never touches cells "
        f"{ex_sc.entry + 1} to {ex_sc.exit - 1}.",
        "Everyone who fits a sign always takes that shortcut; everyone else never does. The shortcut cells (A1, A2, …) "
        "and their surfaces are on the Track data sheet.",
        "'Big Wheels', 'Skaters' and 'Rockets' are tricks (Trick column, Racers sheet). 'grip' and 'top speed' are "
        "the stats worked out from the kart build (Level 1); they never change during a race.",
    ]
    if TRACKS[2].ramp:
        r_, l_ = TRACKS[2].main.index(TRACKS[2].ramp), TRACKS[2].main.index(TRACKS[2].landing)
        sh_notes.append(f"Volcano Leap lava jump (not a shortcut; rule in Level 2): ramp = cell {r_}, landing = cell "
                        f"{l_}. Hoppers only, and only with a new speed of 4 or more on the ramp cell.")
    for line in sh_notes:
        nrow = note(sh, nrow, line, 7)

    rs = b.data_sheet("Racers", gridlines=False, tab_colour="7030A0")
    rs.cell(1, 2, "THE RACERS – kart builds (Engine + Tyres + Body = 10 build points) and each racer's special trick.") \
        .font = Font(bold=True, size=13)
    sheets.set_widths(rs, {1: 2, 2: 5, 3: 15, 4: 9, 5: 9, 6: 9, 7: 9, 8: 66})
    note(rs, 2, "# = racer number (used in the checksums). Initial = the letter used in finishing orders. Top speed, "
                "acceleration and grip are not listed: work them out from the build with the Level 1 formulas.", 8)
    for k, h in enumerate(["#", "Racer", "Initial", "Engine", "Tyres", "Body", "Trick"]):
        c = rs.cell(3, 2 + k, h); c.font = Font(bold=True, color="FFFFFF"); c.fill = fill("305496")
        c.alignment = Alignment(horizontal="left" if h in ("Racer", "Trick") else "center")
    for k, r in enumerate(racers, start=1):
        row_ = 3 + k
        rs.row_dimensions[row_].height = 30
        rs.cell(row_, 2, k).alignment = Alignment(horizontal="center", vertical="center")
        nm = rs.cell(row_, 3, f"{r.icon} {r.name}")
        nm.font = Font(size=14, bold=True); nm.alignment = Alignment(vertical="center")
        for j, v in enumerate([r.initial, *r.build, r.describe()]):
            rs.cell(row_, 4 + j, v).alignment = Alignment(vertical="center", wrap_text=True,
                                                          horizontal="left" if j == 4 else "center")
    sheets.add_name(b.wb, "RacerTable", rs, "$B$4:$H$11")
    rs.cell(13, 2, "The named range RacerTable covers the eight rows above (#, Racer, Initial, Engine, Tyres, Body, Trick).") \
        .font = Font(italic=True, size=9, color="595959")

    # ---- Part B desk: build list + live "balance landscape" heatmap that fills as players sweep
    cm = b.data_sheet("Commissioner", gridlines=False, tab_colour="7030A0")
    zb = by[COMMISSIONED]
    cm.cell(1, 2, f"COMMISSIONER'S DESK (Part B, Level 6) – every legal build for {zb.icon} {zb.name}.") \
        .font = Font(bold=True, size=12)
    sheets.set_widths(cm, {1: 2, 2: 8, 3: 8, 4: 8, 5: 9, 6: 3, 7: 8, 8: 8, 9: 8})
    for k in range(1, 9):
        cm.column_dimensions[sheets.col(9 + k)].width = 5
    note(cm, 2, "Optional working area: type (or link) each build's spread into the yellow column and the map on the "
                "right colours itself in. Only the answer boxes on the Case sheet are scored.", 17)
    CT = 4                                                    # header row of the Builds table
    sheets.write_table(cm, CT, 2, ["Engine", "Tyres", "Body", "Spread"], [(*bb, None) for bb in LEGAL], name="Builds")
    n = len(LEGAL)
    for rr in range(CT + 1, CT + 1 + n):
        cm.cell(rr, 5).fill = fill("FFF2CC")
    sheets.input_cells(cm, f"E{CT + 1}:E{CT + n}", "whole", title="Spread", lo=0, hi=27,
                       prompt="Champion's points minus last place's points over the three races, with this build.")
    E, T, S = f"$B${CT + 1}:$B${CT + n}", f"$C${CT + 1}:$C${CT + n}", f"$E${CT + 1}:$E${CT + n}"
    top, left = CT + 3, 9
    cm.cell(top - 3, left, "Balance map: rows = Engine, columns = Tyres (Body = 10 − Engine − Tyres).") \
        .font = Font(italic=True, size=9)
    cm.cell(top - 2, left, "Green = closer season (small spread), red = runaway season, grey = not a legal build.") \
        .font = Font(italic=True, size=9)
    for k in range(1, 9):
        h = cm.cell(top - 1, left + k, k); h.font = Font(bold=True, size=9); h.alignment = Alignment(horizontal="center")
        v = cm.cell(top + k - 1, left, k); v.font = Font(bold=True, size=9)
        cm.column_dimensions[sheets.col(left + k)].width = 5
    cm.cell(top - 1, left, "E \\ T").font = Font(bold=True, size=8)
    for e in range(1, 9):
        for t_ in range(1, 9):
            c = cm.cell(top + e - 1, left + t_)
            c.alignment = Alignment(horizontal="center", vertical="center")
            if 1 <= 10 - e - t_ <= 8:
                c.value = (f'=IF(COUNTIFS({E},{e},{T},{t_},{S},"<>")=0,"",SUMIFS({S},{E},{e},{T},{t_}))')
            else:
                c.value = "·"; c.fill = fill("D9D9D9"); c.font = Font(color="A6A6A6")
    from openpyxl.formatting.rule import ColorScaleRule
    cm.conditional_formatting.add(f"{sheets.col(left + 1)}{top}:{sheets.col(left + 8)}{top + 7}",
                                  ColorScaleRule(start_type="min", start_color="63BE7B", mid_type="percentile",
                                                 mid_value=50, mid_color="FFEB84", end_type="max", end_color="F8696B"))

    gs = b.data_sheet("Grids", tab_colour="C00000")
    sheets.set_widths(gs, {1: 2, 2: 10})
    gs.cell(1, 2, "STARTING GRIDS – the line-up at the start of each race (racers' initials).").font = Font(bold=True, size=12)
    sheets.set_widths(gs, {3: 16, **{c: 8 for c in range(4, 12)}})
    sheets.write_table(gs, 3, 2, ["Race", "Track", *[f"Slot {k}" for k in range(1, 9)]],
                       [(f"Race {k + 1}", t.name, *g) for k, (t, g) in enumerate(zip(TRACKS, d["grids"]))], name="Grids")
    for rr in range(3, 4 + len(TRACKS)):
        for cc in range(4, 12):
            gs.cell(rr, cc).alignment = Alignment(horizontal="center")
    gr = 5 + len(TRACKS)
    for line in ["Slot 1 starts on the start/finish line (cell 0, d = 0). Slot 2 starts one cell behind (d = −1), slot 3 "
                 "two cells behind (d = −2), … slot 8 seven cells behind (d = −7).",
                 "Everyone starts with speed v = 0. Initials are in the Initial column of the Racers sheet."]:
        gr = note(gs, gr, line, 11)

    @b.solution
    def worked(b: CaseBuilder):
        rt = b.solution_sheet("Routes", "Each racer's lap route on every track (which shortcuts they take, and their lap "
                              "length). Getting the routes right is the base for every later answer.")
        sheets.set_widths(rt, {2: 12, 3: 14, 4: 14, 5: 14})
        sheets.write_table(rt, 2, 2, ["Racer", *[f"{t.name} lap" for t in TRACKS], *[f"{t.name} shortcuts" for t in TRACKS]],
                           [(f"{x.icon} {x.name}", *[len(t.route(x)) for t in TRACKS],
                             *[", ".join(sc.name for sc in t.shortcuts if sc.rule(x)) or "–" for t in TRACKS]) for x in racers],
                           name="SolRoutes")
        rp = b.solution_sheet("Race replays", "Every race tick by tick: each racer's distance d at the end of each "
                              "tick (the model players must build), with a position chart per race. Use it to "
                              "find the exact tick where a player's simulation first diverges.")
        col = 2
        for k, (t, rr) in enumerate(zip(TRACKS, d["results"])):
            rp.cell(1, col, f"{t.name}: {'-'.join(rr.order)}").font = Font(bold=True, color="C00000")
            grid = list(rr.history[0].keys())
            rows = [(tk, *[snap[i][0] for i in grid]) for tk, snap in enumerate(rr.history, start=1)]
            sheets.write_table(rp, 2, col, ["Tick", *[f"{by[i].icon}{i}" for i in grid]], rows, as_excel_table=False)
            ch = LineChart(); ch.title = t.name; ch.y_axis.title = "distance d"; ch.x_axis.title = "tick"
            ch.add_data(Reference(rp, min_col=col + 1, max_col=col + 8, min_row=2, max_row=2 + len(rows)), titles_from_data=True)
            ch.height, ch.width = 7.5, 13
            rp.add_chart(ch, f"{sheets.col(col)}{len(rows) + 5}")
            col += 11
        for k, bb in enumerate(LEGAL):                         # the solved desk: spreads filled in
            cm.cell(CT + 1 + k, 5, d["table"][bb])
        best = best_build(d["table"])[0]
        cm.cell(3, 2, f"Solution: best build {'-'.join(map(str, best))} (spread {d['table'][best]}); the landscape is "
                      "now complete.").font = Font(bold=True, color="C00000")
        st = b.solution_sheet("Standings", "Points per race and the championship table with tie-breaks applied.")
        sheets.set_widths(st, {2: 14})
        pts = {ini: [POINTS[rr.order.index(ini)] for rr in d["results"]] for ini in by}
        sheets.write_table(st, 2, 2, ["Racer", *[t.name for t in TRACKS], "Total"],
                           [(f"{by[i].icon} {by[i].name}", *pts[i], p) for i, p in d["champ"]], name="SolStandings")

    return b, b.save(Path(outdir) / "grid_prix.xlsx")


def track_image(track, px=26):
    """Pillow picture of a track (same tiles as the workbook map)."""
    from PIL import Image, ImageDraw
    from excelcase.render import _emoji_img, _font
    H, W = track.size
    hexrgb = lambda h: tuple(int(h[k:k + 2], 16) for k in (0, 2, 4))
    im = Image.new("RGB", (W * px, H * px + 34), "white")
    dr = ImageDraw.Draw(im)
    for (r, c), t in track_tiles(track).items():
        x, y = c * px, r * px + 34
        dr.rectangle([x, y, x + px - 1, y + px - 1], fill=hexrgb(t["fill"]))
        if t["kind"] == "short":
            dr.rectangle([x + 1, y + 1, x + px - 2, y + px - 2], outline=hexrgb("7030A0"), width=2)
        elif t.get("corner"):
            dr.rectangle([x, y, x + px - 1, y + px - 1], outline=hexrgb("C00000"), width=2)
        elif t["kind"] == "main":
            dr.rectangle([x, y, x + px - 1, y + px - 1], outline=hexrgb("404040"), width=1)
        if t["kind"] == "sign":
            dr.text((x + px // 2 - 5, y + 4), t["label"], fill=hexrgb("7030A0"), font=_font(px - 10, True))
        elif t.get("icon"):
            em = _emoji_img(t["icon"], px - 6)
            if em:
                im.paste(em, (x + 3, y + 3), em)
    return im


def race_gif(track, res, out, px=26, every=1, racers=None):
    """Animated GIF of a race: emoji racers driving their own routes around the track. Pass the season's roster
    (case.ctx.data["racers"]): the RACERS global may belong to another seed by the time this runs."""
    from PIL import ImageDraw
    from excelcase.render import _emoji_img, _font
    base = track_image(track, px)
    racers = list(racers or RACERS)
    icon = {x.initial: x.icon for x in racers}
    routes = {x.initial: track.route(x) for x in racers}
    frames = []
    for tk, snap in enumerate(res.history[::every], start=1):
        fr = base.copy(); fd = ImageDraw.Draw(fr)
        fd.text((6, 7), f"{track.name}  –  tick {tk * every}", fill="black", font=_font(17, True))
        occupied = {}
        for ini, (dist, _) in snap.items():
            rt = routes[ini]
            cell = rt[dist % len(rt)]["cell"] if dist < 3 * len(rt) else rt[0]["cell"]
            k = occupied.get(cell, 0); occupied[cell] = k + 1
            em = _emoji_img(icon[ini], px - 2)
            if em:
                fr.paste(em, (cell[1] * px + 1 + k * 6, cell[0] * px + 35 - k * 6), em)
        frames.append(fr)
    frames += [frames[-1]] * 8
    frames[0].save(out, save_all=True, append_images=frames[1:], duration=220, loop=0)
    return out


if __name__ == "__main__":
    from excelcase import render, validate
    from excelcase.event import seed_from_argv
    seed = seed_from_argv(sys.argv, 5)
    builder, paths = build(seed)
    print(validate.full_check(builder, paths, make_case=make_case, formulas=False))
    out = Path(paths["player"]).parent
    render.render_sheet(paths["player"], out / "tracks.png", sheet="Tracks", scale=1.2)
    for t in TRACKS:
        track_image(t, 30).save(out / f"map_{t.theme}.png")
    render.render_sheet(paths["player"], out / "racers.png", sheet="Racers", cell_range="A1:H12", scale=1.5)
    d = builder.case.ctx.data
    race_gif(TRACKS[2], d["results"][2], out / "volcano_race.gif", racers=d["racers"])
    race_gif(TRACKS[1], d["results"][1], out / "glacier_race.gif", racers=d["racers"])
    race_gif(TRACKS[0], d["results"][0], out / "dune_race.gif", racers=d["racers"])
    print({k: v["answer"] for k, v in builder.case.answer_key().items()})
