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
from excelcase.racing import POINTS, Racer, Track, championship, race
from excelcase.styles import fill

LAPS = 3
RACERS = [
    Racer("T", "Tank", "🐢", 4, 1, 3, "BigWheels"),
    Racer("B", "Blaze", "🦊", 6, 2, 1),
    Racer("P", "Pip", "🐧", 5, 1, 2, "Skater"),
    Racer("Z", "Zip", "🐇", 7, 1, 1),
    Racer("I", "Inka", "🐙", 5, 2, 4, "Slipstreamer"),
    Racer("R", "Rex", "🦖", 6, 1, 2, "Rocket"),
    Racer("K", "Kip", "🦘", 5, 2, 2, "Hopper"),
    Racer("M", "Moss", "🐻", 5, 2, 3, "BigWheels"),
]
BY = {r.initial: r for r in RACERS}
TRACK_ROWS = {
    "Dune Loop": [
        "....................",
        ".Srrrrrsssrrrrrrr...",
        ".r..............r...",
        ".r....rrrrrss...r...",
        ".s....r.....r...r...",
        ".s....r.....r...r...",
        ".s....r.....rrrrr...",
        ".r....r.............",
        ".rrrrrr.............",
        "....................",
    ],
    "Glacier Ring": [
        "....................",
        "..Srriiiiiirrrr.....",
        "..r...........r.....",
        "..r...........i.....",
        "..b...........i.....",
        "..i...........irr...",
        "..i.............r...",
        "..i....rrrriiiiir...",
        "..r....r............",
        "..rrrrrr............",
    ],
    "Volcano Leap": [
        "....................",
        ".Srrrbrrrrrrrrrrr...",
        ".r..............r...",
        ".r..............r...",
        ".L~~~~~~~~~~~~~~j...",
        ".r..............r...",
        ".r..............b...",
        ".r..............r...",
        ".rrrrrrrrrrrrrrrr...",
        "....................",
    ],
}
TRACKS = [Track(n, rows) for n, rows in TRACK_ROWS.items()]
TILE = {"r": "BFBFBF", "S": "FFFFFF", "s": "F4D58D", "i": "BDD7EE", "b": "FFC000", "j": "C55A11", "L": "C55A11",
        "~": "C00000", ".": "548235"}
MISTAKES = {   # per track: the mistakes that matter there (the wrong-answer map requires them to change the result)
    "Dune Loop": {"no slipstream": dict(slipstream=False), "racers move one at a time (not simultaneously)": dict(synchronous=False),
},
    "Glacier Ring": {"no slipstream": dict(slipstream=False), "racers move one at a time (not simultaneously)": dict(synchronous=False),
                     "ice treated like road": dict(ice_rule=False)},
    "Volcano Leap": {"no slipstream": dict(slipstream=False), "racers move one at a time (not simultaneously)": dict(synchronous=False),
                     "Kip never jumps": dict(jumps=False), "Rocket ability ignored": dict(rocket=False)},
}


def run_all(grids, **kw):
    return [race(t, RACERS, g, LAPS, **kw) for t, g in zip(TRACKS, grids)]


def generate(seed: int) -> dict:
    """Pick start grids so the season is interesting and every rule is actually tested."""
    for attempt in range(2000):
        r = gen.rng(seed * 10_000 + attempt)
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
            return dict(grids=grids, results=res, champ=champ)
    raise RuntimeError("no interesting season for this seed")


def time_trial(track):
    return {x.initial: race(track, [x], [x.initial], LAPS).finish_tick[x.initial] for x in RACERS}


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
    dune, glacier, volcano = TRACKS
    case = Case(
        title="Grid Prix", seed=seed, author="excelcase demo",
        tagline="Three tracks. Eight racers. One championship. Predict it before the lights go green.",
        hook="The bookies have closed. The only way to know who wins the Grid Prix is to run the whole "
             "championship in your head (or in your spreadsheet) tick by tick.",
        story=("Welcome to the Grid Prix, the most chaotic kart championship in the valley. Eight racers, each with "
               "their own strengths and one special trick, race three laps on each of three very different tracks: the "
               "sandy Dune Loop, the slippery Glacier Ring and the Volcano Leap, where one racer can jump the lava.\n\n"
               "You're the championship's official predictor. Before every race the organisers give you the track, the "
               "racers' stats and the starting grid. Your job is to say exactly how each race finishes, and who lifts "
               "the trophy. The Tracks sheet shows every track cell by cell (numbers are cell numbers along the "
               "lap), the Racers sheet has everyone's stats and tricks, and the Grids sheet has the starting orders."),
        mission=["Read the tracks: find where the corners and special surfaces are.",
                 "Time each racer alone (a time trial) to learn how fast they are on each track.",
                 "Predict the full finishing order of all three races, with every racer on track together.",
                 "Add up the championship points and predict the final standings."],
        rules=[
            "Time moves in ticks. Each racer has a distance d (cells travelled) and a speed v. In every tick, ALL "
            "racers decide their new speed from the situation at the START of the tick, then all move at once.",
            "A racer's cell is d MOD (track length). Cell 0 is the start/finish line. At the start, the racer in grid "
            "slot 1 has d = 0, slot 2 has d = −1, slot 3 has d = −2, and so on, and everyone has v = 0.",
            "New speed: v + acceleration, but no more than top speed (+1 if slipstreaming). Then the surface of the "
            "cell you are ON applies: SAND caps it at 2; a CORNER caps it at grip + 1; ICE means your speed doesn't "
            "change at all that tick (no speeding up, no slowing down, even on an icy corner); a BOOST pad sets it "
            "to top speed + 2. Then you move forward that many cells.",
            "A corner is any track cell where the track turns (the direction in differs from the direction out).",
            "Slipstream: if at the start of the tick another racer still racing is 1 or 2 cells ahead of you "
            "(their d − your d is 1 or 2), your top speed is 1 higher this tick.",
            "Ramp (Volcano Leap): only a Hopper can use it. If a Hopper's new speed on the ramp cell is 4 or more, "
            "they jump straight to the landing cell (the far side of the lava) instead of moving normally.",
            "Abilities: see the Racers sheet. They change exactly one of the rules above.",
            f"A racer finishes on the first tick their d reaches {LAPS} laps (3 × track length) and then leaves "
            "the track (no more slipstream from them). Order: earlier tick first; same tick → larger d first; still "
            "tied → better grid slot first.",
            f"Points: {', '.join(map(str, POINTS))} for 1st to 8th. Championship ties: more race wins first, then the "
            "better Volcano Leap finish.",
            "Finishing orders are written as the racers' initials in order, e.g. KTRBZIPM.",
        ],
        epilogue=("As the champion lifts the trophy, a hooded figure on a tortoise-drawn cart hands you an envelope: "
                  "'Next season: reverse grids, rain, and a racer who can drive backwards.'"))
    case.ctx.data.update(d)
    order_fmt = "8 initials, e.g. KTRBZIPM"

    l1 = case.level(1, "Track walk", "Find the corners and special surfaces on the Tracks sheet.", points=70,
                    story_beat="Every good predictor walks the tracks first. Where are the corners? Where is the sand?",
                    breadcrumb="Corners cap speed by grip, sand caps everyone. Time to see what that means for each racer.")
    cs = lambda t: sum(k for k, c in enumerate(t.corner) if c)
    l1.q("L1Q1", "Dune Loop: add up the cell numbers of all its corners.", lambda c: cs(dune),
         example=f"Volcano Leap's corners are cells {', '.join(str(k) for k, c in enumerate(volcano.corner) if c)}, adding up to {cs(volcano)}.",
         explanation="Walk the loop in cell order; a corner is a cell where the step in and the step out point "
                     "different ways. With Row/Col from the Track data sheet: corner ⇔ (Δrow, Δcol) in ≠ out.",
         misreadings={"counting from cell 1": lambda c: cs(dune) + sum(dune.corner)})
    l1.q("L1Q2", "Glacier Ring: add up the cell numbers of all its ice cells.",
         lambda c: sum(k for k, s in enumerate(glacier.surface) if s == "i"),
         explanation="SUMIF over the Glacier Ring cell table where Surface = i.")

    l2 = case.level(2, "Time trials", "Each racer drives 3 laps alone (no one else on track, so no slipstream), "
                    "starting from d = 0, v = 0.", points=140,
                    story_beat="Alone on the track, a racer's true pace shows. Who is quick on sand? Who loves corners?",
                    breadcrumb="Time trials are tidy. Races are not: put eight karts together and they start drafting.")
    tt_d, tt_v = time_trial(dune), time_trial(volcano)
    l2.q("L2Q1", "Dune Loop time trials: add up all eight racers' finishing ticks.", lambda c: sum(tt_d.values()),
         example=f"Tank 🐢 finishes his Dune Loop time trial on tick {tt_d['T']}.",
         explanation=lambda c: f"Simulate each racer alone. Finishing ticks: {tt_d}.")
    l2.q("L2Q2", "Volcano Leap time trials: add up all eight racers' finishing ticks.", lambda c: sum(tt_v.values()),
         example=f"Zip 🐇 finishes on tick {tt_v['Z']}.",
         explanation=lambda c: f"Finishing ticks: {tt_v}. Alone, Kip never reaches speed 4 on the ramp (he comes "
                               "off the corner too slowly), so he can't jump. In a race, slipstream can change that!")

    def race_q(level, k, track, points=0):
        rr = res[k]
        level.q(f"L{level.number}Q1", f"{track.name}: what is the full finishing order?", lambda c: "".join(rr.order),
                points=points,
                answer_type="text", answer_format=order_fmt, answer_space=40320,
                example=f"after tick 5 the leader is {BY[max(rr.history[4], key=lambda i: rr.history[4][i][0])].name} "
                        f"at d = {max(v[0] for v in rr.history[4].values())}.",
                explanation=lambda c: (f"Simulate all eight together (a ticks × racers grid, every cell reading the "
                                       f"previous tick's row). Winner {BY[rr.order[0]].name} on tick "
                                       f"{rr.finish_tick[rr.order[0]]}. See the replay on the Race replays sheet."),
                misreadings={name: (lambda kw: lambda c: "".join(race(track, RACERS, grids[k], LAPS, **kw).order))(kw)
                             for name, kw in MISTAKES[track.name].items()})

    l3 = case.level(3, "Race 1: Dune Loop", f"Grid: {'-'.join(grids[0])} (slot 1 first).", points=190,
                    story_beat="Lights out on the dunes. Sand everywhere and eight karts nose to tail.",
                    breadcrumb="The Glacier Ring is next. On ice, nobody can brake.")
    race_q(l3, 0, dune)
    l4 = case.level(4, "Race 2: Glacier Ring", f"Grid: {'-'.join(grids[1])}.", points=240,
                    story_beat="On ice you keep whatever speed you came in with, even into a corner. Pip the "
                               "penguin is the only one who can still speed up.",
                    breadcrumb="One race left. Kip has been practising jumps over the lava all week.")
    race_q(l4, 1, glacier)
    l5 = case.level(5, "Race 3 & the title", f"Volcano Leap grid: {'-'.join(grids[2])}. Then add up the points from "
                    "all three races.", points=360,
                    story_beat="Boost pads, a lava lake, one kangaroo with no fear, and the trophy on the line.")
    race_q(l5, 2, volcano, points=200)

    standings = "".join(ini for ini, _ in champ)
    l6 = l5
    l6.q("L5Q2", "What are the final championship standings (initials, champion first)?", lambda c: standings,
         answer_type="text", answer_format=order_fmt, answer_space=40320,
         explanation=lambda c: "Points: " + ", ".join(f"{BY[i].name} {p}" for i, p in champ) + ". Ties: more wins, then "
                               "better Volcano Leap finish.",
         points=110, misreadings={"ties broken by grid slot instead of wins": lambda c: "".join(
             ini for ini, _ in sorted(champ, key=lambda ip: (-ip[1], grids[2].index(ip[0]))))})
    l6.q("L5Q3", "Points checksum: Σ (finishing position in the standings × points).",
         lambda c: sum((k + 1) * p for k, (_, p) in enumerate(champ)),
         example="if the standings were A 25, B 20, …, the checksum would start 1×25 + 2×20 + …",
         explanation="SUMPRODUCT(SEQUENCE(8), sorted points).", points=50)

    b = case.level(99, "Lead changes", "Who led, and when?", bonus=True, points=60)
    b.q("B1", "Race 3: for every tick on which the lead changes hands, take tick × the new leader's roster number "
              "(Racers sheet order, 1–8). Add them up. The leader is the racer with the largest d at the end of the "
              "tick; if several tie, the current leader keeps the lead (otherwise the earliest on the roster).",
        lambda c: lead_log(res[2]),
        explanation="From the Race 3 replay grid: leader per tick with MAX/XMATCH, flag changes, SUMPRODUCT.")

    case.design_notes = {
        "Concept": ("A kart-racing championship in a spreadsheet: three visually distinct tracks, eight characters "
                    "with stats and one trick each, and races you must predict exactly. Genre-inspired, with "
                    "all-original names, characters and rules."),
        "Intended approach": [
            "L1: derive corners from the track geometry (direction change), plus surface lookups.",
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
            "Each track tests a different rule: sand and Big Wheels (Dune), ice momentum and the Skater (Glacier), "
            "boosts, Rocket and the Hopper's jump (Volcano). The generator only accepts start grids where every "
            "listed mistake changes that race's order, the three races have three different winners, and the title "
            "is decided by at most 3 points.",
            "Answers are full finishing orders (8! = 40,320 possibilities) or checksums, so guessing 'who wins' "
            "earns nothing.",
        ],
        "Fair difficulty": [
            "Every rule is one sentence on the Case sheet with no hidden physics. Ties, start positions, "
            "finishers leaving and the championship tie-break are all stated.",
            "Checkpoints: a solo time for one racer per track, and the leader after tick 5 of each race.",
            "Solvable with nothing but the sheet. It's hard because simulating eight interacting racers correctly "
            "in 30 minutes is hard, not because anything is hidden.",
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
def draw_track(ws, track, top, left, numbers=True):
    H, W = len(track.rows), len(track.rows[0])
    cv = GridCanvas(ws, H, W, top=top, left=left, cell_size=3.2, rulers=None, font_size=7)
    idx = {cell: k for k, cell in enumerate(track.order)}
    for i in range(H):
        for j in range(W):
            ch = track.rows[i][j]
            colour = TILE.get(ch, TILE["."])
            if (i, j) in idx:
                k = idx[(i, j)]
                label = {"S": "🏁", "b": "⚡", "j": "⤴", "L": "⤵"}.get(ch, k if numbers else None)
                cv.paint(i, j, colour, label, "000000", size=7 if isinstance(label, int) else 11)
            else:
                cv.paint(i, j, colour, "🔥" if ch == "~" else None)
    cv.outline("404040")
    return cv


def build(seed: int = 5, outdir: str | Path = "out/grid_prix"):
    case = make_case(seed)
    d = case.ctx.data
    b = CaseBuilder(case)

    ts = b.data_sheet("Tracks", gridlines=False, tab_colour="548235")
    ts.cell(1, 2, "THE TRACKS – numbers are cell numbers along the lap (🏁 = cell 0). Laps run in increasing cell order.") \
        .font = Font(bold=True, size=12)
    for k, t in enumerate(TRACKS):
        top = 4 + k * 13
        ts.cell(top - 1, 2, f"{t.name} – {t.n} cells per lap").font = Font(bold=True, size=11)
        cv = draw_track(ts, t, top, 2)
    lg = Legend().add("road", fill_hex=TILE["r"]).add("sand", fill_hex=TILE["s"]).add("ice", fill_hex=TILE["i"]) \
        .add("boost pad", "⚡", TILE["b"]).add("ramp / landing", "⤴", TILE["j"]).add("lava (not track)", "🔥", TILE["~"]) \
        .add("start / finish = cell 0", "🏁", TILE["S"])
    cv.legend(lg, top=4, left=24)

    td = b.data_sheet("Track data", tab_colour="A9D08E")
    for k, t in enumerate(TRACKS):
        left = 2 + k * 6
        sheets.set_widths(td, {left: 6, left + 1: 6, left + 2: 6, left + 3: 9})
        td.cell(1, left, t.name).font = Font(bold=True)
        sheets.write_table(td, 2, left, ["Cell", "Row", "Col", "Surface"],
                           [(c, i + 1, j + 1, s if s != "S" else "start") for c, ((i, j), s) in enumerate(zip(t.order, t.surface))],
                           name=t.name.replace(" ", ""))
    td.cell(1, 20, "Surfaces: r road, s sand, i ice, b boost, j ramp, L landing.").font = Font(italic=True, size=9)

    rs = b.data_sheet("Racers", gridlines=False, tab_colour="7030A0")
    rs.cell(1, 2, "THE RACERS").font = Font(bold=True, size=14)
    sheets.set_widths(rs, {1: 2, 2: 5, 3: 15, 4: 8, 5: 7, 6: 7, 7: 7, 8: 58})
    for k, h in enumerate(["#", "Racer", "Initial", "Top", "Accel", "Grip", "Trick"]):
        c = rs.cell(3, 2 + k, h); c.font = Font(bold=True, color="FFFFFF"); c.fill = fill("305496")
    for k, r in enumerate(RACERS, start=1):
        row = 3 + k
        rs.row_dimensions[row].height = 30
        rs.cell(row, 2, k)
        rs.cell(row, 3, f"{r.icon} {r.name}").font = Font(size=14, bold=True)
        for j, v in enumerate([r.initial, r.top, r.acc, r.grip, r.describe()]):
            rs.cell(row, 4 + j, v).alignment = Alignment(vertical="center", wrap_text=True)
    sheets.add_name(b.wb, "RacerTable", rs, "$B$4:$H$11")

    gs = b.data_sheet("Grids", tab_colour="C00000")
    sheets.set_widths(gs, {1: 2, 2: 16})
    sheets.write_table(gs, 2, 2, ["Race", *[f"Slot {k}" for k in range(1, 9)]],
                       [(t.name, *g) for t, g in zip(TRACKS, d["grids"])], name="Grids")

    @b.solution
    def worked(b: CaseBuilder):
        rp = b.solution_sheet("Race replays", "Every race tick by tick: each racer's distance d at the end of each "
                              "tick (the model players must build), with a position chart per race. Use it to "
                              "find the exact tick where a player's simulation first diverges.")
        col = 2
        for k, (t, rr) in enumerate(zip(TRACKS, d["results"])):
            rp.cell(1, col, f"{t.name}: {'-'.join(rr.order)}").font = Font(bold=True, color="C00000")
            grid = list(rr.history[0].keys())
            rows = [(tk, *[snap[i][0] for i in grid]) for tk, snap in enumerate(rr.history, start=1)]
            sheets.write_table(rp, 2, col, ["Tick", *[f"{BY[i].icon}{i}" for i in grid]], rows, as_excel_table=False)
            ch = LineChart(); ch.title = t.name; ch.y_axis.title = "distance d"; ch.x_axis.title = "tick"
            ch.add_data(Reference(rp, min_col=col + 1, max_col=col + 8, min_row=2, max_row=2 + len(rows)), titles_from_data=True)
            ch.height, ch.width = 7.5, 13
            rp.add_chart(ch, f"{sheets.col(col)}{len(rows) + 5}")
            col += 11
        st = b.solution_sheet("Standings", "Points per race and the championship table with tie-breaks applied.")
        sheets.set_widths(st, {2: 14})
        pts = {ini: [POINTS[rr.order.index(ini)] for rr in d["results"]] for ini in BY}
        sheets.write_table(st, 2, 2, ["Racer", *[t.name for t in TRACKS], "Total"],
                           [(f"{BY[i].icon} {BY[i].name}", *pts[i], p) for i, p in d["champ"]], name="SolStandings")

    return b, b.save(Path(outdir) / "grid_prix.xlsx")


def race_gif(track, res, out, px=26, every=1):
    """Animated GIF of a race: emoji racers moving around the track."""
    from PIL import Image, ImageDraw
    from excelcase.render import _emoji_img, _font
    H, W = len(track.rows), len(track.rows[0])
    base = Image.new("RGB", (W * px, H * px + 30), "white")
    dr = ImageDraw.Draw(base)
    for i in range(H):
        for j in range(W):
            hexc = TILE.get(track.rows[i][j], TILE["."])
            dr.rectangle([j * px, i * px + 30, (j + 1) * px - 1, (i + 1) * px + 29], fill=tuple(int(hexc[k:k + 2], 16) for k in (0, 2, 4)))
    frames = []
    for tk, snap in enumerate(res.history[::every], start=1):
        fr = base.copy(); fd = ImageDraw.Draw(fr)
        fd.text((6, 6), f"{track.name} – tick {tk * every}", fill="black", font=_font(16, True))
        occupied = {}
        for ini, (dist, _) in snap.items():
            cell = track.order[max(dist, 0) % track.n] if dist < 3 * track.n else track.order[0]
            k = occupied.get(cell, 0); occupied[cell] = k + 1
            em = _emoji_img(BY[ini].icon, px - 4)
            if em:
                fr.paste(em, (cell[1] * px + 2 + k * 5, cell[0] * px + 32 - k * 5), em)
        frames.append(fr)
    frames += [frames[-1]] * 8
    frames[0].save(out, save_all=True, append_images=frames[1:], duration=260, loop=0)
    return out


if __name__ == "__main__":
    from excelcase import render, validate
    seed = int(sys.argv[1]) if len(sys.argv) > 1 else 5
    builder, paths = build(seed)
    print(validate.full_check(builder, paths, make_case=make_case, formulas=False))
    out = Path(paths["player"]).parent
    render.render_sheet(paths["player"], out / "tracks.png", sheet="Tracks", cell_range="A1:AB40", scale=1.3)
    render.render_sheet(paths["player"], out / "racers.png", sheet="Racers", cell_range="A1:H12", scale=1.5)
    d = builder.case.ctx.data
    race_gif(TRACKS[2], d["results"][2], out / "volcano_race.gif")
    race_gif(TRACKS[1], d["results"][1], out / "glacier_race.gif")
    print({k: v["answer"] for k, v in builder.case.answer_key().items()})
