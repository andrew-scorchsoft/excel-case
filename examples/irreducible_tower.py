"""Example 5 - "The Irreducible Tower" (Wolfram's computational irreducibility as a game).

A machine called the Builder adds one floor per tick. Each floor is a row of lights, made from the floor below
by an elementary cellular automaton (Wolfram code 0–255). Its motto: "There is no faster way to know
than to build." Some zones agree with it (Rule 30 is computationally irreducible: you must take the
stairs). Others hide *pockets of reducibility* (lifts): conservation laws, free-flow shifts, Pascal's
triangle mod 2 (Lucas' theorem) and the inevitable periodicity of finite worlds. The skill being
tested is telling stairs from lifts.

    python examples/irreducible_tower.py [seed]
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font

from excelcase import Case, CaseBuilder, ComplexityReport, GridCanvas, assert_forces_approach, generators as gen, sheets
from excelcase.automata import checksum, find_cycle, floor_at, is_free_flow_184, lucas_lit, rotate, rule_table, run, step
from excelcase.complexity import Approach
from excelcase.styles import fill

W = 63                         # tower width (cells per floor), wraps around
STAIR_FLOORS = 100
CROWN_W = 15
BIG_TRAFFIC = 10 ** 12
BIG_CROWN = 10 ** 14          # 15 digits: Excel keeps only 15 significant digits (panel catch)
L1_RULES = [45, 57, 73, 105, 106, 124, 137, 147, 169, 193, 210, 225]
MYSTERY_RULES = [18, 22, 26, 41, 45, 54, 57, 60, 62, 73, 75, 86, 89, 101, 105, 106, 110, 122, 124, 126,
                 129, 131, 135, 137, 146, 147, 149, 150, 153, 161, 165, 169, 182, 193, 195, 225]
LIT = {"stairs": "FFC000", "plaque": "A9D18E", "traffic": "5B9BD5", "lift": "FF66CC", "crown": "B4A7D6"}


def bits_row(r, n, p=0.5):
    return [1 if r.random() < p else 0 for _ in range(n)]


def generate(seed: int) -> dict:
    r = gen.rng(seed)
    d = {}
    # Zone A: the stairwell, Rule 30 from one lit cell
    s0 = [0] * W; s0[W // 2] = 1
    d["stairs"] = run(s0, 30, STAIR_FLOORS)
    # Zone B: worn plaque, all 8 neighbourhoods present on the shown floor
    while True:
        rule = r.choice(MYSTERY_RULES)
        row = bits_row(r, W)
        nb = {4 * row[(i - 1) % W] + 2 * row[i] + row[(i + 1) % W] for i in range(W)}
        mirrored = sum(rule_table(rule)[4 * (n & 1) + (n & 2) + (n >> 2)] << n for n in range(8))
        # the data must *test* the bit-order and mirroring rules: reject palindromic / mirror-symmetric rules
        if len(nb) == 8 and int(format(rule, "08b")[::-1], 2) != rule and mirrored != rule:
            break
    d["mystery_rule"], d["mystery_floor"] = rule, r.randint(500, 900)
    # L1's decoding drill uses a seeded, unfamous rule (gamer: "Rule 110 = 01101110" is public knowledge)
    d["l1_rule"] = r.choice([q for q in L1_RULES if q != rule])
    # bonus: a seeded column read over floors where the wrap has already reached it (not OEIS A051023)
    d["dice_col"] = r.choice([c for c in range(6, 59) if abs(c - 32) >= 8])
    d["mystery_rows"] = run(row, rule, 40)          # [shown floor, shown+1, ...]
    # Zone C: traffic decks (Rule 184), density ~0.4, ring
    while True:
        t0 = bits_row(r, W, 0.4)
        if 20 <= sum(t0) <= 28:
            break
    d["traffic0"] = t0
    cur, ff = t0, 0
    while not is_free_flow_184(cur):
        cur, ff = step(cur, 184), ff + 1
    d["traffic_free_floor"], d["traffic_free_state"] = ff, cur
    # Zone D: the Sierpinski lift - probes (floor, offset) with floors up to ~2^44
    probes = []
    for pid in range(1, 201):
        t = r.randint(10 ** 9, 2 ** 44)
        if r.random() < 0.5:                       # a lit probe: k a sub-mask of t
            k = sum(1 << b for b in range(t.bit_length()) if (t >> b) & 1 and r.random() < 0.5)
        else:
            k = r.randint(0, t)
        x = 2 * k - t + (1 if r.random() < 0.15 else 0)   # some wrong-parity probes
        probes.append((pid, t, x))
    d["probes"] = probes
    d["lift_floor"] = r.randint(10 ** 8, 10 ** 9)
    # Zone E: the clockwork crown - Rule 30 on a 15-cell ring, cycle must be findable in ~2,000 floors
    while True:
        c0 = bits_row(r, CROWN_W)
        mu, lam = find_cycle(c0, 30)
        # forgetting the lead-in must actually matter (target index must fall before the loop starts)
        if 150 <= mu + lam <= 2000 and lam >= 300 and mu >= 20:
            break
    d["crown0"], d["crown_mu"], d["crown_lam"] = c0, mu, lam
    # pick the target just above 10^15 so its residue lands *before* the loop starts: then forgetting the
    # lead-in (target MOD cycle) is genuinely wrong, which the wrong-answer map verifies
    d["crown_target"] = BIG_CROWN + ((r.randint(1, mu - 1) - BIG_CROWN) % lam)
    return d


def traffic_at(d, T):
    ff, st = d["traffic_free_floor"], d["traffic_free_state"]
    if T <= ff:
        return run(d["traffic0"], 184, T)[-1]
    return rotate(st, T - ff)


def make_case(seed: int = 30) -> Case:
    d = generate(seed)
    stairs = d["stairs"]
    case = Case(
        title="The Irreducible Tower", seed=seed, time_limit_minutes=45,
        tagline="Take the stairs where you must. Take the lift where you can.",
        hook="The Builder says there is no faster way to know floor one trillion than to build every floor "
             "beneath it. It is right about some floors and badly wrong about others.",
        story=("In the desert stands a tower that builds itself: the Builder adds one floor per tick, forever. Each "
               "floor is a row of lights, and every light is decided only by the three lights beneath it (below-left, "
               "below, below-right), following the rule number on the zone's plaque. That's Wolfram's code for the "
               "256 'elementary cellular automata'.\n\n"
               "Carved over the door is the Builder's motto: THERE IS NO FASTER WAY TO KNOW THAN TO BUILD. Sometimes "
               "that's true: some rules are computationally irreducible, and the only way up is the stairs. But "
               "some zones hide lifts: patterns, laws and repetitions that let you jump a trillion floors in one "
               "formula. The tower's owners want readings from floors nobody will ever build. Your job is to know "
               "which zones have lifts.\n\n"
               "The Tower sheet is the Stairwell, ready for you to build. The Skyline sheet shows small sketches of "
               "four rules. The Zones sheet holds the starting floors of the other zones, and the Probes sheet holds "
               "the lift's sensor readings."),
        mission=["Learn the Builder's rule code and build the Stairwell (Rule 30) floor by floor on the Tower sheet.",
                 "Read a worn plaque: work out which rule turned one floor into the next.",
                 "Predict floors far too high to build in three zones: the Traffic Decks, the Sierpinski Lift and the "
                 "Clockwork Crown. Find the shortcut each zone hides.",
                 "Report every reading as a checksum: add up the column numbers (1–63) of the lit cells on that floor."],
        rules=[
            "Wolfram code: number the patterns of three lights (below-left, below, below-right) as n = 4·L + 2·C + R, "
            "from 0 (□□□) to 7 (■■■). The new light is ON exactly when bit n of the rule number is 1, i.e. "
            "BITAND(rule, 2^n) > 0. Example: Rule 30 = 00011110 in binary, so pattern 001 (n = 1) turns ON and 111 "
            "(n = 7) turns OFF.",
            "Floor 0 is the given starting floor. Floor f+1 is computed from floor f.",
            "Checksum of a floor = the sum of the column numbers of its lit cells. Columns are numbered 1 to 63, "
            "or 1 to 15 in the Crown.",
        ],
        epilogue=("On the roof there's a single plaque, newer than the rest: RULE 110: UNIVERSAL. Underneath, someone "
                  "has scratched: 'which means no lift will ever reach the top. See you in Season 2.'"))
    case.ctx.data.update(d)
    case.ctx.extra["checksum"] = checksum

    # ---------------- L1: the Builder's code ----------------
    l1 = case.level(1, "The Builder's code", "Decode the rule numbers and start building the Stairwell.", points=60,
                    story_beat="The ground floor of the Stairwell has a single light on, in the middle (column 32). "
                               "The plaque says 30.",
                    breadcrumb="Three floors up, the pattern is already lopsided. Rule 30 does not do symmetry.")
    R1 = d["l1_rule"]
    l1.q("L1Q1", f"Write Rule {R1}'s outputs for the patterns 111, 110, 101, 100, 011, 010, 001, 000, in that order, "
                 "as an 8-character string of 0s and 1s.",
         lambda c: format(R1, "08b"), answer_type="text", answer_space=256,
         example="Rule 30 gives 00011110.",
         explanation=f"Rule {R1} in binary is {format(R1, '08b')}. The pattern 111 is bit 7, the most significant, so it comes first.",
         misreadings={"reversed bit order": lambda c: format(R1, "08b")[::-1]},
         excel_formula=f'DEC2BIN({R1},8)')
    l1.q("L1Q2", "What is the checksum of Stairwell floor 5?", lambda c: checksum(stairs[5]),
         example=f"floor 1 lights columns 31, 32 and 33, so its checksum is {checksum(stairs[1])}; floor 2 is {checksum(stairs[2])}.",
         explanation="Build floors 1–5 from the rule. Each light reads the three lights below it.",
         misreadings={"rule bits reversed": lambda c: checksum(run(stairs[0], int(format(30, '08b')[::-1], 2), 5)[-1]),
                      "Rule 30 mirrored (L and R swapped)": lambda c: checksum(run(stairs[0], 86, 5)[-1])})

    # ---------------- L2: the stairwell ----------------
    l2 = case.level(2, "The stairwell", "Build all 100 floors of the Stairwell on the Tower sheet.", points=120,
                    rules=["Floors wrap around: the left neighbour of column 1 is column 63, and the right neighbour "
                           "of column 63 is column 1."],
                    story_beat="Rule 30 has been studied for forty years, and nobody has found a shortcut. Its centre "
                               "column is random enough that it was once used as a random-number generator. Up the stairs you go.",
                    breadcrumb="Somewhere above you, a plaque has been scratched almost clean. Only two floors of its "
                               "zone are still lit.")
    nowrap = run(stairs[0], 30, STAIR_FLOORS, wrap=False)
    l2.q("L2Q1", "What is the checksum of floor 100?", lambda c: checksum(stairs[100]),
         example=f"checkpoint: floor 20's checksum is {checksum(stairs[20])} and floor 50's is {checksum(stairs[50])}.",
         explanation="Copy one wrap-aware formula across 63 columns and up 100 floors. The wrap matters from about "
                     "floor 31, when the pattern reaches the edges.",
         misreadings={"no wrap-around (edges are dark)": lambda c: checksum(nowrap[100]),
                      "off by one floor (floor 99)": lambda c: checksum(stairs[99])})
    l2.q("L2Q2", "How many lights are on in total across floors 1–100?", lambda c: sum(map(sum, stairs[1:])),
         explanation="SUM over the whole built block, excluding floor 0.",
         misreadings={"including floor 0": lambda c: sum(map(sum, stairs)),
                      "no wrap-around": lambda c: sum(map(sum, nowrap[1:]))})

    # ---------------- L3: the worn plaque ----------------
    mr, mrows = d["mystery_rule"], d["mystery_rows"]
    F = d["mystery_floor"]
    l3 = case.level(3, "The worn plaque", f"The Zones sheet shows floors {F} and {F + 1} of a zone whose plaque is "
                    "unreadable. Work out its rule, then keep building.", points=150,
                    story_beat="Two floors, 63 lights each. Every pattern of three lights below appears at least "
                               "once, so the rule is fully determined. You just have to read it.",
                    breadcrumb="Below the worn zone you hear engines: the Traffic Decks, where lights move like cars.")
    l3.q("L3Q1", "What is the worn plaque's rule number (0–255)?", lambda c: mr, answer_space=256,
         explanation=lambda c: (f"For each n = 4L+2C+R seen on floor {F}, read the light above it on floor {F + 1}; "
                                f"rule = Σ out(n)·2^n = {mr} ({format(mr, '08b')})."),
         misreadings={"bits read in reverse order": lambda c: int(format(mr, "08b")[::-1], 2),
                      "neighbourhood mirrored (n = 4R+2C+L)": lambda c: sum(
                          rule_table(mr)[4 * (n & 1) + (n & 2) + (n >> 2)] << n for n in range(8))})
    l3.q("L3Q2", f"Using that rule, what is the checksum of floor {F + 40}?", lambda c: checksum(mrows[40]),
         example=f"checkpoint: floor {F + 2} has checksum {checksum(mrows[2])}.",
         explanation="Build 39 more floors from the given floer with the rule from L3Q1.".replace("floer", "floor"))

    # ---------------- L4: the traffic decks ----------------
    t0 = d["traffic0"]
    l4 = case.level(4, "The traffic decks", "The Traffic Decks follow Rule 184. Their floor 0 is on the Zones sheet. "
                    "Predict floors far beyond anything you could build.", points=180,
                    rules=["Big numbers in Excel: BITAND works up to 2^48 (all floors here fit); DEC2BIN only up to 511 "
                           "(use it for rule numbers, not floors); MOD can fail on huge values, so n − d·INT(n/d) is the "
                           "safe remainder."],
                    story_beat="Read Rule 184 as traffic: a lit cell is a car, and each floor every car moves one "
                               "cell right if the cell ahead is empty. Jams form, then dissolve...",
                    breadcrumb="Past the traffic, a glass lift climbs a wall covered in triangles inside triangles.")
    total = sum(t0) * (10 ** 6 + 1)
    l4.q("L4Q1", "How many lights are on in total across floors 0 to 1,000,000?", lambda c: total,
         example=f"floor 0's checksum is {checksum(t0)} and floor 3's is {checksum(run(t0, 184, 3)[-1])}.",
         explanation=("Rule 184 conserves cars: a car moves or waits, but never appears or vanishes. Every floor has "
                      f"{sum(t0)} lights, so the total is {sum(t0)} × 1,000,001. That's the first lift."),
         misreadings={"forgot floor 0 (×1,000,000)": lambda c: sum(t0) * 10 ** 6})
    l4.q("L4Q2", f"What is the checksum of floor {BIG_TRAFFIC:,}?", lambda c: checksum(traffic_at(d, BIG_TRAFFIC)),
         example=f"checkpoint: floor 100 has checksum {checksum(traffic_at(d, 100))}.",
         explanation=lambda c: (f"Fewer than half the cells are cars, so the jams dissolve. From floor "
                                f"{d['traffic_free_floor']} on, no car is directly behind another, and the whole floor just "
                                f"shifts one cell right per floor. So floor 10^12 = floor {d['traffic_free_floor']} "
                                f"rotated by (10^12 − {d['traffic_free_floor']}) MOD 63 cells. That's the second lift."),
         misreadings={"rotate the wrong way": lambda c: checksum(rotate(d["traffic_free_state"], -(BIG_TRAFFIC - d["traffic_free_floor"]))),
                      "rotate from floor 0 (ignoring the jam)": lambda c: checksum(rotate(t0, BIG_TRAFFIC))})

    # ---------------- L5: the Sierpinski lift ----------------
    pr = d["probes"]
    lit_ids = [pid for pid, t, x in pr if lucas_lit(t, x)]
    LF = d["lift_floor"]
    l5 = case.level(5, "The Sierpinski lift",
                    "Decide which of the 200 lift sensors (Probes sheet) are lit, on floors far too high to build.",
                    points=220,
                    rules=["The Lift zone follows Rule 90 and grows from a single lit cell on a row with no edges (it "
                           "never wraps).",
                           "A sensor is (floor, offset): offset x counts cells from that first light (negative = left)."],
                    story_beat="Rule 90 lights a cell when exactly one of its two diagonal neighbours below is lit. "
                               "The lift engineer left a note, which you can check on your own small builds: "
                               "\"floor t + 2^k looks like floor t copied twice, once shifted 2^k left and once 2^k "
                               "right, with any overlap cancelling out\" (for any t and any power of two 2^k). Worked check: floor 1 is "
                               "lit at −1 and +1; floor 1 + 2 = 3 is that copied 2 left (−3, −1) and 2 right (1, 3), "
                               "so floor 3 is lit at −3, −1, 1, 3. Build floors 0–8 yourself and you'll see it hold.",
                    breadcrumb="At the very top, a crown of 15 lights spins in a ring. It has been spinning for a "
                               "very long time.")
    l5.q("L5Q1", "Add up the sensor IDs of every probe that is lit.", lambda c: sum(lit_ids),
         example=(f"sensor (floor 4, offset 4) is {'lit' if lucas_lit(4, 4) else 'dark'} and (floor 4, offset 0) is "
                  f"{'lit' if lucas_lit(4, 0) else 'dark'}. On floor 3 the lit offsets are "
                  f"{', '.join(str(x) for x in range(-3, 4) if lucas_lit(3, x))}."),
         explanation=("Apply the engineer's note to the binary digits of the floor: starting from the single light, each "
                      "1-bit 2^j of t copies the pattern to ±2^j. So cell (t, x) is lit iff x is a sum of ±2^j over "
                      "t's 1-bits, i.e. t + x is even and k = (t + x)/2 uses only t's 1-bits: BITAND(k, t) = k "
                      "(equivalently BITAND(k, t − k) = 0). No outside maths is needed: this is the note applied "
                      "once per bit. (Mathematicians know it as Pascal's triangle mod 2 and Lucas' theorem.)"),
         solution_formula="SUM(FILTER(Probes[ID], ISEVEN(t+x) * (ABS(x)<=t) * (BITAND((t+x)/2, (t-x)/2)=0)))",
         misreadings={"parity check forgotten": lambda c: sum(pid for pid, t, x in pr
                                                              if abs(x) <= t and ((t + x) // 2 & (t - (t + x) // 2)) == 0)})
    kk_sum = lambda t: sum((t + x) // 2 for x in range(-t, t + 1, 2) if lucas_lit(t, x)) if t < 4096 else \
        t * 2 ** (bin(t).count("1") - 1)
    l5.q("L5Q2", f"On Lift floor {LF:,}, number each lit cell by k = (floor + offset) / 2. Add up k over every lit cell.",
         lambda c: kk_sum(LF),
         example=f"floor 6 has lit offsets −6, −2, 2 and 6, so k = 0, 2, 4, 6 and the total is 12.",
         explanation=lambda c: (f"From the engineer's note, each 1-bit 2^j of the floor number contributes ±2^j to the "
                                f"offset, so the lit k are exactly the sub-masks of t. There are 2^(number of 1-bits), "
                                f"and each bit is 'on' in half of them, so Σk = t × 2^(ones − 1) = {kk_sum(LF):,}."),
         misreadings={"Σ offsets instead of k": lambda c: 0, "count of lit cells": lambda c: 2 ** bin(LF).count("1")})

    # ---------------- L6: the clockwork crown ----------------
    c0, mu, lam = d["crown0"], d["crown_mu"], d["crown_lam"]
    l6 = case.level(6, "The clockwork crown", "The Crown is Rule 30 again, on a ring of just 15 cells (wrap-around). "
                    "Its floor 0 is on the Zones sheet.", points=270,
                    story_beat="Rule 30 is irreducible, so no formula jumps ahead. But the Crown has only 2^15 possible "
                               "floors. Sooner or later it must repeat one, and from then on it loops forever.",
                    breadcrumb="")
    l6.q("L6Q1", "Eventually the Crown shows a floor it has shown before. What is the number of the first floor that "
                 "repeats an earlier floor?", lambda c: mu + lam,
         example="a toy 4-cell ring 1000 under Rule 30 goes 1000 → 1101 → 0001 → 1011 → … and loops "
                 "after a few floors. Your ring is much longer.",
         explanation=lambda c: (f"Build floors and look up each floor's pattern (as a 15-character string) among "
                                f"earlier floors. Floor {mu + lam} is the first repeat (of floor {mu}), so after a "
                                f"{mu}-floor lead-in the Crown loops every {lam} floors. Stairs, then a lift."),
         misreadings={"cycle length instead of the floor": lambda c: lam,
                      "the earlier floor it matches": lambda c: mu,
                      "off by one (last new floor)": lambda c: mu + lam - 1})
    CT = d["crown_target"]
    l6.q("L6Q2", f"What is the checksum of Crown floor {CT:,}?", lambda c: checksum(floor_at(c0, 30, CT)),
         example=f"checkpoint: floor 1,000 has checksum {checksum(floor_at(c0, 30, 1000))}. The loop doesn't necessarily "
                 "start at floor 0: a few hundred lead-in floors may come first. (Tip: for MOD of very big numbers, "
                 "n − d·INT(n/d) always works; MOD can return #NUM! in some Excel versions.)",
         explanation=lambda c: (f"Floor {CT:,} = floor {mu} + (({CT:,} − {mu}) MOD {lam}) = floor "
                                f"{mu + (CT - mu) % lam}, which you already built. Careful: {CT:,} MOD {lam} = "
                                f"{CT % lam} lands *before* the loop starts, so you can't skip the lead-in."),
         misreadings={"forgot the lead-in (target MOD cycle)": lambda c: checksum(floor_at(c0, 30, CT % lam)),
                      "used the first-repeat floor as the cycle length": lambda c: checksum(
                          floor_at(c0, 30, mu + (CT - mu) % (mu + lam)))})

    # ---------------- bonus ----------------
    DC = d["dice_col"]
    centre = [stairs[f][DC - 1] for f in range(40, 71)]
    b = case.level(99, "Wolfram's dice", "Read Rule 30's randomness directly.", bonus=True, points=60)
    b.q("B1", f"Read the Stairwell's column {DC} on floors 40–70 (31 floors) as a binary number, with floor 40 as the "
              "most significant bit. What is it in decimal?", lambda c: int("".join(map(str, centre)), 2),
        example="three floors reading 1, 0, 1 (top bit first) would be 4 + 0 + 1 = 5.",
        explanation="BIN → decimal with SUMPRODUCT(bits, 2^(70 − floor)). Wrap-around matters by these floors, so "
                    "only a correct wrap-aware build gets it.",
        misreadings={"floor 40 as least significant bit": lambda c: int("".join(map(str, centre[::-1])), 2),
                     "no wrap-around": lambda c: int("".join(str(nowrap[f][DC - 1]) for f in range(40, 71)), 2),
                     "floors 41–71": lambda c: int("".join(str(stairs[f][DC - 1]) for f in range(41, 72)), 2)})

    case.cast = [("🏗️", "The Builder", "adds one floor per tick, forever, and insists there are no shortcuts"),
                 ("🛗", "The lift engineer", "left a note that says otherwise"),
                 ("🧑‍🔬", "You", "hired to read floors nobody will ever build")]
    case.glossary = {"Floor": "one row of 63 lights; floor f+1 is made from floor f by the zone's rule number.",
                     "Rule number": "0–255; its 8 binary digits say which 3-light patterns turn a light on.",
                     "Checksum": "add up the column numbers of the lit cells: one number per floor.",
                     "Loop (cycle)": "once a finite zone repeats a floor, it repeats the same floors forever."}
    case.codex = ("L5Q1", "D", 5, 6)          # big answer space (gamer: L6Q2's ~120 checksums leaked 1 in 5)
    case.icon, case.accent = "🏗️", "A0700A"
    case.finale = 'All answers in. The Builder pauses for the first time in a million ticks.'
    for _lv in case.levels:
        _lv.skills = {1: ['bit logic'], 2: ['simulation'], 3: ['rule inference'], 4: ['conservation', 'rotation'], 5: ['insight', 'bitwise'], 6: ['cycle detection'], 99: ['binary']}.get(_lv.number, [])
    case.design_notes = {
        "Concept": ("Stephen Wolfram's computational irreducibility as a game: some systems have no shortcut, and "
                    "you must simulate every step. Others hide 'pockets of reducibility'. The tower makes that "
                    "distinction literal: stairs (simulate) versus lifts (find the law). The headline skill is telling "
                    "which is which."),
        "Intended approach": [
            "L1–L2: one wrap-aware BITAND rule formula, filled across 63 columns and up 100 floors. The Tower sheet "
            "turns into Rule 30's chaotic triangle as you build it.",
            "L3: rule inference. Tabulate the 8 neighbourhoods on the old floor against the light above, then build 40 floors.",
            "L4: conservation (every floor has the same number of cars), then free flow (the whole floor shifts by 1): "
            "a rotation by (T − T0) MOD 63.",
            "L5: use the engineer's doubling note bit by bit: lit cells on floor t are ±2^j combinations of t's 1-bits, "
            "so lit iff BITAND((t+x)/2, t) = (t+x)/2. That's Lucas' theorem, rediscovered from the note without needing to know it.",
            "L6: cycle detection on a 15-cell ring (Floyd/Brent, or MATCH of TEXTJOIN'd floors), then MOD to fast-forward.",
        ],
        "Why it's designed this way": [
            "It's a direct contrast of an irreducible zone (Rule 30) with reducible zones, so players feel the "
            "difference between simulating and reasoning. That *is* Wolfram's thesis.",
            "Every reading is a checksum over a floor, or over IDs, which leaves thousands of plausible values. "
            "That's the panel's guessability rule from the start.",
            "The zones are independent (separate starting floors), so a slip in one zone can't zero another. The "
            "only chain is within L3, and it has a checkpoint.",
            "Each 'lift' level asks for a floor far beyond Excel's grid (10^12, 2^44, 10^14), so brute force "
            "isn't slow, it's impossible. Small checkpoints let players verify their law against real simulation first.",
            "The insights are learnable from the case itself: the Skyline sheet shows the Sierpinski triangle (the "
            "Pascal hint), the story frames 184 as traffic (conservation), and the Crown's 15 cells make 'it must "
            "repeat' visible.",
            "The automated wrong-answer map checks that the classic slips (no wrap, reversed bit order, mirrored "
            "neighbourhood, wrong rotation direction, forgetting the lead-in before the cycle) each give a distinct, wrong answer.",
        ],
        "Fair difficulty": [
            "Solvable with no outside knowledge (user brief): every shortcut follows from facts on the sheet. Conservation "
            "and free flow follow from the stated traffic rule; the Lift's bit rule follows from the engineer's note "
            "(stated and checkable on small builds); and 'a finite ring must repeat' is stated in the Crown story. "
            "Knowing Wolfram, Pascal or Lucas helps, but isn't required.",
            "Panel round 4 fixes: the 16-digit target floor (Excel truncates past 15 digits) is now 15 digits; the "
            "ambiguous 'start repeating' wording is gone; and examples no longer reveal the laws (the old 25 × 11 total "
            "and the 4/8 power-of-two hints).",
            "Every rule is on the Case sheet with a worked example (Rule 30 = 00011110). Wrap-around and floor "
            "numbering are stated, and so is the one zone that doesn't wrap.",
            "Each zone has a checkpoint floor computed by real simulation, so a player's 'lift' can be tested against "
            "their 'stairs' before trusting it.",
            "Knowing *what* to do (find a shortcut) isn't the same as finding it. The difficulty is discovering "
            "four different reducibility mechanisms in 30 minutes.",
        ],
        "Traps & alternative routes": [
            "Simulating Rule 184 or Rule 90 to the target floor is impossible (far beyond 1,048,576 rows), so there's "
            "no grind route to L4–L6.",
            "L6 *is* a grind-then-insight hybrid: about 2,000 floors × 15 cells is feasible, and the insight is "
            "noticing the loop.",
            "Anyone who knows Lucas' theorem has an advantage in L5. The Skyline sketch and the Pascal hint in the story "
            "are there so non-mathematicians can get there too.",
        ],
        "Research background": [
            "S. Wolfram, A New Kind of Science (2002): elementary CA, Wolfram codes, computational irreducibility, "
            "the Principle of Computational Equivalence, Rule 30 as a PRNG, Rule 110's universality (M. Cook, 2004).",
            "Rule 184 as a traffic model (a deterministic precursor of Nagel–Schreckenberg); car conservation and free-flow phases.",
            "Rule 90 = Pascal's triangle mod 2, via Lucas' theorem (1878) and Glaisher's count of odd binomial coefficients.",
            "Cycle detection in finite deterministic systems (Floyd's tortoise and hare; Brent, 1980).",
        ],
        "Difficulty curve": "L1 5 min · L2 build · L3 deduction · L4 two laws · L5 the big aha · L6 stairs then lift · Bonus binary.",
    }
    return case


def complexity_report() -> ComplexityReport:
    rep = ComplexityReport().add(
        Approach("simulate traffic to 10^12", formula_cells=BIG_TRAFFIC * W, ops=BIG_TRAFFIC * W),
        Approach("simulate lift to 2^44", formula_cells=2 ** 44 * 2 ** 45, ops=2 ** 44 * 2 ** 45),
        Approach("simulate crown to 10^14", formula_cells=BIG_CROWN * CROWN_W, ops=BIG_CROWN * CROWN_W),
        Approach("traffic: free-flow rotation", formula_cells=64 * W + W, ops=64 * W * 4),
        Approach("lift: Lucas per probe", formula_cells=200, ops=200 * 10),
        Approach("crown: cycle detection", formula_cells=2000 * CROWN_W + 2000, ops=2000 * 2000 // 2),
    )
    assert_forces_approach(rep, must_fail=["simulate traffic to 10^12", "simulate lift to 2^44", "simulate crown to 10^14"],
                           must_pass=["traffic: free-flow rotation", "lift: Lucas per probe", "crown: cycle detection"])
    return rep


# ---- workbook --------------------------------------------------------------------------
def lit_cf(ws, rng, colour, dark="1B1B2F"):
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=["1"], fill=fill(colour), font=Font(color=colour)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=["0"], fill=fill(dark), font=Font(color=dark)))


def paint_rows(ws, rows, top, left, colour, dark="1B1B2F", bottom_up=True, cell=1.0, height=None):
    """Static picture of a list of floors (floor 0 at the bottom)."""
    n = len(rows)
    height = height or sheets.square_row_height(cell)
    for k, row in enumerate(rows):
        rr = top + (n - 1 - k if bottom_up else k)
        ws.row_dimensions[rr].height = height
        for j, v in enumerate(row):
            ws.cell(rr, left + j).fill = fill(colour if v else dark)
    for j in range(len(rows[0])):
        ws.column_dimensions[sheets.col(left + j)].width = cell


def build(seed: int = 30, outdir: str | Path = "out/irreducible_tower"):
    case = make_case(seed)
    d = case.ctx.data
    b = CaseBuilder(case)

    # --- the Tower sheet: the player's building site (floor 0 at the bottom)
    tw = b.data_sheet("Tower", gridlines=False, tab_colour="FFC000")
    tw.cell(1, 2, "THE STAIRWELL – Rule 30. Floor 0 is at the bottom. Fill floors 1–100 with your rule formula "
                  "and watch the tower rise.").font = Font(bold=True, size=12)
    TOP, LEFT = 4, 3                                   # floor 100 at row TOP, floor 0 at row TOP+100
    floor_row = lambda f: TOP + STAIR_FLOORS - f
    tw.column_dimensions["A"].width = 2
    tw.column_dimensions["B"].width = 5
    for j in range(W):
        h = tw.cell(TOP - 1, LEFT + j, j + 1); h.font = Font(size=6, color="A6A6A6"); h.alignment = Alignment(horizontal="center")
        tw.column_dimensions[sheets.col(LEFT + j)].width = 1.4
    for f in range(STAIR_FLOORS + 1):
        rr = floor_row(f)
        tw.row_dimensions[rr].height = sheets.square_row_height(1.4)
        lab = tw.cell(rr, 2, f); lab.font = Font(size=6, color="A6A6A6")
        if f == 0:
            for j, v in enumerate(d["stairs"][0]):
                tw.cell(rr, LEFT + j, v)
    grid = f"{sheets.col(LEFT)}{TOP}:{sheets.col(LEFT + W - 1)}{TOP + STAIR_FLOORS}"
    lit_cf(tw, grid, LIT["stairs"])
    sheets.add_name(b.wb, "Stairwell", tw, f"${sheets.col(LEFT)}${TOP}:${sheets.col(LEFT + W - 1)}${TOP + STAIR_FLOORS}")
    tw.freeze_panes = f"C{TOP}"

    # --- Skyline: teaching sketches (static)
    sk = b.data_sheet("Skyline", gridlines=False, tab_colour="7030A0")
    sk.cell(1, 2, "SKYLINE – four rules, 32 floors each, floor 0 at the bottom. For inspiration only: none of these is one of your zones.").font = Font(bold=True, size=12)
    r = gen.rng(seed + 99)
    one = [0] * 65; one[32] = 1
    two = [0] * 65; two[20] = two[44] = 1          # NOT the Stairwell's start (red team: identical sketch leaked answers)
    sketches = [("Rule 30 from two lights", run(two, 30, 31, wrap=False), LIT["stairs"]),
                ("Rule 90 from one light", run(one, 90, 31, wrap=False), LIT["lift"]),
                ("Rule 184 from random traffic", run([1 if r.random() < 0.4 else 0 for _ in range(65)], 184, 31), LIT["traffic"]),
                ("Rule 110 from one light", run([0] * 64 + [1], 110, 31, wrap=False), LIT["plaque"])]
    for k, (title, rows, colour) in enumerate(sketches):
        left = 2 + k * 67
        sk.cell(3, left, title).font = Font(bold=True, size=10)
        paint_rows(sk, rows, 5, left, colour)

    # --- Zones: starting floors for the other zones
    zn = b.data_sheet("Zones", tab_colour="5B9BD5")
    sheets.set_widths(zn, {1: 2, 2: 46})
    F = d["mystery_floor"]
    rows_ = [(f"Worn plaque – floor {F}", d["mystery_rows"][0], LIT["plaque"]),
             (f"Worn plaque – floor {F + 1}", d["mystery_rows"][1], LIT["plaque"]),
             ("Traffic Decks (Rule 184) – floor 0", d["traffic0"], LIT["traffic"]),
             ("Clockwork Crown (Rule 30, 15-cell ring) – floor 0", d["crown0"], LIT["crown"])]
    zn.cell(2, 2, "Zone / floor").font = Font(bold=True)
    for j in range(W):
        zn.cell(2, 3 + j, j + 1).font = Font(size=7, color="7F7F7F")
        zn.column_dimensions[sheets.col(3 + j)].width = 3.0
    for k, (label, row, colour) in enumerate(rows_):
        rr = 3 + k * 2
        zn.cell(rr, 2, label).font = Font(bold=True, size=9)
        for j, v in enumerate(row):
            zn.cell(rr, 3 + j, v)
        lit_cf(zn, f"C{rr}:{sheets.col(2 + len(row))}{rr}", colour, dark="E7E6E6")
    for nm, rr, n in (("WornA", 3, W), ("WornB", 5, W), ("Traffic0", 7, W), ("Crown0", 9, CROWN_W)):
        sheets.add_name(b.wb, nm, zn, f"$C${rr}:${sheets.col(2 + n)}${rr}")
    zn.cell(11, 2, "Each zone's floor is one row, read left (column 1) to right; floor f+1 sits ABOVE floor f when "
                   "you build. Lit cells show as coloured; the cell values are 1 (on) and 0 (off).").font = Font(italic=True, size=9, color="7F7F7F")
    # rule-bit reference table (expert: saves everyone re-deriving the pattern order)
    zn.cell(13, 2, "Pattern n = 4L+2C+R").font = Font(bold=True, size=9)
    for n in range(8):
        zn.cell(13, 3 + n, n).font = Font(size=8, bold=True)
        zn.cell(14, 3 + n, "".join("■" if (n >> b) & 1 else "□" for b in (2, 1, 0))).font = Font(size=8)
        zn.cell(15, 3 + n, (30 >> n) & 1).font = Font(size=8)
    zn.cell(14, 2, "L C R below").font = Font(size=9)
    zn.cell(15, 2, "Rule 30's output (bit n)").font = Font(size=9)
    for j in range(8):
        zn.column_dimensions[sheets.col(3 + j)].width = 4.0

    # --- Probes
    pb = b.data_sheet("Probes", tab_colour="FF66CC")
    sheets.set_widths(pb, {1: 2, 2: 7, 3: 18, 4: 18})
    sheets.write_table(pb, 2, 2, ["ID", "Floor", "Offset"], d["probes"], name="Probes",
                       number_formats={"Floor": "#,##0", "Offset": "#,##0"})

    # ---------------- worked solution ----------------
    @b.solution
    def worked(b: CaseBuilder):
        # live rule formulas on the Tower: the solved tower IS the formula version
        for f in range(1, STAIR_FLOORS + 1):
            rr, below = floor_row(f), floor_row(f - 1)
            for j in range(W):
                L = sheets.col(LEFT + (j - 1) % W); C = sheets.col(LEFT + j); R = sheets.col(LEFT + (j + 1) % W)
                tw.cell(rr, LEFT + j, f"=IF(BITAND(30,2^(4*{L}{below}+2*{C}{below}+{R}{below}))>0,1,0)")
        tw.cell(2, 2, "Solution: every floor holds the rule formula =IF(BITAND(30, 2^(4L+2C+R))>0,1,0) with wrap-around.") \
            .font = Font(bold=True, color="C00000")

        tr = b.solution_sheet("Traffic solved", "Floors 0–80 of the Traffic Decks: the jams dissolve and then the "
                              "whole pattern drifts one cell per floor (free flow). That's the reducibility pocket "
                              "behind L4Q2. The red line marks the first free-flow floor.", gridlines=False)
        tr.cell(1, 2, "Traffic Decks, floors 0–80 (floor 0 at the bottom). Cars conserved; free flow from the red floor upward.") \
            .font = Font(bold=True, size=12)
        rows = run(d["traffic0"], 184, 80)
        paint_rows(tr, rows, 3, 3, LIT["traffic"], cell=1.4)
        ffr = 3 + 80 - d["traffic_free_floor"]
        tr.cell(ffr, 2, "free →").font = Font(bold=True, color="C00000", size=7)

        cr = b.solution_sheet("Crown cycle", "Every Crown floor up to the first repeat, with its 15-light pattern as "
                              "text and the earlier floor it matches. It shows the cycle detection behind L6 and "
                              "which floor 10^14 maps to.")
        sheets.set_widths(cr, {1: 2, 2: 8, 3: 20, 4: 11, 5: 14})
        mu, lam = d["crown_mu"], d["crown_lam"]
        states = run(d["crown0"], 30, mu + lam)
        first = {}
        rows = []
        for f, s in enumerate(states):
            key = "".join(map(str, s))
            rows.append((f, key, checksum(s), first.get(key, "")))
            first.setdefault(key, f)
        sheets.write_table(cr, 3, 2, ["Floor", "Pattern", "Checksum", "Repeats floor"], rows, name="SolCrown")
        cr.cell(1, 2, f"Cycle: floor {mu + lam} repeats floor {mu} → period {lam}. Target floor ≡ floor "
                      f"{mu + (d['crown_target'] - mu) % lam}.").font = Font(bold=True, color="C00000")

        lf = b.solution_sheet("Lift solved", "Rule 90 floors 0–63 next to Pascal's triangle mod 2, showing they are "
                              "identical. This is why Lucas' theorem (BITAND(k, t−k) = 0) answers L5 without simulating.",
                              gridlines=False)
        lf.cell(1, 2, "Rule 90 from one light (left) vs Pascal's triangle mod 2 (right), floors 0–31, floor 0 at the top here.").font = Font(bold=True, size=12)
        rows = run([0] * 32 + [1] + [0] * 32, 90, 31, wrap=False)
        paint_rows(lf, rows, 3, 2, LIT["lift"], bottom_up=False)
        from math import comb
        pas = [[1 if (abs(x) <= t and (t + x) % 2 == 0 and comb(t, (t + x) // 2) % 2) else 0 for x in range(-32, 33)] for t in range(32)]
        paint_rows(lf, pas, 3, 70, "FF9933", bottom_up=False)
        lf.cell(36, 2, "Cell (t, x) is lit ⇔ C(t, (t+x)/2) is odd ⇔ BITAND(k, t−k) = 0 (Lucas). Same picture, so same numbers.") \
            .font = Font(bold=True, size=11)

    return b, b.save(Path(outdir) / "irreducible_tower.xlsx")


if __name__ == "__main__":
    from excelcase import render, validate
    print(complexity_report().table(), "\n")
    from excelcase.event import seed_from_argv
    seed = seed_from_argv(sys.argv, 30)
    builder, paths = build(seed)
    print(validate.full_check(builder, paths, make_case=make_case, formulas=True))
    out = Path(paths["player"]).parent
    render.render_sheet(paths["player"], out / "skyline.png", sheet="Skyline", scale=1.6)
    render.render_sheet(paths["player"], out / "zones.png", sheet="Zones", cell_range="A1:BM11", scale=1.4)
    print({k: v["answer"] for k, v in builder.case.answer_key().items()})
