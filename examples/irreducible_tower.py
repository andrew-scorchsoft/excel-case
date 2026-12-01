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
EXCEL_MAX = 10 ** 15          # answers must stay below this: 15 digits is all Excel shows (and all an answer box takes)
DICE_FLOORS = (40, 70)        # bonus: the Stairwell floors read as one binary number
L1_RULES = [45, 57, 73, 105, 106, 124, 137, 147, 169, 193, 210, 225]
MYSTERY_RULES = [18, 22, 26, 41, 45, 54, 57, 60, 62, 73, 75, 86, 89, 101, 105, 106, 110, 122, 124, 126,
                 129, 131, 135, 137, 146, 147, 149, 150, 153, 161, 165, 169, 182, 193, 195, 225]
LIT = {"stairs": "FFC000", "plaque": "A9D18E", "traffic": "5B9BD5", "lift": "FF66CC", "crown": "B4A7D6"}


def bits_row(r, n, p=0.5):
    return [1 if r.random() < p else 0 for _ in range(n)]


def column_reading(rows, col, first, last):
    """Column `col` (1-based) on floors first..last as a binary number, floor `first` = most significant bit."""
    return int("".join(str(rows[f][col - 1]) for f in range(first, last + 1)), 2)


def dice_readings(stairs, nowrap, col):
    """The bonus answer for one column, followed by what each classic slip would give instead."""
    a, b = DICE_FLOORS
    key = column_reading(stairs, col, a, b)
    return [key, int(format(key, f"0{b - a + 1}b")[::-1], 2), column_reading(nowrap, col, a, b),
            column_reading(stairs, col, a + 1, b + 1)]


def crown_target(r, c0, mu, lam, tries=60):
    """A 15-digit Crown floor whose residue lands in the lead-in, so that forgetting the lead-in is wrong. The
    checksums of the true floor and of both classic slips must all differ (they are only 0-120, so a chance
    tie is common: about 1 seed in 15 used to produce a case where a wrong method scored)."""
    for _ in range(tries):
        ct = BIG_CROWN + ((r.randint(1, mu - 1) - BIG_CROWN) % lam)
        readings = {checksum(floor_at(c0, 30, n)) for n in (ct, ct % lam, mu + (ct - mu) % (mu + lam))}
        if len(readings) == 3:
            return ct
    return None


def generate(seed: int) -> dict:
    r = gen.rng(seed)
    d = {}
    # Zone A: the stairwell, Rule 30 from one lit cell
    s0 = [0] * W; s0[W // 2] = 1
    d["stairs"] = run(s0, 30, STAIR_FLOORS)
    d["stairs_nowrap"] = run(s0, 30, STAIR_FLOORS, wrap=False)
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
    cands = [c for c in range(6, 59) if abs(c - 32) >= 8]
    col = r.choice(cands)
    # ... and only where the reading really tests the rules: on columns 40-52 the wrap has not yet changed
    # anything by floor 70, so a build with dark edges scored full marks (and 1 seed in 3 failed validation).
    # One draw either way, so the rest of the seeded data does not move.
    good = [c for c in cands if len(set(dice_readings(d["stairs"], d["stairs_nowrap"], c))) == 4]
    d["dice_col"] = col if col in good else good[cands.index(col) % len(good)]
    d["mystery_rows"] = run(row, rule, 40)          # [shown floor, shown+1, ...]
    # Zone C: traffic decks (Rule 184), density ~0.4, ring
    while True:
        t0 = bits_row(r, W, 0.4)
        if not 20 <= sum(t0) <= 28:
            continue
        cur, ff = t0, 0
        while not is_free_flow_184(cur):
            cur, ff = step(cur, 184), ff + 1
        # the reading must test the method: rotating the wrong way, or rotating floor 0 as if there had never
        # been a jam, has to give a different checksum (a chance tie used to slip through for some seeds)
        shift = (BIG_TRAFFIC - ff) % W
        if len({checksum(rotate(cur, shift)), checksum(rotate(cur, -shift)), checksum(rotate(t0, BIG_TRAFFIC))}) == 3:
            break
    d["traffic0"] = t0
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
    while True:                                    # L5Q2's answer t x 2^(ones-1) must fit in 15 digits
        d["lift_floor"] = r.randint(10 ** 8, 10 ** 9)
        if d["lift_floor"] * 2 ** (bin(d["lift_floor"]).count("1") - 1) < EXCEL_MAX:
            break
    # Zone E: the clockwork crown - Rule 30 on a 15-cell ring, cycle must be findable in ~2,000 floors
    while True:
        c0 = bits_row(r, CROWN_W)
        mu, lam = find_cycle(c0, 30)
        # forgetting the lead-in must actually matter (target index must fall before the loop starts)
        if not (150 <= mu + lam <= 2000 and lam >= 300 and mu >= 20 and mu != lam):
            continue
        # pick the target just above 10^14 so its residue lands *before* the loop starts: then forgetting the
        # lead-in (target MOD cycle) is genuinely wrong, which the wrong-answer map verifies
        target = crown_target(r, c0, mu, lam)
        if target:
            break
    d["crown0"], d["crown_mu"], d["crown_lam"], d["crown_target"] = c0, mu, lam, target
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
               "256 'elementary cellular automata' (you need nothing about them beyond the rules on this sheet).\n\n"
               "Carved over the door is the Builder's motto: THERE IS NO FASTER WAY TO KNOW THAN TO BUILD. Sometimes "
               "that's true: some rules are 'computationally irreducible' (nobody knows a shortcut formula), and the "
               "only way up is the stairs. But "
               "some zones hide lifts: patterns, laws and repetitions that let you jump a trillion floors in one "
               "formula. The tower's owners want readings from floors nobody will ever build. Your job is to know "
               "which zones have lifts.\n\n"
               "The Tower sheet is the Stairwell, ready for you to build. The Skyline sheet shows small sketches of "
               "four rules. The Zones sheet holds the starting floors of the other zones, and the Probes sheet lists "
               "the lift's 200 sensors."),
        objective="Say which lights are on, on chosen floors of a tower that builds itself by a simple rule: build the "
                  "low floors with a formula, and find a shortcut for the floors far too high to build.",
        mission=["Learn the Builder's rule code and build the Stairwell (Rule 30) floor by floor on the Tower sheet.",
                 "Read a worn plaque: work out which rule turned one floor into the next.",
                 "Predict floors far too high to build in three zones: the Traffic Decks, the Sierpinski Lift and the "
                 "Clockwork Crown. Find the shortcut each zone hides.",
                 "Report a floor as its checksum: the column numbers of its lit cells, added up."],
        rules=[
            "The rule code: a floor is a row of lights (1 = lit, 0 = dark). Each light on a new floor reads three "
            "lights on the floor below: L (below-left), C (directly below) and R (below-right). Work out "
            "n = 4·L + 2·C + R (0 to 7). The light is ON exactly when BITAND(rule, 2^n) > 0, where rule is the "
            "zone's rule number. Example: Rule 30 = 2 + 4 + 8 + 16, so a light is ON for n = 1, 2, 3 or 4 and OFF "
            "for n = 0, 5, 6 or 7 (see the table on the Zones sheet).",
            "Floor 0 is the given starting floor. Floor f+1 is built from floor f.",
            "Checksum of a floor = the column numbers of its lit cells, added up. Columns count from 1 on the left "
            "(lights in columns 2 and 5 give 7).",
        ],
        epilogue=("On the roof there's a single plaque, newer than the rest: RULE 110: UNIVERSAL. Underneath, someone "
                  "has scratched: 'which means no lift will ever reach the top. See you in Season 2.'"))
    case.ctx.data.update(d)
    case.ctx.extra["checksum"] = checksum

    # ---------------- L1: the Builder's code ----------------
    l1 = case.level(1, "The Builder's code", "Practise the rule code, then build the first 5 floors of the "
                    "Stairwell (Rule 30) on the Tower sheet.", points=60,
                    rules=["Every zone is a ring unless its level says otherwise: column 1 reads the last column as "
                           "its L, and the last column reads column 1 as its R."],
                    story_beat="Floor 0 of the Stairwell has a single light on, in the middle (column 32 of 63). "
                               "The plaque says 30.",
                    breadcrumb="Three floors up, the pattern is already lopsided. Rule 30 does not do symmetry.")
    R1 = d["l1_rule"]
    l1.q("L1Q1", f"Write the three lights below as L C R. For Rule {R1}, write the new light (1 = ON, 0 = OFF) for "
                 "111, 110, 101, 100, 011, 010, 001, 000, in that order, as one string of eight 0s and 1s.",
         lambda c: format(R1, "08b"), answer_type="text", answer_space=256, answer_format="eight 0s and 1s",
         example="Rule 30 gives 00011110.",
         explanation=f"Rule {R1} in binary is {format(R1, '08b')}. The pattern 111 is n = 7, the most significant bit, so it comes first.",
         misreadings={"reversed bit order": lambda c: format(R1, "08b")[::-1]},
         excel_formula=f'DEC2BIN({R1},8)')
    l1.q("L1Q2", "What is the checksum of Stairwell floor 5?", lambda c: checksum(stairs[5]),
         example=f"floor 1 lights columns 31, 32 and 33, so its checksum is {checksum(stairs[1])}; floor 2 is {checksum(stairs[2])}.",
         explanation="Build floors 1–5 from the rule. Each light reads the three lights below it.",
         misreadings={"rule bits reversed": lambda c: checksum(run(stairs[0], int(format(30, '08b')[::-1], 2), 5)[-1]),
                      "Rule 30 mirrored (L and R swapped)": lambda c: checksum(run(stairs[0], 86, 5)[-1])})

    # ---------------- L2: the stairwell ----------------
    wrap_from = next(f for f in range(STAIR_FLOORS + 1) if stairs[f] != d["stairs_nowrap"][f])
    l2 = case.level(2, "The stairwell", "Build all 100 floors of the Stairwell (Rule 30) on the Tower sheet.", points=120,
                    rules=[f"The lights reach the edges of the Tower at floor {wrap_from - 1}, so from floor {wrap_from} "
                           "the ring rule matters: column 1 reads column 63 as its L, and column 63 reads column 1 "
                           "as its R."],
                    story_beat="Rule 30 has been studied for forty years, and nobody has found a shortcut. Its centre "
                               "column is random enough that it was once used as a random-number generator. Up the stairs you go.",
                    breadcrumb="Somewhere above you, a plaque has been scratched almost clean. Only two floors of its "
                               "zone are still lit.")
    nowrap = d["stairs_nowrap"]
    assert wrap_from <= 50 and stairs[50] != nowrap[50]      # the floor-50 checkpoint must test the ring rule
    l2.q("L2Q1", "What is the checksum of Stairwell floor 100?", lambda c: checksum(stairs[100]),
         example=f"floor 20 has checksum {checksum(stairs[20])} and floor 50 has checksum {checksum(stairs[50])} "
                 "(check your build against both).",
         explanation="Copy one wrap-aware formula across 63 columns and up 100 floors. The wrap matters from "
                     f"floor {wrap_from}, once the pattern has reached the edges.",
         misreadings={"no wrap-around (edges are dark)": lambda c: checksum(nowrap[100]),
                      "off by one floor (floor 99)": lambda c: checksum(stairs[99])})
    l2.q("L2Q2", "How many lights are on in total on Stairwell floors 1 to 100 (do not count floor 0)?",
         lambda c: sum(map(sum, stairs[1:])),
         explanation="SUM over the whole built block, excluding floor 0.",
         misreadings={"including floor 0": lambda c: sum(map(sum, stairs)),
                      "no wrap-around": lambda c: sum(map(sum, nowrap[1:]))})

    # ---------------- L3: the worn plaque ----------------
    mr, mrows = d["mystery_rule"], d["mystery_rows"]
    F = d["mystery_floor"]
    l3 = case.level(3, "The worn plaque", f"The Zones sheet shows floors {F} and {F + 1} of a zone whose plaque is "
                    f"unreadable. Work out its rule number, then keep building upwards from floor {F + 1}.", points=150,
                    rules=[f"The worn zone is a ring of 63 columns, like the Stairwell. One rule number built floor "
                           f"{F + 1} from floor {F}, and builds every floor above them."],
                    story_beat="Two floors, 63 lights each. Every pattern of three lights below appears at least "
                               "once, so the rule is fully determined. You just have to read it.",
                    breadcrumb="Below the worn zone you hear engines: the Traffic Decks, where lights move like cars.")
    l3.q("L3Q1", "What is the worn plaque's rule number (0–255)?", lambda c: mr, answer_space=256,
         example="a rule that is ON only for n = 0 and n = 7 would be 2^0 + 2^7 = 129.",
         explanation=lambda c: (f"For each n = 4L+2C+R seen on floor {F}, read the light above it on floor {F + 1}; "
                                f"rule = Σ out(n)·2^n = {mr} ({format(mr, '08b')})."),
         misreadings={"bits read in reverse order": lambda c: int(format(mr, "08b")[::-1], 2),
                      "neighbourhood mirrored (n = 4R+2C+L)": lambda c: sum(
                          rule_table(mr)[4 * (n & 1) + (n & 2) + (n >> 2)] << n for n in range(8))})
    l3.q("L3Q2", f"Keep building with that rule. What is the checksum of floor {F + 40}?", lambda c: checksum(mrows[40]),
         example=f"floor {F + 2} has checksum {checksum(mrows[2])} (check your rule against it before you build on).",
         explanation=f"Build 39 more floors above floor {F + 1} with the rule from L3Q1, wrapping like the Stairwell.")

    # ---------------- L4: the traffic decks ----------------
    t0 = d["traffic0"]
    l4 = case.level(4, "The traffic decks", "The Traffic Decks follow Rule 184; their floor 0 is on the Zones sheet. "
                    "Build some floors, see what the traffic does, then predict floors far too high to build.", points=180,
                    rules=["The Traffic Decks are a ring of 63 columns. Rule 184 read as traffic: a lit cell is a car. "
                           "On each new floor every car moves one cell to the right if that cell was empty on the "
                           "floor below; otherwise it stays where it is. A car leaving column 63 enters column 1.",
                           "Big numbers in Excel: every number in this case has 15 digits or fewer, so Excel holds it "
                           "exactly. BITAND works below 2^48 (all floors here fit). MOD(n, d) gives #NUM! when n is "
                           "huge compared with d: the safe remainder is n − d·INT(n/d). DEC2BIN stops at 511, so use "
                           "it for rule numbers only."],
                    story_beat="Jams form, then dissolve... and the Builder would still have you build every floor "
                               "to find out what comes next.",
                    breadcrumb="Past the traffic, a glass lift climbs a wall covered in triangles inside triangles.")
    total = sum(t0) * (10 ** 6 + 1)
    l4.q("L4Q1", "How many lights are on in total across floors 0 to 1,000,000 (both included)?", lambda c: total,
         example=f"floor 0 has checksum {checksum(t0)} and floor 3 has checksum {checksum(run(t0, 184, 3)[-1])} "
                 "(check your build against both).",
         explanation=("Rule 184 conserves cars: a car moves or waits, but never appears or vanishes. Every floor has "
                      f"{sum(t0)} lights, so the total is {sum(t0)} × 1,000,001. That's the first lift."),
         misreadings={"forgot floor 0 (×1,000,000)": lambda c: sum(t0) * 10 ** 6})
    l4.q("L4Q2", f"What is the checksum of floor {BIG_TRAFFIC:,} (that is 10^12)?",
         lambda c: checksum(traffic_at(d, BIG_TRAFFIC)),
         example=f"floor 100 has checksum {checksum(traffic_at(d, 100))} (test your shortcut on it first).",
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
                    rules=["The Lift follows Rule 90 (a light is ON when exactly one of its L and R is lit). It grows "
                           "from a single light on floor 0, on a row with no edges: this zone is not a ring.",
                           "A sensor names one cell as (floor, offset): offset = columns to the right of that first "
                           "light (negative = to the left). The sensor is lit if that cell is ON.",
                           "The lift engineer's note (true; check it on a small build): \"for any floor t and any "
                           "power of two p (1, 2, 4, 8, …), floor t + p is floor t copied twice, once moved p columns "
                           "left and once p columns right. A cell lit by both copies is dark.\" Check: floor 1 is "
                           "lit at −1 and +1, so floor 3 (= 1 + 2) is lit at −3, −1, 1 and 3.",
                           "MOD gives #NUM! on most floors this big: use n − d·INT(n/d) instead."],
                    story_beat=f"The sensors sit on floors up to {max(t for _, t, _ in pr) // 10 ** 12} trillion. "
                               "The Skyline sheet sketches this zone's first 32 floors: try the note there first.",
                    breadcrumb="At the very top, a crown of 15 lights spins in a ring. It has been spinning for a "
                               "very long time.")
    l5.q("L5Q1", "Add up the IDs of all the sensors on the Probes sheet that are lit.", lambda c: sum(lit_ids),
         example=(f"sensor (floor 4, offset 4) is {'lit' if lucas_lit(4, 4) else 'dark'} and (floor 4, offset 0) is "
                  f"{'lit' if lucas_lit(4, 0) else 'dark'}. On floor 3 the lit offsets are "
                  f"{', '.join(str(x).replace('-', '−') for x in range(-3, 4) if lucas_lit(3, x))}."),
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
    ex6 = [x for x in range(-6, 7) if lucas_lit(6, x)]
    l5.q("L5Q2", f"On Lift floor {LF:,}, give every lit cell the number k = (floor + offset) / 2. Add up k over all "
                 "the lit cells on that floor.",
         lambda c: kk_sum(LF),
         example=(f"floor 6 is lit at offsets {', '.join(str(x).replace('-', '−') for x in ex6)}, so k = "
                  f"{', '.join(str((6 + x) // 2) for x in ex6)} and the total is {sum((6 + x) // 2 for x in ex6)}."),
         explanation=lambda c: (f"From the engineer's note, each 1-bit 2^j of the floor number contributes ±2^j to the "
                                f"offset, so the lit k are exactly the sub-masks of t. There are 2^(number of 1-bits), "
                                f"and each bit is 'on' in half of them, so Σk = t × 2^(ones − 1) = {kk_sum(LF):,}."),
         misreadings={"Σ offsets instead of k": lambda c: 0, "count of lit cells": lambda c: 2 ** bin(LF).count("1")})

    # ---------------- L6: the clockwork crown ----------------
    c0, mu, lam = d["crown0"], d["crown_mu"], d["crown_lam"]
    l6 = case.level(6, "The clockwork crown", "Build the Crown from its floor 0 (Zones sheet) until it starts to "
                    "repeat itself, then use that to read a floor far too high to build.", points=270,
                    rules=["The Crown follows Rule 30 on a ring of just 15 columns: column 1 reads column 15 as its L, "
                           "and column 15 reads column 1 as its R."],
                    story_beat="Rule 30 has no shortcut formula. But 15 lights can only show 32,768 different "
                               "patterns, so sooner or later the Crown must show a floor it has shown before, and "
                               "from then on it loops forever.",
                    breadcrumb="")
    toy = run([0, 0, 1, 0, 0], 30, 12)
    toy_txt = ["".join(map(str, t)) for t in toy]
    toy_rep = next(f for f in range(1, len(toy)) if toy[f] in toy[:f])
    l6.q("L6Q1", "Build upwards from floor 0. What is the number of the first floor whose 15 lights exactly match "
                 "an earlier floor?", lambda c: mu + lam,
         example=(f"a toy ring of 5 lights starting {toy_txt[0]} goes {' → '.join(toy_txt[:toy_rep + 1])}. Floor "
                  f"{toy_rep} is the first to match an earlier floor (floor {toy.index(toy[toy_rep])}), so the toy's "
                  f"answer would be {toy_rep}."),
         explanation=lambda c: (f"Build floors and look up each floor's pattern (as a 15-character string) among "
                                f"earlier floors. Floor {mu + lam} is the first repeat (of floor {mu}), so after a "
                                f"{mu}-floor lead-in the Crown loops every {lam} floors. Stairs, then a lift."),
         misreadings={"cycle length instead of the floor": lambda c: lam,
                      "the earlier floor it matches": lambda c: mu,
                      "off by one (last new floor)": lambda c: mu + lam - 1})
    CT = d["crown_target"]
    l6.q("L6Q2", f"What is the checksum of Crown floor {CT:,}?", lambda c: checksum(floor_at(c0, 30, CT)),
         answer_space=121,                         # 15 columns: every checksum from 0 to 120 can occur
         example=f"floor 1,000 has checksum {checksum(floor_at(c0, 30, 1000))}. The loop does not have to start at "
                 "floor 0: a few hundred lead-in floors may come first. (For the remainder of a number this big, "
                 "n − d·INT(n/d) always works; MOD can give #NUM!.)",
         explanation=lambda c: (f"Floor {CT:,} = floor {mu} + (({CT:,} − {mu}) MOD {lam}) = floor "
                                f"{mu + (CT - mu) % lam}, which you already built. Careful: {CT:,} MOD {lam} = "
                                f"{CT % lam} lands *before* the loop starts, so you can't skip the lead-in."),
         misreadings={"forgot the lead-in (target MOD cycle)": lambda c: checksum(floor_at(c0, 30, CT % lam)),
                      "used the first-repeat floor as the cycle length": lambda c: checksum(
                          floor_at(c0, 30, mu + (CT - mu) % (mu + lam)))})

    # ---------------- bonus ----------------
    DC = d["dice_col"]
    DA, DB = DICE_FLOORS
    dice = dice_readings(stairs, nowrap, DC)       # [key, bits reversed, no wrap, one floor late]
    b = case.level(99, "Wolfram's dice", "Read a random-looking number straight off your finished Stairwell "
                   "(Level 2).", bonus=True, points=60)
    b.q("B1", f"Read the Stairwell's column {DC} on floors {DA} to {DB} ({DB - DA + 1} floors) as one binary number: "
              f"floor {DA} is the first digit (worth 2^{DB - DA}) and floor {DB} is the last (worth 1). What is that "
              "number in decimal?", lambda c: dice[0],
        example="three floors reading 1, 1, 0 from the lowest floor up would be 4 + 2 + 0 = 6.",
        explanation=f"Binary → decimal with SUMPRODUCT(bits, 2^({DB} − floor)). Wrap-around has changed this column "
                    "by these floors, so only a correct wrap-aware build gets it.",
        misreadings={f"floor {DA} as least significant bit": lambda c: dice[1],
                     "no wrap-around": lambda c: dice[2],
                     f"floors {DA + 1}–{DB + 1}": lambda c: dice[3]})

    case.cast = [("🏗️", "The Builder", "adds one floor per tick, forever, and insists there are no shortcuts"),
                 ("🛗", "The lift engineer", "left a note that says otherwise"),
                 ("🧑‍🔬", "You", "hired to read floors nobody will ever build")]
    case.glossary = {"Floor": "one row of lights (63, or 15 in the Crown); floor f+1 is built from floor f by the "
                              "zone's rule number.",
                     "Lit / dark": "a light that is ON is the value 1, a light that is OFF is 0.",
                     "L, C, R": "the three lights a new light reads on the floor below: below-left, directly below, "
                                "below-right.",
                     "Rule number": "0–255. It is the sum of 2^n over the patterns n = 4L + 2C + R that turn a light on.",
                     "Ring (wrap-around)": "the first and last columns of a floor count as neighbours.",
                     "Checksum": "add up the column numbers of the lit cells: one number per floor.",
                     "Loop": "once a ring shows a floor it has shown before, it repeats the same floors forever."}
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
            "Every rule is on the Case sheet with a worked example (Rule 30 = 2 + 4 + 8 + 16 = 00011110, with the "
            "full table on the Zones sheet). Wrap-around is stated from Level 1 and repeated per zone, floor "
            "numbering is stated, and so is the one zone that doesn't wrap.",
            "Each zone has a checkpoint floor computed by real simulation, so a player's 'lift' can be tested against "
            "their 'stairs' before trusting it.",
            "Every seed is fair, not just the practice one: the generator redraws the traffic start, the Crown's "
            "target floor and the bonus column until each classic slip gives a different answer from the key, and "
            "keeps L5Q2 within the 15 digits Excel can show.",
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
def lit_cf(ws, rng, colour, dark="1B1B2F", show_values=False):
    """Colour 1s and 0s. The digits are hidden (same colour as the fill) unless `show_values`."""
    on, off = ("1B1B2F", "7F7F7F") if show_values else (colour, dark)
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=["1"], fill=fill(colour), font=Font(color=on, bold=show_values)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=["0"], fill=fill(dark), font=Font(color=off)))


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
    TOP, LEFT = 4, 3                                   # floor 100 at row TOP, floor 0 at row TOP+100
    floor_row = lambda f: TOP + STAIR_FLOORS - f
    last_col = sheets.col(LEFT + W - 1)
    tw.cell(1, 2, f"THE STAIRWELL – Rule 30. Floor 0 is given at the bottom (row {floor_row(0)}). Fill floors 1–100 "
                  "with your rule formula and watch the tower rise.").font = Font(bold=True, size=12)
    tw.cell(2, 2, f"Each cell holds 1 (lit) or 0 (dark) and colours itself. Floor numbers: column A. Column numbers "
                  f"1–63: row {TOP - 1} ({sheets.col(LEFT)} to {last_col}). A floor sits on the row above the one it "
                  f"is built from. Columns B and {sheets.col(LEFT + W)} are spare.") \
        .font = Font(italic=True, size=9, color="595959")
    # floor labels live in column A, NOT next to column 1: a formula that reads "the cell to the left" of column 1
    # used to pick up the floor number as if it were a light
    tw.column_dimensions["A"].width = 4.5
    tw.column_dimensions["B"].width = 1.4
    tw.column_dimensions[sheets.col(LEFT + W)].width = 1.4
    for j in range(W):
        h = tw.cell(TOP - 1, LEFT + j, j + 1); h.font = Font(size=6, color="7F7F7F"); h.alignment = Alignment(horizontal="center")
        tw.column_dimensions[sheets.col(LEFT + j)].width = 1.4
    for f in range(STAIR_FLOORS + 1):
        rr = floor_row(f)
        tw.row_dimensions[rr].height = sheets.square_row_height(1.4)
        lab = tw.cell(rr, 1, f); lab.font = Font(size=6, color="7F7F7F"); lab.alignment = Alignment(horizontal="right")
        if f == 0:
            for j, v in enumerate(d["stairs"][0]):
                tw.cell(rr, LEFT + j, v)
    grid = f"{sheets.col(LEFT)}{TOP}:{sheets.col(LEFT + W - 1)}{TOP + STAIR_FLOORS}"
    lit_cf(tw, grid, LIT["stairs"])
    sheets.add_name(b.wb, "Stairwell", tw, f"${sheets.col(LEFT)}${TOP}:${sheets.col(LEFT + W - 1)}${TOP + STAIR_FLOORS}")
    tw.freeze_panes = f"{sheets.col(LEFT)}{TOP}"
    # open at the bottom of the tower, where floor 0 is and where the building starts
    first_seen = floor_row(0) - 34
    tw.sheet_view.pane.topLeftCell = f"{sheets.col(LEFT)}{first_seen}"
    for sel in tw.sheet_view.selection:
        if sel.pane == "bottomRight":
            sel.activeCell = sel.sqref = f"{sheets.col(LEFT)}{floor_row(1)}"

    # --- Skyline: teaching sketches (static)
    sk = b.data_sheet("Skyline", gridlines=False, tab_colour="7030A0")
    sk.cell(1, 2, "SKYLINE – sketches of four rules, 32 floors each, floor 0 at the bottom. Pictures only: nothing to fill in here.").font = Font(bold=True, size=12)
    sk.cell(2, 2, "The Rule 90 sketch is floors 0–31 of the Lift zone (Level 5). The other three start from different "
                  "floors than your zones, so use them for the look of each rule, not for readings.").font = Font(italic=True, size=9, color="595959")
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
    sheets.set_widths(zn, {1: 2, 2: 52})
    F = d["mystery_floor"]
    zn.cell(1, 2, "ZONES – the given floors. One row = one floor; each cell is a light: 1 = lit, 0 = dark. "
                  "Column 1 is on the left.").font = Font(bold=True, size=12)
    # the worn plaque's later floor sits ABOVE the earlier one, as on the Tower ("the three lights below")
    rows_ = [(3, "WornB", f"Level 3 · Worn plaque – floor {F + 1}", d["mystery_rows"][1], LIT["plaque"]),
             (4, "WornA", f"Level 3 · Worn plaque – floor {F}", d["mystery_rows"][0], LIT["plaque"]),
             (6, "Traffic0", "Level 4 · Traffic Decks (Rule 184) – floor 0", d["traffic0"], LIT["traffic"]),
             (8, "Crown0", "Level 6 · Clockwork Crown (Rule 30) – floor 0", d["crown0"], LIT["crown"])]
    zn.cell(2, 2, "Zone and floor  (column number →)").font = Font(bold=True)
    for j in range(W):
        h = zn.cell(2, 3 + j, j + 1); h.font = Font(size=7, color="7F7F7F"); h.alignment = Alignment(horizontal="center")
        zn.column_dimensions[sheets.col(3 + j)].width = 3.0
    for rr, nm, label, row, colour in rows_:
        zn.cell(rr, 2, label).font = Font(bold=True, size=9)
        for j, v in enumerate(row):
            c = zn.cell(rr, 3 + j, v); c.font = Font(size=8); c.alignment = Alignment(horizontal="center")
        lit_cf(zn, f"C{rr}:{sheets.col(2 + len(row))}{rr}", colour, dark="E7E6E6", show_values=True)
        sheets.add_name(b.wb, nm, zn, f"$C${rr}:${sheets.col(2 + len(row))}${rr}")
    note = Font(italic=True, size=9, color="595959")
    zn.cell(10, 2, "Floor f+1 always sits on the row ABOVE floor f, here and on the Tower sheet. Copy a floor to a "
                   "sheet of your own to build on it.").font = note
    zn.cell(11, 2, f"Named ranges: WornA (floor {F}), WornB (floor {F + 1}), Traffic0, Crown0. The Crown has only "
                   "15 columns; the other zones have 63.").font = note
    # rule-bit reference table (expert: saves everyone re-deriving the pattern order)
    zn.cell(13, 2, "THE RULE CODE, worked for Rule 30").font = Font(bold=True, size=10)
    table = [("Lights below, written L C R", lambda n: format(n, "03b"), False),
             ("Pattern number n = 4·L + 2·C + R", lambda n: n, True),
             ("2^n", lambda n: 2 ** n, False),
             ("Rule 30: new light (1 = ON) = BITAND(30, 2^n) > 0", lambda n: (30 >> n) & 1, True)]
    for k, (label, value, bold) in enumerate(table):
        zn.cell(14 + k, 2, label).font = Font(size=9, bold=bold)
        for n in range(8):
            c = zn.cell(14 + k, 3 + n, value(n)); c.font = Font(size=8, bold=bold); c.alignment = Alignment(horizontal="center")
    on = [n for n in range(8) if (30 >> n) & 1]
    zn.cell(18, 2, f"A rule number is the sum of 2^n over the patterns that turn ON: "
                   f"{' + '.join(str(2 ** n) for n in on)} = {sum(2 ** n for n in on)}.").font = note
    zn.freeze_panes = "C3"

    # --- Probes
    pb = b.data_sheet("Probes", tab_colour="FF66CC")
    sheets.set_widths(pb, {1: 2, 2: 8, 3: 26, 4: 26})
    pb.cell(1, 2, "PROBES – the Lift's 200 sensors (Level 5). Each row names one cell of the Lift zone.").font = Font(bold=True, size=12)
    pb.cell(2, 2, "Floor = which floor (floor 0 holds the single first light). Offset = columns to the right of that "
                  "first light; negative = to the left.").font = Font(italic=True, size=9, color="595959")
    sheets.write_table(pb, 4, 2, ["ID", "Floor", "Offset"], d["probes"], name="Probes",
                       number_formats={"Floor": "#,##0", "Offset": "#,##0"})
    pb.freeze_panes = "A5"

    # ---------------- worked solution ----------------
    @b.solution
    def worked(b: CaseBuilder):
        # live rule formulas on the Tower: the solved tower IS the formula version
        for f in range(1, STAIR_FLOORS + 1):
            rr, below = floor_row(f), floor_row(f - 1)
            for j in range(W):
                L = sheets.col(LEFT + (j - 1) % W); C = sheets.col(LEFT + j); R = sheets.col(LEFT + (j + 1) % W)
                tw.cell(rr, LEFT + j, f"=IF(BITAND(30,2^(4*{L}{below}+2*{C}{below}+{R}{below}))>0,1,0)")
        tw.cell(2, 2, "Solution: every floor holds the rule formula =IF(BITAND(30, 2^(4L+2C+R))>0,1,0) with wrap-around "
                      f"(column {sheets.col(LEFT)} reads column {last_col} as its L, and column {last_col} reads column "
                      f"{sheets.col(LEFT)} as its R).").font = Font(bold=True, color="C00000")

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
    render.render_sheet(paths["player"], out / "zones.png", sheet="Zones", cell_range="A1:BM18", scale=1.4)
    print({k: v["answer"] for k, v in builder.case.answer_key().items()})
