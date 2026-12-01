"""Example 3 - a research-flavoured case: "Qubit Quarry" (quantum circuit simulation).

Why it's hard to crack:
* Nobody arrives with a pre-built quantum-gate LAMBDA. Players must turn a
  verbal spec (bit-indexed amplitude pairs, CNOT as XOR swaps, ...) into a
  state-vector simulator built from BITAND/BITXOR/MAKEARRAY/REDUCE.
* The concepts are unfamiliar: amplitudes can be negative and cancel
  (interference), and probability = amplitude².
* The final level (Grover's search on 20 qubits = 1,048,576 amplitudes, up to 300
  iterations) is far too big to run gate by gate. Two insights crack it:
    1. the "diffuser" gate sequence H·X·MCZ·X·H just reflects every amplitude
       about the mean (a -> 2*mean - a, up to a global sign);
    2. it then has a closed form: P(r) = sin²((2r+1)·asin(√(M/N))).
  The ComplexityReport below proves gate-by-gate is infeasible and the insight
  routes are not. (In the built case the amplifier only reaches 16 of the 20 qubits,
  so the reflection and the closed form apply per block of 65,536 indices; how many
  gems sit in which block comes from the seed.)

    python examples/qubit_quarry.py [seed]
"""
from __future__ import annotations

import math
import sys
from collections import Counter
from functools import lru_cache
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import numpy as np
from openpyxl.styles import Alignment, Font

from excelcase import Case, CaseBuilder, ComplexityReport, GridCanvas, assert_forces_approach
from excelcase import generators as gen, sheets
from excelcase.complexity import Approach, Budget
from excelcase.styles import box, fill

N_Q, STEPS, PRELUDE = 5, 36, 8
G_Q, G_MAX_R = 20, 300
G_D = 16          # in-world: q16..q19 pick one of 16 drill heads; the amplifier works inside a head only
NB = 2 ** (G_Q - G_D)
ALIVE_EPS = 1e-6  # stated on the Case sheet: anything smaller than this counts as zero (rounding dust)
TWO_Q = {"CNOT", "CZ", "SWAP"}
S2 = 1 / math.sqrt(2)


# ---- simulator: a literal implementation of the rules printed on the Case sheet ----
def matrix(gate: str, angle: float | None = None):
    if gate == "H": return (S2, S2, S2, -S2)
    if gate == "X": return (0, 1, 1, 0)
    if gate == "Z": return (1, 0, 0, -1)
    if gate == "RY":
        h = math.radians(angle) / 2
        return (math.cos(h), -math.sin(h), math.sin(h), math.cos(h))
    raise ValueError(gate)


def apply(state: np.ndarray, g: dict, marked=()) -> np.ndarray:
    n = int(math.log2(len(state)))
    idx = np.arange(len(state))
    gate, t, c = g["gate"], g.get("target"), g.get("control")
    new = state.copy()
    if gate in ("H", "X", "Z", "RY"):
        a, b, cc, d = matrix(gate, g.get("angle"))
        i = idx[((idx >> t) & 1) == 0]
        j = i | (1 << t)
        new[i] = a * state[i] + b * state[j]
        new[j] = cc * state[i] + d * state[j]
    elif gate == "CNOT":
        new = state[idx ^ ((((idx >> c) & 1)) << t)]
    elif gate == "CZ":
        new[(((idx >> c) & 1) & ((idx >> t) & 1)) == 1] *= -1
    elif gate == "SWAP":
        bt, bc = (idx >> t) & 1, (idx >> c) & 1
        new = state[idx ^ ((bt ^ bc) << t) ^ ((bt ^ bc) << c)]
    elif gate == "MCZ":                      # negate every index whose qubits q0..q(d-1) are all 1
        mask = (1 << g.get("qubits", n)) - 1
        new[(idx & mask) == mask] *= -1
    elif gate == "ORACLE":
        new[list(marked)] *= -1
    else:
        raise ValueError(gate)
    return new


def run(circuit: list[dict], n: int, upto: int | None = None) -> np.ndarray:
    s = np.zeros(2 ** n); s[0] = 1.0
    for g in circuit[:upto]:
        s = apply(s, g)
    return s


def grover_iteration_gates(n: int, d: int | None = None) -> list[dict]:
    """One round exactly as listed on the Grover sheet; the amplifier acts on qubits q0..q(d-1)."""
    d = n if d is None else d
    gs = [{"gate": "ORACLE"}]
    for name in ("H", "X"):
        gs += [{"gate": name, "target": q} for q in range(d)]
    gs.append({"gate": "MCZ", "qubits": d})
    for name in ("X", "H"):
        gs += [{"gate": name, "target": q} for q in range(d)]
    return gs


def grover_gate_by_gate(n: int, marked, iters: int, d: int | None = None) -> list[float]:
    """Slow reference: literal gate simulation. Returns success prob after r=0..iters."""
    s = np.zeros(2 ** n); s[0] = 1.0
    for q in range(n):
        s = apply(s, {"gate": "H", "target": q})
    out = [float(np.sum(s[list(marked)] ** 2))]
    for _ in range(iters):
        for g in grover_iteration_gates(n, d):
            s = apply(s, g, marked)
        out.append(float(np.sum(s[list(marked)] ** 2)))
    return out


def grover_reflection(n: int, marked, iters: int, d: int | None = None) -> list[float]:
    """Insight 1: oracle = sign flip, amplifier = reflect about the mean *within each block* of 2^d indices
    that share the same high qubits (the whole list when d = n)."""
    d = n if d is None else d
    s = np.full(2 ** n, 1 / math.sqrt(2 ** n))
    out = [float(np.sum(s[list(marked)] ** 2))]
    for _ in range(iters):
        s[list(marked)] *= -1
        blocks = s.reshape(2 ** (n - d), 2 ** d)
        s = (2 * blocks.mean(axis=1, keepdims=True) - blocks).reshape(-1)
        out.append(float(np.sum(s[list(marked)] ** 2)))
    return out


def grover_closed_form(n: int, m: int, r: int) -> float:
    """The textbook formula (one block holding all m marked items)."""
    th = math.asin(math.sqrt(m / 2 ** n))
    return math.sin((2 * r + 1) * th) ** 2


def grover_closed_form_blocks(n: int, d: int, marked, r: int) -> float:
    """Insight 2 for a partial amplifier: each block is an independent textbook Grover of size 2^d,
    weighted by its share 2^(d-n) of the probability."""
    per_block = Counter(m >> d for m in marked)
    return sum(2 ** (d - n) * grover_closed_form(d, mb, r) for mb in per_block.values())


# ---- data -------------------------------------------------------------------------------
def _states(circ) -> list[np.ndarray]:
    """State after 0, 1, …, len(circ) steps."""
    out = [np.zeros(2 ** N_Q)]; out[0][0] = 1.0
    for g in circ:
        out.append(apply(out[-1], g))
    return out


def _track(circ, upto: int, msb: bool = False, swap_ct: bool = False, x_only: bool = False) -> int:
    """Level 1 on a single integer: the index holding the 1 after `upto` classical steps. The flags give
    the three classic misreadings (qubit 0 as the most significant bit; control and target exchanged on
    CNOT; CNOT and SWAP skipped) so the generator can make sure the data tells them apart."""
    bit = (lambda q: N_Q - 1 - q) if msb else (lambda q: q)
    i = 0
    for g in circ[:upto]:
        t = bit(g["target"])
        c = bit(g["control"]) if g.get("control") is not None else None
        if swap_ct and g["gate"] == "CNOT":
            t, c = c, t
        if g["gate"] == "X":
            i ^= 1 << t
        elif x_only:
            continue
        elif g["gate"] == "CNOT":
            i ^= ((i >> c) & 1) << t
        elif g["gate"] == "SWAP" and ((i >> c) & 1) != ((i >> t) & 1):
            i ^= (1 << t) | (1 << c)
    return i


def _tie(x: float, dp: int = 4) -> bool:
    """True if x sits on (or within a hair of) a rounding boundary at dp decimals, e.g. 0.03125 = 1/32: Excel's
    ROUND gives 0.0313, Python's 0.0312, and the ±0.00006 tolerance would mark one of them wrong."""
    f = abs(x) * 10 ** dp
    return abs(f - math.floor(f) - 0.5) < 0.01


def _qubit_prob(state, q: int) -> float:
    return float((state ** 2)[(np.arange(len(state)) >> q) & 1 == 1].sum())


@lru_cache(maxsize=None)
def _head_mixes() -> tuple[tuple[int, ...], ...]:
    """Gems-per-head patterns the dig plan may use (e.g. [1, 1, 1, 2] = three heads with one gem and one head
    with two). Every pattern has a head with 2+ gems, so the heads peak at different r and the textbook
    one-block formula is wrong. Kept only if the best r in 1…G_MAX_R is a clear single winner and the
    bonus (first r below half the peak) happens within G_MAX_R, with margins far above rounding noise."""
    out = []
    for ones in range(1, 6):
        for twos in range(3):
            for threes in range(2):
                counts = [1] * ones + [2] * twos + [3] * threes
                if twos + threes == 0:
                    continue
                p = [sum(grover_closed_form(G_D, m, k) for m in counts) / NB for k in range(G_MAX_R + 1)]
                order = sorted(range(1, G_MAX_R + 1), key=lambda k: -p[k])
                best = order[0]
                half = next((k for k in range(best + 1, G_MAX_R + 1) if p[k] < p[best] / 2), None)
                if p[best] - p[order[1]] < 1e-6 or half is None:
                    continue
                if min(p[half - 1] - p[best] / 2, p[best] / 2 - p[half]) < 1e-5:
                    continue
                out.append(tuple(counts))
    return tuple(out)


def generate(seed: int) -> dict:
    """Retry circuits until the data tests the rules: see _prepare for what is checked."""
    for attempt in range(2000):
        r = gen.rng(seed if attempt == 0 else seed * 1000 + attempt)
        d = _generate_once(r)
        if _prepare(d):
            return d
    raise RuntimeError("no suitable circuit")


def _generate_once(r) -> dict:
    circ = []
    def two(kind):
        t, c = r.sample(range(N_Q), 2)
        return {"gate": kind, "target": t, "control": c}
    for _ in range(PRELUDE):   # classical, reversible prelude
        k = r.choice(["X", "X", "X", "CNOT", "CNOT", "SWAP"])
        circ.append(two(k) if k in TWO_Q else {"gate": k, "target": r.randrange(N_Q)})
    circ += [{"gate": "H", "target": q} for q in r.sample(range(N_Q), 3)]
    while len(circ) < STEPS:
        k = r.choices(["H", "X", "Z", "RY", "CNOT", "CZ", "SWAP"], weights=[4, 1, 1, 4, 4, 2, 1])[0]
        if k in TWO_Q:
            circ.append(two(k))
        elif k == "RY":
            circ.append({"gate": k, "target": r.randrange(N_Q), "angle": 22.5 * r.randint(1, 15)})
        else:
            circ.append({"gate": k, "target": r.randrange(N_Q)})
    for i, g in enumerate(circ, start=1):
        g["step"] = i
    # dig plan: a seeded gems-per-head pattern (so Level 5's answers change with the seed), on random heads
    counts = r.choice(_head_mixes())
    heads = r.sample(range(NB), len(counts))
    marked = sorted((h << G_D) | x for h, m in zip(heads, counts) for x in r.sample(range(2 ** G_D - 1), m))
    return dict(circuit=circ, marked=marked, amp_probe=r.randrange(2 ** N_Q), qubit_probe=r.randrange(N_Q),
                rq_pick=r.random())


def _prepare(d: dict) -> bool:
    """Choose the checkpoints, probes and examples for a circuit. False = this circuit does not test the
    rules well enough (a classic misreading would still score, an answer would be a give-away such as
    0.5, or an example would show nothing), so generate() tries the next one."""
    circ = d["circuit"]
    st = _states(circ)
    final = st[-1]
    n = 2 ** N_Q
    # no amplitude anywhere near the "counts as zero" threshold, so the threshold can never be in dispute
    if any(1e-12 < abs(a) < 1e-3 for s in st for a in s):
        return False
    # ---- Level 1: the answer and its example must expose the three classic misreadings
    ans1 = _track(circ, PRELUDE)
    if ans1 != int(np.argmax(np.abs(st[PRELUDE]))) or ans1 == 0:
        return False
    wrong1 = {_track(circ, PRELUDE, msb=True), _track(circ, PRELUDE, swap_ct=True), _track(circ, PRELUDE, x_only=True)}
    if ans1 in wrong1 or len(wrong1) < 3:
        return False
    ex1 = [k for k in range(2, PRELUDE - 1)
           if _track(circ, k) not in (0, ans1, _track(circ, k, msb=True), _track(circ, k, swap_ct=True))]
    if not ex1:
        return False
    d["l1_example_step"] = ex1[0]
    # ---- Level 2: a step where the alive set changes on both sides (off-by-one is detectable), not "all 32"
    alive = lambda k: [i for i, a in enumerate(st[k]) if abs(a) > ALIVE_EPS]
    ok = [k for k in range(12, STEPS - 4)
          if len({sum(alive(k - 1)), sum(alive(k)), sum(alive(k + 1))}) == 3 and len(alive(k)) < n
          and sum(alive(k)) >= 60]                     # a small sum would be guessable (validator's 50-answer gate)
    if not ok:
        return False
    d["k2"] = k2 = max(ok, key=lambda k: (sum(alive(k)) >= 100, -k))
    # ---- Level 3: probe a clearly non-zero amplitude, preferring a negative one (sign errors are the classic slip)
    fine = [i for i in range(n) if not _tie(final[i])]
    cands = [i for i in fine if final[i] < -0.05] or [i for i in fine if abs(final[i]) > 0.05]
    if not cands:
        return False
    d["amp_probe"] = probe = cands[d["amp_probe"] % len(cands)]
    # its example: another index with clearly non-zero values at two checkpoints and at the end (never on or
    # next to K2, which would leak Level 2), a different size from the answer, ideally with a minus sign
    best = None
    mean_at = lambda k: float(np.dot(np.arange(n), st[k] ** 2))       # Level 4's "average dig site" after step k
    for cp in range(n):
        if cp == probe or abs(abs(final[cp]) - abs(final[probe])) < 0.001:
            continue
        for ck in range(13, 20):
            for ck2 in range(22, 30):
                if min(abs(ck - k2), abs(ck2 - k2)) <= 1:
                    continue
                vals = [st[ck][cp], st[ck2][cp], final[cp]]
                if min(abs(v) for v in vals) > 0.05 and not any(_tie(v) for v in vals) and not _tie(mean_at(ck2)):
                    score = (min(vals) < 0, len({round(abs(v), 3) for v in vals}))
                    if best is None or score > best[0]:
                        best = (score, cp, ck, ck2)
    if best is None:
        return False
    d["l3_example"] = best[1:]
    # ---- Level 4: the probed qubit must not read 1 with probability 0, 0.5 or 1 (guessable), nor its example
    pq = [_qubit_prob(final, q) for q in range(N_Q)]
    fair = [q for q in range(N_Q) if min(pq[q], abs(pq[q] - 0.5), 1 - pq[q]) > 0.02 and not _tie(pq[q])]
    if not fair:
        return False
    d["qubit_probe"] = qp = fair[d["qubit_probe"] % len(fair)]
    others = [q for q in fair if q != qp and abs(pq[q] - pq[qp]) > 0.001 and abs(pq[q] + pq[qp] - 1) > 0.001]
    if not others:
        return False
    d["qubit_example"] = others[0]
    # the average-index question must tell its misreadings apart
    probs = final ** 2
    mean = float(np.dot(np.arange(n), probs))
    wrong = [float(np.dot(np.arange(n), np.abs(final))),
             float(sum(int(format(i, f"0{N_Q}b")[::-1], 2) * p for i, p in enumerate(probs)))]
    if min(abs(mean - w) for w in wrong) < 0.01 or abs(wrong[0] - wrong[1]) < 0.01 or _tie(mean):
        return False
    return True


def make_case(seed: int = 3) -> Case:
    d = generate(seed)
    circ = d["circuit"]
    st = _states(circ)
    final = st[-1]
    probs = final ** 2
    marked = d["marked"]
    M, N = len(marked), 2 ** G_Q
    per_head = sorted(Counter(m >> G_D for m in marked).values())   # gems in each gem head
    grov = grover_reflection(G_Q, marked, G_MAX_R, G_D)
    textbook = [grover_closed_form(G_Q, M, k) for k in range(G_MAX_R + 1)]
    # two independent routes to the key must agree (the third, gate by gate, is checked at small size in tests)
    assert max(abs(grov[k] - grover_closed_form_blocks(G_Q, G_D, marked, k)) for k in range(G_MAX_R + 1)) < 1e-9
    case = Case(title="Qubit Quarry", tagline="Five qubits, one circuit, and a needle in a million haystacks.",
                seed=seed,
                hook="BERTHA-Q, the world's first quantum mining drill, crashed mid-shift. Nobody knows "
                     "where she was about to dig, and she was about to dig.",
                objective=f"Follow BERTHA's {STEPS}-step program: every step is a simple rule that rewrites a list of "
                          f"{2 ** N_Q} numbers. Report the numbers asked for. No physics needed: every rule is on this sheet.",
                story=("Granite & Sons Quarry spent the pension fund on BERTHA-Q, a drill that 'feels' for gems with "
                       "qubits instead of guessing. This morning she froze mid-program with the drill bit spinning. "
                       "The engineers have gone home. You have the program printout (Circuit sheet) and the dig plan "
                       "she was running (Grover sheet).\n\n"
                       "How BERTHA thinks: her state is a list of 2ⁿ numbers called amplitudes, one per index "
                       "0 … 2ⁿ−1. Each gate rewrites the list using the rules below. When she 'measures', she picks "
                       "index i with probability amplitude(i)². Amplitudes can be negative, and that's where the "
                       "magic (and the bugs) live."),
                mission=[f"Run BERTHA's {STEPS}-step program on her list of {2 ** N_Q} numbers, following the gate rules exactly.",
                         "Report what the list looks like at the checkpoints asked for: indices, amplitudes, probabilities.",
                         f"Then crack her {G_Q}-qubit dig plan: work out how likely she is to hit a gem after r "
                         "'amplify' rounds, and the best moment to dig."],
                epilogue=("BERTHA-Q powers down with a contented beep. In her logs, one line stands out: "
                          "'NEXT JOB: The Hollow Mountain. Crystal survey requested by S. Cove.'"),
                rules=[
                    f"BERTHA's state is a list of {2 ** N_Q} numbers called amplitudes, one per index 0–{2 ** N_Q - 1} "
                    "(think: 32 rows). 'Qubit k' just means binary digit (bit) k of the index, the one worth 2^k: "
                    "bit k of i is 1 when BITAND(i, 2^k) > 0. Example: index 6 = 4 + 2 has bits 1 and 2 set and is "
                    "written |00110⟩ (qubit 4 first, qubit 0 last).",
                    "Start: amplitude 1 at index 0, all others 0. Each row of the Circuit table (Circuit sheet) is one "
                    "step: a gate that rewrites the whole list. Target and Control are qubit numbers, called t and c below.",
                    "In the rules, old(i) is the amplitude of index i before a step and new(i) the one after it. "
                    "Every new value is worked out from the old list, never from a half-updated one."])
    case.ctx.data.update(d)

    K2 = d["k2"]
    L1X = d["l1_example_step"]
    l1 = case.level(1, "Wiring", f"Steps 1–{PRELUDE} use only X, CNOT and SWAP. These just move the single amplitude 1 "
                    "from one index to another: track where it goes.",
                    rules=["X (Target t): flip bit t. The 1 moves from index i to BITXOR(i, 2^t).",
                           "CNOT (Control c, Target t): flip bit t only if bit c is 1. As a list rule: for every i "
                           "whose bit c is 1, new(i) = old(BITXOR(i, 2^t)); the rest stay.",
                           "SWAP (c, t): bits c and t trade places: new(i) = old(i with bits c and t exchanged).",
                           "Try it from index 5 (bits 0 and 2 set): X on qubit 1 gives 7. CNOT control 0, target 3 gives 13. "
                           "CNOT control 3, target 0 leaves 5. SWAP of qubits 0 and 1 gives 6."],
                    points=60,
                    story_beat="Warm-up: BERTHA's first eight steps are plain old bit-flips. No quantum weirdness yet.",
                    breadcrumb="Step 9 on the printout reads 'H'. The engineers' sticky note says: 'here be dragons'.")
    l1.q("L1Q1", f"How many of the {STEPS} steps are two-qubit gates (Gate is CNOT, CZ or SWAP)?",
         lambda c: sum(g["gate"] in TWO_Q for g in c["circuit"]),
         example=f"the first {PRELUDE} steps contain {sum(g['gate'] in TWO_Q for g in circ[:PRELUDE])}.",
         explanation="Count rows of the Circuit table whose Gate is CNOT, CZ or SWAP.",
         solution_formula='SUM(COUNTIF(Circuit[Gate],{"CNOT","CZ","SWAP"}))')
    after = lambda k: int(np.argmax(np.abs(st[k])))
    l1.q("L1Q2", f"After step {PRELUDE}, which index holds the amplitude 1?", lambda c: after(PRELUDE),
         example=f"after step {L1X} it is index {after(L1X)}.",
         misreadings={"qubit 0 read as the most significant bit": lambda c: _track(circ, PRELUDE, msb=True),
                      "control and target exchanged": lambda c: _track(circ, PRELUDE, swap_ct=True),
                      "CNOT and SWAP skipped": lambda c: _track(circ, PRELUDE, x_only=True)},
         explanation=("Track one integer. X on qubit t is BITXOR(i, 2^t). CNOT flips bit t only if bit c is set. "
                      "SWAP exchanges bits c and t."),
         solution_formula=('REDUCE(0,SEQUENCE(8),LAMBDA(i,s,LET(g,INDEX(Circuit[Gate],s),t,INDEX(Circuit[Target],s),'
                           'c,INDEX(Circuit[Control],s),bt,BITAND(BITRSHIFT(i,t),1),bc,BITAND(BITRSHIFT(i,c),1),'
                           'SWITCH(g,"X",BITXOR(i,2^t),"CNOT",BITXOR(i,bc*2^t),"SWAP",BITXOR(i,(bt<>bc)*(2^t+2^c))))))'))

    alive_idx = lambda k: [i for i, a in enumerate(st[k]) if abs(a) > ALIVE_EPS]
    alive = lambda k: int(sum(alive_idx(k)))
    H1 = PRELUDE + 1                                       # the first H: exactly two alive indices
    ex2 = (f"after step {H1} (the first H) only indices {' and '.join(str(i) for i in alive_idx(H1))} are alive, with "
           f"amplitudes {' and '.join(f'{st[H1][i]:+.4f}' for i in alive_idx(H1))}: {len(alive_idx(H1))} alive indices, sum {alive(H1)}.")
    if K2 - (H1 + 2) > 1:                                  # a second self-check, never on or next to K2
        ex2 += f" After step {H1 + 2}: {len(alive_idx(H1 + 2))} alive indices, sum {alive(H1 + 2)}."
    # checkpoint step where the alive set changes on both sides, so an off-by-one step gives a different answer
    l2 = case.level(2, "Superposition", f"Run the circuit up to and including step {K2}, then add up the indices that are "
                    "'alive' (amplitude not zero). Build your simulator here: 32 rows (one per index), one column per "
                    "step. Everything after this reuses it.", points=200,
                    rules=["H, X, Z and RY (Target t) work on pairs of indices that differ only in bit t: i with bit "
                           "t = 0, and j = i + 2^t.",
                           "H: new(i) = (old(i) + old(j)) / √2, new(j) = (old(i) − old(j)) / √2.   "
                           "X: new(i) = old(j), new(j) = old(i).   Z: new(i) = old(i), new(j) = −old(j).",
                           "RY, with h = RADIANS(Angle) / 2 (Angle column, in degrees): new(i) = COS(h)·old(i) − SIN(h)·old(j), "
                           "new(j) = SIN(h)·old(i) + COS(h)·old(j).",
                           "CZ (c, t): multiply by −1 the amplitude of every index whose bits c and t are both 1. "
                           "CNOT and SWAP: the Level 1 list rules.",
                           "Rounding dust counts as zero: treat any amplitude between −0.000001 and 0.000001 as 0. "
                           "Self-check: the 32 squared amplitudes add up to 1 after every step."],
                    story_beat="Each H gate splits BERTHA's attention in two. She is now, technically, digging in several places at once.",
                    breadcrumb="Some amplitudes on your sheet have turned negative. That's not a bug. Probably.")
    l2.q("L2Q1", f"After step {K2}, what do the alive indices add up to? (Add the index numbers, not the amplitudes.)",
         lambda c: alive(K2), example=ex2,
         misreadings={"off by one step (one too few)": lambda c: alive(K2 - 1), "one step too many": lambda c: alive(K2 + 1)},
         explanation=("Build the general simulator here: one APPLY(state, step) LAMBDA covering every gate rule, "
                      "run with REDUCE over the steps. Then count ABS(amplitude) > 1E-6 (use a tolerance, never = 0). "
                      "The State trace sheet shows every intermediate state."),
         solution_formula=('APPLY = LAMBDA(s,k, LET(n,ROWS(s), i,SEQUENCE(n)-1, g,INDEX(Circuit[Gate],k), t,INDEX(Circuit[Target],k), '
                           'c,INDEX(Circuit[Control],k), bt,BITAND(BITRSHIFT(i,t),1), j,BITXOR(i,2^t), '
                           'm,SWITCH(g,"H",{1,1;1,-1}/SQRT(2),"X",{0,1;1,0},"Z",{1,0;0,-1},"RY",LET(h,RADIANS(INDEX(Circuit[Angle],k))/2,'
                           '{1,0;0,1}*COS(h)+{0,-1;1,0}*SIN(h)),0), ... ))'))

    CP, CK, CK2 = d["l3_example"]                           # example index and its two checkpoint steps
    l3 = case.level(3, "Interference", f"Run all {STEPS} steps and report one amplitude, minus sign included.", points=200,
                    rules=["Decimal answers: round to 4 decimal places, like -0.1234 (anything within ±0.00006 of the "
                           "exact value is accepted). Keep the minus sign if there is one."],
                    story_beat="Positive and negative amplitudes cancel like waves, which is how BERTHA rules out bad dig sites.",
                    breadcrumb="The amplitudes are set. Time to see what BERTHA would actually do if you pressed 'measure'.")
    l3.q("L3Q1", f"After step {STEPS} (the whole circuit), what is the amplitude of index {d['amp_probe']}? (4 dp, keep the sign)",
         lambda c: round(float(final[c['amp_probe']]), 4), tolerance=0.00006,
         example=f"the amplitude of index {CP} is {st[CK][CP] + 0.0:+.4f} after step {CK}, {st[CK2][CP] + 0.0:+.4f} "
                 f"after step {CK2} and {final[CP] + 0.0:+.4f} after step {STEPS}.",
         explanation=lambda c: (f"Run all {STEPS} steps and read index {c['amp_probe']}: {final[c['amp_probe']]:+.6f}. "
                                "A sign error in Z, CZ or RY shows up here first (column 36 of State trace)."))

    l4 = case.level(4, "Measurement", f"Turn the final amplitudes (after step {STEPS}) into probabilities.", points=220,
                    rules=["The probability of index i is its amplitude squared. The 32 probabilities add up to 1. "
                           "Answer as a number between 0 and 1, not as a percentage.",
                           "'Qubit k reads 1' means: BERTHA lands on an index whose bit k is 1. Its probability is the "
                           "sum of the probabilities of those 16 indices."],
                    story_beat="Square every amplitude and you get BERTHA's odds. Reading them correctly is the job.",
                    breadcrumb=f"The program was only the warm-up. Under it, the real dig plan: {G_Q} qubits, {N:,} "
                               f"dig sites, {M} of them gems.")
    qp, qe = d["qubit_probe"], d["qubit_example"]
    l4.q("L4Q1", f"What is the probability that qubit {qp} reads 1? (4 dp)",
         lambda c: round(_qubit_prob(final, qp), 4), tolerance=0.00006,
         example=f"the probability that qubit {qe} reads 1 is {_qubit_prob(final, qe):.4f}.",
         explanation=f"Square every final amplitude, then sum those whose index has bit {qp} set.",
         solution_formula=f'SUMPRODUCT(final^2, BITAND(BITRSHIFT(SEQUENCE(32)-1,{qp}),1))')
    rev = lambda i: int(format(i, f"0{N_Q}b")[::-1], 2)
    l4.q("L4Q2", "BERTHA's average dig site: multiply each index (0–31) by its probability and add up all 32 "
                 "products. What is the total? (4 dp)",
         lambda c: round(float(np.dot(np.arange(2 ** N_Q), probs)), 4), tolerance=0.00006,
         example=f"after step {CK2} it would be {float(np.dot(np.arange(2 ** N_Q), st[CK2] ** 2)):.4f}.",
         explanation=lambda c: f"SUMPRODUCT(SEQUENCE(32)−1, final²) = {float(np.dot(np.arange(2 ** N_Q), probs)):.4f}. "
                               f"The most likely single index is {int(np.argmax(probs))}.",
         solution_formula="SUMPRODUCT(SEQUENCE(32)-1, final^2)",
         misreadings={"amplitudes not squared": lambda c: round(float(np.dot(np.arange(2 ** N_Q), np.abs(final))), 4),
                      "qubit order reversed": lambda c: round(float(sum(rev(i) * p for i, p in enumerate(probs))), 4)})

    HEAD = 2 ** G_D
    l5 = case.level(5, "Grover's search",
                    f"Predict how likely BERTHA's {G_Q}-qubit dig plan (Grover sheet) is to hit a gem after r rounds.",
                    rules=[f"The dig plan is a list of {N:,} amplitudes, index 0 to {N - 1:,} ({G_Q} qubits). Each index is "
                           f"a dig site: the {M} indices in the Marked table (Grover sheet) are gems, the rest is rock.",
                           f"Start: amplitude 1 at index 0, then H on every qubit, which makes all amplitudes equal to "
                           f"1/{math.isqrt(N):,}. Then run the 6-row round on the Grover sheet r times.",
                           f"ORACLE: multiply every gem amplitude by −1. MCZ: multiply by −1 the amplitude of every index "
                           f"whose bits 0–{G_D - 1} are all 1.",
                           f"BERTHA has {NB} drill heads; the head of an index is INT(index / {HEAD:,}). Rows 2–6 of a "
                           f"round (the amplifier) only use qubits 0–{G_D - 1}, so they never move amplitude between heads.",
                           "Engineer's note (also on the Grover sheet): \"Rows 2–6 together do this inside each head: "
                           "every amplitude a becomes 2 × (that head's average) − a, then every sign flips. Check it on "
                           "a 2-qubit toy if you don't believe me.\" Flipping every sign never changes a probability.",
                           "Success probability = the sum of amplitude² over the gem indices."],
                    points=320,
                    story_beat="Each 'amplify' round nudges probability from rock towards gems. Too few and BERTHA "
                               "digs rubble. Too many and the gems fade back into rock.")
    # ask where the textbook one-block formula is clearly wrong; which such r is asked depends on the seed
    rq_ok = [k for k in range(30, 100) if abs(grov[k] - textbook[k]) >= 0.01 and not _tie(grov[k])]
    RQ = rq_ok[int(d["rq_pick"] * len(rq_ok))] if rq_ok else max(range(5, 100), key=lambda k: abs(grov[k] - textbook[k]))
    mix = sorted(Counter(per_head).items())      # [(gems in a head, how many such heads)]
    closed = "(" + " + ".join(f"{n}*SIN((2*R+1)*ASIN(SQRT({m}/{HEAD})))^2" for m, n in mix) + f")/{NB}"
    l5.q("L5Q1", f"What is the success probability after r = {RQ} rounds? (4 dp)",
         lambda c: round(grov[RQ], 4), tolerance=0.00006,
         example=f"after r = 0 it is {M}/{N:,} = {grov[0]:.7f}; after r = 1 it is {grov[1]:.7f}; after r = 10 it is {grov[10]:.4f}; after r = 100 it is {grov[100]:.4f}.",
         explanation=(f"Running it gate by gate (about {4 * G_D + 2} gates on {N:,} amplitudes per round, for hundreds of rounds) "
                      "takes longer than the whole case. Insight: "
                      f"the amplifier acting on q0–q{G_D - 1} is H·X·MCZ·X·H, which maps every amplitude a → 2·mean − a "
                      f"*within its drill head* (block) of {HEAD:,} indices sharing the same q{G_D}–q{G_Q - 1} (up to a "
                      "global sign). Inside a head all rock amplitudes stay equal and all gem amplitudes stay equal, so "
                      "two numbers per head are enough; heads without gems never change. Each head is an independent "
                      f"Grover search: P(r) = Σ over heads (1/{NB})·sin²((2r+1)·asin(√(gems in head / {HEAD}))). Here the "
                      f"gem heads hold {', '.join(str(m) for m in per_head)} gems. The textbook "
                      f"sin²((2r+1)·asin(√({M}/{N}))) is wrong here."),
         solution_formula=closed,
         misreadings={"textbook formula (amplifier on all qubits)": lambda c: round(textbook[RQ], 4)})
    best = int(np.argmax(grov[1:]) + 1)
    peak_of = lambda m: round(math.pi / (4 * math.asin(math.sqrt(m / HEAD))) - .5)
    l5.q("L5Q2", f"Which r from 1 to {G_MAX_R} (inclusive) gives the highest success probability? (Compare unrounded "
                 "probabilities; a tie would go to the lower r.)", lambda c: best,
         explanation=lambda c: ("On its own, " + "; ".join(f"a head with {m} gem{'s' if m > 1 else ''} peaks near r ≈ {peak_of(m)}"
                                                           for m, _ in mix) + ". "
                                f"Their sum peaks at r = {best} (P = {grov[best]:.6f}). The Grover curve sheet charts "
                                f"every r, next to the textbook curve whose best r in range is {int(np.argmax(textbook[1:]) + 1)}."),
         misreadings={"textbook formula": lambda c: int(np.argmax(textbook[1:]) + 1)})

    b = case.level(99, "Overshoot", "Find when extra rounds start to hurt.", bonus=True, points=50)
    l = next(rr for rr in range(best + 1, G_MAX_R + 1) if grov[rr] < grov[best] / 2)
    b.q("B1", "Going on past your L5Q2 answer, what is the first r whose success probability is less than half of "
              "the L5Q2 peak probability?",
        lambda c: l,
        explanation=lambda c: f"Grover overshoots: past the peak the blocks rotate away again. P(r) first drops below "
                              f"{grov[best] / 2:.5f} at r = {l}.")
    case.cast = [("🛠️", "BERTHA-Q", "the quantum drill, frozen mid-dig"),
                 ("🪨", "Granite & Sons", "a quarry that spent the pension fund on her"),
                 ("🧑‍🔧", "You", "the only one who stayed late")]
    case.glossary = {"Amplitude": "one number per index; it can be negative. Probability = amplitude².",
                     "Index": "a whole number 0…2ⁿ−1 that labels one amplitude (one row of your list).",
                     "Qubit k": "binary digit (bit) k of the index, the one worth 2^k. Qubit 0 is the last digit.",
                     "Gate": "one step of the program; it rewrites the list of amplitudes by a stated rule.",
                     "Target / Control": "the qubit numbers a gate works on (columns of the Circuit table).",
                     "BITAND / BITXOR": "Excel functions that combine the binary digits of two numbers.",
                     "|00110⟩": "just a way of writing an index in binary, qubit 4 first; |00110⟩ = index 6.",
                     "Alive": "an index whose amplitude is not zero (rounding dust below 0.000001 counts as zero).",
                     "Round": "the six rows of the Grover sheet, applied once in order.",
                     "Oracle": "the gate that knows where the gems are: it flips the sign of each marked index.",
                     "MCZ": "flips the sign of every index whose listed bits are all 1.",
                     "Drill head": "a block of 65,536 neighbouring indices: head = INT(index / 65,536)."}
    case.codex = ("L4Q2", "M", 3, 6)          # gamer: L5Q2 (~60 possible r) leaked 1-in-2 via the codex
    case.icon, case.accent = "⛏️", "C55A11"
    case.finale = 'All answers in. BERTHA-Q hums, lowers her drill, and strikes gems.'
    for _lv in case.levels:
        _lv.par_minutes = {1: 3, 2: 10, 3: 4, 4: 4, 5: 9}.get(_lv.number)
        _lv.skills = {1: ['bit logic'], 2: ['simulator build'], 3: ['simulation'], 4: ['probability'], 5: ['insight', 'scaling up'], 99: ['overshoot']}.get(_lv.number, [])
    case.design_notes = {
        "Fair difficulty": [
            "Every gate is defined as index arithmetic on the Case sheet, with no physics knowledge needed and no "
            "hidden conventions (bit order, start state and tie-breaks are all stated).",
            "Worked examples at each level (a four-move toy and an early step in L1, the first H with its two "
            "amplitudes in L2, one index at three steps in L3, another qubit in L4, r = 0, 1, 10 and 100 in L5) let "
            "players check their simulator as they go. The generator rejects circuits whose examples show nothing "
            "(all zeros) or whose answers are give-aways (a qubit probability of 0, 0.5 or 1; every index alive).",
            "The gate rules are written as plain new(i)/old(i) formulas, not matrices, and the zero threshold for "
            "'alive' is stated, so floating-point dust is not a hidden trap.",
            "The difficulty is real: implementing seven gate types correctly, then spotting that the final level "
            "is too big for that simulator. Knowing *what* Grover does doesn't make it cheap to compute.",
            "BERTHA's story makes the overshoot bonus intuitive ('dig too late and the gems fade').",
        ],
        "Concept": ("Players build a working quantum-computer simulator from a written spec, then meet a problem "
                    "(Grover's search on 20 qubits, amplified inside 16 blocks of 16 qubits) that the simulator is too slow for. "
                    "The insight is the key."),
        "Intended approach": [
            "L1: classical bit logic only (BITXOR / BITAND / BITRSHIFT) on a single integer.",
            "L2–L4: a general APPLY(state, step) LAMBDA over a 32-row amplitude column, REDUCE'd over the circuit; "
            "probabilities are squares.",
            "L5: recognise that the diffuser reflects every amplitude about the mean, so each round is two array "
            "operations; or recognise the rotation and use P(r) = sin²((2r+1)θ).",
        ],
        "Why it's designed this way": [
            "Nobody has a pre-made gate-simulator LAMBDA, so everyone starts from the same written rules.",
            "Rules are given as index arithmetic, not matrices or bra-ket notation, so no physics knowledge is "
            "needed and everything maps to Excel bit functions.",
            "Only real-valued gates (H, X, Z, RY, CNOT, CZ, SWAP), because Excel's complex-number functions would "
            "be a distraction from the ideas.",
            "The prelude is classical so L1 is quick, but it still checks the bit-ordering convention before amplitudes "
            "appear: the generator keeps only circuits where reading qubit 0 as the top bit, exchanging control and "
            "target, or skipping CNOT/SWAP gives a different L1 answer, and where the L1 example already shows it.",
            "L3 deliberately asks for a *negative* amplitude: sign errors are the most common bug.",
            "Panel review found the textbook closed form solved L5 from memory (domain knowledge, not spreadsheet skill). "
            "Fix: the amplifier reaches only 16 of 20 qubits (in-world: it works inside one of 16 drill heads), so the reflection happens within 16 blocks and at least one block "
            "holds two or three gems. The textbook answer is now wrong by definition (checked by the wrong-answer map), while "
            "the 'reflect about the mean' insight still works, per block.",
            "The number of gems and how they are spread over the heads come from the seed (16 patterns, 3 to 12 gems), "
            "and so does the r asked in L5Q1. Before this, every seed gave the same three Level 5 answers, so anyone "
            "who had played a practice build knew 370 points of an event build.",
            "Panel round 4: 'impossible' now means longer than the 30-minute case. At 2^20 amplitudes × about 66 gates × "
            "hundreds of rounds, gate-by-gate needs tens of billions of operations (beyond the time box), while the per-block "
            "reflection needs about 6×10^8 and the closed form a few hundred. "
            "(Earlier sizing was 65,536 amplitudes × 200 rounds × about 50 gates, so gate-by-gate needed about 2.6 billion "
            "operations and fails, while the insight needs about 40 million or 1,000.) The ComplexityReport in code checks this.",
        ],
        "Traps & alternative routes": [
            "Treating qubit 0 as the most significant bit flips every index.",
            "Testing amplitude = 0 with exact equality fails on floating-point dust (RY of 180° leaves about 6E-17); "
            "the sheet tells players to treat anything below 0.000001 as zero.",
            "The diffuser equals the reflection only up to a global sign of −1, which doesn't affect probabilities. "
            "That's why the questions only ask for probabilities in L5.",
        ],
        "Research background": [
            "Grover, 'A fast quantum mechanical algorithm for database search' (1996).",
            "State-vector simulation as used in quantum SDKs; amplitude amplification geometry gives the closed form.",
        ],
    }
    return case


def complexity_report() -> ComplexityReport:
    N, gates = 2 ** G_Q, len(grover_iteration_gates(G_Q, G_D))
    # a one-off ~1 minute recalc is acceptable inside a 30-minute case, so the pass budget is 2 minutes
    rep = ComplexityReport(budget=Budget(max_recalc_seconds=120)).add(
        Approach("gate-by-gate, column per gate", formula_cells=G_MAX_R * gates * N,
                 ops=G_MAX_R * gates * N * 4),
        Approach("gate-by-gate REDUCE LAMBDA", formula_cells=1, array_elements=N,
                 ops=G_MAX_R * gates * N * 4, notes="a good generic simulator - still ~1 min recalc"),
        Approach("reflect about mean (REDUCE)", formula_cells=G_MAX_R, array_elements=N,
                 ops=G_MAX_R * N * 3),
        Approach("closed form sin²((2r+1)θ)", formula_cells=G_MAX_R, ops=G_MAX_R * 5),
    )
    assert_forces_approach(rep, must_fail=["gate-by-gate, column per gate", "gate-by-gate REDUCE LAMBDA"],
                           must_pass=["reflect about mean (REDUCE)", "closed form sin²((2r+1)θ)"])
    return rep


# ---- workbook -------------------------------------------------------------------------
GATE_FILL = {"H": "5B9BD5", "X": "E06666", "Z": "6AA84F", "RY": "E69138", "SWAP": "8E7CC3"}


def draw_circuit(ws, circ, top=4, left=3):
    canvas = GridCanvas(ws, N_Q, len(circ), top=top, left=left, cell_size=4.2, rulers=None, gridlines=False)
    wire = Font(name="Calibri", size=14, color="808080")
    for q in range(N_Q):
        lab = ws.cell(top + q, left - 1, f"q{q}")
        lab.font = Font(bold=True); lab.alignment = Alignment(horizontal="right", vertical="center")
        for s in range(len(circ)):
            cell = canvas.cell(q, s); cell.value = "─"; cell.font = wire
    for s, g in enumerate(circ):
        ws.cell(top - 1, left + s, s + 1).font = Font(size=8, color="7F7F7F")
        ws.cell(top - 1, left + s).alignment = Alignment(horizontal="center")
        t, c = g["target"], g.get("control")
        if g["gate"] in TWO_Q:
            for q in range(min(t, c) + 1, max(t, c)):
                canvas.paint(q, s, icon="┼", font_colour="404040", size=14)
            if g["gate"] == "SWAP":
                canvas.paint(t, s, GATE_FILL["SWAP"], "✕", "FFFFFF", bold=True)
                canvas.paint(c, s, GATE_FILL["SWAP"], "✕", "FFFFFF", bold=True)
            else:
                canvas.paint(c, s, icon="●", font_colour="000000", size=14)
                if g["gate"] == "CNOT":
                    canvas.paint(t, s, icon="⊕", font_colour="000000", size=16)
                else:                                   # CZ: two identical dots (it has no target/control roles)
                    canvas.paint(t, s, icon="●", font_colour="000000", size=14)
        else:
            canvas.paint(t, s, GATE_FILL[g["gate"]], g["gate"], "FFFFFF", bold=True)
    return canvas


def build(seed: int = 3, outdir: str | Path = "out/qubit_quarry"):
    case = make_case(seed)
    d = case.ctx.data
    b = CaseBuilder(case)
    note_font = Font(size=10, color="404040")

    # Circuit sheet: the table (the data players compute on) sits top-left where the sheet opens; the diagram
    # of the same steps is to its right, with a legend for every symbol underneath it.
    ws = b.data_sheet("Circuit", gridlines=False, tab_colour="5B9BD5")
    sheets.set_widths(ws, {1: 3, 2: 7, 3: 8, 4: 8, 5: 9, 6: 8, 7: 3, 8: 5})
    ws.cell(1, 2, f"BERTHA's program: {STEPS} steps on {N_Q} qubits (q0–q{N_Q - 1})").font = Font(bold=True, size=13)
    ws.cell(2, 2, "The Circuit table is the program: one row per step, run from the top. Target and Control are "
                  "qubit numbers (qubit k = bit k of the index, worth 2^k).").font = note_font
    ws.cell(3, 2, "H, X, Z and RY use the Target only. CNOT, CZ and SWAP use Target and Control. "
                  "Angle (in degrees) is for RY only.").font = note_font
    T0, DL = 5, 9                              # table header row; first diagram column
    sheets.write_table(ws, T0, 2, ["Step", "Gate", "Target", "Control", "Angle"],
                       [(g["step"], g["gate"], g["target"], g.get("control"), g.get("angle")) for g in d["circuit"]],
                       name="Circuit")
    ws.cell(T0 - 1, DL - 1, "The same program as a picture: one line per qubit, time runs left → right, "
                            "step numbers on top.").font = Font(bold=True, size=11)
    draw_circuit(ws, d["circuit"], top=T0 + 1, left=DL)
    lr = T0 + N_Q + 3                          # legend: under the diagram
    ws.cell(lr - 1, DL, "Symbols in the picture").font = Font(bold=True)
    legend = [("H", GATE_FILL["H"], "H gate"), ("X", GATE_FILL["X"], "X gate"), ("Z", GATE_FILL["Z"], "Z gate"),
              ("RY", GATE_FILL["RY"], "RY gate (its Angle is in the table)"),
              ("✕", GATE_FILL["SWAP"], "SWAP: a ✕ on each of its two qubits"),
              ("⊕", None, "CNOT: ⊕ on its Target qubit, ● on its Control qubit"),
              ("●", None, "CZ: ● on both of its qubits (no ⊕ in that step)"),
              ("┼", None, "the joining line only crosses this qubit: the gate does not use it"),
              ("─", None, "nothing happens to this qubit in this step")]
    for k, (sym, colour, text) in enumerate(legend):
        sw = ws.cell(lr + k, DL, sym)
        sw.alignment = Alignment(horizontal="center", vertical="center")
        sw.border = box()
        if colour:
            sw.fill, sw.font = fill(colour), Font(bold=True, color="FFFFFF")
        ws.cell(lr + k, DL + 1, " " + text).font = note_font

    # Grover sheet: the round, the gem list and the engineer's note the Case sheet says is taped here
    gw = b.data_sheet("Grover", tab_colour="7030A0")
    sheets.set_widths(gw, {1: 3, 2: 8, 3: 10, 4: 12, 5: 70, 6: 3, 7: 12})
    N, HEAD, M = 2 ** G_Q, 2 ** G_D, len(d["marked"])
    gw.cell(1, 2, f"BERTHA's dig plan: {G_Q} qubits, {N:,} amplitudes (index 0 to {N - 1:,})").font = Font(bold=True, size=13)
    plain = dict(font=note_font, alignment=Alignment(horizontal="left", vertical="top", wrap_text=True))
    sticky = dict(font=Font(size=11, color="3F3F3F"), fill=fill("FFF2CC"),
                  alignment=Alignment(horizontal="left", vertical="top", wrap_text=True))
    r = sheets.write_paragraph(gw, 2, 2, "One round = rows 1 to 6 of the table below, in that order. Row 1 (ORACLE) flags "
                               f"the gems; rows 2–6 are the amplifier. The Marked table on the right lists the {M} gem "
                               "indices.", 4, style=plain)
    r = sheets.write_paragraph(gw, r, 2, f"Drill head of an index = INT(index / {HEAD:,}), a whole number 0–{NB - 1} "
                               f"(bits {G_D}–{G_Q - 1} of the index). Each head owns {HEAD:,} neighbouring indices. Rows "
                               "2–6 never move amplitude from one head to another.", 4, style=plain)
    r = sheets.write_paragraph(gw, r, 2, "📝 Engineer's note: \"Rows 2–6 together do this inside each head: every "
                               "amplitude a becomes 2 × (that head's average) − a, then every sign flips. Check it on a "
                               "2-qubit toy if you don't believe me.\"  (Flipping every sign never changes a "
                               "probability.)", 4, style=sticky)
    qs = f"q0 … q{G_D - 1}"
    rows = [(1, "ORACLE", "all", "multiply the amplitude of every gem index (Marked table) by −1"),
            (2, "H", qs, f"the H rule on each of qubits 0–{G_D - 1}, one after the other ({G_D} gates)"),
            (3, "X", qs, f"the X rule on each of qubits 0–{G_D - 1} ({G_D} gates)"),
            (4, "MCZ", qs, f"multiply by −1 the amplitude of every index whose bits 0–{G_D - 1} are all 1"),
            (5, "X", qs, f"the X rule on each of qubits 0–{G_D - 1} ({G_D} gates)"),
            (6, "H", qs, f"the H rule on each of qubits 0–{G_D - 1} ({G_D} gates)")]
    sheets.write_table(gw, r + 1, 2, ["Row", "Gate", "Qubits", "What it does"], rows, name="GroverRound")
    sheets.write_table(gw, r + 1, 7, ["Marked"], [(m,) for m in d["marked"]], name="Marked",
                       number_formats={"Marked": "0"})
    @b.solution
    def worked(b: CaseBuilder):
        from openpyxl.chart import LineChart, Reference
        from openpyxl.formatting.rule import ColorScaleRule
        # state vector after every step, colour-coded (red negative, blue positive)
        ws = b.solution_sheet("State trace", "Every amplitude after every step (columns = steps, rows = basis "
                              "indices), coloured red/blue by sign. Players can find the first step where "
                              "their simulator differs; sign errors show up as a red/blue swap.", gridlines=False)
        ws.cell(1, 2, "Amplitude of every basis index after each step (red < 0 < blue)").font = Font(bold=True, size=13)
        sheets.set_widths(ws, {1: 2, 2: 7, 3: 9})
        ws.cell(3, 2, "Index").font = Font(bold=True)
        ws.cell(3, 3, "q4…q0").font = Font(bold=True)
        states = [run(d["circuit"], N_Q, k) for k in range(STEPS + 1)]
        for k in range(STEPS + 1):
            h = ws.cell(3, 4 + k, k)
            h.font = Font(bold=True); h.alignment = Alignment(horizontal="center")
            ws.column_dimensions[sheets.col(4 + k)].width = 7.5
        ws.cell(2, 4, "step →").font = Font(italic=True, color="7F7F7F")
        for i in range(2 ** N_Q):
            ws.cell(4 + i, 2, i)
            ws.cell(4 + i, 3, format(i, f"0{N_Q}b")).font = Font(name="Consolas")
            for k, st in enumerate(states):
                v = round(float(st[i]), 4)
                c = ws.cell(4 + i, 4 + k, 0 if abs(v) < 1e-9 else v)
                c.number_format = '0.000;-0.000;""'
                c.font = Font(size=9)
        rng = f"D4:{sheets.col(4 + STEPS)}{3 + 2 ** N_Q}"
        ws.conditional_formatting.add(rng, ColorScaleRule(start_type="num", start_value=-1, start_color="F8696B",
                                                          mid_type="num", mid_value=0, mid_color="FFFFFF",
                                                          end_type="num", end_value=1, end_color="5A8AC6"))
        ws.freeze_panes = "D4"

        # Grover curve: live closed form next to the reflection simulation
        gw = b.solution_sheet("Grover curve", f"Success probability for r = 0…{G_MAX_R} using two independent shortcuts: "
                              "live Excel closed-form formulas and the reflect-about-mean simulation. They "
                              "agree, which confirms the insight Level 5 relies on, and the chart shows the "
                              "peak and the overshoot (bonus).")
        gw.cell(1, 2, "Grover success probability by iteration count").font = Font(bold=True, size=13)
        counts = Counter(m >> G_D for m in d["marked"])
        terms = "+".join(f"SIN((2*B{{r}}+1)*ASIN(SQRT({mb}/{2 ** G_D})))^2" for mb in counts.values())
        gw.cell(2, 2, f"Gems per block (high qubits q{G_D}–q{G_Q - 1}): {dict(sorted(counts.items()))}").font = Font(bold=True)
        sheets.set_widths(gw, {1: 2, 2: 6, 3: 18, 4: 18, 5: 18})
        grov = grover_reflection(G_Q, d["marked"], G_MAX_R, G_D)
        for j, h in enumerate(["r", "P block formula", "P mirror sim", "P textbook (wrong)"]):
            hc = gw.cell(4, 2 + j, h)
            hc.font, hc.fill = Font(bold=True, color="FFFFFF"), fill("305496")
        for r_ in range(G_MAX_R + 1):
            gw.cell(5 + r_, 2, r_)
            gw.cell(5 + r_, 3, "=(" + terms.replace("{r}", str(5 + r_)) + f")/{2 ** (G_Q - G_D)}").number_format = "0.000000"
            gw.cell(5 + r_, 4, round(grov[r_], 6)).number_format = "0.000000"
            gw.cell(5 + r_, 5, f"=SIN((2*B{5 + r_}+1)*ASIN(SQRT({len(d['marked'])}/2^{G_Q})))^2").number_format = "0.000000"
        ch = LineChart()
        ch.title, ch.y_axis.title, ch.x_axis.title = "P(success) vs r", "probability", "iterations r"
        ch.add_data(Reference(gw, min_col=4, min_row=4, max_row=5 + G_MAX_R), titles_from_data=True)
        ch.add_data(Reference(gw, min_col=5, min_row=4, max_row=5 + G_MAX_R), titles_from_data=True)
        ch.set_categories(Reference(gw, min_col=2, min_row=5, max_row=5 + G_MAX_R))
        ch.height, ch.width = 9, 22
        gw.add_chart(ch, "F4")

    return b, b.save(Path(outdir) / "qubit_quarry.xlsx")


if __name__ == "__main__":
    from excelcase import render, validate
    print(complexity_report().table(), "\n")
    from excelcase.event import seed_from_argv
    seed = seed_from_argv(sys.argv, 3)
    builder, paths = build(seed)
    print(validate.full_check(builder, paths, make_case=make_case, formulas=False))
    out = Path(paths["player"]).parent
    render.render_sheet(paths["player"], out / "circuit.png", sheet="Circuit", cell_range="A1:AS24", scale=2)
    render.render_sheet(paths["player"], out / "case.png", sheet="Case", cell_range="A1:K60", scale=1.3)
    render.render_sheet(paths["solution"], out / "solution_key.png", sheet="Answer Key", scale=1.2)
    render.render_sheet(paths["solution"], out / "solution_state.png", sheet="State trace", cell_range="A1:AN36", scale=1.5)
    render.render_libreoffice(paths["solution"], out / "solution_grover.png", sheet="Grover curve")
    print({k: v["answer"] for k, v in builder.case.answer_key().items()})
