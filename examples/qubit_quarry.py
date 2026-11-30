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
  routes are not.

    python examples/qubit_quarry.py [seed]
"""
from __future__ import annotations

import math
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import numpy as np
from openpyxl.styles import Alignment, Font

from excelcase import Case, CaseBuilder, ComplexityReport, GridCanvas, Legend, assert_forces_approach
from excelcase import generators as gen, sheets
from excelcase.complexity import Approach, Budget
from excelcase.styles import fill

N_Q, STEPS, PRELUDE = 5, 36, 8
G_Q, G_MARKED, G_MAX_R = 20, 5, 300
G_D = 16          # in-world: q16..q19 pick one of 16 drill heads; the amplifier works inside a head only
NB = 2 ** (G_Q - G_D)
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
    from collections import Counter
    per_block = Counter(m >> d for m in marked)
    return sum(2 ** (d - n) * grover_closed_form(d, mb, r) for mb in per_block.values())


# ---- data -------------------------------------------------------------------------------
def _alive_sum(circ, k):
    return int(sum(i for i, a in enumerate(run(circ, N_Q, k)) if abs(a) > 1e-9))


def _checkpoint_step(circ):
    """A step where the alive set changes on both sides (so off-by-one mistakes are detectable)."""
    ok = [k for k in range(12, STEPS - 4) if len({_alive_sum(circ, k - 1), _alive_sum(circ, k), _alive_sum(circ, k + 1)}) == 3]
    return max(ok, key=lambda k: (_alive_sum(circ, k) >= 100, -k)) if ok else None


def generate(seed: int) -> dict:
    """Retry circuits until the data tests the off-by-one rule for L2."""
    for attempt in range(100):
        d = _generate_once(gen.rng(seed if attempt == 0 else seed * 1000 + attempt))
        d["k2"] = _checkpoint_step(d["circuit"])
        if d["k2"] is not None:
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
    blocks = r.sample(range(2 ** (G_Q - G_D)), G_MARKED - 1)          # one block gets two gems, so two
    marked = sorted({(blocks[0] << G_D) | x for x in r.sample(range(2 ** G_D), 2)} |   # frequencies interfere
                    {(b_ << G_D) | r.randrange(2 ** G_D) for b_ in blocks[1:]})
    amp_probe = r.randrange(2 ** N_Q)
    return dict(circuit=circ, marked=marked, amp_probe=amp_probe, qubit_probe=r.randrange(N_Q))


def make_case(seed: int = 3) -> Case:
    d = generate(seed)
    circ = d["circuit"]
    final = run(circ, N_Q)
    probs = final ** 2
    grov = grover_reflection(G_Q, d["marked"], G_MAX_R, G_D)
    textbook = [grover_closed_form(G_Q, G_MARKED, k) for k in range(G_MAX_R + 1)]
    # probe a clearly non-zero amplitude, preferring a negative one (sign errors are the classic slip)
    cands = [i for i in range(2 ** N_Q) if final[i] < -0.05] or [i for i in range(2 ** N_Q) if abs(final[i]) > 0.05]
    d["amp_probe"] = cands[d["amp_probe"] % len(cands)]
    case = Case(title="Qubit Quarry", tagline="Five qubits, one circuit, and a needle in a million haystacks.",
                seed=seed,
                hook="BERTHA-Q, the world's first quantum mining drill, crashed mid-shift. Nobody knows "
                     "where she was about to dig, and she was about to dig.",
                story=("Granite & Sons Quarry spent the pension fund on BERTHA-Q, a drill that 'feels' for gems with "
                       "qubits instead of guessing. This morning she froze mid-program with the drill bit spinning. "
                       "The engineers have gone home. You have the program printout (Circuit sheet) and the dig plan "
                       "she was running (Grover sheet).\n\n"
                       "How BERTHA thinks: her state is a list of 2ⁿ numbers called amplitudes, one per basis index "
                       "0 … 2ⁿ−1. Each gate rewrites the list using the rules below. When she 'measures', she picks "
                       "index i with probability amplitude(i)². Amplitudes can be negative, and that's where the "
                       "magic (and the bugs) live."),
                mission=["Rebuild BERTHA's 5-qubit program step by step, following the gate rules exactly.",
                         "Report what her state looks like at the checkpoints asked for: indices, amplitudes, probabilities.",
                         "Then crack her 20-qubit dig plan: work out how likely she is to hit a gem seam after r "
                         "'amplify' rounds, and the best moment to dig."],
                epilogue=("BERTHA-Q powers down with a contented beep. In her logs, one line stands out: "
                          "'NEXT JOB: The Hollow Mountain. Crystal survey requested by S. Cove.'"),
                rules=[
                    "BERTHA's state is a list of 32 numbers (amplitudes), one per basis index 0–31. Qubit k is bit k "
                    "of the index (qubit 0 = least significant bit): index 6 = |00110⟩ means q1 = q2 = 1.",
                    "Start: amplitude 1 at index 0, all others 0. The Circuit sheet lists the gates (steps) in order.",
                    "Ties go to the lowest index."])
    case.ctx.data.update(d)

    K2 = d["k2"]
    CK = next(k for k in (12, 13, 14, 11) if abs(k - K2) > 1)          # checkpoints never sit on/next to K2 (leak)
    CK2 = next(k for k in (24, 25, 23, 26) if abs(k - K2) > 1)
    l1 = case.level(1, "Wiring", "Follow steps 1–8 (only X, CNOT and SWAP), which simply move BERTHA between basis indices.",
                    rules=["X on qubit t flips bit t of the index: amplitude moves from i to i XOR 2^t.",
                           "CNOT(control c, target t): for every index whose bit c is 1, flip bit t (new(i) = old(i XOR "
                           "2^t)). Other amplitudes are unchanged.",
                           "SWAP(c, t): new(i) = old(i with bits c and t exchanged)."],
                    points=60,
                    story_beat="Warm-up: BERTHA's first eight steps are plain old bit-flips. No quantum weirdness yet.",
                    breadcrumb="Step 9 on the printout reads 'H'. The engineers' sticky note says: 'here be dragons'.")
    l1.q("L1Q1", "How many two-qubit gates (CNOT, CZ, SWAP) does the whole circuit contain?",
         lambda c: sum(g["gate"] in TWO_Q for g in c["circuit"]),
         example=f"the first 8 steps contain {sum(g['gate'] in TWO_Q for g in circ[:8])}.",
         explanation="Count rows of the Circuit table whose Gate is CNOT, CZ or SWAP.",
         solution_formula='SUM(COUNTIF(Circuit[Gate],{"CNOT","CZ","SWAP"}))')
    after = lambda k: int(np.argmax(np.abs(run(circ, N_Q, k))))
    l1.q("L1Q2", "After step 8, which basis index has amplitude 1?", lambda c: after(PRELUDE),
         example=f"after step 3 it is index {after(3)}.",
         explanation=("Track one integer. X on qubit t is BITXOR(i, 2^t). CNOT flips bit t only if bit c is set. "
                      "SWAP exchanges bits c and t."),
         solution_formula=('REDUCE(0,SEQUENCE(8),LAMBDA(i,s,LET(g,INDEX(Circuit[Gate],s),t,INDEX(Circuit[Target],s),'
                           'c,INDEX(Circuit[Control],s),bt,BITAND(BITRSHIFT(i,t),1),bc,BITAND(BITRSHIFT(i,c),1),'
                           'SWITCH(g,"X",BITXOR(i,2^t),"CNOT",BITXOR(i,bc*2^t),"SWAP",BITXOR(i,(bt<>bc)*(2^t+2^c))))))'))

    nz = lambda k: int(np.sum(np.abs(run(circ, N_Q, k)) > 1e-9))
    alive = lambda k: int(sum(i for i, a in enumerate(run(circ, N_Q, k)) if abs(a) > 1e-9))
    # checkpoint step where the alive set changes on both sides, so an off-by-one step gives a different answer
    l2 = case.level(2, "Superposition", f"Run the circuit up to step {K2} and find which indices are 'alive' (non-zero). "
                    "This is where you build your simulator: one formula pattern per gate type, applied one row "
                    "(step) at a time. Everything after this reuses it.", points=200,
                    rules=["Single-qubit gate [[a,b],[c,d]] on qubit t: for each index i whose bit t is 0, let j = i + "
                           "2^t; then new(i) = a·old(i) + b·old(j) and new(j) = c·old(i) + d·old(j).",
                           "H = [[s, s],[s, −s]] with s = 1/√2.   X = [[0,1],[1,0]].   Z = [[1,0],[0,−1]].   "
                           "RY(θ) = [[cos θ/2, −sin θ/2],[sin θ/2, cos θ/2]] with θ in degrees (Angle column).",
                           "CZ(c, t): negate the amplitude of every index where bits c and t are both 1."],
                    story_beat="Each H gate splits BERTHA's attention in two. She is now, technically, digging in several places at once.",
                    breadcrumb="Some amplitudes on your sheet have turned negative. That's not a bug. Probably.")
    l2.q("L2Q1", f"After step {K2}, add up the indices of every basis state with a non-zero amplitude.", lambda c: alive(K2),
         example=f"after step 9 there are {nz(9)} alive indices, adding up to {alive(9)}.",
         misreadings={"off by one step (one too few)": lambda c: alive(K2 - 1), "one step too many": lambda c: alive(K2 + 1)},
         explanation=("Build the general simulator here: one APPLY(state, step) LAMBDA covering every gate rule, "
                      "run with REDUCE over the steps. Then count ABS(amplitude) > 1E-9 (use a tolerance, never = 0). "
                      "The State trace sheet shows every intermediate state."),
         solution_formula=('APPLY = LAMBDA(s,k, LET(n,ROWS(s), i,SEQUENCE(n)-1, g,INDEX(Circuit[Gate],k), t,INDEX(Circuit[Target],k), '
                           'c,INDEX(Circuit[Control],k), bt,BITAND(BITRSHIFT(i,t),1), j,BITXOR(i,2^t), '
                           'm,SWITCH(g,"H",{1,1;1,-1}/SQRT(2),"X",{0,1;1,0},"Z",{1,0;0,-1},"RY",LET(h,RADIANS(INDEX(Circuit[Angle],k))/2,'
                           '{1,0;0,1}*COS(h)+{0,-1;1,0}*SIN(h)),0), ... ))'))

    l3 = case.level(3, "Interference", "Run the whole circuit and report one amplitude, sign included.", points=200,
                    rules=["Decimal answers: give 4 decimal places (accepted within ±0.00006). Keep the minus sign."],
                    story_beat="Positive and negative amplitudes cancel like waves, which is how BERTHA rules out bad dig sites.",
                    breadcrumb="The amplitudes are set. Time to see what BERTHA would actually do if you pressed 'measure'.")
    l3.q("L3Q1", f"After the full circuit, what is the amplitude of index {d['amp_probe']}? (4 dp, keep the sign)",
         lambda c: round(float(final[c['amp_probe']]), 4), tolerance=0.00006,
         example=(lambda cp: f"checkpoints for index {cp}: {run(circ, N_Q, CK)[cp] + 0.0:+.4f} after step {CK}, "
                             f"{run(circ, N_Q, CK2)[cp] + 0.0:+.4f} after step {CK2} and {final[cp] + 0.0:+.4f} after step {STEPS}.")(
             next((i for i in range(2 ** N_Q) if i != d["amp_probe"] and min(abs(run(circ, N_Q, CK)[i]),
                   abs(run(circ, N_Q, CK2)[i]), abs(final[i])) > 0.05),
                  next(i for i in range(2 ** N_Q) if i != d["amp_probe"] and abs(final[i]) > 0.05))),
         explanation=lambda c: (f"Run all {STEPS} steps and read index {c['amp_probe']}: {final[c['amp_probe']]:+.6f}. "
                                "A sign error in Z, CZ or RY shows up here first (column 36 of State trace)."))

    l4 = case.level(4, "Measurement", "Turn the final amplitudes into probabilities.", points=220,
                    story_beat="Square every amplitude and you get BERTHA's odds. Reading them correctly is the job.",
                    breadcrumb="The program was only the warm-up. Under it, the real dig plan: 20 qubits, 1,048,576 seams, 5 of them gems.")
    qp = d["qubit_probe"]
    l4.q("L4Q1", f"What is the probability that qubit {qp} reads 1? (4 dp)",
         lambda c: round(float(probs[(np.arange(2 ** N_Q) >> qp) & 1 == 1].sum()), 4), tolerance=0.00006,
         example=f"the probability that qubit {(qp + 1) % N_Q} reads 1 is "
                 f"{probs[(np.arange(2 ** N_Q) >> ((qp + 1) % N_Q)) & 1 == 1].sum():.4f}.",
         explanation=f"Square every final amplitude, then sum those whose index has bit {qp} set.",
         solution_formula=f'SUMPRODUCT(final^2, BITAND(BITRSHIFT(SEQUENCE(32)-1,{qp}),1))')
    rev = lambda i: int(format(i, f"0{N_Q}b")[::-1], 2)
    l4.q("L4Q2", "BERTHA's average dig site: what is Σ index × probability over all 32 indices? (4 dp)",
         lambda c: round(float(np.dot(np.arange(2 ** N_Q), probs)), 4), tolerance=0.00006,
         example=f"after step {CK2} it would be {float(np.dot(np.arange(2 ** N_Q), run(circ, N_Q, CK2) ** 2)):.4f}.",
         explanation=lambda c: f"SUMPRODUCT(SEQUENCE(32)−1, final²) = {float(np.dot(np.arange(2 ** N_Q), probs)):.4f}. "
                               f"The most likely single index is {int(np.argmax(probs))}.",
         solution_formula="SUMPRODUCT(SEQUENCE(32)-1, final^2)",
         misreadings={"amplitudes not squared": lambda c: round(float(np.dot(np.arange(2 ** N_Q), np.abs(final))), 4),
                      "qubit order reversed": lambda c: round(float(sum(rev(i) * p for i, p in enumerate(probs))), 4)})

    l5 = case.level(5, "Grover's search",
                    f"Predict how likely BERTHA's {G_Q}-qubit dig plan (Grover sheet) is to hit a gem after r rounds.",
                    rules=[f"Start from index 0 and apply H to all {G_Q} qubits ({2 ** G_Q:,} amplitudes), then repeat "
                           "the round listed on the Grover sheet r times.",
                           "ORACLE: negate the amplitude of every marked (gem) index. MCZ on qubits q0…q(k): negate "
                           "every index whose bits 0…k are all 1.",
                           f"BERTHA has 16 drill heads: a seam's head is INT(index / 65,536) (qubits q{G_D}–q{G_Q - 1}). "
                           f"Her amplifier (the H/X/MCZ part of a round) works inside a head, on q0–q{G_D - 1} only.",
                           "Success = total probability of the marked indices."],
                    points=320,
                    story_beat="Each 'amplify' round nudges probability from rock towards gems. Too few and BERTHA "
                               "digs rubble. Too many and the gems fade back into rock. Taped to the Grover sheet is "
                               "the engineer's note: \"One amplifier pass (the H, X, MCZ, X, H gates) does the same as "
                               "this, inside each drill head: replace every amplitude a by 2 × (that head's average) − a, "
                               "then flip every sign. Check it on a 2-qubit toy with your simulator if you don't "
                               "believe me.\" (Flipping every sign never changes a probability.)")
    RQ = max(range(5, 60), key=lambda k: abs(grov[k] - textbook[k]))      # where the textbook answer is most wrong
    l5.q("L5Q1", f"What is the success probability after r = {RQ} rounds? (4 dp)",
         lambda c: round(grov[RQ], 4), tolerance=0.00006,
         example=f"after r = 0 it is {G_MARKED}/{2 ** G_Q:,} = {grov[0]:.7f}; after r = 1 it is {grov[1]:.7f}; after r = 10 it is {grov[10]:.4f}; after r = 100 it is {grov[100]:.4f}.",
         explanation=(f"Running it gate by gate (about {4 * G_D + 2} gates on {2 ** G_Q:,} amplitudes per round, for hundreds of rounds) "
                      "takes longer than the whole case. Insight: "
                      f"the amplifier acting on q0–q{G_D - 1} is H·X·MCZ·X·H, which maps every amplitude a → 2·mean − a "
                      f"*within its drill head* (block) of {2 ** G_D:,} indices sharing the same q{G_D}–q{G_Q - 1} (up to a "
                      f"global sign). So each head is an independent Grover search: P(r) = Σ over heads (1/{NB})·"
                      f"sin²((2r+1)·asin(√(gems in head / {2 ** G_D}))). The textbook sin²((2r+1)·asin(√(5/{2 ** G_Q}))) is wrong here."),
         solution_formula=f"(3*SIN((2*R+1)*ASIN(SQRT(1/{2 ** G_D})))^2 + SIN((2*R+1)*ASIN(SQRT(2/{2 ** G_D})))^2)/{NB}",
         misreadings={"textbook formula (amplifier on all qubits)": lambda c: round(textbook[RQ], 4)})
    best = int(np.argmax(grov[1:]) + 1)
    l5.q("L5Q2", f"Which r between 1 and {G_MAX_R} gives the highest success probability? (Compare unrounded "
                 "probabilities; a tie would go to the lower r.)", lambda c: best,
         explanation=lambda c: (f"Heads with one gem peak near r ≈ {round(math.pi / (4 * math.asin(math.sqrt(1 / 2 ** G_D))) - .5)} and the head with "
                                f"two gems near r ≈ {round(math.pi / (4 * math.asin(math.sqrt(2 / 2 ** G_D))) - .5)}. "
                                f"Their sum peaks at r = {best} (P = {grov[best]:.6f}). The Grover curve sheet charts "
                                f"every r, next to the textbook curve that peaks at r = {int(np.argmax(textbook[1:]) + 1)}."),
         misreadings={"textbook formula": lambda c: int(np.argmax(textbook[1:]) + 1)})

    b = case.level(99, "Overshoot", "Find when extra rounds start to hurt.", bonus=True, points=50)
    l = next(rr for rr in range(best + 1, G_MAX_R + 1) if grov[rr] < grov[best] / 2)
    b.q("B1", "What is the first r after the L5Q2 peak where the success probability falls below half of that peak value?",
        lambda c: l,
        explanation=lambda c: f"Grover overshoots: past the peak the blocks rotate away again. P(r) first drops below "
                              f"{grov[best] / 2:.5f} at r = {l}.")
    case.cast = [("🛠️", "BERTHA-Q", "the quantum drill, frozen mid-dig"),
                 ("🪨", "Granite & Sons", "a quarry that spent the pension fund on her"),
                 ("🧑‍🔧", "You", "the only one who stayed late")]
    case.glossary = {"Amplitude": "one number per basis index; it can be negative. Probability = amplitude².",
                     "Basis index": "a whole number 0…2ⁿ−1; its binary digits are the qubits (qubit 0 = last digit).",
                     "Gate": "one step of the program; it rewrites the list of amplitudes by a stated rule.",
                     "BITAND / BITXOR": "Excel functions that combine the binary digits of two numbers.",
                     "|00110⟩ (ket)": "just a way of writing a basis index in binary, qubit 4 first; |00110⟩ = index 6.",
                     "Oracle": "the gate that knows where the gems are: it flips the sign of each marked index.",
                     "MCZ": "multi-controlled Z: flips the sign of indices whose listed bits are all 1.",
                     "Reflection": "a → 2·average − a: values above the average drop below it by the same amount, and vice versa."}
    case.codex = ("L4Q2", "M", 3, 6)          # gamer: L5Q2 (~60 possible r) leaked 1-in-2 via the codex
    case.icon, case.accent = "⛏️", "C55A11"
    case.finale = 'All answers in. BERTHA-Q hums, lowers her drill, and strikes gems.'
    for _lv in case.levels:
        _lv.par_minutes = {1: 3, 2: 10, 3: 4, 4: 4, 5: 9}.get(_lv.number)
        _lv.skills = {1: ['bit logic'], 2: ['simulator build'], 3: ['simulation'], 4: ['probability'], 5: ['insight', 'per-block reflection'], 99: ['overshoot']}.get(_lv.number, [])
    case.design_notes = {
        "Fair difficulty": [
            "Every gate is defined as index arithmetic on the Case sheet, with no physics knowledge needed and no "
            "hidden conventions (bit order, start state and tie-breaks are all stated).",
            "Worked examples at each level (after step 3, after step 9, after step 12, r = 0 and r = 1) let players "
            "check their simulator as they go.",
            "The difficulty is real: implementing seven gate types correctly, then spotting that the final level "
            "is too big for that simulator. Knowing *what* Grover does doesn't make it cheap to compute.",
            "BERTHA's story makes the overshoot bonus intuitive ('dig too late and the gems fade').",
        ],
        "Concept": ("Players build a working quantum-computer simulator from a written spec, then meet a problem "
                    "(Grover's search on 16 qubits) that the simulator is too slow for. The insight is the key."),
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
            "The prelude is classical so L1 is quick, but it still checks the bit-ordering convention before amplitudes appear.",
            "L3 deliberately asks for a *negative* amplitude: sign errors are the most common bug.",
            "Panel review found the textbook closed form solved L5 from memory (domain knowledge, not spreadsheet skill). "
            "Fix: the amplifier reaches only 16 of 20 qubits (in-world: it works inside one of 16 drill heads), so the reflection happens within 16 blocks and one block "
            "holds two gems. The textbook answer is now wrong by definition (checked by the wrong-answer map), while "
            "the 'reflect about the mean' insight still works, per block.",
            "Panel round 4: 'impossible' now means longer than the 30-minute case. At 2^20 amplitudes × about 66 gates × "
            "hundreds of rounds, gate-by-gate needs tens of billions of operations (beyond the time box), while the per-block "
            "reflection needs about 6×10^8 and the closed form a few hundred. "
            "(Earlier sizing was 65,536 amplitudes × 200 rounds × about 50 gates, so gate-by-gate needed about 2.6 billion "
            "operations and fails, while the insight needs about 40 million or 1,000. The ComplexityReport in code checks this.",
        ],
        "Traps & alternative routes": [
            "Treating qubit 0 as the most significant bit flips every index.",
            "Testing amplitude = 0 with exact equality fails on floating-point dust; use ABS() < 1E-9.",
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
                canvas.paint(t, s, icon="⊕" if g["gate"] == "CNOT" else "●", font_colour="000000", size=16)
        else:
            label = g["gate"] if g["gate"] != "RY" else f"RY"
            canvas.paint(t, s, GATE_FILL[g["gate"]], label, "FFFFFF", bold=True)
    return canvas


def build(seed: int = 3, outdir: str | Path = "out/qubit_quarry"):
    case = make_case(seed)
    d = case.ctx.data
    b = CaseBuilder(case)

    ws = b.data_sheet("Circuit", gridlines=False, tab_colour="5B9BD5")
    ws.cell(1, 2, "Circuit diagram (time flows left → right; step numbers on top)").font = Font(bold=True, size=13)
    canvas = draw_circuit(ws, d["circuit"])
    lg = Legend().add("Hadamard", "H", "5B9BD5").add("Pauli-X (NOT)", "X", "E06666").add("Pauli-Z", "Z", "6AA84F") \
        .add("RY(θ) rotation", "RY", "E69138").add("SWAP", "✕", "8E7CC3").add("CNOT: ● control, ⊕ target", "⊕") \
        .add("CZ: ● on both qubits", "●")
    side = 3 + len(d["circuit"]) + 1          # first column right of the diagram
    canvas.legend(lg, top=3, left=side, label_width=26)
    sheets.set_widths(ws, {side + 3: 7, side + 4: 7, side + 5: 8, side + 6: 8, side + 7: 7})
    sheets.write_table(ws, 3, side + 3, ["Step", "Gate", "Target", "Control", "Angle"],
                       [(g["step"], g["gate"], g["target"], g.get("control"), g.get("angle")) for g in d["circuit"]],
                       name="Circuit")

    gw = b.data_sheet("Grover", tab_colour="7030A0")
    sheets.set_widths(gw, {1: 2, 2: 10, 3: 12, 4: 40, 6: 12})
    gw.cell(1, 2, f"Grover search on {G_Q} qubits").font = Font(bold=True, size=13)
    rows = [(1, "ORACLE", "-", "negate the marked indices"),
            (2, "H", f"q0 … q{G_D - 1}", f"one H on each of q0–q{G_D - 1} (the amplifier can't reach q{G_D}–q{G_Q - 1}, the drill-head selector)"),
            (3, "X", f"q0 … q{G_D - 1}", f"one X on each of q0–q{G_D - 1}"),
            (4, "MCZ", f"q0 … q{G_D - 1}", f"negate every index whose bits 0–{G_D - 1} are all 1"),
            (5, "X", f"q0 … q{G_D - 1}", f"one X on each of q0–q{G_D - 1}"),
            (6, "H", f"q0 … q{G_D - 1}", f"one H on each of q0–q{G_D - 1}")]
    sheets.write_table(gw, 3, 2, ["Order", "Gate", "Qubits", "Note"], rows, name="GroverIteration")
    sheets.write_table(gw, 3, 6, ["Marked"], [(m,) for m in d["marked"]], name="Marked")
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
        gw = b.solution_sheet("Grover curve", "Success probability for r = 0…200 using two independent shortcuts: "
                              "live Excel closed-form formulas and the reflect-about-mean simulation. They "
                              "agree, which confirms the insight Level 5 relies on, and the chart shows the "
                              "peak and the overshoot (bonus).")
        gw.cell(1, 2, "Grover success probability by iteration count").font = Font(bold=True, size=13)
        from collections import Counter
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
            gw.cell(5 + r_, 5, f"=SIN((2*B{5 + r_}+1)*ASIN(SQRT({G_MARKED}/2^{G_Q})))^2").number_format = "0.000000"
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
    render.render_sheet(paths["player"], out / "circuit.png", sheet="Circuit", cell_range="A1:BC20", scale=2)
    render.render_sheet(paths["player"], out / "case.png", sheet="Case", cell_range="A1:K60", scale=1.3)
    render.render_sheet(paths["solution"], out / "solution_key.png", sheet="Answer Key", scale=1.2)
    render.render_sheet(paths["solution"], out / "solution_state.png", sheet="State trace", cell_range="A1:AN36", scale=1.5)
    render.render_libreoffice(paths["solution"], out / "solution_grover.png", sheet="Grover curve")
    print({k: v["answer"] for k, v in builder.case.answer_key().items()})
