# What makes an Excel-esports case – research notes

Sources: Microsoft Excel World Championship (MEWC) / Financial Modeling World Cup
(FMWC) coverage and rules pages, Excel Esports battle write-ups (Excel Campus
"Square of Fortune", the 2022 ESPN All-Star Battle, MEWC "maze" cases, the 2025
British battle "Whodunnit"), and press coverage (PCWorld, TechRadar, The Register).

## Format conventions (what the framework encodes)

| Convention seen in the market | How `excelcase` represents it |
|---|---|
| A **case** is one self-contained puzzle world, played in about **30 minutes** | `Case(time_limit_minutes=30)` |
| Questions sit in **levels** of rising difficulty and points (5–8 levels, plus **bonus** questions) | `Case.level(n, …)`, `bonus=True`; `validate_case` warns on short ladders or falling points |
| A **1,000-point** scale; ties go to whoever finishes first | `total_points=1000`; `assign_points()` splits points on a rising curve, summing exactly |
| Answers are short **number or text type-ins**, never essays | `answer_type="number"/"text"`; validator warns on long text answers |
| **No domain knowledge** is needed (MEWC is explicitly non-financial); all rules are in the case | Rules and story live on the Case sheet; every rule needed is stated there |
| **Worked examples** ("for X the answer is Y") let players self-check a formula before applying it | `Question.example`; validator notes when few questions have one |
| Levels **build on each other** (a level-2 formula is reused in level 4) | Solvers share helpers through `CaseContext` (see `walk()` in the treasure example) |
| **Game/simulation themes**: board games, dice, cards, TV game shows, regattas, platformers, mazes, whodunnits | `generators`: dice, decks, names, codes, words, terrain, mazes, walks, BFS |
| **Visual map/grid cases**: move around a map by arrows, find items | `GridCanvas`: square cells, terrain, icons, walls, rulers, legend, paths, data-driven colouring |
| Big data that rewards **dynamic arrays / LAMBDA** over manual work | `complexity` module: cost models that show manual or brute-force work fails |
| Fair play: answers must not be recoverable from the file | `validate_workbook`: empty answer cells, leak scan, hidden-sheet warning; key kept in a separate JSON |

## Design principles

1. **One source of truth.** Data is generated from a seed and the *same* data
   feeds both the workbook and the Python solvers, so the key can't drift.
2. **Two independent implementations.** Where practical, give each question an
   `excel_formula`; LibreOffice recalculates it and it must match the Python answer.
3. **Reproducible variants.** Seed in, case out. A new seed gives a new practice
   case; `check_determinism` makes sure the same seed always gives the same case.
4. **Unambiguous rules.** Spell out tie-breaks, edge behaviour (walking off the
   map), rounding and the coordinate system. Most disputed cases come down to an
   unstated tie-break.
5. **Easy start, hard finish.** Level 1 should take everyone about 2 minutes.
   The last level should only fall to an elegant approach.
6. **Visual ≠ cosmetic.** A map is coded data (with conditional formatting or a
   legend) so players can compute on it as well as look at it.
7. **Force the approach by construction, not by obscurity.** To push a
   different approach (e.g. a vector index instead of brute force), make the
   naive method *infeasible* (cells, array size, recalc time, manual actions) or
   *wrong by definition* (the case defines the algorithm, as with the vault's
   indexed search). `assert_forces_approach` turns that into a test.

## Story, fun and "hard but fair"

A case should be **easy to understand and hard to do**. Players should know
exactly what they're trying to compute within a minute of reading the intro;
the challenge is in *executing* it under time pressure, never in guessing
hidden rules.

The framework enforces the structure (`validate_case`, `validate_workbook`):

| Element | Field | Purpose | Check |
|---|---|---|---|
| Hook | `Case.hook` | One line that makes people want to start | warning if missing |
| Story | `Case.story` | A world with a reason to care | warning if missing |
| Mission | `Case.mission` | Plain-language list of what to do, with no puzzle in the wording | **error** if missing |
| Task per level | `Level.description` | Shown as "What to do:" | **error** if missing |
| Story beat | `Level.story_beat` | What's happening as the level opens | warning if missing |
| Breadcrumb | `Level.breadcrumb` | A teaser for the next level | warning if missing (except last) |
| Epilogue | `Case.epilogue` | Pay-off plus a hook to the next case | info |
| Answer format | `Question.format_hint()` | Shown under every answer cell ("whole number", "number to 4 decimals", "text") | automatic |
| Sheet references | – | Every "X sheet" the player is told about must exist in their file | **error** |
| Design notes | `design_notes["Fair difficulty"]` | Why it's hard *and* fair | **error** if missing |

Guidelines that the checks can't fully enforce:

- **Concept first.** Each case is one memorable idea with a personality: an
  amnesiac retracing their own footsteps, a lazy museum robot (MUSE), a crashed
  quantum drill (BERTHA-Q), crystals that spell words from one exact angle.
- **The story explains the maths.** MUSE's laziness *is* approximate search;
  BERTHA's "gems fade if you dig too late" *is* Grover overshoot. When the
  story and the algorithm match, the rules are easier to remember.
- **Breadcrumbs pull forward.** End each level with a question the next level
  answers ("Your legs are screaming. What did past-you put them through?").
- **Scope is explicit.** "Surface only for this level", "everything counts from
  here". Ambiguous scope is the most common accidental obscurity.
- **Solvable from the sheet alone.** No level may need outside knowledge (a theorem, a named algorithm, a
  physics fact). If an insight is needed, the case states a checkable fact that leads to it, like the
  Tower's engineer's note ("for any power of two p, floor t + p is floor t copied twice, moved p left and p right; a cell lit by both copies is dark"). From that, players can
  rediscover Lucas' theorem without ever hearing of it. Experts may be faster; outsiders must still be able to get there.
- **Self-checks over secrecy.** Worked examples, test views (AHOY) and
  self-verifying mechanics (route cost → camera angle) let players know
  they're on track without being told the answer.
- **A connected universe.** Epilogues link the cases (Shipwreck Cove → Hollow
  Mountain; MUSE → BERTHA-Q → Hollow Mountain's crystal survey) so finishing
  one case makes people want the next.

## Research-flavoured cases that pre-made LAMBDAs won't cover

Top players bring a library of LAMBDAs (grid walkers, parsers, BFS, sorting
helpers). To get past that, base a case on an *idea* that isn't in anyone's
library, and make the last level fall to an *insight* rather than raw compute.

| Idea | Research hook | Why it's hard | The insight that cracks the top level | Visual? |
|---|---|---|---|---|
| **Quantum circuit simulation + Grover search** (built: `examples/qubit_quarry.py`) | Grover 1996; state-vector simulation as used in today's quantum SDKs | Amplitudes, negative interference, bit-indexed gates (BITAND/BITXOR) | The diffuser reflects amplitudes about the mean; then P(r)=sin²((2r+1)θ) | Circuit diagram |
| **Tropical (min-plus) algebra** | Tropical geometry; ReLU networks are tropical rational maps (Zhang, Naitzat & Lim 2018) | Must redefine matrix multiply as ⊕=MIN, ⊗=+ ; no built-in | Shortest paths of ≤k hops = k-th tropical power; use repeated squaring (log k) instead of k multiplies | Road map |
| **Abelian sandpiles** | Bak–Tang–Wiesenfeld; the sandpile group and identity element (fractal) | Topple until stable: an unbounded loop, avalanches | Toppling order doesn't matter (abelian property), so topple every unstable cell at once with whole-grid array steps | Fractal grid |
| **HyperLogLog / Count-Min sketch** | Flajolet et al. 2007; HLL++ (Heule et al. 2013) | Probabilistic estimates, hashing, leading-zero counts, harmonic means | Answers are *defined* as the sketch's estimate, so an exact COUNT(UNIQUE()) is wrong by definition | – |
| **Hyperdimensional computing** | Vector-symbolic architectures (Kanerva; Kleyko et al. survey 2022) | Encode records by binding (XOR / ×) and bundling (majority), then query a memory by unbinding | Binding is its own inverse, so you can "ask" a superposed vector for a field | Bit strips |
| **Wave Function Collapse** | Gumin 2016; constraint propagation for procedural generation | Constraint propagation with min-entropy choice and deterministic tie-breaks | Arc consistency: propagate constraints rather than search | Tile map |
| **Lattice reduction / LLL (2D Gauss reduction)** | Post-quantum lattice cryptography (e.g. ML-KEM / Kyber) | The "shortest vector" is non-obvious; naive search explodes | Gauss–Lagrange reduction gives the shortest vector in a few swaps | Lattice plot |

Patterns that make these work as cases:
- **Define the algorithm in the case** (e.g. "the engine's answer counts"), so
  the familiar shortcut gives the wrong answer.
- **Ladder from the literal spec to the insight**: early levels make players
  implement the rules literally (small n), the final level scales n until only
  the insight survives. Back that claim with `assert_forces_approach`.
- **Verify three ways in tests**: a literal simulator, the insight, and a
  textbook or closed-form version must agree (see `tests/test_framework.py`).
