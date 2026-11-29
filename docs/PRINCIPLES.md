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

## Ideas for unusual cases (future)

- Vector search / embeddings (done: `examples/vector_vault.py`).
- Cellular automata: N generations of a 100×100 board. You need a LAMBDA/REDUCE
  loop because one sheet per generation doesn't scale.
- Graph problems: shortest paths, flood fills or connected components on maps
  (BFS without VBA).
- Cipher/whodunnit chains, where each answer is the key for the next level.
- Compression/encoding: run-length or Huffman encoding of a pixel-art grid.
- Monte-Carlo with fixed "random" tables so answers are still deterministic.
