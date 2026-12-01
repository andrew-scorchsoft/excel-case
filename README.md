# excel-case

A Python framework for building **Excel-esports style cases**: spreadsheet
puzzle games played in Excel, like the ones at the Microsoft Excel World
Championship. It generates the player workbook, an answer key and a solution
file. It also validates the case, grades submissions and screenshots sheets.

See [`docs/PRINCIPLES.md`](docs/PRINCIPLES.md) for the market research and the design rules the code follows.
See [`CHANGELOG.md`](CHANGELOG.md) for a spoiler-free list of what changed in each sheet version.

Each case is meant to be **easy to understand and hard to do**: a fun premise, a plain-language mission, story beats and breadcrumbs that pull players forward, and difficulty that comes from execution, not hidden rules. See the "Story, fun and hard but fair" section of the principles doc.

## Quick start

```bash
pip install -r requirements.txt
python examples/treasure_map.py     # visual map case  -> out/treasure_map/
python examples/vector_vault.py     # complexity-forcing vector-search case -> out/vector_vault/
python examples/qubit_quarry.py     # quantum-circuit + Grover case (insight beats brute force) -> out/qubit_quarry/
python examples/hollow_mountain.py  # sequel: altitude/caves/passages pathfinding + 3D voxel viewport -> out/hollow_mountain/
python examples/irreducible_tower.py # Wolfram-style cellular automata: stairs (simulate) vs lifts (find the law)
python examples/grid_prix.py        # kart championship: 3 tracks, 8 racers, predict every race and the title
python -m pytest -q
```

## Anatomy of a case

```python
from excelcase import Case, CaseBuilder, GridCanvas, generators as gen

case = Case("My Case", story="...", rules=["..."], seed=42)
case.ctx.data["rolls"] = gen.dice(500, gen.rng(42))          # one source of truth

l1 = case.level(1, "Warm-up", "Count things.")
l1.q("L1Q1", "How many sixes?", lambda c: c["rolls"].count(6),
     excel_formula="COUNTIF(Rolls,6)", example="the first 20 rolls contain 3 ones.")

l1.questions[-1].explanation = "COUNTIF over the rolls."   # or pass explanation=... to q()

b = CaseBuilder(case)
ws = b.data_sheet("Data")      # draw data, tables, grids on it ...

@b.solution                    # worked-solution sheets: only in the solution file
def working(b):
    ws = b.solution_sheet("Working")
    ...                        # traces, routes drawn on maps, charts, live formulas

paths = b.save("out/my_case.xlsx")   # player .xlsx + .key.json + .solution.xlsx
```

## Sheet version

Generated workbooks carry an edition stamp, currently **v4** (`excelcase.SHEET_VERSION`; override per case with
`Case(version=...)`). It is printed on the Case sheet's meta line and on the Briefing sheet, written to the
workbook properties (File > Info in Excel) and stored as `meta.version` in the key. v4 is the December 2026
audit: Briefing sheet, answer boxes that accept formulas, checks for clock questions, clearer rules and
corrected keys in all six cases. Bump the constant when the player files change in a way people should notice.

## The three outputs

| File | Who gets it | Contents |
|---|---|---|
| `my_case.xlsx` | players | the Case sheet (start-here box, rules, levels, empty yellow answer cells), a Briefing sheet (glossary, story, cast, scoring), data sheets |
| `my_case.solution.xlsx` | shareable after the event | red SOLUTION banner; answers filled in green; a "how it's solved" note next to each answer; a **Design Notes** sheet (concept, intended approach, why it's designed this way, traps, difficulty, research, plus the purpose of every worked sheet); an **Answer Key** sheet (answer, tolerance, points, explanation, reference formula shown as text); worked-solution sheets from `@b.solution` steps |
| `my_case.key.json` | the grader only | machine-readable answers and tolerances |

Design notes are required: `Case.design_notes` must have *Concept*, *Intended approach* and *Why it's designed this way*, and every `solution_sheet(name, purpose)` must say what it's for.

The validators make sure these stay separate. `validate_workbook` fails the
player file if it contains a solution sheet, the SOLUTION banner or a filled
answer cell. `validate_solution` fails the solution file unless it grades 100%,
has every declared solution sheet, and (as a warning) has an explanation for
every question.

Each question can carry two formulas:
- `excel_formula`: classic functions only. LibreOffice recalculates it to
  cross-check the Python answer.
- `solution_formula`: shown to readers only, so it may use LAMBDA, LET, REDUCE
  and other newer functions.

## Modules

| Module | Purpose |
|---|---|
| `model` | `Case` → `Level` → `Question` (solver, type, tolerance, example, reference formula), point allocation, answer key |
| `builder` | Renders the Case sheet (story, rules, scoring, levels, yellow answer cells named `ANS_<id>`), data sheets, key and solution files |
| `sheets` | Tables (structured Excel Tables), matrices, wrapped paragraphs, banners, defined names, widths |
| `grid` | `GridCanvas` for maps and boards: square cells, terrain palette, emoji icons, walls, paths, rulers, legend, conditional-format colouring, named ranges |
| `generators` | Seeded data: terrain noise, mazes, scatter, walks, BFS, names, codes, dice, cards, sentences, clustered vectors, an Excel-implementable hash embedding |
| `complexity` | Excel limits and cost models; checks that the naive approach fails and the intended one works |
| `validate` | Design checks, workbook checks (leaks, limits, names), determinism, formula cross-check through LibreOffice, grading |
| `voxels` | 3D voxel scenes for cell-pixel viewports: camera maths (with Excel twins of each step), 5×7 pixel font, anamorphic hidden-word scenes with decoys, scene checks, animated GIF orbits |
| `automata` | Elementary cellular automata (Wolfram codes), checksums, Rule 90 bit rule, cycle detection, Rule 184 free flow |
| `racing` | Deterministic kart-race engine (tracks from ASCII maps, corners from geometry, slipstream, surfaces, abilities, championship) |
| `render` | Screenshots: a fast Pillow renderer (fills, fonts, borders, merges, emoji, conditional formatting) and a LibreOffice → PDF → PNG renderer; `montage` |
| `recalc` | Headless LibreOffice recalculation (openpyxl never computes formulas) |

## CLI

```bash
python -m excelcase check  out/treasure_map/shipwreck_cove.xlsx --formulas
python -m excelcase grade  attempt.xlsx out/treasure_map/shipwreck_cove.key.json
python -m excelcase shot   out/treasure_map/shipwreck_cove.xlsx --sheet Map --scale 2
python -m excelcase shot   out/treasure_map/shipwreck_cove.xlsx --sheet Map --lo   # LibreOffice render
python -m excelcase recalc some.xlsx
```

## Quality bar (enforced by `validate`)

Cases are scored against the panel rubric in [`docs/RUBRIC.md`](docs/RUBRIC.md). The validator automatically enforces its checkable parts:
- **Guessability gate:** an answer worth 5% or more of the points with fewer than about 50 plausible values is an error.
- **Wrong-answer map:** every listed mistake must give a distinct, wrong answer, so the data really tests each rule.
- **Excel precision:** no number over 15 significant digits.
- **Leaks:** no solution content in the player file, no dangling sheet references.
- **Required story and design sections**, including Fair difficulty.

Generators retry seeds until the data tests the rules.

## Player experience features (automatic)

- **Plausibility lights (practice builds only):** next to big-answer-space questions, "✓ plausible" / "✗ check"
  from a fingerprint of the typed answer modulo a small prime. Each question gets the smallest prime that tells
  the key apart from every listed misreading, so the classic mistakes always show ✗. Text answers use a
  position-weighted sum over letters *and* digits (IDs like A01234 and binary strings are covered). Because a
  visible check is also an oracle against our own traps, `CaseBuilder` leaves lights out of event builds
  (secret seed); pass `practice=True/False` to override.
- **Start here box:** the 30-second version at the top of every Case sheet (goal, how it works, how to answer,
  how to check, the data, jump links to each level). Every level opens with a bold **TASK ▸** line. Set a one-
  sentence `Case.objective` for the goal line.
- **Just-in-time rules:** `Case.rules` holds only what every level needs; each `Level(rules=[...])` lists the rules
  that level introduces, shown as "New in this level" under its TASK line. Story, cast, glossary and scoring sit
  on a separate **Briefing** sheet one click away, so a player reaches Level 1 after about 100 words. (They used to
  sit in a collapsed row group, but Excel cannot expand a group on a protected sheet, so practice players could
  never open it.) The validator warns when rules are front-loaded or a TASK line runs long.
- **Jargon lint:** `Case.glossary` is printed in plain English on the Briefing sheet. The validator warns when a
  case has no glossary, or when player text uses a word from `validate.JARGON` (Manhattan distance, checksum,
  centroid, qubit, slipstream, ...) that the glossary does not list.
- **Answer checks and live score (practice builds):** a ✔ / ✘ under every answer and a "Confirmed score" line.
  The sheet stores only a salted fingerprint (`model.answer_digest`), so the answer is never written anywhere,
  and the check formulas are hidden behind sheet protection (only the yellow boxes can be edited; players may
  still resize rows and columns). Clock questions are checked against the player's own chosen value. This stops anyone *looking* for answers, not anyone
  *scripting* guesses: a determined player can try candidates one at a time. That is why event builds leave the
  checks out (`CaseBuilder(..., verify=False)` is the default there) and use the external grader.
- **Clock questions:** `Question(dynamic=dict(param, prompt, default, table))` adds a player-chosen input (e.g.
  departure minute D). The key stores the answer for every D, and `validate.grade(..., submitted_minute=m)`
  also rejects a D earlier than the minute the file was handed in (Shipwreck Cove's live tide).
- **Answer boxes that take what people type:** number answers get a number format and a typed-value guard; text
  answers stay `General` so a formula that returns the answer still calculates (in a Text-formatted cell Excel
  shows a typed formula as literal text). All-digit codes such as `01101110` get a `00000000` format, so the
  leading zeros stay on screen and the check still passes when Excel has stored the code as a number.
- **Par times** in every level banner, a live **progress meter** on the frozen top row, a clickable **sheet list** with ↩
  back-links, plus a **cast** and **glossary** (`Case.cast`, `Case.glossary`).
- **Season codex:** `Case.codex` turns one answer per case into a letter (decimals enter as answer × 10^dp).
  The validator rejects a codex on a small answer space, where knowing the letter would narrow the answer. In season order (Shipwreck Cove,
  Vector Vault, Qubit Quarry, Hollow Mountain, Irreducible Tower, Grid Prix) the letters spell **LAMBDA**.
- **Broadcast notes:** a commentator sheet in every solution file (par, what to watch for, what to show).

## Running a live event (read this)

The red team showed that cases built with the examples' default seeds can be regenerated by anyone with
this repository. For competition:
1. Build with a secret seed: `python examples/grid_prix.py event` (64 random bits). The validator warns on
   small practice seeds, and `full_check` makes that an error for event builds. Event builds also drop the
   plausibility lights (see above).
2. Keep event generators private. With the public generator a player could run the solvers on their own data.
3. Shipwreck Cove's live tide needs the organiser to type the event start time on its Live Tide sheet (or tell
   players to), and to note the minute each file is handed in: grade with `submitted_minute=`.
4. Distribute only the player `.xlsx`. The grader reads the fixed answer cells recorded in the key (it can't be
   redirected by renamed names) and survives hostile files. Run any formula recalculation sandboxed and offline.

## Known limits

- LibreOffice 24.2 has no `LAMBDA` or `LET`, so reference formulas used for
  cross-checking should stick to classic functions. Check LAMBDA-heavy
  solutions in real Excel.
- The Pillow renderer covers the formatting cases need. It does not draw Excel
  table-style stripes, charts or shapes; use `--lo` for those.
- Throughput figures in `complexity.Budget` are rules of thumb. Tune them for your audience.
