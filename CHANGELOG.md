# Changelog

Spoiler-free: nothing here gives away an answer or the idea behind a level.

## v4 (December 2026)

A full audit of all six cases. Rules are clearer, several keys and generators were corrected, and the
workbooks are easier to use. Every workbook now shows "Sheet version: v4" under its title.

**Old answers no longer apply** to Shipwreck Cove, Qubit Quarry and The Hollow Mountain (new puzzle data), or to
one Level 3 question in The Vector Vault. The Irreducible Tower and Grid Prix keep their practice answers.

### All cases

- **New Briefing sheet.** The story, cast, a plain-English list of every special word, and the scoring table now
  sit on their own sheet, one click from the Case sheet. They used to be in a folded section that could not be
  opened in practice workbooks.
- **Words are explained where you meet them.** Each level defines its own terms, and the Briefing sheet lists
  them all again.
- **Every level says what to do.** Each TASK line now states the action, and the goal at the top covers the
  whole case.
- **Answer boxes accept formulas.** You can type a value or link a formula in any box. Codes made only of
  digits keep their leading zeros.
- **Progress and score stay in view.** The progress bar and confirmed score are on the top row, which stays put
  as you scroll. Bonus points are shown separately from the 1000.
- **More to check yourself against.** More questions carry a worked example, and the examples now exercise the
  rules that are easiest to misread.
- **Sheets are easier to read.** Legends and notes moved on-screen, clipped headers widened, and each data sheet
  says what its rows and columns hold. On the Case sheet you can resize rows and columns.

### Shipwreck Cove

- New island and log, so the practice answers are new.
- Levels 5 and 6 are rewritten: how time is counted, when the tide rule applies, and how to read the tide
  tables are now stated exactly.
- Levels 2 to 4 spell out what the log walk ignores, how blocked steps are counted and priced, and how the
  gems are identified.
- The live-tide question now gets a tick in practice workbooks, checked against the departure minute you chose.
- The Live Tide sheet explains its clock, its tables and what to do when practising alone.

### The Vector Vault

- One Level 3 question could be decided by a dead heat between two entries; it now has a clear winner (new
  answer).
- A Level 6 question now says how repeats are counted.
- Levels 1 to 5 define each term in spreadsheet terms, with the sheet and columns to use.
- Two tips that pointed the wrong way were corrected.
- Data sheets have notes and frozen headers.

### Qubit Quarry

- New circuit and Level 5 data, so the practice answers are new. Level 5 now differs from build to build.
- Each gate is given as an explicit old-to-new formula, and the numbering conventions are stated up front.
- "Non-zero" and "probability" are defined in the levels that use them.
- A note the case said was on the Grover sheet is now actually there.
- The circuit table sits at the top-left of its sheet with a complete legend.

### Shipwreck Cove II: The Hollow Mountain

- New mountain, so the practice answers are new.
- Movement rules are complete: directions, map edges, what each kind of move costs and when the climb rule
  applies.
- The camera level says where to type the angles, how the screen lights up, and how to tell when you have the
  right view.
- There is a second camera test, so you can confirm your camera before using it on the real views.
- The Journal, Crystals and Viewport sheets have titles, captions and labelled helper columns.

### The Irreducible Tower

- Practice answers unchanged.
- The rule code is explained step by step, with a worked table on the Zones sheet.
- Every level that depends on what happens at the edges now says so.
- The Tower sheet no longer has labels sitting next to the first column of lights, and it opens at the ground
  floor.
- The Zones sheet shows its digits and lists its named ranges.

### Grid Prix

- Practice answers unchanged.
- The race rules are pinned down: how routes are built, where speed is taken from, the lava ramp, the finish,
  starting positions and tie-breaks.
- Part B says exactly what changes and what stays the same.
- Finishing-order answers state which end comes first.
- Track, shortcut, racer and grid sheets have legends and notes where you need them.

### For organisers

- Several cases could fail to build, or build a flawed case, on some seeds. All six now build cleanly on every
  seed tried, including random event seeds.
- One key could disagree with the written rules on some builds; the rules and the key now agree.
- The grader reports bonus points separately from the main score.
- The version is also stored in each workbook's properties and in the key file (`meta.version`).
