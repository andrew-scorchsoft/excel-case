# Case quality rubric v1.0

Agreed by a four-person panel after a proposal round and a debate round:
- an esports finalist and case author (**A**)
- a game and puzzle designer (**B**)
- an assessment designer and psychometrician (**C**)
- a CS and algorithmic-challenge researcher (**D**)

## Scoring

Score each criterion from 1 to 5. **Total = Σ(score × weight) / 5**, out of 100.

**Gates (G).** A score below 3 on any gated criterion sends the case back for revision, whatever its total.

## Criteria

| # | Criterion | Wt | Gate |
|---|---|---|---|
| 1 | Insight-driven difficulty | 15 | |
| 2 | Clarity & confirmability ("hard, not obscure") | 15 | G |
| 3 | Answer integrity, verified key & non-guessability | 12 | G |
| 4 | Difficulty ladder & time-box fit | 12 | G (time-box part) |
| 5 | Forced approach & shortcut resistance | 10 | |
| 6 | Conceptual novelty | 9 | |
| 7 | Story–mechanic integration, hook & breadcrumbs | 8 | |
| 8 | Payoff & spectacle (best when the visual verifies the answer) | 7 | |
| 9 | Dependency resilience | 7 | |
| 10 | Accessibility & platform fairness | 5 | G (platform & colour) |

### 1. Insight-driven difficulty (15)
Later levels should turn on a real idea or reframing, not on more rows.
- **1:** Hard only because it is long.
- **3:** One real idea plus grinding.
- **5:** Most later levels have a distinct "aha", and once you see it the build gets short.

### 2. Clarity & confirmability (15, gated)
Each rule has exactly one reading. Edge cases (ties, bounds, rounding, indexing) are shown in worked examples. Time to understand is short and time to solve is long. Players can check themselves through worked examples, checkpoint values, or visuals that resolve when right.
- **1:** Two testers get different valid answers.
- **3:** Clear only after studying the example.
- **5:** Clear in one read, and every level offers something to confirm against.

### 3. Answer integrity, verified key & non-guessability (12, gated)
- Unique answers, with format and rounding stated.
- The grader is robust to locale, spacing and case variants.
- At least two independent reference implementations agree across seeds.
- **Fail** if any answer worth 5% or more of the points can be guessed from fewer than about 50 plausible values, or read off a chart or picture without computing.

### 4. Difficulty ladder & time-box fit (12; time-box part gated)
- Difficulty rises monotonically and points track effort.
- Gate: the best player should get about 85–95% in 30 minutes. A case is sent back if the best estimate finishes in under 20 minutes or can't reach halfway.
- How far the top players are spread is judged post-event only. It can't be assessed at design time.

### 5. Forced approach & shortcut resistance (10)
- The literal brute-force build is infeasible within Excel's limits or time, or is wrong by definition.
- Plausible wrong methods give distinct wrong answers.
- Pre-built LAMBDA libraries should speed up typing but not thinking. Preparation is a legitimate skill; the case only fails here if preparation trivialises it.

### 6. Conceptual novelty (9)
Fresh compared with the back catalogue of cases and the common LAMBDA libraries, yet learnable from the intro in about 3 minutes.

### 7. Story–mechanic integration, hook & breadcrumbs (8)
- Fails the theme-swap test, i.e. the story predicts the rules.
- Has a one-line premise.
- Breadcrumbs pull players into the next level.

### 8. Payoff & spectacle (7)
A visual or narrative reveal that viewers can follow. Highest marks when the reveal also verifies the answer.

### 9. Dependency resilience (7)
- No silent upstream answer controls more than 30% of the downstream points.
- Chains are fine when they are checkpointed (e.g. "for reference, the sample gives 412") or self-verifying (e.g. a picture only resolves when the upstream answer is right).
- Consistency-credit grading is an option: mark a later answer correct if it follows from the player's own earlier answer.

### 10. Accessibility & platform fairness (5; platform & colour gated)
- GA Excel 365 functions only, working on Windows, Mac and web.
- Colour is always backed by a value or symbol.
- Plain English, at most about 150 words per level.

## Design-time checks (no playtest needed)

| Check | Feeds | What to do |
|---|---|---|
| **Insight & reason ledger** (B) | #1, #7 | One line per level: the key insight, the in-world reason for each rule, and how the solver confirms they're right. A level fails on "same as before, more rows", on a rule whose only reason is "because", or on a blank confirm column. |
| **Wrong-answer map** (A, C, D independently proposed the same check) | #2, #3, #5 | Implement 5–10 plausible mistakes: off-by-one, inclusive vs exclusive, tie rule, 0- vs 1-indexing, greedy instead of optimal, banker's rounding. None may reproduce the key, and no two may give the same wrong answer. |
| **Naive-solver run** (D) | #5 | Write the most literal brute-force build. Record its operation count against Excel's limits, and whether it gets the key. |
| **Dependency graph** (C) | #9 | For each answer, add up the points downstream of it. Flag any chain over 30% that has no checkpoint or self-check. |
| **Time-box proxy** (A) | #4 | Author's solve time × 2, the number of steps in the reference solution, and the size of the answer space. |
| **Theme-swap test** (B) | #7 | Swap the theme. If nothing about the rules changes, the story is decoration. |

## How to read playtests

Panel consensus: with 10–15 testers, playtests are a **smoke alarm, not a measurement**.

**Act on:**
- a level nobody solves
- a level everyone solves
- an inverted step in the ladder
- a rule dispute
- a finish that is too fast

**Ignore:**
- small differences in mean scores
- item-total correlations

## Tie-breaks

The majority (A, B, D) chose **bonus questions first, then the time of the last correct submission**. This applies only if the bonus questions have been checked to be unsolvable by most players within 30 minutes. The psychometrician dissented in favour of per-level submission time.
