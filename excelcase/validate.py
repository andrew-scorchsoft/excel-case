"""Validation & grading.

Layers (run them all via ``full_check``):

1. ``validate_case``      - the design: ids, answers, points, level ladder, answer format.
2. ``validate_workbook``  - the file: answer cells exist/empty/named, no answer leaks,
                            Excel limits, sheet names, formula errors.
3. ``check_determinism``  - same seed -> same answers (reproducible variants).
4. ``cross_check_formulas`` - reference Excel formulas recomputed by LibreOffice
                            must agree with the Python solvers (two independent
                            implementations of each answer).
5. ``grade``              - mark a player's submission against the key.
"""
from __future__ import annotations

import json
import math
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

from openpyxl import load_workbook

from .complexity import EXCEL_LIMITS
from .model import Case

# Words a strong Excel user may never have met. If player-facing text uses one, the case glossary must list it
# (the glossary is printed in plain English on the Briefing sheet). Excel function names are not jargon here.
JARGON = {
    "Manhattan distance": r"manhattan", "checksum": r"checksums?", "centroid": r"centroids?", "cosine": r"cosine",
    "dot product": r"dot products?", "embedding": r"embeddings?", "n-gram": r"(?:n-|tri|bi)grams?",
    "amplitude": r"amplitudes?", "qubit": r"qubits?", "oracle": r"oracle", "ket": r"kets?",
    "diffuser": r"diffusers?", "superposition": r"superpositions?", "XOR": r"xor", "modulo": r"modulo",
    "Wolfram code": r"wolfram", "automaton": r"automat(?:on|a)", "yaw": r"yaw", "orthographic": r"orthographic",
    "voxel": r"voxels?", "clipping": r"clipp(?:ing|ed)", "slipstream": r"slipstream(?:s|ing)?",
    "BFS": r"bfs|breadth-first", "Dijkstra": r"dijkstra", "heuristic": r"heuristics?", "median": r"median",
    "permutation": r"permutations?", "nearest neighbour": r"nearest neighbou?rs?",
    "normalise": r"normali[sz]ed?", "irreducible": r"irreducib\w+",
}


def player_text(case: Case) -> list[str]:
    """Everything a player reads on the Case sheet (not the optional story/epilogue)."""
    out = [case.hook, case.objective, *case.mission, *case.rules]
    for lv in case.levels:
        out += [lv.description, *lv.rules, lv.story_beat, lv.breadcrumb]
        for q in lv.questions:
            out += [q.prompt, q.example or "", (q.dynamic or {}).get("prompt", "")]
    return [t for t in out if t]


def undefined_jargon(case: Case) -> list[str]:
    import re
    text = " ".join(player_text(case))
    keys = " ".join(case.glossary)
    return [name for name, pat in JARGON.items()
            if re.search(rf"\b(?:{pat})\b", text, re.IGNORECASE) and not re.search(rf"\b(?:{pat})\b", keys, re.IGNORECASE)]


ERROR_VALUES = {"#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#SPILL!", "#CALC!",
                "Err:502", "Err:504", "Err:508", "Err:522"}
MAX_TEXT_ANSWER = 40


@dataclass
class Issue:
    severity: str            # "error" | "warning" | "info"
    code: str
    message: str

    def __str__(self) -> str:
        return f"[{self.severity.upper():7}] {self.code}: {self.message}"


@dataclass
class Report:
    issues: list[Issue] = field(default_factory=list)

    def add(self, severity: str, code: str, message: str) -> None:
        self.issues.append(Issue(severity, code, message))

    def extend(self, other: "Report") -> "Report":
        self.issues.extend(other.issues); return self

    @property
    def ok(self) -> bool:
        return not any(i.severity == "error" for i in self.issues)

    def __str__(self) -> str:
        if not self.issues:
            return "✓ no issues"
        head = "✓ passed with notes" if self.ok else "✗ FAILED"
        return head + "\n" + "\n".join(map(str, sorted(self.issues, key=lambda i: ("error", "warning", "info").index(i.severity))))


# ---- answer comparison --------------------------------------------------------------
_NUM_RE = None


def _to_number(v: Any) -> float | None:
    """Lenient but safe number parsing: Unicode minus, accounting (parentheses), thousands commas,
    trailing %, currency symbols and surrounding spaces are accepted; underscores and other junk are not."""
    import re
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if not isinstance(v, str):
        return None
    t = v.strip().replace("\u2212", "-").replace("\u00a0", "").replace(" ", "")
    neg = t.startswith("(") and t.endswith(")")
    if neg:
        t = t[1:-1]
        if t[:1] in "+-":                   # "(-5)" is not accounting notation: refuse rather than flip the sign
            return None
    pct = t.endswith("%")
    t = t.rstrip("%").lstrip("$£€")
    if not re.fullmatch(r"[-+]?(\d{1,3}(,\d{3})+|\d*)(\.\d*)?([eE][-+]?\d+)?", t) or not re.search(r"\d", t):
        return None
    x = float(t.replace(",", ""))
    x = -x if neg else x
    return x / 100 if pct else x


def _norm_text(x: Any, key: str) -> str:
    s = str(int(x)) if isinstance(x, float) and x.is_integer() else str(x)
    s = s.strip()
    if key.isalnum():                       # IDs, codes, orders: ignore separators people naturally type
        import re
        s = re.sub(r"[\s\-_.,'\"/|]+", "", s)
        if key.isdigit() and s.isdigit() and len(s) < len(key):
            s = s.zfill(len(key))           # a numeric cell dropped the leading zeros (e.g. 01101110)
    return s


def answers_match(expected: Any, got: Any, answer_type: str = "number", tolerance: float = 0.0,
                  case_sensitive: bool = False) -> bool:
    if got is None or got == "":
        return False
    if answer_type == "number":
        e, g = _to_number(expected), _to_number(got)
        if e is None or g is None:
            return False
        if not tolerance and float(e).is_integer():
            return float(g) == float(e)      # whole numbers must match exactly (no hidden relative slack)
        return abs(e - g) <= max(tolerance, 1e-12) + 1e-12
    e = str(expected).strip()
    g = _norm_text(got, e)
    return e == g if case_sensitive else e.casefold() == g.casefold()


# ---- 1. design ------------------------------------------------------------------------
def validate_case(case: Case, event: bool = False) -> Report:
    rep = Report()
    case.assign_points()
    ids = [q.id for q in case.questions]
    dupes = {i for i in ids if ids.count(i) > 1}
    if dupes:
        rep.add("error", "duplicate-id", f"question ids repeated: {sorted(dupes)}")
    nums = [lv.number for lv in case.levels if not lv.bonus]
    if nums != sorted(nums) or len(set(nums)) != len(nums):
        rep.add("error", "level-order", f"levels must be strictly increasing, got {nums}")
    if len(nums) < 3:
        rep.add("warning", "short-ladder", f"only {len(nums)} levels; cases usually have 5-8")
    ladder = [lv for lv in case.levels if not lv.bonus]
    pts = [sum(q.points for q in lv.questions) for lv in ladder]
    if any(b < a for a, b in zip(pts, pts[1:])):
        rep.add("warning", "points-curve", f"level points should not decrease: {pts}")
    total = sum(pts)
    if total != case.total_points:
        rep.add("warning", "points-total", f"ladder points sum to {total}, case says {case.total_points}")
    # --- story & clarity: understandable up front, hard in execution, never hard by obscurity
    if not case.mission:
        rep.add("error", "no-mission", "case has no mission: players must be told plainly what they are trying to do")
    if not case.story:
        rep.add("warning", "no-story", "case has no story")
    if not case.hook:
        rep.add("warning", "no-hook", "case has no hook line")
    last_ladder = ladder[-1] if ladder else None
    for lv in case.levels:
        if not lv.questions:
            rep.add("error", "empty-level", f"level {lv.number} '{lv.title}' has no questions")
        if not lv.description:
            rep.add("error", "no-task", f"level {lv.number} '{lv.title}' never says what to do (description)")
        if not lv.bonus and not lv.story_beat:
            rep.add("warning", "no-story-beat", f"level {lv.number} has no story beat")
        if not lv.bonus and lv is not last_ladder and not lv.breadcrumb:
            rep.add("warning", "no-breadcrumb", f"level {lv.number} has no breadcrumb leading to the next")
    # jargon: every special word needs a plain-English entry (shown on the Briefing sheet)
    if not case.glossary:
        rep.add("warning", "no-glossary", "case has no glossary: list every special word in Case.glossary")
    missing = undefined_jargon(case)
    if missing:
        rep.add("warning", "jargon-not-in-glossary", "player text uses " + ", ".join(missing) +
                " but the glossary has no entry for " + ("it" if len(missing) == 1 else "them"))
    # reading load: get players to Level 1 fast; teach each rule when it is first needed
    upfront = sum(len(x) for x in case.rules) + sum(len(x) for x in case.mission)
    if upfront > 1100:
        rep.add("warning", "front-loaded", f"{upfront} characters of mission and rules before Level 1: move rules "
                "into the level that first needs them (Level.rules)")
    for lv in case.levels:
        first = lv.description.strip().split("\n\n")[0] if lv.description else ""
        if len(first) > 260:
            rep.add("warning", "long-task", f"level {lv.number}'s TASK line is {len(first)} characters: keep it to "
                    "one short sentence and put the details in Level.rules")
    pars = [lv.par_minutes for lv in case.levels if not lv.bonus]
    if case.time_limit_minutes and all(p is not None for p in pars) and sum(pars) > case.time_limit_minutes:
        rep.add("warning", "par-over-limit", f"level pars add up to {sum(pars):g} min but the limit is "
                f"{case.time_limit_minutes} min: raise the limit or trim the pars")
    if not case.epilogue:
        rep.add("info", "no-epilogue", "no epilogue/teaser after the final level")
    from .event import PRACTICE_SEED_LIMIT
    if case.seed is not None and abs(case.seed) < PRACTICE_SEED_LIMIT:
        rep.add("error" if event else "warning", "practice-seed", f"seed {case.seed} is small: fine for practice, but anyone with the generator "
                "can regenerate the key. For a live event build with a secret seed (`python examples/<case>.py event`).")
    if case.codex:
        from .model import codex_offset, codex_value
        qid, letter, pos, length = case.codex
        q = next((q for q in case.questions if q.id == qid), None)
        if q is None:
            rep.add("error", "codex", f"codex question {qid} does not exist")
        else:
            from .model import codex_scale
            sc = codex_scale(q)
            v = round(q.solve(case.ctx) * sc) if sc > 1 else q.solve(case.ctx)
            off = codex_offset(v, letter)
            if chr(65 + (codex_value(v) + off) % 26) != letter.upper():
                rep.add("error", "codex", "codex arithmetic does not produce the target letter")
            space = q.estimated_answer_space(q.solve(case.ctx))
            if space is not None and space < 26 * 50:
                rep.add("error", "codex-small-space", f"codex on {qid} (≈{space} plausible answers) narrows it to "
                        f"≈{max(1, space // 26)} candidates for anyone who knows the season word: use a bigger answer")
    for q in case.questions:
        if not q.prompt.strip():
            rep.add("error", "empty-prompt", f"{q.id} has no prompt")
        if not q.id.replace("_", "").isalnum():
            rep.add("error", "bad-id", f"{q.id!r} must be alphanumeric (it becomes a defined name)")
        try:
            a = q.solve(case.ctx)
        except Exception as ex:  # noqa: BLE001
            rep.add("error", "solver-crash", f"{q.id}: {type(ex).__name__}: {ex}")
            continue
        if a is None or a == "":
            rep.add("error", "no-answer", f"{q.id} solver returned {a!r}")
        elif q.answer_type == "number":
            n = _to_number(a)
            if n is None or not math.isfinite(n):
                rep.add("error", "answer-type", f"{q.id} expects a number, solver gave {a!r}")
            elif isinstance(a, float) and not q.tolerance and not float(a).is_integer():
                rep.add("warning", "float-no-tolerance",
                        f"{q.id} answer {a!r} is fractional; set tolerance or ask for a rounded value")
        else:
            if len(str(a)) > MAX_TEXT_ANSWER:
                rep.add("warning", "long-text", f"{q.id} text answer is {len(str(a))} chars; keep type-ins short")
        if q.points <= 0:
            rep.add("warning", "no-points", f"{q.id} is worth 0 points")
    # rubric gate #3: high-value answers must not be guessable from a small answer space
    total_pts = sum(q.points for lv in ladder for q in lv.questions) or 1
    key_ans = {}
    for q in case.questions:
        try:
            key_ans[q.id] = q.solve(case.ctx)
        except Exception:  # noqa: BLE001 (reported above)
            continue
        space = q.estimated_answer_space(key_ans[q.id])
        if q.points >= 0.05 * total_pts and space is not None and space < 50:
            rep.add("error", "guessable", f"{q.id} ({q.points} pts, {100 * q.points / total_pts:.0f}%) has only "
                    f"~{space} plausible answers; ask for a checksum/aggregate, or declare answer_space≥50 if wrong")
    # stray escape sequences (a literal backslash-n) in player-facing text
    for t in [case.story, case.hook, case.epilogue, *case.rules, *case.mission, *(q.prompt for q in case.questions),
              *(lv.description for lv in case.levels), *(lv.story_beat for lv in case.levels)]:
        if t and "\\n" in t:
            rep.add("error", "escaped-newline", f"literal \\n in player text: {t[:60]!r}…")
    # Excel precision: numbers players must type or receive must fit 15 significant digits
    import re as _re
    texts = [case.story, *case.rules, *(q.prompt for q in case.questions),
             *(q.example or "" for q in case.questions), *(lv.description for lv in case.levels)]
    for t in texts:
        for m in _re.findall(r"\d[\d,]{15,}", t or ""):
            digits = m.replace(",", "")
            if len(digits.lstrip("0")) > 15:
                rep.add("error", "excel-precision", f"number {m} has more than 15 significant digits; Excel can't hold it exactly")
    for qid, a in key_ans.items():
        if isinstance(a, (int, float)) and not isinstance(a, bool) and abs(a) >= 1e15:
            rep.add("error", "excel-precision", f"{qid} answer {a} is ≥ 10^15; Excel can't hold it exactly")
    # wrong-answer map: plausible mistakes must give distinct, wrong answers
    for q in case.questions:
        if not q.misreadings or q.id not in key_ans:
            continue
        seen = {}
        for name, fn in q.misreadings.items():
            try:
                v = fn(case.ctx)
            except Exception as ex:  # noqa: BLE001
                rep.add("warning", "misreading-crash", f"{q.id}/{name}: {ex}"); continue
            if answers_match(key_ans[q.id], v, q.answer_type, q.tolerance, q.case_sensitive):
                rep.add("error", "misreading-hits-key", f"{q.id}: the mistake '{name}' still gives the correct answer {v!r}")
            for other, ov in seen.items():
                if answers_match(ov, v, q.answer_type, q.tolerance, q.case_sensitive):
                    rep.add("warning", "misreadings-collide", f"{q.id}: '{name}' and '{other}' both give {v!r}")
            seen[name] = v
    with_ex = sum(1 for q in case.questions if q.example)
    if case.questions and with_ex / len(case.questions) < 0.3:
        rep.add("info", "few-examples", f"only {with_ex}/{len(case.questions)} questions have worked examples")
    return rep


# ---- 2. file --------------------------------------------------------------------------
def validate_workbook(player_path: str | Path, key_path: str | Path | None = None,
                      max_file_mb: float = 25) -> Report:
    rep = Report()
    player_path = Path(player_path)
    key_path = Path(key_path) if key_path else player_path.with_suffix(".key.json")
    key_doc = json.loads(key_path.read_text()) if key_path.exists() else {}
    key = key_doc.get("answers", {})
    sol_sheets = set(key_doc.get("meta", {}).get("solution_sheets", []))
    size_mb = player_path.stat().st_size / 1e6
    if size_mb > max_file_mb:
        rep.add("warning", "file-size", f"{size_mb:.1f} MB; large files are slow to open under time pressure")
    wb = load_workbook(player_path)
    for ws in wb.worksheets:
        if ws.title in sol_sheets:
            rep.add("error", "solution-sheet-leak", f"solution sheet '{ws.title}' is in the player file")
        if isinstance(ws["B1"].value, str) and ws["B1"].value.startswith("SOLUTION"):
            rep.add("error", "solution-banner", f"'{ws.title}' carries the SOLUTION banner - wrong file?")
        if len(ws.title) > EXCEL_LIMITS["sheet_name_length"]:
            rep.add("error", "sheet-name", f"'{ws.title}' longer than 31 chars")
        if ws.sheet_state != "visible":
            rep.add("warning", "hidden-sheet", f"'{ws.title}' is {ws.sheet_state}; players can unhide it - no answers there!")
        if ws.max_row > EXCEL_LIMITS["rows"] or ws.max_column > EXCEL_LIMITS["cols"]:
            rep.add("error", "too-big", f"'{ws.title}' exceeds Excel grid")
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str):
                    if len(v) > EXCEL_LIMITS["chars_per_cell"]:
                        rep.add("error", "cell-text", f"{ws.title}!{c.coordinate} has {len(v)} chars")
                    if v.startswith("=") and len(v) > EXCEL_LIMITS["formula_length"]:
                        rep.add("error", "formula-length", f"{ws.title}!{c.coordinate}")
                    if v in ERROR_VALUES:
                        rep.add("error", "error-value", f"{ws.title}!{c.coordinate} contains {v}")
    names = {n: wb.defined_names[n] for n in wb.defined_names}
    for qid, spec in key.items():
        nm = f"ANS_{qid}"
        if nm not in names:
            rep.add("error", "missing-answer-name", f"{nm} not defined")
            continue
        for sheet, coord in names[nm].destinations:
            v = wb[sheet][coord.replace("$", "")].value
            if v not in (None, ""):
                rep.add("error", "answer-leak", f"{nm} ({sheet}!{coord}) is pre-filled with {v!r}")
            cell = wb[sheet][coord.replace("$", "")]
            want_text = spec.get("answer_type") == "text"
            from .sheets import text_answer_format
            if want_text and cell.number_format != text_answer_format(spec["answer"]):
                rep.add("error", "input-format", f"{nm} is a text answer but its box is formatted {cell.number_format!r}, "
                        f"expected {text_answer_format(spec['answer'])!r} (Excel would eat leading zeros such as "
                        "01101110, or show a typed formula as text)")
            if not want_text and cell.number_format in ("General", "@"):
                rep.add("error", "input-format", f"{nm} is a number but its box is formatted {cell.number_format!r} "
                        "(long answers would show as 2.35E+14; decimals would not show their places)")
            if not any(coord.replace("$", "") in str(dv.sqref) for dv in wb[sheet].data_validations.dataValidation):
                rep.add("warning", "input-validation", f"{nm} has no data validation / input prompt")
    # clarity: every "<Name> sheet" the player is told about must exist in *their* file
    import re as _re
    briefing = [ws for ws in wb.worksheets[1:2] if isinstance(ws["B2"].value, str)
                and ws["B2"].value.startswith("Optional reading")]        # the builder's story/glossary sheet
    case_text = " ".join(str(c.value) for ws in [wb.worksheets[0], *briefing]
                         for row in ws.iter_rows() for c in row if isinstance(c.value, str))
    names_lower = {n.lower() for n in wb.sheetnames}
    for m in set(_re.findall(r"\b([A-Z][A-Za-z]+) sheet", case_text)):
        multi = any(n.endswith(" " + m.lower()) and n in case_text.lower() for n in names_lower)  # e.g. "Live Tide"
        if m.lower() not in names_lower and not multi and m.lower() not in ("the", "each", "this", "every", "any", "a"):
            rep.add("error", "dangling-sheet-reference", f"case text mentions the '{m}' sheet, which the player file lacks")
    # leak scan: distinctive text answers should not appear verbatim in the player file
    distinctive = {qid: str(s["answer"]) for qid, s in key.items()
                   if s["answer_type"] == "text" and len(str(s["answer"])) >= 5}
    if distinctive:
        wb_v = load_workbook(player_path, data_only=True)
        for case_ws in [wb_v.worksheets[0], *[wb_v[ws.title] for ws in briefing]]:
            for row in case_ws.iter_rows(values_only=True):
                for v in row:
                    if isinstance(v, str):
                        for qid, ans in distinctive.items():
                            if ans.casefold() in v.casefold():
                                rep.add("warning", "possible-leak",
                                        f"answer of {qid} ({ans!r}) appears on the {case_ws.title} sheet")
    return rep


def validate_solution(solution_path: str | Path, key_path: str | Path, case: Case | None = None) -> Report:
    """The shareable solution must be complete: it grades 100% (bonus included), has the
    banner, the Answer Key sheet and every declared worked-solution sheet, and (if the
    case is given) every question has a 'how it's solved' explanation."""
    rep = Report()
    key_doc = json.loads(Path(key_path).read_text())
    wb = load_workbook(solution_path)
    for name in key_doc["meta"].get("solution_sheets", []):
        if name not in wb.sheetnames:
            rep.add("error", "solution-sheet-missing", f"'{name}' missing from solution file")
    banner = wb.worksheets[0]["B1"].value
    if not (isinstance(banner, str) and banner.startswith("SOLUTION")):
        rep.add("error", "no-solution-banner", "first sheet lacks the SOLUTION banner")
    g = grade(solution_path, key_path)
    wrong = [q for q, r in g.per_question.items() if not r["correct"]]
    if wrong:
        rep.add("error", "solution-incomplete", f"solution file has wrong/missing answers for {wrong}")
    purposes = key_doc["meta"].get("solution_purposes", {})
    for name in key_doc["meta"].get("solution_sheets", []):
        if name not in ("Design Notes", "Answer Key") and not purposes.get(name):
            rep.add("error", "sheet-without-purpose", f"worked sheet '{name}' does not explain its purpose")
    if case is not None:
        from .model import DESIGN_SECTIONS
        missing = [q.id for q in case.questions if not q.explain(case.ctx)]
        if missing:
            rep.add("warning", "no-explanation", f"no 'how it's solved' text for {missing}")
        gaps = [s for s in DESIGN_SECTIONS if not case.design_notes.get(s)]
        if gaps:
            rep.add("error", "design-notes-missing", f"design notes lack required sections {gaps}")
    return rep


def scan_formula_errors(path: str | Path, recalc: bool = True) -> Report:
    """Recalculate (LibreOffice) and report any error values produced by formulas."""
    from .recalc import recalculate
    rep = Report()
    with tempfile.TemporaryDirectory() as tmp:
        p = recalculate(path, Path(tmp) / "r.xlsx") if recalc else Path(path)
        wb = load_workbook(p, data_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value in ERROR_VALUES:
                        rep.add("error", "formula-error", f"{ws.title}!{c.coordinate} = {c.value}")
    return rep


# ---- 3. determinism -------------------------------------------------------------------
def check_determinism(make_case: Callable[[int], Case], seed: int = 1, other_seed: int | None = 2) -> Report:
    rep = Report()
    if other_seed == seed:                  # comparing a seed with itself would always look "seed-insensitive"
        other_seed = seed + 1
    a, b = make_case(seed).answer_key(), make_case(seed).answer_key()
    if a != b:
        diff = [k for k in a if a[k] != b.get(k)]
        rep.add("error", "nondeterministic", f"same seed gave different answers for {diff}")
    if other_seed is not None:
        c = make_case(other_seed).answer_key()
        same = [k for k in a if k in c and a[k]["answer"] == c[k]["answer"]]
        if len(same) == len(a):
            rep.add("warning", "seed-insensitive", "a different seed produced identical answers - is the data random?")
    return rep


# ---- 4. dual implementation -----------------------------------------------------------
def cross_check_formulas(builder, workdir: str | Path | None = None) -> Report:
    """Put each question's ``excel_formula`` into its answer cell, recalc in LibreOffice,
    and compare with the Python solver. Questions without a formula are skipped."""
    from .recalc import recalculate
    rep = Report()
    qs = [q for q in builder.case.questions if q.excel_formula]
    if not qs:
        rep.add("info", "no-formulas", "no excel_formula given; skipping cross-check")
        return rep
    if not builder.answer_cells:
        builder.build()
    key = builder.case.answer_key()
    with tempfile.TemporaryDirectory() as tmp:
        wd = Path(workdir or tmp)
        src = wd / "formula_check.xlsx"
        builder.clear_answers()
        builder.fill_answers(key, use_formulas=True)
        from .sheets import prefix_future_functions
        prefix_future_functions(builder.wb)
        builder.wb.save(src)
        builder.clear_answers()
        wb = load_workbook(recalculate(src, wd / "formula_check.recalc.xlsx"), data_only=True)
        ws = wb[builder.case_ws.title]
        for q in qs:
            got = ws[builder.answer_cells[q.id]].value
            spec = key[q.id]
            if not answers_match(spec["answer"], got, q.answer_type, q.tolerance, q.case_sensitive):
                rep.add("error", "formula-mismatch", f"{q.id}: python={spec['answer']!r} excel={got!r}")
    return rep


# ---- 5. grading -----------------------------------------------------------------------
@dataclass
class GradeResult:
    score: int
    max_score: int
    per_question: dict[str, dict]
    bonus_score: int = 0                     # part of ``score`` that came from bonus questions (extra to max_score)

    def __str__(self) -> str:
        lines = [f"Score: {self.score}/{self.max_score}"
                 + (f" (includes {self.bonus_score} bonus points on top of the {self.max_score})" if self.bonus_score else "")]
        for qid, r in self.per_question.items():
            mark = "✓" if r["correct"] else "✗"
            lines.append(f"  {mark} {qid:8} got={r['got']!r:<20} pts={r['points'] if r['correct'] else 0}")
        return "\n".join(lines)


def read_answers(path: str | Path, recalc_if_needed: bool = True, cells: dict[str, str] | None = None,
                 recalc_timeout: int = 60) -> dict[str, Any]:
    """Read submitted answers. With ``cells`` ({qid: "Sheet!A1"} from the key) the fixed answer cells are read and
    player-editable defined names are ignored (they can be repointed). Every read is crash-proof: anything odd
    just counts as no answer. Formulas without cached values are recalculated (do this sandboxed, offline)."""
    try:
        wb_f = load_workbook(path)
        wb_v = load_workbook(path, data_only=True)
    except Exception:  # noqa: BLE001 - unreadable submission scores zero
        return {}
    targets: dict[str, tuple[str, str]] = {}
    if cells:
        for qid, ref in cells.items():
            sheet, coord = ref.rsplit("!", 1)
            targets[qid] = (sheet.strip("'"), coord.replace("$", ""))
    else:
        for name in list(wb_f.defined_names):
            if name.startswith("ANS_"):
                try:
                    sheet, coord = next(iter(wb_f.defined_names[name].destinations))
                    targets[name[4:]] = (sheet, coord.replace("$", ""))
                except Exception:  # noqa: BLE001
                    continue
    out, need_recalc = {}, False
    for qid, (sheet, coord) in targets.items():
        try:
            v = wb_v[sheet][coord].value
            f = wb_f[sheet][coord].value
        except Exception:  # noqa: BLE001 - missing sheet, range instead of a cell, …
            out[qid] = None
            continue
        if v is None and isinstance(f, str) and f.startswith("="):
            need_recalc = True
        out[qid] = v
    if need_recalc and recalc_if_needed:
        from .recalc import recalculate
        try:
            with tempfile.TemporaryDirectory() as tmp:
                return read_answers(recalculate(path, Path(tmp) / "g.xlsx"), recalc_if_needed=False, cells=cells)
        except Exception:  # noqa: BLE001 - a submission must never break the grading run
            return out
    return out


def grade(submission: str | Path, key_path: str | Path, submitted_minute: int | None = None) -> GradeResult:
    """Grade a submission. Clock-dependent questions (key spec has "dynamic") read the player's chosen parameter
    (e.g. departure minute D) and look up the expected answer for it; with ``submitted_minute`` (event minute
    at which the organiser received the file) the choice must also obey the rule D ≥ submitted_minute."""
    doc = json.loads(Path(key_path).read_text())
    key = doc["answers"]
    meta = doc.get("meta", {})
    cells = dict(meta.get("answer_cells") or {})
    for qid, ref in (meta.get("param_cells") or {}).items():
        cells[f"PARAM_{qid}"] = ref
    got = read_answers(submission, cells=cells or None)
    per, score, max_score, bonus_score = {}, 0, 0, 0
    for qid, spec in key.items():
        expected = spec["answer"]
        extra = {}
        if spec.get("dynamic"):
            dyn, prm = spec["dynamic"], _to_number(got.get(f"PARAM_{qid}"))
            ok_param = prm is not None and float(prm).is_integer() and str(int(prm)) in dyn["table"]
            if ok_param and submitted_minute is not None and int(prm) < submitted_minute:
                ok_param = False
                extra["late"] = True
            expected = dyn["table"][str(int(prm))] if ok_param else None
            extra[dyn["param"]] = got.get(f"PARAM_{qid}")
            ok = ok_param and answers_match(expected, got.get(qid), spec["answer_type"], spec["tolerance"],
                                            spec["case_sensitive"])
        else:
            ok = answers_match(expected, got.get(qid), spec["answer_type"], spec["tolerance"], spec["case_sensitive"])
        per[qid] = dict(correct=ok, got=got.get(qid), expected=expected, points=spec["points"], **extra)
        if not spec.get("bonus"):
            max_score += spec["points"]
        elif ok:
            bonus_score += spec["points"]
        score += spec["points"] if ok else 0
    return GradeResult(score, max_score, per, bonus_score)


# ---- all-in-one -----------------------------------------------------------------------
def full_check(builder, paths: dict[str, Path], make_case: Callable[[int], Case] | None = None,
               formulas: bool = True, solution_grades_full: bool = True, event: bool | None = None) -> Report:
    """event=True (default when the case is not a practice build) turns a guessable seed into an error."""
    if event is None:
        event = not getattr(builder, "practice", True)
    rep = validate_case(builder.case, event=event)
    rep.extend(validate_workbook(paths["player"], paths.get("key")))
    if make_case is not None:
        rep.extend(check_determinism(make_case, builder.case.seed or 1))
    if formulas:
        rep.extend(cross_check_formulas(builder))
    if solution_grades_full and "solution" in paths and "key" in paths:
        rep.extend(validate_solution(paths["solution"], paths["key"], builder.case))
    return rep
