"""Declarative description of a case: story, data, levels, questions, answers.

Mirrors how Excel-esports cases are structured:

* A case has a short story/premise and one or more data sheets.
* Questions are grouped into **levels** of rising difficulty and points; later
  levels usually reuse the logic from earlier ones (the "ladder").
* Answers are always short **number or text type-ins** - never essays - so they
  can be graded automatically.
* Many questions include a **worked example** ("for input X the answer is Y") so
  players can verify their formula before applying it to the real input.
* Optional **bonus** questions sit outside the ladder.

Every answer is produced by a Python reference solver that runs against exactly
the same data that is written to the workbook, so the key can never drift from
the sheet. An optional Excel formula for the same answer enables a second,
independent check (see ``validate.cross_check_formulas``).
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Callable, Literal

AnswerType = Literal["number", "text"]

# Version of the generated workbooks ("the sheets"). Shown on the Case and Briefing sheets, stored in the
# workbook properties and in the key, so anyone can tell which edition a file is. Bump it when the player
# files change in a way people should notice. v4 = the 2026-12 audit (Briefing sheet, clearer rules, fixed keys).
SHEET_VERSION = "v4"

DESIGN_SECTIONS = ("Concept", "Intended approach", "Why it's designed this way", "Fair difficulty")
OPTIONAL_DESIGN_SECTIONS = ("Traps & alternative routes", "Difficulty curve", "Research background")


@dataclass
class Question:
    id: str                                   # unique, e.g. "L1Q1"; becomes the named range ANS_<id>
    prompt: str
    solver: Callable[["CaseContext"], Any] | Any   # callable(ctx) -> answer, or a literal
    answer_type: AnswerType = "number"
    points: int = 0                           # 0 => derived from level points
    tolerance: float = 0.0                    # absolute tolerance for numbers
    case_sensitive: bool = False              # for text answers
    example: str | None = None                # worked example shown to the player
    excel_formula: str | None = None          # optional reference formula, recalculated by LibreOffice to cross-check
    hint: str | None = None                   # not shown to players; for designers/reviewers
    explanation: str | Callable[["CaseContext"], str] | None = None   # "how it's solved", solution file only
    answer_format: str | None = None          # shown under the answer cell; derived if None (clarity > obscurity)
    # Rubric #3 non-guessability: how many plausible answers exist. None = estimate heuristically.
    answer_space: int | None = None
    # Rubric wrong-answer map: plausible mistakes -> callable(ctx) giving the answer that mistake produces.
    # Each must differ from the key and from each other (else the data doesn't test that rule).
    misreadings: dict[str, Callable[["CaseContext"], Any]] = field(default_factory=dict)
    # plausibility light next to the answer: None = automatic (whole numbers / long text with big answer spaces)
    sanity: bool | None = None
    dynamic: dict | None = None               # answer depends on a player-chosen value (see Shipwreck's live tide)
    solution_formula: str | None = None       # display-only formula for the solution (may use LAMBDA/LET etc.)

    def solve(self, ctx: "CaseContext") -> Any:
        return self.solver(ctx) if callable(self.solver) else self.solver

    def estimated_answer_space(self, answer: Any) -> int | None:
        """Rough count of plausible answers (None = unknown/large)."""
        if self.answer_space is not None:
            return self.answer_space
        if self.answer_type == "number" and isinstance(answer, (int, float)) and not isinstance(answer, bool):
            if self.tolerance:
                return None                      # decimals: effectively continuous
            if float(answer).is_integer():
                return int(max(10, 2 * abs(answer) + 1))   # people guess within ~0..2×
            return None
        if isinstance(answer, str) and len(answer) <= 2:
            return 26 * 26 if len(answer) == 2 else 36
        return None

    def format_hint(self, answer: Any = None) -> str:
        """What a valid answer looks like. Players should never lose points guessing the format."""
        if self.answer_format:
            return self.answer_format
        if self.answer_type != "number" and answer is not None and not self.case_sensitive:
            a = str(answer).strip()
            if a.isalpha():
                return f"{len(a)} letter{'s' if len(a) > 1 else ''} (any case)"
            if a.isdigit():
                return f"{len(a)} digits (keep any leading zeros)"
            if a.isalnum():
                return "letters and digits (any case)"
        if self.answer_type == "number":
            if not self.tolerance:
                return "whole number"
            import math
            dp = max(0, math.ceil(-math.log10(self.tolerance * 2) - 1e-9))
            return f"number to {dp} decimals" if dp else f"number (±{self.tolerance:g})"
        return "text" + (" (case-sensitive)" if self.case_sensitive else " (any case)")

    def explain(self, ctx: "CaseContext") -> str:
        e = self.explanation
        return (e(ctx) if callable(e) else e) or ""

    @property
    def shown_formula(self) -> str | None:
        f = self.solution_formula or self.excel_formula
        return None if f is None else (f if f.startswith("=") else "=" + f)


@dataclass
class Level:
    number: int
    title: str
    description: str
    questions: list[Question] = field(default_factory=list)
    points: int = 0                           # total points for the level
    bonus: bool = False
    story_beat: str = ""                      # flavour: what's happening in the story as this level opens
    breadcrumb: str = ""                      # teaser shown after the level: the pull towards the next one
    par_minutes: float | None = None          # suggested pace; None = time limit × level share of points
    skills: list[str] = field(default_factory=list)   # chips shown in the banner, e.g. ["simulation", "routing"]
    stars: int | None = None                  # difficulty 1-5 shown in the banner; None = from the points ladder
    rules: list[str] = field(default_factory=list)   # rules first needed in THIS level (shown just in time)

    def q(self, *args, **kwargs) -> Question:
        """Fluent helper: level.q("L1Q1", "How many ...?", solver=...)."""
        question = Question(*args, **kwargs)
        self.questions.append(question)
        return question


@dataclass
class CaseContext:
    """What solvers see: the generated data plus anything the designer stores."""
    data: dict[str, Any] = field(default_factory=dict)
    seed: int | None = None
    extra: dict[str, Any] = field(default_factory=dict)

    def __getitem__(self, key: str) -> Any:
        return self.data[key]


@dataclass
class Case:
    title: str
    tagline: str = ""
    story: str = ""
    rules: list[str] = field(default_factory=list)
    hook: str = ""                            # one irresistible line: why should I care?
    objective: str = ""                       # ONE plain sentence for skimmers: what am I actually computing?
    mission: list[str] = field(default_factory=list)   # plain-language "what you must do", no puzzles here
    epilogue: str = ""                        # teaser after the last level (sequel, twist, next case)
    cast: list[tuple[str, str, str]] = field(default_factory=list)    # (icon, name, one-line role)
    icon: str = ""                            # title icon - each case gets its own identity
    accent: str = ""                          # hex accent colour for banners/title (case identity)
    finale: str = ""                          # shown in the progress meter once every answer is filled in
    glossary: dict[str, str] = field(default_factory=dict)            # term -> plain-English meaning
    # season meta-puzzle: (question id, target letter, position, word length). The case prints an offset so
    # that (answer value + offset) MOD 26 gives the target letter; letters across a season spell a word.
    codex: tuple[str, str, int, int] | None = None
    levels: list[Level] = field(default_factory=list)
    time_limit_minutes: int = 30
    total_points: int = 1000
    author: str = ""
    version: str = SHEET_VERSION              # edition of the generated sheets (see SHEET_VERSION)
    seed: int | None = None
    ctx: CaseContext = field(default_factory=CaseContext)
    # Designer's rationale, rendered as the "Design Notes" sheet of the solution file.
    # Required sections: see DESIGN_SECTIONS. Values may be str or list[str] (bullets).
    design_notes: dict[str, Any] = field(default_factory=dict)

    def level(self, number: int, title: str, description: str = "", points: int = 0,
              bonus: bool = False, story_beat: str = "", breadcrumb: str = "", rules: list[str] | None = None) -> Level:
        lvl = Level(number, title, description, points=points, bonus=bonus,
                    story_beat=story_beat, breadcrumb=breadcrumb, rules=list(rules or []))
        self.levels.append(lvl)
        return lvl

    @property
    def questions(self) -> list[Question]:
        return [q for lvl in self.levels for q in lvl.questions]

    def assign_points(self) -> None:
        """Split each level's points across its questions where not set explicitly.

        If no level has points, distribute ``total_points`` with a rising curve
        (level n weighted n), which matches the escalating-reward convention.
        """
        ladder = [lv for lv in self.levels if not lv.bonus]
        if ladder and not any(lv.points for lv in ladder):
            weights = list(range(1, len(ladder) + 1))
            for lv, share in zip(ladder, _split(self.total_points, weights)):
                lv.points = share
        for lv in self.levels:
            unset = [q for q in lv.questions if not q.points]
            fixed = sum(q.points for q in lv.questions if q.points)
            if unset and lv.points:
                for q, share in zip(unset, _split(max(lv.points - fixed, 0), [1] * len(unset))):
                    q.points = share

    def answer_key(self) -> dict[str, dict]:
        key = {}
        for lv in self.levels:
            for q in lv.questions:
                key[q.id] = dict(level=lv.number, bonus=lv.bonus, answer=q.solve(self.ctx),
                                 answer_type=q.answer_type, points=q.points,
                                 tolerance=q.tolerance, case_sensitive=q.case_sensitive)
                if q.dynamic:
                    key[q.id]["dynamic"] = dict(param=q.dynamic["param"], default=q.dynamic["default"],
                                                table={str(k): v for k, v in q.dynamic["table"].items()},
                                                rule=q.dynamic.get("rule", ""))
        return key


LIGHT_MODULI = (7, 11, 13, 17, 19, 23, 29, 31, 37, 41, 43, 47)


def fingerprint(answer: Any) -> int:
    """Plausibility-light fingerprint. Numbers: the rounded value. Text: position-weighted sum over every letter
    AND digit (0-9 = 1-10, A-Z = 11-36; separators ignored), so IDs like A01234 or binary strings differ."""
    if isinstance(answer, (int, float)) and not isinstance(answer, bool):
        return int(round(answer))
    chars = [ch for ch in str(answer).upper() if ch.isdigit() or "A" <= ch <= "Z"]
    return sum((k + 1) * (ord(ch) - 47 if ch.isdigit() else ord(ch) - 54) for k, ch in enumerate(chars))


def light_modulus(answer: Any, misreadings) -> int | None:
    """Smallest prime modulus that separates the key from every known misreading (None if none of ours does)."""
    key = fingerprint(answer)
    wrong = [fingerprint(m) for m in misreadings if fingerprint(m) != key]
    for m in LIGHT_MODULI:
        if all((w - key) % m for w in wrong):
            return m
    return None


# ---- answer verification (practice builds) ---------------------------------------------------------
# A salted, non-reversible fingerprint the workbook can compute with ordinary formulas. The sheet stores only
# the fingerprint, so the answer is never written anywhere in the file. (Anyone who scripts the formula can still
# try candidates one by one: that is why event builds leave verification out and use the external grader.)
VERIFY_P = 29_999_999          # prime; every intermediate stays below 2^53 so Excel computes it exactly


def _is_prime(n: int) -> bool:
    return n > 1 and all(n % k for k in range(2, int(n ** 0.5) + 1))


assert _is_prime(VERIFY_P)


def verify_salts(case_salt: str, qid: str) -> tuple[int, int, int, int]:
    import hashlib
    h = hashlib.sha256(f"{case_salt}|{qid}".encode()).digest()
    n = lambda a, b: int.from_bytes(h[a:b], "big")
    return 1 + n(0, 4) % 997, 1 + n(4, 8) % (VERIFY_P - 2), n(8, 12) % VERIFY_P, n(12, 16) % VERIFY_P


def verify_dp(q: "Question") -> int:
    return codex_scale(q).bit_length() and len(str(codex_scale(q))) - 1


def canonical_answer(q: "Question", answer: Any) -> str:
    """The string the workbook fingerprints. Numbers: rounded to the question's decimals (half away from zero,
    like Excel's ROUND) and written like TEXT(x, "0.0000"). Text: upper-case letters and digits only."""
    if q.answer_type == "number":
        from decimal import Decimal, ROUND_HALF_UP
        dp = verify_dp(q)
        x = Decimal(str(answer)).quantize(Decimal(1).scaleb(-dp), rounding=ROUND_HALF_UP)
        if x == 0:
            x = abs(x)
        return f"{x:.{dp}f}"
    return "".join(ch for ch in str(answer).upper() if ch.isdigit() or "A" <= ch <= "Z")


def _char_value(ch: str) -> int:
    if ch.isdigit():
        return ord(ch) - 47
    if "A" <= ch <= "Z":
        return ord(ch) - 54
    return {"-": 37, ".": 38}[ch]


def number_key(q: "Question", answer: Any) -> tuple[int, int]:
    """(N, negative) with N = |answer| × 10^dp rounded half away from zero (Excel ROUND)."""
    from decimal import Decimal, ROUND_HALF_UP
    x = Decimal(str(answer)) * (10 ** verify_dp(q))
    n = int(abs(x).quantize(Decimal(1), rounding=ROUND_HALF_UP))
    return n, int(x < 0 and n > 0)


def answer_digest(q: "Question", answer: Any, case_salt: str) -> int:
    """Numbers are fingerprinted arithmetically (no TEXT(): its format codes depend on the Excel locale)."""
    s1, k, s2, s3 = verify_salts(case_salt, q.id)
    if q.answer_type == "number":
        n, neg = number_key(q, answer)
        a, b = divmod(n, 10 ** 7)
        h = a * k + b * ((k * s1) % VERIFY_P) + neg * 7919
    else:
        c = canonical_answer(q, answer)
        h = sum(_char_value(ch) * (((i + 1 + s1) ** 2 * k) % VERIFY_P) for i, ch in enumerate(c))
    return (((h + s2) % VERIFY_P) ** 2 + s3) % VERIFY_P


def codex_scale(q: "Question") -> int:
    """Decimal answers enter the codex as whole numbers: answer × 10^dp (the decimals the question asks for)."""
    if q.answer_type == "number" and q.tolerance:
        import math
        return 10 ** max(0, math.ceil(-math.log10(q.tolerance * 2) - 1e-9))
    return 1


def codex_value(answer: Any) -> int:
    """Number used by the season codex and plausibility lights: the answer itself, or for text the
    position-weighted letter sum Σ position × value (A=1 … Z=26), so reorderings (finishing orders!) differ."""
    if isinstance(answer, (int, float)) and not isinstance(answer, bool):
        return int(round(answer))
    letters = [ch for ch in str(answer).upper() if "A" <= ch <= "Z"]
    return sum((k + 1) * (ord(ch) - 64) for k, ch in enumerate(letters))


def codex_offset(answer: Any, letter: str) -> int:
    return (ord(letter.upper()) - 65 - codex_value(answer)) % 26


def _split(total: int, weights: list[int]) -> list[int]:
    """Integer split of ``total`` proportional to ``weights`` that sums exactly to total
    (largest-remainder method), rounded to multiples of 5 where possible."""
    raw = [total * w / sum(weights) for w in weights]
    unit = 5 if total % 5 == 0 and total >= 5 * len(weights) else 1
    parts = [int(x // unit) * unit for x in raw]
    order = sorted(range(len(raw)), key=lambda i: raw[i] - parts[i], reverse=True)
    k = 0
    while sum(parts) < total:
        parts[order[k % len(order)]] += unit; k += 1
    return parts
