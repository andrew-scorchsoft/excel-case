"""CaseBuilder: render a ``Case`` into a player workbook, an answer key and a
solution workbook.

Outputs of ``save("out/my_case.xlsx")``::

    out/my_case.xlsx           player file - questions, empty answer cells, data
    out/my_case.key.json       answer key for automated grading (never ship to players)
    out/my_case.solution.xlsx  shareable solution: answers filled in and highlighted,
                               "how it's solved" notes beside each answer, an
                               Answer Key sheet, and any worked-solution sheets
                               registered with ``@builder.solution``

The solution is built *after* the player file is saved, on the same workbook,
so it always reflects the exact data the players received.

Design choices that follow esports conventions:
* The "Case" sheet is first and holds intro, rules, scoring and all levels.
* Each answer cell is a single yellow cell registered as a defined name
  ``ANS_<question id>``; grading looks names up, so layout can change freely.
* Data lives on separate sheets created through ``data_sheet()``; designers
  draw on them with the helpers in ``sheets`` and ``grid``.
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Callable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.worksheet import Worksheet

from .model import Case, Question
from .sheets import add_name, banner, hide_gridlines, set_widths, write_paragraph
from .styles import DEFAULT_THEME, WRAP, Theme, apply, box, fill

# Column layout of the Case sheet: A gutter | B# | C..I prompt | J answer | K points
_PROMPT_FIRST, _PROMPT_COLS = 3, 7
_ANS_COL, _PTS_COL = 10, 11
_HOW_COL = 12                     # solution file only: 'how it's solved' notes


def _link(cell, sheet: str) -> None:
    """Internal jump link (a workbook location, not an external '#…' URL that some viewers open as a file)."""
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!A1", display=str(cell.value or ""))


class CaseBuilder:
    """practice=None means: practice aids (plausibility lights, season codex) only when the seed is a small,
    reproducible practice seed. Event builds (secret 64-bit seed) leave them out, because any per-answer check
    the player can see is also an oracle against our wrong-answer traps."""

    def __init__(self, case: Case, theme: Theme = DEFAULT_THEME, case_sheet_name: str = "Case",
                 practice: bool | None = None, verify: bool | None = None):
        from .event import PRACTICE_SEED_LIMIT
        if practice is None:
            practice = case.seed is None or abs(case.seed) < PRACTICE_SEED_LIMIT
        self.practice = practice
        # verify: a ✔/✘ check under every answer plus a live confirmed score (salted fingerprints, answers never
        # stored). On for practice builds; event builds use the external grader instead.
        self.verify = practice if verify is None else verify
        import hashlib
        self.verify_salt = hashlib.sha256(f"{case.title}|{case.seed}|verify".encode()).hexdigest()[:16]
        self.verify_cells: dict[str, str] = {}
        self.param_cells: dict[str, str] = {}
        if case.accent and theme is DEFAULT_THEME:          # each case can carry its own colour identity
            from dataclasses import replace as _replace
            theme = _replace(theme, accent=case.accent.lstrip("#"), header_fill=case.accent.lstrip("#"))
        self.case, self.theme = case, theme
        self.wb = Workbook()
        self.case_ws: Worksheet = self.wb.active
        self.case_ws.title = case_sheet_name
        self.answer_cells: dict[str, str] = {}       # qid -> "A1"
        self._solution_steps: list[Callable[["CaseBuilder"], None]] = []
        self.data_sheets: dict[str, Worksheet] = {}
        self.solution_sheets: list[str] = []
        self.solution_purposes: dict[str, str] = {}
        self._in_solution = False
        self.light_moduli: dict[str, int] = {}
        self.briefing_name = "Briefing"               # story, cast, glossary, scoring: one click from the Case sheet

    # ---- designer hooks ---------------------------------------------------------
    def data_sheet(self, name: str, gridlines: bool = True, tab_colour: str | None = None) -> Worksheet:
        if len(name) > 31 or any(ch in name for ch in r"[]:*?/\\"):
            raise ValueError(f"illegal sheet name {name!r}")
        ws = self.wb.create_sheet(name)
        if not gridlines:
            hide_gridlines(ws)
        if tab_colour:
            ws.sheet_properties.tabColor = tab_colour
        self.data_sheets[name] = ws
        return ws

    def solution(self, fn: Callable[["CaseBuilder"], None]) -> Callable[["CaseBuilder"], None]:
        """Register a worked-solution step (decorator). It runs only when the solution
        workbook is produced; create sheets in it with ``solution_sheet``. Steps may
        also draw on existing data sheets (e.g. paint the route on a map) - those
        changes appear only in the solution file."""
        self._solution_steps.append(fn)
        return fn

    def solution_sheet(self, name: str, purpose: str, gridlines: bool = True,
                       tab_colour: str = "C00000") -> Worksheet:
        """Create a worked-solution sheet. ``purpose`` (required) says what the sheet shows
        and how it supports the intended approach; it is listed on the Design Notes sheet."""
        if not self._in_solution:
            raise RuntimeError("solution_sheet() may only be called inside a @builder.solution step")
        if not purpose or not purpose.strip():
            raise ValueError(f"solution sheet {name!r} needs a purpose")
        ws = self.data_sheet(name, gridlines=gridlines, tab_colour=tab_colour)
        self.solution_sheets.append(name)
        self.solution_purposes[name] = purpose.strip()
        return ws

    # ---- case sheet -------------------------------------------------------------
    def _render_case_sheet(self) -> None:
        ws, t, case = self.case_ws, self.theme, self.case
        hide_gridlines(ws)
        set_widths(ws, {1: 2, 2: 7, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 14,
                        _ANS_COL: 22, _PTS_COL: 9})
        last = _PTS_COL
        apply(ws.cell(2, 2, f"{case.icon}  {case.title}" if case.icon else case.title), **t.title())
        ws.row_dimensions[2].height = 34
        r = 3
        if case.tagline:
            apply(ws.cell(r, 2, case.tagline), **t.subtitle())
            r += 1
        meta = f"Time limit: {case.time_limit_minutes} min   |   Max score: {case.total_points} pts"
        if case.author:
            meta += f"   |   Author: {case.author}"
        if case.version:
            meta += f"   |   Sheet version: {case.version}"
        ws.cell(r, 2, meta).font = Font(name=t.font, size=10, color=t.muted)
        self._progress_row = 1                        # live progress meter on the frozen top row: always in view
        r += 2
        r = self._render_quick_start(ws, r, last)

        if case.hook:
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=last)
            apply(ws.cell(r, 2, case.hook), font=Font(name=t.font, size=14, bold=True, italic=True, color=t.accent),
                  alignment=WRAP)
            ws.row_dimensions[r].height = 22 * max(1, -(-len(case.hook) // 95))
            r += 2
        if case.mission:
            banner(ws, r, "Your mission (what you need to do)", 2, last, t); r += 1
            for k, item in enumerate(case.mission, start=1):
                r = write_paragraph(ws, r, 2, f"{k}.  {item}", last - 1,
                                    style=dict(font=Font(name=t.font, size=11, bold=True, color=t.text), alignment=WRAP))
            r += 1
        data_sheets = [n for n in self.data_sheets if n not in self.solution_sheets]
        banner(ws, r, "Sheets in this case (click to jump; ↩ in each sheet's top-left corner brings you back)", 2, last, t); r += 1
        for k, name in enumerate(data_sheets):
            c = ws.cell(r + k // 4, 2 + 2 * (k % 4) + (1 if k % 4 else 0), f"▸ {name}")
            _link(c, name)
            c.font = Font(name=t.font, color="0563C1", underline="single")
        r += (len(data_sheets) + 3) // 4
        # optional background lives on its own sheet, so skimmers reach Level 1 fast and the glossary is one click away
        c = ws.cell(r, 2, f"▸ {self.briefing_name}")
        self._briefing_link = c
        c.font = Font(name=t.font, color="0563C1", underline="single")
        ws.cell(r, 5, self._briefing_summary() + " (optional reading)").font = Font(name=t.font, italic=True, color=t.muted)
        r += 2
        if case.rules:
            title = "Rules for every level" if any(lv.rules for lv in case.levels) else "Rules"
            banner(ws, r, title + ("  (each level adds its own new rules when you get there)"
                                   if any(lv.rules for lv in case.levels) else ""), 2, last, t); r += 1
            for rule in case.rules:
                r = write_paragraph(ws, r, 2, f"•  {rule}", last - 1)
            r += 1

        for lv in case.levels:
            pts = sum(q.points for q in lv.questions)
            label = "Bonus" if lv.bonus else f"Level {lv.number}"
            par = lv.par_minutes if lv.par_minutes is not None else (
                case.time_limit_minutes * pts / max(1, sum(q.points for q in case.questions if not self._is_bonus(q))))
            ladder_pts = sorted(sum(q.points for q in l2.questions) for l2 in case.levels if not l2.bonus)
            lo, hi = (min(ladder_pts), max(ladder_pts)) if ladder_pts else (pts, pts)
            stars = lv.stars if lv.stars is not None else (
                4 if lv.bonus else 1 + round(4 * (pts - lo) / max(1, hi - lo)))
            stars = max(1, min(5, stars))
            chips = ("  ·  " + " · ".join(lv.skills)) if lv.skills else ""
            banner(ws, r, f"{label} – {lv.title}   ({pts} pts · par {max(1, round(par))} min · "
                          f"{'★' * stars}{'☆' * (5 - stars)}){chips}", 2, last, t); r += 1
            self._level_rows[lv.number] = r - 1
            if lv.description:
                for k, para in enumerate(lv.description.strip().split("\n\n")):
                    if k == 0:
                        r = write_paragraph(ws, r, 2, "TASK ▸  " + para.strip(), last - 1,
                                            style=dict(font=Font(name=t.font, size=12, bold=True, color=t.text),
                                                       alignment=WRAP))
                    else:
                        r = write_paragraph(ws, r, 2, para.strip(), last - 1)
            if lv.rules:
                ws.cell(r, 2, "New in this level:").font = Font(name=t.font, bold=True, color=t.accent); r += 1
                for rule in lv.rules:
                    r = write_paragraph(ws, r, 2, f"•  {rule}", last - 1)
            if lv.story_beat:
                r = write_paragraph(ws, r, 2, lv.story_beat.strip(), last - 1,
                                    style=dict(font=Font(name=t.font, italic=True, color="595959"),
                                               fill=fill(t.accent_light), alignment=WRAP))
            for j, h in ((2, "#"), (_PROMPT_FIRST, "Question"), (_ANS_COL, "Answer"), (_PTS_COL, "Pts")):
                apply(ws.cell(r, j, h), **t.header())
            ws.merge_cells(start_row=r, start_column=_PROMPT_FIRST, end_row=r,
                           end_column=_PROMPT_FIRST + _PROMPT_COLS - 1)
            r += 1
            for q in lv.questions:
                r = self._render_question(ws, r, q)
            if lv.breadcrumb:
                r = write_paragraph(ws, r, 2, f"➜  {lv.breadcrumb.strip()}", last - 1,
                                    style=dict(font=Font(name=t.font, italic=True, bold=True, color="C55A11"),
                                               alignment=WRAP))
            r += 1
        if case.epilogue:
            banner(ws, r, "Epilogue", 2, last, t); r += 1
            for para in case.epilogue.strip().split("\n\n"):
                r = write_paragraph(ws, r, 2, para.strip(), last - 1,
                                    style=dict(font=Font(name=t.font, italic=True, color="595959"),
                                               fill=fill(t.accent_light), alignment=WRAP))
        ws.freeze_panes = "A2"

    def _briefing_summary(self) -> str:
        case = self.case
        parts = [n for n, have in (("the story", case.story), ("the cast", case.cast),
                                   ("every special word explained", case.glossary)) if have] + ["the scoring table"]
        return (", ".join(parts[:-1]) + " and " + parts[-1]) if len(parts) > 1 else parts[0]

    def _render_briefing(self) -> None:
        """Background a player may want but does not need before Level 1: story, cast, glossary, scoring.
        (It used to be a collapsed row group on the Case sheet, but Excel cannot expand groups on a protected
        sheet, so practice players could never open it.)"""
        t, case = self.theme, self.case
        ws = self.wb.create_sheet(self.briefing_name, 1)
        hide_gridlines(ws)
        set_widths(ws, {1: 4, 2: 30, 3: 100})
        ws["A1"].value = "↩"
        _link(ws["A1"], self.case_ws.title)
        ws["A1"].font = Font(color="0563C1", bold=True)
        _link(self._briefing_link, self.briefing_name)
        apply(ws.cell(1, 2, f"{case.icon}  {case.title}: briefing" if case.icon else f"{case.title}: briefing"),
              font=Font(name=t.font, size=18, bold=True, color=t.accent))
        ws.row_dimensions[1].height = 28
        ws.cell(2, 2, "Optional reading. Everything you need to answer is on the Case sheet; this page is the "
                      "background and a plain-English list of the words the case uses."
                      + (f"  (Sheet version {case.version})" if case.version else "")).font = Font(
            name=t.font, italic=True, color=t.muted)
        r = 4
        if case.glossary:
            banner(ws, r, "Words used in this case", 2, 3, t); r += 1
            for term, meaning in case.glossary.items():
                ws.cell(r, 2, term).font = Font(name=t.font, bold=True, color=t.accent)
                ws.cell(r, 2).alignment = WRAP
                apply(ws.cell(r, 3, meaning), **t.body())
                ws.row_dimensions[r].height = 15 * max(1, -(-len(term) // 26), -(-len(meaning) // 90))
                r += 1
            r += 1
        if case.story:
            banner(ws, r, "The story", 2, 3, t); r += 1
            for para in case.story.strip().split("\n\n"):
                r = write_paragraph(ws, r, 2, para.strip(), 2, chars_per_line=115)
            r += 1
        if case.cast:
            banner(ws, r, "Cast", 2, 3, t); r += 1
            for icon, name, role in case.cast:
                ws.cell(r, 2, f"{icon}  {name}").font = Font(name=t.font, bold=True, color=t.text)
                ws.cell(r, 2).alignment = WRAP
                apply(ws.cell(r, 3, role), **t.body())
                ws.row_dimensions[r].height = 15 * max(1, -(-len(role) // 90))
                r += 1
            r += 1
        banner(ws, r, "Scoring", 2, 3, t); r += 1
        ladder_total = sum(q.points for q in case.questions if not self._is_bonus(q))
        for lv in case.levels:
            pts, n = sum(q.points for q in lv.questions), len(lv.questions)
            ws.cell(r, 2, f"{'Bonus' if lv.bonus else f'Level {lv.number}'}: {lv.title}").font = Font(name=t.font, bold=True)
            ws.cell(r, 3, f"{pts} pts  ·  {n} question{'s' if n != 1 else ''}"
                    + ("  ·  on top of the maximum score" if lv.bonus else "")).font = Font(name=t.font, color=t.text)
            r += 1
        ws.cell(r, 2, "Maximum score").font = Font(name=t.font, bold=True, color=t.accent)
        ws.cell(r, 3, f"{ladder_total} pts" + (" (bonus points are extra)" if any(lv.bonus for lv in case.levels) else "")
                ).font = Font(name=t.font, bold=True, color=t.accent)
        r += 2
        ws.cell(r, 2, "Wrong or empty answers score 0; there is no penalty for a wrong guess.").font = Font(
            name=t.font, italic=True, color=t.muted)

    def _render_quick_start(self, ws: Worksheet, r: int, last: int) -> int:
        """The 30-second version for people who skim: goal, how to answer, how to check, where to go."""
        t, case = self.theme, self.case
        banner(ws, r, "▶  START HERE  (the 30-second version)", 2, last, t); r += 1
        ladder = [lv for lv in case.levels if not lv.bonus]
        bonus = any(lv.bonus for lv in case.levels)
        goal = case.objective or (case.mission[0] if case.mission else case.tagline)
        data = [n for n in self.data_sheets if n not in self.solution_sheets]
        counts = sorted({len(lv.questions) for lv in case.levels if lv.questions}) or [1]
        asks = (f"{counts[0]}–{counts[-1]} questions" if counts[0] != counts[-1] else
                "one question" if counts[0] == 1 else f"{counts[0]} questions")
        with_ex = sum(1 for q in case.questions if q.example)
        some = ("Every question shows" if with_ex == len(case.questions) else
                "Most questions show" if 2 * with_ex >= len(case.questions) else "Some questions show")
        lines = [
            ("🎯  YOUR GOAL", goal),
            ("🪜  HOW IT WORKS", f"{len(ladder)} levels below, each harder than the last" + (", then a bonus" if bonus else "") +
             f". Every level starts with a bold TASK line, then asks {asks}. You have {case.time_limit_minutes} minutes."),
            ("✍️  HOW TO ANSWER", "Type each answer (a value, or a formula that returns it) into its yellow box in column J. "
             "The small grey text under the box says what is expected: a whole number, a decimal, or a short code. "
             + ("Only the yellow boxes on this sheet can be edited, so do your working on the data sheets or on a "
                "sheet you add." if self.verify else "Do your working on the data sheets or on a sheet you add.")),
            ("🔍  CHECK YOURSELF", (f"{some} an Example (green). Get your method to reproduce it before you trust it."
                                   if with_ex else "Read each level's rules closely before you build.")
             + (" A ✔ appears next to an answer as soon as it is right, and your confirmed score is on the top line."
                if self.verify else "")),
            ("📂  THE DATA", "Everything you need is in this workbook: " + ", ".join(data) + " (click the links below)."
             if data else "Everything you need is on this sheet."),
        ]
        if case.glossary:
            lines.append(("📖  NEW WORDS", "Every special word is explained where it is first used. They are all listed again "
                          f"in plain English on the {self.briefing_name} sheet, with the story and the scoring table."))
        for label, text in lines:
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
            apply(ws.cell(r, 2, label), font=Font(name=t.font, size=10, bold=True, color=t.accent),
                  fill=fill(t.accent_light), alignment=Alignment(vertical="top", wrap_text=True))
            r = write_paragraph(ws, r, 4, text, last - 3,
                                style=dict(font=Font(name=t.font, size=11, color=t.text), fill=fill(t.accent_light),
                                           alignment=WRAP))
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        apply(ws.cell(r, 2, "⏩  JUMP TO"), font=Font(name=t.font, size=10, bold=True, color=t.accent),
              fill=fill(t.accent_light))
        self._jump_cells = []
        for k, lv in enumerate(case.levels[: last - 3]):
            c = ws.cell(r, 4 + k, "Bonus" if lv.bonus else f"Level {lv.number}")
            apply(c, font=Font(name=t.font, color="0563C1", underline="single", bold=True), fill=fill(t.accent_light),
                  alignment=Alignment(horizontal="center"))
            self._jump_cells.append((c, lv.number))
        for cc in range(4 + len(self._jump_cells), last + 1):
            ws.cell(r, cc).fill = fill(t.accent_light)
        return r + 2

    def _link_jumps(self) -> None:
        for c, num in getattr(self, "_jump_cells", []):
            if num in self._level_rows:
                c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{self.case_ws.title}'!B{self._level_rows[num]}",
                                        display=str(c.value))

    def _render_question(self, ws: Worksheet, r: int, q: Question) -> int:
        t = self.theme
        if q.dynamic:                       # a player-chosen input the answer depends on (e.g. departure minute)
            write_paragraph(ws, r, _PROMPT_FIRST, "↳ First choose: " + q.dynamic["prompt"], _PROMPT_COLS,
                            style=dict(font=Font(name=t.font, bold=True, color=t.accent), alignment=WRAP))
            pc = ws.cell(r, _ANS_COL)
            apply(pc, **t.answer())
            from openpyxl.styles import Protection
            pc.protection = Protection(locked=False)
            self.param_cells[q.id] = pc.coordinate
            from .sheets import input_cells
            keys = sorted(int(k) for k in q.dynamic["table"])
            input_cells(ws, pc.coordinate, "whole", title=q.dynamic["param"][:32], lo=keys[0], hi=keys[-1],
                        prompt=f"Type {q.dynamic['param']} as a whole number from {keys[0]} to {keys[-1]}.")
            add_name(self.wb, f"PARAM_{q.id}", ws, f"${pc.column_letter}${pc.row}")
            ws.cell(r, _PTS_COL, q.dynamic["param"]).font = Font(name=t.font, size=8, italic=True, color=t.muted)
            r += 1
        ws.cell(r, 2, q.id).font = Font(name=t.font, bold=True, color=t.accent)
        write_paragraph(ws, r, _PROMPT_FIRST, q.prompt, _PROMPT_COLS)
        a = ws.cell(r, _ANS_COL)
        apply(a, **t.answer())
        from .model import verify_dp
        from .sheets import input_cells
        key_answer = q.solve(self.case.ctx)
        kind = "text" if q.answer_type != "number" else ("decimal" if q.tolerance else "whole")
        hint = q.format_hint(key_answer)
        from .sheets import text_answer_format
        text_fmt = text_answer_format(key_answer) if kind == "text" else None
        input_cells(ws, a.coordinate, kind, title=f"{q.id}: {hint}",
                    prompt=f"Type your answer here: {hint}." + (
                        " Keep the minus sign if there is one." if kind == "decimal" else
                        " Type or paste the value itself: this box is text, so a formula would not calculate here."
                        if text_fmt == "@" else ""),
                    dp=verify_dp(q) if kind == "decimal" else 0, number_format=text_fmt)
        from openpyxl.styles import Protection
        a.protection = Protection(locked=False)
        self.answer_cells[q.id] = a.coordinate
        add_name(self.wb, f"ANS_{q.id}", ws, f"${a.column_letter}${a.row}")
        ws.cell(r, _PTS_COL, q.points).font = Font(name=t.font, color=t.muted)
        r += 1
        if q.example:
            write_paragraph(ws, r, _PROMPT_FIRST, f"Example: {q.example}", _PROMPT_COLS, style=t.example())
        fh = ws.cell(r, _ANS_COL, hint)
        apply(fh, font=Font(name=t.font, size=8, italic=True, color=t.muted), alignment=Alignment(horizontal="center", vertical="top"))
        if self.verify:
            light = self._verify_formula(q, a.coordinate, self.param_cells.get(q.id))
        else:
            light = self._sanity_formula(q, a.coordinate) if (self.practice and not q.dynamic) else None
        if light:
            lc = ws.cell(r, _PTS_COL, light)
            apply(lc, font=Font(name=t.font, size=8, bold=True, color="7F7F7F"), alignment=Alignment(horizontal="center", vertical="top"))
            if self.verify:
                self.verify_cells[q.id] = lc.coordinate
                from openpyxl.styles import Protection
                lc.protection = Protection(locked=True, hidden=True)
                lc.font = Font(name=t.font, size=9, bold=True, color="7F7F7F")
        return r + 1

    @staticmethod
    def _text_ref(q: Question, answer, ref: str) -> str:
        """All-digit codes (01101110) typed into a 0000-formatted box arrive as numbers: restore the leading zeros."""
        from .sheets import text_answer_format
        fmt = text_answer_format(answer) if q.answer_type != "number" else None
        return f'TEXT({ref},"{fmt}")' if fmt and set(fmt) == {"0"} else ref

    def _verify_formula(self, q: Question, ref: str, param_ref: str | None = None) -> str:
        """✔ when the typed answer's salted fingerprint matches the key's (same maths as model.answer_digest).
        A clock question (q.dynamic) compares with the fingerprint for the player's chosen parameter."""
        from .model import VERIFY_P as P, answer_digest, verify_dp, verify_salts
        s1, k, s2, s3 = verify_salts(self.verify_salt, q.id)
        target = answer_digest(q, q.solve(self.case.ctx), self.verify_salt)
        if q.dynamic and param_ref:
            table = {int(kk): v for kk, v in q.dynamic["table"].items()}
            keys = sorted(table)
            digests = ",".join(str(answer_digest(q, table[kk], self.verify_salt)) for kk in keys)
            target = f'IFERROR(INDEX({{{digests}}},MATCH({param_ref},{{{",".join(map(str, keys))}}},0)),-2)'
        cell, ref = ref, self._text_ref(q, q.solve(self.case.ctx), ref)
        if q.answer_type == "number":
            n = f"ROUND(ABS({ref})*10^{verify_dp(q)},0)"
            a = f"INT({n}/10^7)"
            h = f"({a}*{k}+({n}-{a}*10^7)*{(k * s1) % P}+({ref}<0)*({n}>0)*7919)"
            test = f"ISNUMBER({ref})"
        else:
            ch = f'MID(UPPER({ref}),ROW(INDIRECT("1:"&LEN({ref}))),1)'
            isd = f'(({ch}>="0")*({ch}<="9"))'
            isl = f'(({ch}>="A")*({ch}<="Z"))'
            ok = f'({isd}+{isl})'
            pos = f'MMULT(--(ROW(INDIRECT("1:"&LEN({ref})))>=TRANSPOSE(ROW(INDIRECT("1:"&LEN({ref}))))),{ok})'
            val = f'({isd}*(CODE({ch})-47)+{isl}*(CODE({ch})-54))'
            h = f'SUMPRODUCT({val}*MOD(({pos}+{s1})^2*{k},{P}))'
            test = "TRUE"
        digest = f"MOD(MOD({h}+{s2},{P})^2+{s3},{P})"
        return (f'=IF({cell}="","",IF(AND({test},IFERROR({digest},-1)={target}),"✔ correct","✘ not yet"))')

    def _sanity_formula(self, q: Question, ref: str) -> str | None:
        """Plausibility light: compares a 1-in-7 fingerprint of the typed answer with the key's. It rules out
        6 of 7 wrong answers but never confirms one. Only for answers with big answer spaces (never helps guessers)."""
        from .model import fingerprint, light_modulus
        ans = q.solve(self.case.ctx)
        alnum = sum(ch.isalnum() for ch in str(ans))
        auto = (q.answer_type == "number" and not q.tolerance and isinstance(ans, (int, float))
                and float(ans).is_integer() and abs(ans) >= 1000) or (q.answer_type == "text" and alnum >= 6)
        if not (q.sanity if q.sanity is not None else auto):
            return None
        wrong = []
        for fn in (q.misreadings or {}).values():
            try:
                wrong.append(fn(self.case.ctx))
            except Exception:
                pass
        mod = light_modulus(ans, wrong)
        if mod is None:
            return None                     # no small modulus tells the key from a known mistake: no light
        k = fingerprint(ans) % mod
        self.light_moduli[q.id] = mod
        cell, ref = ref, self._text_ref(q, ans, ref)
        if q.answer_type == "number":
            val = f"MOD(ROUND({ref},0),{mod})"
        else:
            # position-weighted sum over letters and digits (0-9 → 1-10, A-Z → 11-36), separators ignored
            ch = f'MID(UPPER({ref}),ROW(INDIRECT("1:"&LEN({ref}))),1)'
            isd = f'(({ch}>="0")*({ch}<="9"))'
            isl = f'(({ch}>="A")*({ch}<="Z"))'
            ok = f'({isd}+{isl})'
            pos = f'MMULT(--(ROW(INDIRECT("1:"&LEN({ref})))>=TRANSPOSE(ROW(INDIRECT("1:"&LEN({ref}))))),{ok})'
            val = f'MOD(SUMPRODUCT({pos}*({isd}*(CODE({ch})-47)+{isl}*(CODE({ch})-54))),{mod})'
        return f'=IF({cell}="","",IF(ISERROR({val}),"✗ check",IF({val}={k},"✓ plausible","✗ check")))'

    def _render_progress(self) -> None:
        ws, t = self.case_ws, self.theme
        cells = [self.answer_cells[q.id] for q in self.case.questions]
        n = len(cells)
        cnt = "+".join(f'({c}<>"")' for c in cells)
        ws.merge_cells(start_row=self._progress_row, start_column=2, end_row=self._progress_row, end_column=_HOW_COL - 1)
        finale = (self.case.finale or "All answers in. Now submit!").replace('"', '""')
        score = ""
        if self.verify and self.verify_cells:
            pts = {q.id: q.points for q in self.case.questions}
            bonus_ids = {q.id for q in self.case.questions if self._is_bonus(q)}
            tally = lambda ids: "+".join(f'IF({c}="✔ correct",{pts[qid]},0)'
                                         for qid, c in self.verify_cells.items() if qid in ids) or "0"
            ok = tally(set(pts) - bonus_ids)
            right = "+".join(f'({c}="✔ correct")' for c in self.verify_cells.values())
            max_pts = sum(v for qid, v in pts.items() if qid not in bonus_ids)
            # bonus points are extra: keep them out of the "of 1000" figure so it can never read 1060 of 1000
            extra = f'&IF(({tally(bonus_ids)})>0," + "&({tally(bonus_ids)})&" bonus","")' if bonus_ids else ""
            score = (f'&"     ✔ Confirmed score: "&({ok})&" of {max_pts} pts"{extra}'
                     f'&"  ("&({right})&" of {len(self.verify_cells)} correct)"')
            if len(self.verify_cells) == n:
                finale_test = f'({right})={n}'
            else:
                finale_test = f'({cnt})={n}'
        else:
            finale_test = f'({cnt})={n}'
        c = ws.cell(self._progress_row, 2,
                    f'=IF({finale_test},"★ {finale}","Progress  "&REPT("■",{cnt})&REPT("□",{n}-({cnt}))&"  "&({cnt})&" / {n} answered"){score}')
        c.font = Font(name=t.font, size=11, bold=True, color=t.accent)
        c.alignment = Alignment(vertical="center")
        ws.row_dimensions[self._progress_row].height = 20
        if self.verify:
            from openpyxl.styles import Protection
            c.protection = Protection(locked=True, hidden=True)
            import secrets
            ws.protection.sheet = True           # hides the check formulas from the formula bar (a deterrent only)
            ws.protection.password = secrets.token_hex(4)
            ws.protection.selectLockedCells = False
            ws.protection.selectUnlockedCells = False
            ws.protection.formatColumns = False  # players may still widen columns / grow rows to suit their screen
            ws.protection.formatRows = False

    def _add_back_links(self) -> None:
        for name, ws in self.data_sheets.items():
            if ws["A1"].value in (None, ""):
                ws["A1"].value = "↩"
                _link(ws["A1"], self.case_ws.title)
                ws["A1"].font = Font(color="0563C1", bold=True)

    # ---- output -----------------------------------------------------------------
    def build(self) -> Workbook:
        self.case.assign_points()
        self._apply_codex()
        if self.practice and not self.verify:
            self.case.rules = list(self.case.rules) + [
                "Practice build: a grey ✓ / ✗ light appears under some answers once you type them. ✗ means that "
                "answer is definitely wrong; ✓ means only 'not ruled out' (and it does catch the common mistakes). "
                "Lights are left out of event builds."]
        self._level_rows = {}
        while self.briefing_name in self.wb.sheetnames:       # a designer's own sheet already uses the name
            self.briefing_name = "About this case" if self.briefing_name == "Briefing" else self.briefing_name + "_"
        self._render_case_sheet()
        self._render_briefing()
        self._link_jumps()
        self._render_progress()
        self._add_back_links()
        self.wb.active = 0
        # edition stamp in the file's own properties (File > Info in Excel), so a renamed copy can still be identified
        self.wb.properties.title = f"{self.case.title} ({self.case.version})" if self.case.version else self.case.title
        self.wb.properties.version = self.case.version or None
        return self.wb

    def _apply_codex(self) -> None:
        """Season meta-puzzle: append the codex instruction to the epilogue."""
        from .model import codex_offset
        if not self.case.codex:
            return
        qid, letter, pos, length = self.case.codex
        q = next(q for q in self.case.questions if q.id == qid)
        from .model import codex_scale
        sc = codex_scale(q)
        off = codex_offset(round(q.solve(self.case.ctx) * sc) if sc > 1 else q.solve(self.case.ctx), letter)
        how = (f"take your answer to {qid} × {sc:,} (as a whole number)" if sc > 1 else
               f"take your answer to {qid}" if q.answer_type == "number" else
               f"turn your answer to {qid} into a number, Σ position × letter value (A = 1 … Z = 26; "
               "e.g. CAB = 1×3 + 2×1 + 3×2 = 11)")
        self.case.ctx.extra["codex_offset"] = off
        self.case.epilogue = (self.case.epilogue + ("\n\n" if self.case.epilogue else "") +
                              f"SEASON CODEX: {how}, add {off}, and find the remainder after dividing "
                              f"by 26 (0 = A, 1 = B, …, 25 = Z). That is letter {pos} of {length} of this season's "
                              f"secret word. Collect all {length} letters across the season's cases.")

    def save(self, path: str | Path, solution: bool = True, key: bool = True) -> dict[str, Path]:
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        if self._in_solution:
            raise RuntimeError("save() already produced the solution; build a new CaseBuilder")
        if not self.answer_cells:
            self.build()
        out = {"player": path}
        from .sheets import prefix_future_functions
        prefix_future_functions(self.wb)
        self.wb.save(path)
        answers = self.case.answer_key()
        if solution:
            sp = path.with_suffix(".solution.xlsx")
            self._render_solution(answers)
            prefix_future_functions(self.wb)
            self.wb.save(sp)
            out["solution"] = sp
        if key:
            kp = path.with_suffix(".key.json")
            meta = dict(title=self.case.title, seed=self.case.seed, version=self.case.version,
                        total_points=sum(q.points for q in self.case.questions if not self._is_bonus(q)),
                        answer_cells={k: f"{self.case_ws.title}!{v}" for k, v in self.answer_cells.items()},
                        param_cells={k: f"{self.case_ws.title}!{v}" for k, v in self.param_cells.items()},
                        solution_sheets=["Design Notes", "Answer Key", *self.solution_sheets],
                        solution_purposes=self.solution_purposes)
            kp.write_text(json.dumps(dict(meta=meta, answers=answers), indent=2, default=str))
            out["key"] = kp
        return out

    def _is_bonus(self, q: Question) -> bool:
        return any(q in lv.questions and lv.bonus for lv in self.case.levels)

    # ---- solution workbook ------------------------------------------------------
    def _render_solution(self, answers: dict) -> None:
        self._in_solution = True
        t, ws, ctx = self.theme, self.case_ws, self.case.ctx
        # 1. unmistakable banner on the frozen top row (it replaces the player's progress line)
        for mr in [m for m in ws.merged_cells.ranges if m.min_row == 1]:
            ws.unmerge_cells(str(mr))
        ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=_HOW_COL)
        apply(ws.cell(1, 2, "SOLUTION – contains all answers. Do not give to players before the case is played."),
              font=Font(name=t.font, bold=True, color="FFFFFF", size=12), fill=fill("C00000"))
        ws.row_dimensions[1].height = 22
        # 2. answers filled + highlighted, explanation beside each one
        ws.column_dimensions[get_column_letter(_HOW_COL)].width = 70
        sol_fill, sol_font = fill("C6EFCE"), Font(name=t.font, size=12, bold=True, color="006100")
        for q in self.case.questions:
            cell = ws[self.answer_cells[q.id]]
            cell.value = answers[q.id]["answer"]
            cell.fill, cell.font = sol_fill, sol_font
            if q.id in self.param_cells:
                pc = ws[self.param_cells[q.id]]
                pc.value, pc.fill, pc.font = q.dynamic["default"], sol_fill, sol_font
            cell.border = box("00B050", "medium")
            how = q.explain(ctx)
            if how:
                hc = ws.cell(cell.row, _HOW_COL, how)
                apply(hc, font=Font(name=t.font, size=10, italic=True, color="375623"), alignment=WRAP)
                lines = sum(max(1, -(-len(p) // 68)) for p in how.split("\n"))
                cur = ws.row_dimensions[cell.row].height or 15
                ws.row_dimensions[cell.row].height = max(cur, lines * 14 + 4)
                for col_ in (2, _PTS_COL):
                    ws.cell(cell.row, col_).alignment = Alignment(vertical="top")
        # 3. answer key sheet, placed right after the Case sheet
        ak = self.wb.create_sheet("Answer Key", 1)
        ak.sheet_properties.tabColor = "C00000"
        hide_gridlines(ak)
        set_widths(ak, {1: 2, 2: 8, 3: 8, 4: 18, 5: 9, 6: 10, 7: 7, 8: 60, 9: 50})
        apply(ak.cell(1, 2, f"{self.case.title} – answer key"), **t.title())
        ak.row_dimensions[1].height = 32
        heads = ["Q", "Level", "Answer", "Type", "Tolerance", "Pts", "How it's solved", "Reference formula"]
        for j, h in enumerate(heads):
            apply(ak.cell(3, 2 + j, h), **t.header())
        r = 4
        for lv in self.case.levels:
            for q in lv.questions:
                spec = answers[q.id]
                row = [q.id, "Bonus" if lv.bonus else lv.number, spec["answer"], q.answer_type,
                       q.tolerance or None, q.points, q.explain(ctx) or None, q.shown_formula]
                for j, v in enumerate(row):
                    c = ak.cell(r, 2 + j, v)
                    c.alignment = WRAP if j >= 6 else Alignment(vertical="top")
                    if j == 7 and isinstance(v, str):
                        c.data_type = "s"            # show the formula as text, don't evaluate it
                        c.font = Font(name="Consolas", size=9)
                apply(ak.cell(r, 4), font=sol_font, fill=sol_fill)
                how = row[6] or ""
                ak.row_dimensions[r].height = max(16, 15 * max(1, -(-len(how) // 48), -(-len(row[7] or "") // 48)))
                r += 1
        total = sum(q.points for q in self.case.questions if not self._is_bonus(q))
        ak.cell(r + 1, 6, "Max (excl. bonus)").font = Font(bold=True)
        ak.cell(r + 1, 6).alignment = Alignment(horizontal="right")
        ak.cell(r + 1, 7, total).font = Font(bold=True)
        ak.freeze_panes = "A4"
        # 4. designer's worked-solution steps
        for step in self._solution_steps:
            step(self)
        # 5. broadcast notes for commentators / streamers
        self._render_broadcast_notes(answers)
        # 6. design notes (after the steps so every worked sheet's purpose is known)
        self._render_design_notes()

    def _render_broadcast_notes(self, answers: dict) -> None:
        t, ctx = self.theme, self.case.ctx
        name = "Broadcast notes"
        bn = self.wb.create_sheet(name)
        bn.sheet_properties.tabColor = "C00000"
        self.solution_sheets.append(name)
        self.solution_purposes[name] = ("A one-page commentator's guide: per level the par time, the moment to watch "
                                        "for, and which solution visual to put on screen.")
        hide_gridlines(bn)
        set_widths(bn, {1: 2, 2: 8, 3: 24, 4: 8, 5: 70, 6: 30})
        apply(bn.cell(1, 2, f"{self.case.title} – broadcast notes"), **t.title())
        bn.row_dimensions[1].height = 32
        heads = ["Level", "Title", "Par", "What to watch for", "Show on screen"]
        for j, h in enumerate(heads):
            apply(bn.cell(3, 2 + j, h), **t.header())
        visuals = [n for n in self.solution_purposes if n not in ("Design Notes", "Answer Key", name)]
        total = max(1, sum(q.points for q in self.case.questions if not self._is_bonus(q)))
        r = 4
        for lv in self.case.levels:
            pts = sum(q.points for q in lv.questions)
            par = lv.par_minutes if lv.par_minutes is not None else self.case.time_limit_minutes * pts / total
            watch = (lv.story_beat + " ") if lv.story_beat else ""
            first = lv.questions[0].explain(ctx) if lv.questions else ""
            watch += ("Key move: " + first[:240] + ("…" if len(first) > 240 else "")) if first else ""
            row = ["Bonus" if lv.bonus else lv.number, lv.title, f"{max(1, round(par))} min", watch,
                   ", ".join(visuals) if lv is self.case.levels[-1] or lv.number >= 3 else "Case sheet"]
            for j, v in enumerate(row):
                c = bn.cell(r, 2 + j, v)
                c.alignment = WRAP
            bn.row_dimensions[r].height = max(30, 15 * -(-len(watch) // 80))
            r += 1

    def _render_design_notes(self) -> None:
        from .model import DESIGN_SECTIONS, OPTIONAL_DESIGN_SECTIONS
        t, notes = self.theme, self.case.design_notes
        dn = self.wb.create_sheet("Design Notes", 1)
        dn.sheet_properties.tabColor = "C00000"
        hide_gridlines(dn)
        set_widths(dn, {1: 2, 2: 26, 3: 110})
        apply(dn.cell(1, 2, f"{self.case.title} – design notes"), **t.title())
        dn.row_dimensions[1].height = 32
        dn.cell(2, 2, "Why this case exists, how it is meant to be solved, and the thinking behind each choice.") \
            .font = Font(name=t.font, italic=True, color=t.muted)
        r = 4
        order = [*DESIGN_SECTIONS, *OPTIONAL_DESIGN_SECTIONS]
        sections = [k for k in order if k in notes] + [k for k in notes if k not in order]
        for name in sections:
            banner(dn, r, name, 2, 3, t); r += 1
            body = notes[name]
            items = body if isinstance(body, (list, tuple)) else [body]
            for item in items:
                txt = f"•  {item}" if isinstance(body, (list, tuple)) else str(item)
                r = write_paragraph(dn, r, 2, txt, 2, chars_per_line=125)
            r += 1
        if self.solution_purposes:
            banner(dn, r, "Worked-solution sheets in this file", 2, 3, t); r += 1
            for name, purpose in self.solution_purposes.items():
                dn.cell(r, 2, name).font = Font(name=t.font, bold=True, color=t.accent)
                dn.cell(r, 2).alignment = Alignment(vertical="top")
                c = dn.cell(r, 3, purpose)
                apply(c, **t.body())
                dn.row_dimensions[r].height = max(15, 15 * -(-len(purpose) // 115))
                r += 1

    def fill_answers(self, answers: dict | None = None, use_formulas: bool = False) -> None:
        """Write answers (or each question's reference ``excel_formula``) into answer cells."""
        answers = answers or self.case.answer_key()
        for q in self.case.questions:
            cell = self.case_ws[self.answer_cells[q.id]]
            if use_formulas and q.excel_formula:
                cell.value = q.excel_formula if q.excel_formula.startswith("=") else "=" + q.excel_formula
            else:
                cell.value = answers[q.id]["answer"]
            if q.id in self.param_cells:
                self.case_ws[self.param_cells[q.id]].value = q.dynamic["default"]

    def clear_answers(self) -> None:
        for coord in self.answer_cells.values():
            self.case_ws[coord].value = None
