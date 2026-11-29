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
from openpyxl.worksheet.worksheet import Worksheet

from .model import Case, Question
from .sheets import add_name, banner, hide_gridlines, set_widths, write_paragraph
from .styles import DEFAULT_THEME, WRAP, Theme, apply, box, fill

# Column layout of the Case sheet: A gutter | B# | C..I prompt | J answer | K points
_PROMPT_FIRST, _PROMPT_COLS = 3, 7
_ANS_COL, _PTS_COL = 10, 11
_HOW_COL = 12                     # solution file only: 'how it's solved' notes


class CaseBuilder:
    def __init__(self, case: Case, theme: Theme = DEFAULT_THEME, case_sheet_name: str = "Case"):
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
        apply(ws.cell(2, 2, case.title), **t.title())
        ws.row_dimensions[2].height = 34
        r = 3
        if case.tagline:
            apply(ws.cell(r, 2, case.tagline), **t.subtitle())
            r += 1
        meta = f"Time limit: {case.time_limit_minutes} min   |   Max score: {case.total_points} pts"
        if case.author:
            meta += f"   |   Author: {case.author}"
        ws.cell(r, 2, meta).font = Font(name=t.font, size=10, color=t.muted)
        r += 2

        if case.hook:
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=last)
            apply(ws.cell(r, 2, case.hook), font=Font(name=t.font, size=14, bold=True, italic=True, color=t.accent),
                  alignment=WRAP)
            ws.row_dimensions[r].height = 22 * max(1, -(-len(case.hook) // 95))
            r += 2
        if case.story:
            banner(ws, r, "The story", 2, last, t); r += 1
            for para in case.story.strip().split("\n\n"):
                r = write_paragraph(ws, r, 2, para.strip(), last - 1)
            r += 1
        if case.mission:
            banner(ws, r, "Your mission (what you need to do)", 2, last, t); r += 1
            for k, item in enumerate(case.mission, start=1):
                r = write_paragraph(ws, r, 2, f"{k}.  {item}", last - 1,
                                    style=dict(font=Font(name=t.font, size=11, bold=True, color=t.text), alignment=WRAP))
            r += 1
        if case.rules:
            banner(ws, r, "Rules", 2, last, t); r += 1
            for rule in case.rules:
                r = write_paragraph(ws, r, 2, f"•  {rule}", last - 1)
            r += 1

        # scoring overview
        banner(ws, r, "Scoring", 2, last, t); r += 1
        for j, h in enumerate(["Level", "Title", "", "", "", "", "", "", "Questions", "Points"]):
            if h:
                apply(ws.cell(r, 2 + j, h), **t.header())
        r += 1
        for lv in case.levels:
            ws.cell(r, 2, "Bonus" if lv.bonus else lv.number)
            ws.cell(r, 3, lv.title)
            ws.cell(r, _ANS_COL, len(lv.questions))
            ws.cell(r, _PTS_COL, sum(q.points for q in lv.questions))
            r += 1
        r += 1

        for lv in case.levels:
            pts = sum(q.points for q in lv.questions)
            label = "Bonus" if lv.bonus else f"Level {lv.number}"
            banner(ws, r, f"{label} – {lv.title}   ({pts} pts)", 2, last, t); r += 1
            if lv.story_beat:
                r = write_paragraph(ws, r, 2, lv.story_beat.strip(), last - 1,
                                    style=dict(font=Font(name=t.font, italic=True, color="595959"),
                                               fill=fill(t.accent_light), alignment=WRAP))
            if lv.description:
                for k, para in enumerate(lv.description.strip().split("\n\n")):
                    r = write_paragraph(ws, r, 2, ("What to do: " if k == 0 else "") + para.strip(), last - 1)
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
            r = write_paragraph(ws, r, 2, case.epilogue.strip(), last - 1,
                                style=dict(font=Font(name=t.font, italic=True, color="595959"),
                                           fill=fill(t.accent_light), alignment=WRAP))
        ws.freeze_panes = "A2"

    def _render_question(self, ws: Worksheet, r: int, q: Question) -> int:
        t = self.theme
        ws.cell(r, 2, q.id).font = Font(name=t.font, bold=True, color=t.accent)
        write_paragraph(ws, r, _PROMPT_FIRST, q.prompt, _PROMPT_COLS)
        a = ws.cell(r, _ANS_COL)
        apply(a, **t.answer())
        a.number_format = "General" if q.answer_type == "number" else "@"
        self.answer_cells[q.id] = a.coordinate
        add_name(self.wb, f"ANS_{q.id}", ws, f"${a.column_letter}${a.row}")
        ws.cell(r, _PTS_COL, q.points).font = Font(name=t.font, color=t.muted)
        r += 1
        if q.example:
            write_paragraph(ws, r, _PROMPT_FIRST, f"Example: {q.example}", _PROMPT_COLS, style=t.example())
        fh = ws.cell(r, _ANS_COL, q.format_hint())
        apply(fh, font=Font(name=t.font, size=8, italic=True, color=t.muted), alignment=Alignment(horizontal="center", vertical="top"))
        return r + 1

    # ---- output -----------------------------------------------------------------
    def build(self) -> Workbook:
        self.case.assign_points()
        self._render_case_sheet()
        self.wb.active = 0
        return self.wb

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
            meta = dict(title=self.case.title, seed=self.case.seed,
                        total_points=sum(q.points for q in self.case.questions if not self._is_bonus(q)),
                        answer_cells={k: f"{self.case_ws.title}!{v}" for k, v in self.answer_cells.items()},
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
        # 1. unmistakable banner on the frozen top row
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
        # 5. design notes (after the steps so every worked sheet's purpose is known)
        self._render_design_notes()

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

    def clear_answers(self) -> None:
        for coord in self.answer_cells.values():
            self.case_ws[coord].value = None
