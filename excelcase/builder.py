"""CaseBuilder: render a ``Case`` into a player workbook, an answer key and a
solution workbook.

Outputs of ``save("out/my_case.xlsx")``::

    out/my_case.xlsx           player file - questions, empty answer cells, data
    out/my_case.key.json       answer key (never ship to players)
    out/my_case.solution.xlsx  same workbook with answers (or reference formulas) filled in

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
from openpyxl.styles import Font
from openpyxl.worksheet.worksheet import Worksheet

from .model import Case, Question
from .sheets import add_name, banner, hide_gridlines, set_widths, write_paragraph
from .styles import DEFAULT_THEME, Theme, apply, box, fill

# Column layout of the Case sheet: A gutter | B# | C..I prompt | J answer | K points
_PROMPT_FIRST, _PROMPT_COLS = 3, 7
_ANS_COL, _PTS_COL = 10, 11


class CaseBuilder:
    def __init__(self, case: Case, theme: Theme = DEFAULT_THEME, case_sheet_name: str = "Case"):
        self.case, self.theme = case, theme
        self.wb = Workbook()
        self.case_ws: Worksheet = self.wb.active
        self.case_ws.title = case_sheet_name
        self.answer_cells: dict[str, str] = {}       # qid -> "A1"
        self._data_builders: list[tuple[str, Callable[[Worksheet], None]]] = []
        self.data_sheets: dict[str, Worksheet] = {}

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

        if case.story:
            banner(ws, r, "The story", 2, last, t); r += 1
            for para in case.story.strip().split("\n\n"):
                r = write_paragraph(ws, r, 2, para.strip(), last - 1)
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
            if lv.description:
                for para in lv.description.strip().split("\n\n"):
                    r = write_paragraph(ws, r, 2, para.strip(), last - 1)
            for j, h in ((2, "#"), (_PROMPT_FIRST, "Question"), (_ANS_COL, "Answer"), (_PTS_COL, "Pts")):
                apply(ws.cell(r, j, h), **t.header())
            ws.merge_cells(start_row=r, start_column=_PROMPT_FIRST, end_row=r,
                           end_column=_PROMPT_FIRST + _PROMPT_COLS - 1)
            r += 1
            for q in lv.questions:
                r = self._render_question(ws, r, q)
            r += 1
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
            r += 1
        return r

    # ---- output -----------------------------------------------------------------
    def build(self) -> Workbook:
        self.case.assign_points()
        self._render_case_sheet()
        self.wb.active = 0
        return self.wb

    def save(self, path: str | Path, solution: bool = True, key: bool = True) -> dict[str, Path]:
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        if not self.answer_cells:
            self.build()
        out = {"player": path}
        self.wb.save(path)
        answers = self.case.answer_key()
        if key:
            kp = path.with_suffix(".key.json")
            meta = dict(title=self.case.title, seed=self.case.seed,
                        total_points=sum(q.points for q in self.case.questions),
                        answer_cells={k: f"{self.case_ws.title}!{v}" for k, v in self.answer_cells.items()})
            kp.write_text(json.dumps(dict(meta=meta, answers=answers), indent=2, default=str))
            out["key"] = kp
        if solution:
            sp = path.with_suffix(".solution.xlsx")
            self.fill_answers(answers, use_formulas=False)
            self.wb.save(sp)
            self.clear_answers()
            out["solution"] = sp
        return out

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
