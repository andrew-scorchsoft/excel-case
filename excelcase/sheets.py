"""Low-level worksheet helpers shared by the builder, grids and examples."""
from __future__ import annotations

import math
import re
from typing import Any, Iterable, Sequence

from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

from .styles import DEFAULT_THEME, Theme, apply, fill

_NAME_OK = re.compile(r"^[A-Za-z_][A-Za-z0-9_.]*$")


def col(n: int) -> str:
    return get_column_letter(n)


def ref(row: int, column: int, absolute: bool = True) -> str:
    d = "$" if absolute else ""
    return f"{d}{col(column)}{d}{row}"


def range_ref(r1: int, c1: int, r2: int, c2: int, absolute: bool = True) -> str:
    return f"{ref(r1, c1, absolute)}:{ref(r2, c2, absolute)}"


def add_name(wb, name: str, ws: Worksheet, cell_range: str) -> None:
    """Workbook-scoped defined name (used for answer cells and data ranges)."""
    if not _NAME_OK.match(name):
        raise ValueError(f"invalid defined name {name!r}")
    dn = DefinedName(name, attr_text=f"{quote_sheetname(ws.title)}!{cell_range}")
    wb.defined_names[name] = dn


def set_widths(ws: Worksheet, widths: dict[int | str, float] | Sequence[float], start: int = 1) -> None:
    items = widths.items() if isinstance(widths, dict) else enumerate(widths, start)
    for k, w in items:
        letter = k if isinstance(k, str) else col(k)
        ws.column_dimensions[letter].width = w


def write_paragraph(ws: Worksheet, row: int, column: int, text: str, width_cols: int,
                    style: dict | None = None, chars_per_line: int | None = None,
                    line_height: float = 15.0) -> int:
    """Merge a block of cells, write wrapped text, and size the row. Returns next row."""
    ws.merge_cells(start_row=row, start_column=column, end_row=row, end_column=column + width_cols - 1)
    cell = ws.cell(row, column, text)
    apply(cell, **(style or DEFAULT_THEME.body()))
    if chars_per_line is None:
        dims = ws.column_dimensions          # look, don't touch: indexing an unset column would create it at width 13
        total_w = sum((dims[col(c)].width or 8.43) if col(c) in dims else 8.43
                      for c in range(column, column + width_cols))
        chars_per_line = max(int(total_w * 0.9), 10)   # err tall: clipped text is worse
        f = (style or {}).get("font")
        if f is not None and (f.b or (f.sz or 11) > 11):       # bold / large text is wider
            chars_per_line = max(int(chars_per_line * 0.85 * 11 / (f.sz or 11)), 10)
    lines = sum(max(1, math.ceil(len(part) / chars_per_line)) for part in text.split("\n"))
    ws.row_dimensions[row].height = max(line_height, lines * line_height)
    return row + 1


def write_table(ws: Worksheet, top: int, left: int, headers: Sequence[str],
                rows: Iterable[Sequence[Any]], name: str | None = None,
                theme: Theme = DEFAULT_THEME, as_excel_table: bool = True,
                number_formats: dict[str, str] | None = None,
                style_name: str = "TableStyleMedium2") -> tuple[int, int]:
    """Write a header + rows block. Optionally register it as a structured Excel Table
    (so players can use ``Name[Column]`` references). Returns (last_row, last_col)."""
    for j, h in enumerate(headers):
        apply(ws.cell(top, left + j, h), **theme.header())
    r = top
    for r, row in enumerate(rows, start=top + 1):
        for j, v in enumerate(row):
            ws.cell(r, left + j, v)
    last_col = left + len(headers) - 1
    if number_formats:
        for j, h in enumerate(headers):
            fmt = number_formats.get(h)
            if fmt:
                for rr in range(top + 1, r + 1):
                    ws.cell(rr, left + j).number_format = fmt
    if as_excel_table and name and r > top:
        t = Table(displayName=name, ref=range_ref(top, left, r, last_col, absolute=False))
        t.tableStyleInfo = TableStyleInfo(name=style_name, showRowStripes=True)
        ws.add_table(t)
    return r, last_col


def write_matrix(ws: Worksheet, top: int, left: int, matrix: Sequence[Sequence[Any]],
                 number_format: str | None = None) -> tuple[int, int]:
    for i, row in enumerate(matrix):
        for j, v in enumerate(row):
            c = ws.cell(top + i, left + j, v)
            if number_format:
                c.number_format = number_format
    return top + len(matrix) - 1, left + (len(matrix[0]) if matrix else 0) - 1


def banner(ws: Worksheet, row: int, text: str, first_col: int, last_col: int,
           theme: Theme = DEFAULT_THEME, height: float = 22) -> None:
    ws.merge_cells(start_row=row, start_column=first_col, end_row=row, end_column=last_col)
    apply(ws.cell(row, first_col, text), **theme.banner())
    for c in range(first_col, last_col + 1):
        ws.cell(row, c).fill = fill(theme.accent)
    ws.row_dimensions[row].height = height


def square_row_height(col_width: float) -> float:
    """Row height (points) that makes a cell of this column width square (Calibri 11, 100% zoom)."""
    px = col_width * 7 + 5 if col_width >= 1 else col_width * 12
    return round(px * 0.75, 2)


def hide_gridlines(ws: Worksheet) -> None:
    ws.sheet_view.showGridLines = False


# Functions newer than Excel 2007 must be stored as _xlfn.NAME in the file, or Excel (and LibreOffice)
# show #NAME?. openpyxl writes formulas verbatim, so the builder runs every formula through this.
FUTURE_FUNCTIONS = (
    "BITAND BITOR BITXOR BITLSHIFT BITRSHIFT XLOOKUP XMATCH FILTER SORT SORTBY UNIQUE SEQUENCE RANDARRAY LET LAMBDA "
    "MAP REDUCE SCAN BYROW BYCOL MAKEARRAY ISOMITTED TEXTJOIN TEXTSPLIT TEXTBEFORE TEXTAFTER CONCAT IFS SWITCH MAXIFS "
    "MINIFS XOR IFNA DAYS ISOWEEKNUM HSTACK VSTACK TOCOL TOROW WRAPROWS WRAPCOLS TAKE DROP CHOOSEROWS CHOOSECOLS "
    "EXPAND STOCKHISTORY FORECAST.LINEAR STDEV.S STDEV.P COVARIANCE.S PERCENTILE.INC MODE.SNGL NORM.DIST"
).split()
_FUT_RE = re.compile(r"(?<![A-Za-z0-9_.])(" + "|".join(re.escape(f) for f in sorted(FUTURE_FUNCTIONS, key=len, reverse=True))
                     + r")\s*\(", re.IGNORECASE)


def xl_formula(f: str) -> str:
    """Add the _xlfn. prefix to post-2007 functions (idempotent). Leaves string literals alone."""
    if not isinstance(f, str) or not f.startswith("="):
        return f
    parts = f.split('"')
    for i in range(0, len(parts), 2):                 # even parts are outside string literals
        parts[i] = _FUT_RE.sub(lambda m: "_xlfn." + m.group(1).upper() + "(", parts[i])
    return '"'.join(parts)


def prefix_future_functions(wb) -> int:
    n = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("=") and c.data_type == "f":
                    nv = xl_formula(v)
                    if nv != v:
                        c.value = nv; n += 1
    return n


_COERCED = re.compile(r"""^\s*(
      [-+=@].*                                  # formula / sign prefixes
    | [-+]?(\d[\d,]*(\.\d*)?|\.\d+)([eE][-+]?\d+)?%?   # anything Excel reads as a number (1E5, 12%, 1,000)
    | true | false
    | \d{1,4}[-/.:]\d{1,2}([-/.:]\d{1,4})?(\s*[ap]m?)?      # dates, times, fractions typed as 3/4
    | \d{1,2}[-/\s]?(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*([-/\s]?\d{1,4})?
    | (jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*[-/\s]?\d{1,4}
    )\s*$""", re.IGNORECASE | re.VERBOSE)


def text_answer_format(answer: Any) -> str:
    """Number format for a box that takes a TEXT answer.

    * ``General`` for ordinary words and codes (PEARL, X10, A01234): typing works, and so does a formula that
      returns the answer (in a Text-formatted cell Excel shows a typed formula as literal text).
    * ``0000…`` (one zero per digit) for all-digit codes up to 15 digits such as 01101110: Excel keeps the
      leading zeros on screen whether the player types the digits or links a formula.
    * ``@`` (Text) only for the rare answer Excel would otherwise convert (1E5, TRUE, MAR1, 3/4, 16+ digits).
    """
    a = str(answer).strip()
    if a.isascii() and a.isdigit() and len(a) <= 15:
        return "0" * len(a)
    return "@" if (not a or _COERCED.match(a)) else "General"


# ---- player input cells: right type, right display, a hover prompt and a gentle guard -----------------
def input_cells(ws: Worksheet, cells: str, kind: str, title: str = "", prompt: str = "",
                lo: float | None = None, hi: float | None = None, dp: int = 0, strict: bool = True,
                number_format: str | None = None) -> None:
    """Give player-typed cells the right number format and a data-validation rule with an input message.

    kind: "whole" | "decimal" | "text" | "time" | "binary". ``cells`` is a range string ("C3:C4 F2").
    Validation only checks what is TYPED; formulas that return values are never blocked. ``strict`` = stop
    (refuse) on a wrong type; otherwise warn and allow."""
    from openpyxl.worksheet.datavalidation import DataValidation
    fmt = number_format or {"whole": "0", "binary": "0", "decimal": "0." + "0" * dp if dp else "0.0###",
                            "text": "@", "time": "hh:mm"}[kind]
    for part in cells.split():
        for row in ws[part] if ":" in part else [[ws[part]]]:
            for c in row:
                c.number_format = fmt
    if kind == "text":
        dv = DataValidation(type="textLength", operator="between", formula1="1", formula2="60")
        err = "Type a short code or word (letters and digits)."
    elif kind == "time":
        dv = DataValidation(type="time", operator="between", formula1="0", formula2="0.999988")
        err = "Type a time of day, e.g. 14:00."
    else:
        typ = "whole" if kind in ("whole", "binary") else "decimal"
        if kind == "binary":
            lo, hi = 0, 1
        lo = -999999999999999 if lo is None else lo
        hi = 999999999999999 if hi is None else hi
        dv = DataValidation(type=typ, operator="between", formula1=str(lo), formula2=str(hi))
        rng = "" if abs(lo) >= 1e14 else f" between {lo:g} and {hi:g}"
        err = (f"Type a whole number{rng} (no decimals)." if typ == "whole"
               else f"Type a number{rng}" + (f", to {dp} decimal places." if dp else "."))
    dv.allow_blank = True
    dv.showInputMessage, dv.showErrorMessage = bool(prompt), True
    dv.promptTitle, dv.prompt = (title or "Your answer")[:32], prompt[:250]
    dv.errorTitle, dv.error = "Check the format", err[:250]
    dv.errorStyle = "stop" if strict else "warning"
    ws.add_data_validation(dv)
    dv.add(cells)
