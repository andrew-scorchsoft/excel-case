"""GridCanvas: turn a block of cells into a square-pixel canvas for maps & boards.

Visual cases (treasure maps, mazes, board games, seating plans, pixel art) need:

* square cells (column width and row height tuned together),
* terrain colours, icons/glyphs (emoji or Wingdings-style unicode), borders/walls,
* coordinate rulers (A..Z / 1..N or 0-based) so questions can reference cells,
* a legend, and
* optionally *data-driven* rendering - the map is a matrix of codes and
  conditional formatting paints it, so players can read the codes with formulas
  (INDEX/XLOOKUP) while still seeing a picture.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Callable, Iterable, Sequence

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font
from openpyxl.worksheet.worksheet import Worksheet

from .sheets import add_name, col, range_ref
from .styles import DEFAULT_THEME, Theme, apply, fill, side

# Excel column width units are ~ characters; for Calibri 11 at 100% zoom a width of
# 2.7 with row height 15pt renders close to square (~20px). Height ~= width*5.6.
_SQUARE_RATIO = 5.6

# A small icon vocabulary. Use any unicode you like; these are just defaults that
# render in Excel on Windows/Mac and in the screenshot renderer (Noto Emoji).
ICONS = {
    "treasure": "💎", "chest": "🧰", "key": "🔑", "door": "🚪", "skull": "💀",
    "tree": "🌲", "mountain": "⛰", "house": "🏠", "castle": "🏰", "flag": "🚩",
    "start": "▶", "goal": "★", "player": "☺", "enemy": "☠", "coin": "●",
    "up": "↑", "down": "↓", "left": "←", "right": "→", "wall": "█", "boat": "⛵",
    "fire": "🔥", "star": "★", "heart": "♥", "x": "✕", "dot": "·",
}


@dataclass
class Legend:
    entries: list[tuple[str, str | None, str]] = field(default_factory=list)  # (icon, fill, label)

    def add(self, label: str, icon: str = "", fill_hex: str | None = None) -> "Legend":
        self.entries.append((icon, fill_hex, label))
        return self


class GridCanvas:
    """A rows x cols block of square cells anchored at (top, left) on a sheet."""

    def __init__(self, ws: Worksheet, rows: int, cols: int, top: int = 2, left: int = 2,
                 cell_size: float = 2.7, theme: Theme = DEFAULT_THEME,
                 rulers: str | None = "alpha_num", ruler_origin: int = 1,
                 font_size: int = 11, gridlines: bool = True):
        self.ws, self.rows, self.cols = ws, rows, cols
        self.top, self.left, self.theme = top, left, theme
        self.font_size = font_size
        self.ruler_origin = ruler_origin
        for c in range(left, left + cols):
            ws.column_dimensions[col(c)].width = cell_size
        for r in range(top, top + rows):
            ws.row_dimensions[r].height = cell_size * _SQUARE_RATIO
        if rulers:
            self._draw_rulers(rulers)
        if gridlines:
            thin = side(theme.grid_line)
            for r in range(rows):
                for c in range(cols):
                    self.cell(r, c).border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for r in range(rows):
            for c in range(cols):
                self.cell(r, c).alignment = Alignment(horizontal="center", vertical="center")

    # ---- coordinates -------------------------------------------------------------
    def cell(self, r: int, c: int):
        """0-based grid coordinates -> openpyxl cell."""
        if not (0 <= r < self.rows and 0 <= c < self.cols):
            raise IndexError((r, c))
        return self.ws.cell(self.top + r, self.left + c)

    def a1(self, r: int, c: int, absolute: bool = False) -> str:
        d = "$" if absolute else ""
        return f"{d}{col(self.left + c)}{d}{self.top + r}"

    @property
    def range(self) -> str:
        return range_ref(self.top, self.left, self.top + self.rows - 1, self.left + self.cols - 1)

    def label(self, r: int, c: int, style: str = "alpha_num") -> str:
        """Human coordinate as shown on the rulers, e.g. 'C7'."""
        o = self.ruler_origin
        if style == "alpha_num":
            return f"{col(c + 1)}{r + o}"
        return f"({r + o},{c + o})"

    def _draw_rulers(self, style: str) -> None:
        f = Font(name=self.theme.font, size=8, color=self.theme.muted, bold=True)
        o = self.ruler_origin
        for c in range(self.cols):
            txt = col(c + 1) if style == "alpha_num" else c + o
            cell = self.ws.cell(self.top - 1, self.left + c, txt)
            apply(cell, font=f, alignment=Alignment(horizontal="center"))
        for r in range(self.rows):
            cell = self.ws.cell(self.top + r, self.left - 1, r + o)
            apply(cell, font=f, alignment=Alignment(horizontal="right", vertical="center"))
        self.ws.column_dimensions[col(self.left - 1)].width = max(
            self.ws.column_dimensions[col(self.left - 1)].width or 0, 3.5)

    # ---- painting ---------------------------------------------------------------
    def paint(self, r: int, c: int, colour: str | None = None, icon: Any = None,
              font_colour: str | None = None, bold: bool = False, size: int | None = None) -> None:
        cell = self.cell(r, c)
        if colour:
            cell.fill = fill(self.theme.terrain.get(colour, colour))
        if icon is not None:
            cell.value = ICONS.get(icon, icon) if isinstance(icon, str) else icon
            cell.font = Font(name=self.theme.font, size=size or self.font_size, bold=bold,
                             color=(font_colour or "000000").lstrip("#"))

    def fill_rect(self, r1: int, c1: int, r2: int, c2: int, colour: str) -> None:
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                self.paint(r, c, colour)

    def from_matrix(self, matrix: Sequence[Sequence[Any]],
                    colours: dict[Any, str] | Callable[[Any], str | None] | None = None,
                    icons: dict[Any, str] | Callable[[Any], Any] | None = None,
                    write_values: bool = False) -> None:
        """Paint the whole grid from a matrix of codes.

        ``colours``/``icons`` map each code to a terrain/hex colour and icon.
        ``write_values=True`` writes the raw code into the cell (useful when the
        player must compute on the grid) - icons then take precedence.
        """
        look = lambda m, v: (m(v) if callable(m) else m.get(v)) if m else None
        for r, row in enumerate(matrix):
            for c, v in enumerate(row):
                colour, icon = look(colours, v), look(icons, v)
                if write_values and icon is None:
                    icon = v
                self.paint(r, c, colour, icon)

    def wall(self, r: int, c: int, sides: str, colour: str = "000000", style: str = "thick") -> None:
        """Draw walls on any of 'nesw' (north/east/south/west) edges of a cell - for mazes."""
        cell = self.cell(r, c)
        b = cell.border
        s = side(colour, style)
        cell.border = Border(top=s if "n" in sides else b.top, right=s if "e" in sides else b.right,
                             bottom=s if "s" in sides else b.bottom, left=s if "w" in sides else b.left)

    def outline(self, colour: str = "000000", style: str = "medium") -> None:
        for c in range(self.cols):
            self.wall(0, c, "n", colour, style)
            self.wall(self.rows - 1, c, "s", colour, style)
        for r in range(self.rows):
            self.wall(r, 0, "w", colour, style)
            self.wall(r, self.cols - 1, "e", colour, style)

    def path(self, cells: Iterable[tuple[int, int]], colour: str = "path",
             arrows: bool = False) -> None:
        cells = list(cells)
        arrow = {(-1, 0): "up", (1, 0): "down", (0, -1): "left", (0, 1): "right"}
        for i, (r, c) in enumerate(cells):
            icon = None
            if arrows and i + 1 < len(cells):
                dr, dc = cells[i + 1][0] - r, cells[i + 1][1] - c
                icon = arrow.get((max(-1, min(1, dr)), max(-1, min(1, dc))))
            self.paint(r, c, colour, icon)

    # ---- data-driven rendering ---------------------------------------------------
    def conditional_colours(self, code_colours: dict[Any, str], hide_values: bool = True) -> None:
        """Colour cells by their *value* using conditional formatting.

        The map stays live: if a player (or a formula) changes a code, the colour
        follows. With ``hide_values`` the font matches the fill so only colour shows.
        """
        tl = self.a1(0, 0)
        for code, colour in code_colours.items():
            hexc = self.theme.terrain.get(colour, colour).lstrip("#")
            lit = f'"{code}"' if isinstance(code, str) else str(code)
            rule = FormulaRule(formula=[f"{tl}={lit}"], fill=fill(hexc),
                               font=Font(color=hexc) if hide_values else None, stopIfTrue=True)
            self.ws.conditional_formatting.add(self.range.replace("$", ""), rule)

    def colour_scale(self, start: tuple[float, str], end: tuple[float, str],
                     mid: tuple[float, str] | None = None) -> None:
        """Numeric heatmap (e.g. altitude). Values below/above clamp to the end colours.
        Add value-specific ``conditional_colours`` *first* to override (e.g. 0 = sea)."""
        from openpyxl.formatting.rule import ColorScaleRule
        kw = dict(start_type="num", start_value=start[0], start_color=start[1].lstrip("#"),
                  end_type="num", end_value=end[0], end_color=end[1].lstrip("#"))
        if mid:
            kw.update(mid_type="num", mid_value=mid[0], mid_color=mid[1].lstrip("#"))
        self.ws.conditional_formatting.add(self.range.replace("$", ""), ColorScaleRule(**kw))

    def name(self, wb, defined_name: str) -> None:
        """Register the grid as a named range so formulas can say =INDEX(Map, r, c)."""
        add_name(wb, defined_name, self.ws, self.range)

    # ---- legend -----------------------------------------------------------------
    def legend(self, legend: Legend, top: int | None = None, left: int | None = None,
               label_width: float = 18) -> None:
        top = self.top if top is None else top
        left = self.left + self.cols + 1 if left is None else left
        ws = self.ws
        ws.cell(top, left, "Legend").font = Font(name=self.theme.font, bold=True)
        ws.column_dimensions[col(left)].width = 3.5
        ws.column_dimensions[col(left + 1)].width = label_width
        for i, (icon, fhex, label) in enumerate(legend.entries, start=1):
            sw = ws.cell(top + i, left, ICONS.get(icon, icon) if icon else None)
            sw.alignment = Alignment(horizontal="center", vertical="center")
            if fhex:
                sw.fill = fill(self.theme.terrain.get(fhex, fhex))
            sw.border = Border(left=side(), right=side(), top=side(), bottom=side())
            ws.cell(top + i, left + 1, label).font = Font(name=self.theme.font, size=10)
