"""Visual theme + reusable openpyxl style helpers.

Esports cases are read under time pressure, so the theme optimises for scanning:
one accent colour for headings, one unmistakable colour for answer cells, muted
data tables, and a separate palette for map/grid terrain.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


def fill(hex_colour: str) -> PatternFill:
    hex_colour = hex_colour.lstrip("#").upper()
    return PatternFill("solid", start_color=hex_colour, end_color=hex_colour)


def side(colour: str = "BFBFBF", style: str = "thin") -> Side:
    return Side(style=style, color=colour.lstrip("#"))


def box(colour: str = "BFBFBF", style: str = "thin") -> Border:
    s = side(colour, style)
    return Border(left=s, right=s, top=s, bottom=s)


NO_BORDER = Border()
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=False)
WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center")


@dataclass
class Theme:
    font: str = "Calibri"
    accent: str = "1F4E78"         # headings / banners
    accent_light: str = "DDEBF7"
    text: str = "262626"
    muted: str = "7F7F7F"
    answer_fill: str = "FFF2CC"    # the one colour that means "type here"
    answer_border: str = "BF8F00"
    example_fill: str = "E2EFDA"   # worked examples, so players can self-check
    header_fill: str = "305496"
    header_text: str = "FFFFFF"
    band_fill: str = "F2F2F2"
    grid_line: str = "D9D9D9"
    # Terrain palette for maps. Keys are free-form; GridCanvas looks them up.
    terrain: dict[str, str] = field(default_factory=lambda: {
        "water": "9DC3E6", "deep": "2E75B6", "sand": "FFE699", "grass": "A9D08E",
        "forest": "548235", "mountain": "808080", "snow": "F2F2F2", "lava": "C00000",
        "wall": "262626", "floor": "FFFFFF", "path": "F4B183", "fog": "BFBFBF",
        "start": "70AD47", "goal": "FFC000", "danger": "FF0000",
    })

    # --- ready-made style bundles (dicts so callers can **apply) ---
    def title(self) -> dict:
        return dict(font=Font(name=self.font, size=24, bold=True, color=self.accent))

    def subtitle(self) -> dict:
        return dict(font=Font(name=self.font, size=12, italic=True, color=self.muted))

    def banner(self) -> dict:
        return dict(font=Font(name=self.font, size=14, bold=True, color="FFFFFF"),
                    fill=fill(self.accent), alignment=LEFT)

    def body(self) -> dict:
        return dict(font=Font(name=self.font, size=11, color=self.text), alignment=WRAP)

    def header(self) -> dict:
        return dict(font=Font(name=self.font, bold=True, color=self.header_text),
                    fill=fill(self.header_fill), alignment=CENTER, border=box("FFFFFF"))

    def answer(self) -> dict:
        return dict(font=Font(name=self.font, size=12, bold=True, color="000000"),
                    fill=fill(self.answer_fill), alignment=CENTER,
                    border=box(self.answer_border, "medium"))

    def example(self) -> dict:
        return dict(font=Font(name=self.font, italic=True, color="375623"),
                    fill=fill(self.example_fill), alignment=WRAP)


def apply(cell, **styles) -> None:
    """Apply a style bundle (font/fill/border/alignment/number_format) to a cell."""
    for k, v in styles.items():
        setattr(cell, k, v)


DEFAULT_THEME = Theme()
