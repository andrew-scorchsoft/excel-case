"""Screenshots of worksheets, for previews in chat, docs, reviews and visual tests.

Two renderers:

``render_sheet``   pure-Python (Pillow). Fast, deterministic, no Office needed.
                   Draws column widths/row heights, fills, fonts, borders, merges,
                   text overflow, wrap, emoji icons, and simple conditional
                   formatting (``A1="code"`` style rules, cellIs equal) so
                   data-driven maps render. Ideal for grids/maps and CI.
``render_libreoffice`` true office rendering via LibreOffice -> PDF -> PNG.
                   Slower but shows anything LibreOffice draws (charts, shapes).
"""
from __future__ import annotations

import re
import subprocess
import tempfile
from functools import lru_cache
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.worksheet.worksheet import Worksheet
from PIL import Image, ImageDraw, ImageFont

FONT_DIR = Path("/usr/share/fonts/truetype")
_FONTS = {
    (False, False): "dejavu/DejaVuSans.ttf", (True, False): "dejavu/DejaVuSans-Bold.ttf",
    (False, True): "dejavu/DejaVuSans-Oblique.ttf", (True, True): "dejavu/DejaVuSans-BoldOblique.ttf",
}
EMOJI_FONT = FONT_DIR / "noto/NotoColorEmoji.ttf"
_BORDER_PX = {"hair": 1, "thin": 1, "dotted": 1, "dashed": 1, "medium": 2, "mediumDashed": 2,
              "thick": 3, "double": 3}
_THEME_FALLBACK = {0: "FFFFFF", 1: "000000", 2: "E7E6E6", 3: "44546A", 4: "4472C4", 5: "ED7D31",
                   6: "A5A5A5", 7: "FFC000", 8: "5B9BD5", 9: "70AD47"}


# ---- fonts --------------------------------------------------------------------------
@lru_cache(maxsize=64)
def _font(px: int, bold: bool = False, italic: bool = False) -> ImageFont.FreeTypeFont:
    path = FONT_DIR / _FONTS[(bold, italic)]
    if not path.exists():
        path = FONT_DIR / _FONTS[(bold, False)]
    try:
        return ImageFont.truetype(str(path), max(px, 4))
    except OSError:
        return ImageFont.load_default()


@lru_cache(maxsize=1)
def _emoji_font():
    try:
        return ImageFont.truetype(str(EMOJI_FONT), 109)  # CBDT bitmap font: fixed size
    except OSError:
        return None


@lru_cache(maxsize=4096)
def _has_glyph(ch: str) -> bool:
    f = _font(20)
    notdef = bytes(f.getmask("￿"))
    return bytes(f.getmask(ch)) != notdef


def _is_emoji(ch: str) -> bool:
    cp = ord(ch)
    return cp >= 0x1F000 or (0x2600 <= cp <= 0x27BF and not _has_glyph(ch)) or not _has_glyph(ch)


@lru_cache(maxsize=512)
def _emoji_img(ch: str, px: int) -> Image.Image | None:
    ef = _emoji_font()
    if ef is None:
        return None
    im = Image.new("RGBA", (136, 128), (0, 0, 0, 0))
    try:
        ImageDraw.Draw(im).text((0, 0), ch, font=ef, embedded_color=True)
    except Exception:
        return None
    bbox = im.getbbox()
    if not bbox:
        return None
    im = im.crop(bbox)
    s = px / max(im.size)
    return im.resize((max(1, int(im.width * s)), max(1, int(im.height * s))), Image.LANCZOS)


def _runs(text: str):
    """Split text into (is_emoji, chunk) runs, dropping variation selectors."""
    text = text.replace("️", "")
    out: list[list] = []
    for ch in text:
        e = _is_emoji(ch) if ch.strip() else False
        if out and out[-1][0] == e:
            out[-1][1] += ch
        else:
            out.append([e, ch])
    return out


def _text_width(text: str, font, px: int) -> int:
    return sum(len(c) * px if e else int(font.getlength(c)) for e, c in _runs(text))


def _draw_text(img: Image.Image, draw: ImageDraw.ImageDraw, x: int, y: int, text: str, font,
               px: int, colour) -> None:
    for e, chunk in _runs(text):
        if e:
            for ch in chunk:
                em = _emoji_img(ch, px)
                if em is not None:
                    img.paste(em, (int(x + (px - em.width) / 2), int(y + (px - em.height) / 2)), em)
                x += px
        else:
            draw.text((x, y), chunk, font=font, fill=colour)
            x += int(font.getlength(chunk))


# ---- colours ------------------------------------------------------------------------
def _rgb(color, default=None):
    if color is None:
        return default
    try:
        if color.type == "rgb" and isinstance(color.rgb, str):
            h = color.rgb[-6:]
            if color.rgb.upper() in ("00000000",):
                return default
            return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))
        if color.type == "theme":
            h = _THEME_FALLBACK.get(color.theme)
            return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4)) if h else default
        if color.type == "indexed" and color.indexed in (64, 65):
            return default
    except Exception:
        pass
    return default


def _fill_rgb(fill):
    if fill is None or fill.fill_type in (None, "none"):
        return None
    return _rgb(fill.fgColor) or _rgb(fill.start_color)


# ---- value formatting ---------------------------------------------------------------
def _fmt(value: Any, number_format: str) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        nf = number_format or "General"
        if ";" in nf:                       # pos;neg;zero sections
            parts = nf.split(";")
            if value == 0 and len(parts) > 2:
                z = parts[2]
                return z.strip('"') if z.startswith('"') else _fmt(value, z)
            if value < 0 and len(parts) > 1:
                return _fmt(abs(value), parts[1].lstrip("-")).join(["-", ""]) if parts[1].startswith("-") else _fmt(abs(value), parts[1])
            nf = parts[0]
        m = re.fullmatch(r"(#,##)?0(\.0+)?(%)?", nf)
        if m:
            dec = len(m.group(2)) - 1 if m.group(2) else 0
            v = value * 100 if m.group(3) else value
            s = f"{v:,.{dec}f}" if m.group(1) else f"{v:.{dec}f}"
            return s + ("%" if m.group(3) else "")
        if isinstance(value, float):
            return f"{value:.10g}"
        return str(value)
    return str(value)


# ---- conditional formatting (subset) ------------------------------------------------
_CF_EXPR = re.compile(r'^\$?([A-Z]{1,3})\$?(\d+)\s*=\s*(.+)$')


def _cf_lookup(ws: Worksheet):
    """Returns f(row, col, value) -> (fill_rgb, font_rgb) | None for supported rules."""
    rules = []
    for cf_range, cf_rules in ws.conditional_formatting._cf_rules.items():
        for rule in cf_rules:
            lit = None
            anchor = None
            if rule.type == "expression" and rule.formula:
                m = _CF_EXPR.match(rule.formula[0])
                if m:
                    anchor = (int(m.group(2)), column_index_from_string(m.group(1)))
                    lit = m.group(3)
            elif rule.type == "cellIs" and rule.operator == "equal" and rule.formula:
                lit = rule.formula[0]
            if lit is None:
                continue
            lit = lit.strip()
            target = lit[1:-1] if lit.startswith('"') else (float(lit) if re.fullmatch(r"-?\d+(\.\d+)?", lit) else None)
            if target is None:
                continue
            dxf = rule.dxf
            frgb = _fill_rgb(dxf.fill) if dxf and dxf.fill else None
            if dxf and dxf.fill and frgb is None:
                frgb = _rgb(dxf.fill.bgColor)
            font_rgb = _rgb(dxf.font.color) if dxf and dxf.font and dxf.font.color else None
            for rng in cf_range.sqref.ranges:
                c1, r1, c2, r2 = rng.bounds
                rules.append(((r1, c1, r2, c2), anchor, target, frgb, font_rgb, rule.priority))
    rules.sort(key=lambda x: x[-1])
    scales = []
    for cf_range, cf_rules in ws.conditional_formatting._cf_rules.items():
        for rule in cf_rules:
            if rule.type != "colorScale" or rule.colorScale is None:
                continue
            cs = rule.colorScale
            for rng in cf_range.sqref.ranges:
                c1, r1, c2, r2 = rng.bounds
                vals = [v for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2, values_only=True)
                        for v in row if isinstance(v, (int, float)) and not isinstance(v, bool)]
                if not vals:
                    continue
                lo, hi = min(vals), max(vals)
                stops = []
                for cfvo, colr in zip(cs.cfvo, cs.color):
                    if cfvo.type == "min": x = lo
                    elif cfvo.type == "max": x = hi
                    elif cfvo.type == "num": x = float(cfvo.val)
                    elif cfvo.type == "percentile": x = sorted(vals)[int((len(vals) - 1) * float(cfvo.val) / 100)]
                    else: x = lo + (hi - lo) * float(cfvo.val or 50) / 100
                    stops.append((x, _rgb(colr, (255, 255, 255))))
                scales.append(((r1, c1, r2, c2), sorted(stops, key=lambda t: t[0])))

    def scale_colour(r, c, v):
        if not isinstance(v, (int, float)) or isinstance(v, bool):
            return None
        for (r1, c1, r2, c2), stops in scales:
            if r1 <= r <= r2 and c1 <= c <= c2:
                if v <= stops[0][0]: return stops[0][1]
                for (x0, k0), (x1, k1) in zip(stops, stops[1:]):
                    if v <= x1:
                        f = 0 if x1 == x0 else (v - x0) / (x1 - x0)
                        return tuple(int(a + (b - a) * f) for a, b in zip(k0, k1))
                return stops[-1][1]
        return None

    def look(r, c, v):
        for (r1, c1, r2, c2), anchor, target, frgb, font_rgb, _ in rules:
            if r1 <= r <= r2 and c1 <= c <= c2:
                if anchor and anchor != (r1, c1):
                    continue  # only top-left-anchored relative refs supported
                vv = v
                if isinstance(target, float) and isinstance(v, (int, float)):
                    vv = float(v)
                elif isinstance(target, str) and v is not None:
                    vv, target_cmp = str(v).lower(), target.lower()
                    if vv == target_cmp:
                        return frgb, font_rgb
                    continue
                if vv == target:
                    return frgb, font_rgb
        sc = scale_colour(r, c, v) if scales else None
        return (sc, None) if sc else None
    return look if (rules or scales) else (lambda r, c, v: None)


# ---- main renderer ------------------------------------------------------------------
def _col_dim(ws: Worksheet, c: int):
    """Column dimension covering column c. openpyxl stores runs of equal columns once (min..max)."""
    d = ws.column_dimensions.get(get_column_letter(c))
    if d is not None and d.width:
        return d
    for dim in ws.column_dimensions.values():
        if dim.min and dim.max and dim.min <= c <= dim.max and dim.width:
            return dim
    return d


def _col_px(ws: Worksheet, c: int) -> int:
    d = _col_dim(ws, c)
    w = d.width if d is not None and d.width else (ws.sheet_format.defaultColWidth or 8.43)
    if d is not None and d.hidden:
        return 0
    return int(round(w * 7 + 5)) if w >= 1 else int(round(w * 12))


def _row_px(ws: Worksheet, r: int) -> int:
    d = ws.row_dimensions.get(r)
    h = d.height if d is not None and d.height else (ws.sheet_format.defaultRowHeight or 15)
    if d is not None and d.hidden:
        return 0
    return int(round(h * 4 / 3))


def render_sheet(source: str | Path | Worksheet, out: str | Path | None = None, sheet: str | None = None,
                 cell_range: str | None = None, scale: float = 1.0, headers: bool = True,
                 show_formulas: bool = True, max_px: int = 6000) -> Image.Image:
    """Render a sheet (or a range of it) to a PNG-ready PIL image.

    ``source`` may be a path (cached values are read; formulas without cached
    values are shown as ``=...`` in grey) or an in-memory Worksheet.
    """
    formulas_ws = None
    if isinstance(source, Worksheet):
        ws = source
    else:
        wb = load_workbook(source, data_only=True)
        ws = wb[sheet] if sheet else wb.active
        if show_formulas:
            formulas_ws = load_workbook(source)[ws.title]
    if cell_range:
        c1, r1, c2, r2 = range_boundaries(cell_range)
    else:
        c1, r1, c2, r2 = 1, 1, max(ws.max_column, 1), max(ws.max_row, 1)

    cw = [_col_px(ws, c) for c in range(c1, c2 + 1)]
    rh = [_row_px(ws, r) for r in range(r1, r2 + 1)]
    hx, hy = (40, 20) if headers else (0, 0)
    W, H = hx + sum(cw), hy + sum(rh)
    if max(W, H) * scale > max_px:
        scale = max_px / max(W, H)
    S = lambda v: int(round(v * scale))
    xs = [hx]
    for w in cw: xs.append(xs[-1] + w)
    ys = [hy]
    for h in rh: ys.append(ys[-1] + h)

    img = Image.new("RGB", (S(W) + 1, S(H) + 1), "white")
    draw = ImageDraw.Draw(img)
    gridlines = ws.sheet_view.showGridLines is not False

    merged = {}
    covered = set()
    for mr in ws.merged_cells.ranges:
        if mr.max_row < r1 or mr.min_row > r2 or mr.max_col < c1 or mr.min_col > c2:
            continue
        merged[(mr.min_row, mr.min_col)] = (mr.max_row, mr.max_col)
        for rr in range(mr.min_row, mr.max_row + 1):
            for cc in range(mr.min_col, mr.max_col + 1):
                if (rr, cc) != (mr.min_row, mr.min_col):
                    covered.add((rr, cc))

    def box_of(r, c):
        r_end, c_end = merged.get((r, c), (r, c))
        r_end, c_end = min(r_end, r2), min(c_end, c2)
        return xs[c - c1], ys[r - r1], xs[c_end - c1 + 1], ys[r_end - r1 + 1]

    cf = _cf_lookup(ws)
    cells = {}
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cells[(r, c)] = ws.cell(r, c)

    # pass 1: fills + gridlines
    for (r, c), cell in cells.items():
        if (r, c) in covered:
            continue
        x0, y0, x1, y1 = box_of(r, c)
        bg = _fill_rgb(cell.fill)
        hit = cf(r, c, cell.value)
        if hit and hit[0]:
            bg = hit[0]
        if bg:
            draw.rectangle([S(x0), S(y0), S(x1), S(y1)], fill=bg)
        elif gridlines:
            draw.rectangle([S(x0), S(y0), S(x1), S(y1)], outline=(226, 226, 226))

    # pass 2: text (with overflow into empty neighbours for unwrapped left text)
    for (r, c), cell in cells.items():
        if (r, c) in covered:
            continue
        v = cell.value
        is_formula = False
        if v is None and formulas_ws is not None:
            fv = formulas_ws.cell(r, c).value
            if isinstance(fv, str) and fv.startswith("="):
                v, is_formula = fv, True
        if v is None or v == "":
            continue
        x0, y0, x1, y1 = box_of(r, c)
        f = cell.font
        pt = (f.sz or 11) if f else 11
        px = S(pt * 4 / 3)
        font = _font(px, bool(f and f.b), bool(f and f.i))
        colour = _rgb(f.color, (0, 0, 0)) if f else (0, 0, 0)
        hit = cf(r, c, cell.value)
        if hit and hit[1]:
            colour = hit[1]
        if is_formula:
            colour = (128, 128, 128)
        text = _fmt(v, cell.number_format)
        al = cell.alignment
        horiz = al.horizontal or ("right" if isinstance(v, (int, float)) and not isinstance(v, bool) else "left")
        wrap = bool(al.wrap_text)
        right_edge = x1
        if not wrap and horiz in ("left", "general") and (r, c) not in merged:
            cc = c + 1
            while cc <= c2 and (cells.get((r, cc)) is not None and cells[(r, cc)].value in (None, "")) \
                    and (r, cc) not in covered and (r, cc) not in merged:
                if _text_width(text, font, px) <= S(right_edge - x0) - 4:
                    break
                right_edge = xs[cc - c1 + 1]; cc += 1
        bw = S(right_edge - x0) - S(3) * 2
        lines = _wrap(text, font, px, bw) if wrap else text.split("\n")[:1]
        lh = int(px * 1.2)
        th = lh * len(lines)
        vert = al.vertical or "bottom"
        top_px = S(y0) + 2 if vert == "top" else (S(y1) - th - 2 if vert == "bottom" else S(y0) + (S(y1 - y0) - th) // 2)
        clip = Image.new("RGB", (max(1, S(right_edge - x0) - 1), max(1, S(y1 - y0) - 1)))
        region = (S(x0) + 1, S(y0) + 1, S(x0) + 1 + clip.width, S(y0) + 1 + clip.height)
        clip = img.crop(region)
        cd = ImageDraw.Draw(clip)
        for i, line in enumerate(lines):
            tw = _text_width(line, font, px)
            if horiz in ("center", "centerContinuous"):
                tx = (clip.width - tw) // 2
            elif horiz == "right":
                tx = clip.width - tw - S(3)
            else:
                tx = S(3) + int((al.indent or 0) * S(9))
            _draw_text(clip, cd, tx, top_px - S(y0) - 1 + i * lh, line, font, px, colour)
        img.paste(clip, region[:2])

    # pass 3: borders
    for (r, c), cell in cells.items():
        if (r, c) in covered:
            continue
        b = cell.border
        if not b:
            continue
        x0, y0, x1, y1 = box_of(r, c)
        # for merged ranges, use the edge cells' borders
        r_end, c_end = merged.get((r, c), (r, c))
        for side_name, coords in (("top", (x0, y0, x1, y0)), ("bottom", (x0, y1, x1, y1)),
                                  ("left", (x0, y0, x0, y1)), ("right", (x1, y0, x1, y1))):
            src = cell
            if side_name == "bottom" and r_end != r:
                src = ws.cell(min(r_end, r2), c)
            if side_name == "right" and c_end != c:
                src = ws.cell(r, min(c_end, c2))
            s = getattr(src.border, side_name, None)
            if s is None or not s.style:
                continue
            wpx = max(1, S(_BORDER_PX.get(s.style, 1)))
            draw.line([S(coords[0]), S(coords[1]), S(coords[2]), S(coords[3])],
                      fill=_rgb(s.color, (0, 0, 0)), width=wpx)

    if headers:
        hfont = _font(S(11))
        draw.rectangle([0, 0, S(W), S(hy)], fill=(240, 240, 240))
        draw.rectangle([0, 0, S(hx), S(H)], fill=(240, 240, 240))
        for i, c in enumerate(range(c1, c2 + 1)):
            if cw[i] == 0: continue
            lab = get_column_letter(c)
            tw = hfont.getlength(lab)
            draw.text((S((xs[i] + xs[i + 1]) / 2) - tw / 2, S(3)), lab, font=hfont, fill=(90, 90, 90))
            draw.line([S(xs[i]), 0, S(xs[i]), S(hy)], fill=(200, 200, 200))
        for i, r in enumerate(range(r1, r2 + 1)):
            if rh[i] == 0 or rh[i] < 10: continue
            lab = str(r)
            tw = hfont.getlength(lab)
            draw.text((S(hx) - tw - S(4), S((ys[i] + ys[i + 1]) / 2) - S(7)), lab, font=hfont, fill=(90, 90, 90))
            draw.line([0, S(ys[i]), S(hx), S(ys[i])], fill=(200, 200, 200))
    if out:
        Path(out).parent.mkdir(parents=True, exist_ok=True)
        img.save(out)
    return img


def _wrap(text: str, font, px: int, width: int) -> list[str]:
    lines = []
    for para in text.split("\n"):
        cur = ""
        words = []
        for word in para.split(" "):          # Excel breaks over-long words mid-word
            while _text_width(word, font, px) > width and len(word) > 1:
                k = len(word)
                while k > 1 and _text_width(word[:k], font, px) > width:
                    k -= 1
                words.append(word[:k]); word = word[k:]
            words.append(word)
        for word in words:
            trial = f"{cur} {word}" if cur else word
            if _text_width(trial, font, px) <= width or not cur:
                cur = trial
            else:
                lines.append(cur); cur = word
        lines.append(cur)
    return lines


def render_workbook(path: str | Path, outdir: str | Path, scale: float = 1.0,
                    ranges: dict[str, str] | None = None) -> dict[str, Path]:
    """Render every sheet to <outdir>/<sheet>.png. ``ranges`` limits a sheet to a range."""
    outdir = Path(outdir); outdir.mkdir(parents=True, exist_ok=True)
    wb = load_workbook(path)
    out = {}
    for name in wb.sheetnames:
        p = outdir / f"{re.sub(r'[^A-Za-z0-9_-]+', '_', name)}.png"
        render_sheet(path, p, sheet=name, cell_range=(ranges or {}).get(name), scale=scale)
        out[name] = p
    return out


def render_libreoffice(path: str | Path, out: str | Path, sheet: str | None = None,
                       dpi: int = 110, page: int = 1) -> Path:
    """High-fidelity screenshot through LibreOffice. Other sheets are hidden for the export."""
    from .recalc import convert
    path, out = Path(path), Path(out)
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / path.name
        wb = load_workbook(path)
        if sheet:
            for ws in wb.worksheets:
                ws.sheet_state = "visible" if ws.title == sheet else "hidden"
            wb.active = wb.sheetnames.index(sheet)
        for ws in wb.worksheets:
            ws.page_setup.orientation = "landscape"
            ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
            ws.sheet_properties.pageSetUpPr.fitToPage = True
        wb.save(src)
        pdf = convert(src, "pdf", tmp)
        prefix = Path(tmp) / "page"
        subprocess.run(["pdftoppm", "-png", "-r", str(dpi), "-f", str(page), "-l", str(page),
                        "-singlefile", str(pdf), str(prefix)], check=True, capture_output=True)
        out.parent.mkdir(parents=True, exist_ok=True)
        Image.open(f"{prefix}.png").save(out)
    return out


def montage(images: list[Image.Image | str | Path], cols: int = 2, gap: int = 16,
            bg: str = "white", out: str | Path | None = None) -> Image.Image:
    ims = [Image.open(i) if not isinstance(i, Image.Image) else i for i in images]
    rows = [ims[i:i + cols] for i in range(0, len(ims), cols)]
    W = max(sum(i.width for i in row) + gap * (len(row) - 1) for row in rows)
    H = sum(max(i.height for i in row) for row in rows) + gap * (len(rows) - 1)
    canvas = Image.new("RGB", (W, H), bg)
    y = 0
    for row in rows:
        x = 0
        for im in row:
            canvas.paste(im, (x, y)); x += im.width + gap
        y += max(i.height for i in row) + gap
    if out:
        canvas.save(out)
    return canvas
