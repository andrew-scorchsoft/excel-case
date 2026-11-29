"""Command line: python -m excelcase <command> ...

  check  <player.xlsx> [--key KEY]          structural validation of a built case
  grade  <submission.xlsx> <key.json>       mark a submission
  shot   <file.xlsx> [--sheet S] [--range A1:K40] [--scale 2] [--out x.png] [--lo]
  recalc <file.xlsx> [--out recalculated.xlsx]
"""
from __future__ import annotations

import argparse
from pathlib import Path


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="excelcase")
    sub = ap.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("check"); c.add_argument("player"); c.add_argument("--key"); c.add_argument("--formulas", action="store_true")
    g = sub.add_parser("grade"); g.add_argument("submission"); g.add_argument("key")
    s = sub.add_parser("shot"); s.add_argument("file"); s.add_argument("--sheet"); s.add_argument("--range")
    s.add_argument("--scale", type=float, default=1.5); s.add_argument("--out"); s.add_argument("--lo", action="store_true")
    r = sub.add_parser("recalc"); r.add_argument("file"); r.add_argument("--out")
    a = ap.parse_args(argv)

    from . import render, validate
    if a.cmd == "check":
        rep = validate.validate_workbook(a.player, a.key)
        if a.formulas:
            rep.extend(validate.scan_formula_errors(a.player))
        print(rep); return 0 if rep.ok else 1
    if a.cmd == "grade":
        print(validate.grade(a.submission, a.key)); return 0
    if a.cmd == "shot":
        out = a.out or str(Path(a.file).with_suffix("")) + f".{a.sheet or 'active'}.png"
        if a.lo:
            render.render_libreoffice(a.file, out, sheet=a.sheet)
        else:
            render.render_sheet(a.file, out, sheet=a.sheet, cell_range=a.range, scale=a.scale)
        print(out); return 0
    if a.cmd == "recalc":
        from .recalc import recalculate
        print(recalculate(a.file, a.out)); return 0
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
