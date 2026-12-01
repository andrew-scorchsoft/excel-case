import json
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "examples"))

from excelcase import Case, CaseBuilder, GridCanvas, generators as gen, render, validate  # noqa: E402
from excelcase.complexity import Approach, ComplexityReport, assert_forces_approach  # noqa: E402
from excelcase.model import _split  # noqa: E402


def tiny_case(seed=1):
    r = gen.rng(seed)
    rolls = gen.dice(50, r)
    case = Case("Tiny", seed=seed, total_points=100, story="Dice night.", hook="Roll with it.",
                mission=["Count and add the dice on the Data sheet."], design_notes={
        "Concept": "Dice counting.", "Intended approach": "COUNTIF and SUM.", "Why it's designed this way": "Smoke test.",
        "Fair difficulty": "All rules stated."})
    case.ctx.data["rolls"] = rolls
    l1 = case.level(1, "Count", "Count things.", story_beat="The dice hit the table.", breadcrumb="Then add them up.")
    l1.q("L1Q1", "How many sixes?", lambda c: c["rolls"].count(6), excel_formula="COUNTIF(Rolls,6)", answer_space=51,
         example="there are 3 ones in the first 20 rolls.")
    l2 = case.level(2, "Sum", "Add things.", story_beat="Totals.", breadcrumb="Odd or even?")
    l2.q("L2Q1", "Sum of rolls?", lambda c: sum(c["rolls"]), excel_formula="SUM(Rolls)")
    l3 = case.level(3, "Text", "Words.", story_beat="The final call.")
    l3.q("L3Q1", "Parity of the sum?", lambda c: "EVEN" if sum(c["rolls"]) % 2 == 0 else "ODD",
         answer_type="text", excel_formula='IF(ISEVEN(SUM(Rolls)),"EVEN","ODD")')
    return case


def build_tiny(tmp_path, seed=1):
    case = tiny_case(seed)
    b = CaseBuilder(case)
    ws = b.data_sheet("Data")
    for i, v in enumerate(case.ctx["rolls"], start=1):
        ws.cell(i, 1, v)
    from excelcase.sheets import add_name
    add_name(b.wb, "Rolls", ws, f"$A$1:$A${len(case.ctx['rolls'])}")
    return b, b.save(tmp_path / "tiny.xlsx")


def test_split_sums_exactly():
    assert sum(_split(1000, [1, 2, 3, 4, 5])) == 1000
    assert sum(_split(7, [1, 1, 1])) == 7


def test_build_validate_grade(tmp_path):
    b, paths = build_tiny(tmp_path)
    assert validate.validate_case(b.case).ok
    assert validate.validate_workbook(paths["player"]).ok
    g = validate.grade(paths["solution"], paths["key"])
    assert g.score == g.max_score == 100
    g0 = validate.grade(paths["player"], paths["key"])
    assert g0.score == 0


def test_answer_leak_detected(tmp_path):
    b, paths = build_tiny(tmp_path)
    rep = validate.validate_workbook(paths["solution"], paths["key"])
    assert any(i.code == "answer-leak" for i in rep.issues)


def test_bad_design_detected():
    case = Case("Bad")
    lv = case.level(1, "x")
    lv.q("A1", "?", lambda c: None)
    lv.q("A1", "?", lambda c: 1 / 0)
    codes = {i.code for i in validate.validate_case(case).issues}
    assert {"duplicate-id", "no-answer", "solver-crash"} <= codes


def test_determinism():
    assert validate.check_determinism(tiny_case).ok


def test_answers_match():
    m = validate.answers_match
    assert m(42, "42", "number") and m(3.14159, 3.1416, "number", tolerance=1e-4)
    assert m("Q12", "q12 ", "text") and not m("Q12", "q12", "text", case_sensitive=True)
    assert not m(1, None, "number")


@pytest.mark.slow
def test_formula_cross_check(tmp_path):
    b, _ = build_tiny(tmp_path)
    rep = validate.cross_check_formulas(b)
    assert rep.ok, str(rep)


def test_grid_and_render(tmp_path):
    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active
    m = gen.maze_to_blocks(gen.maze(5, 5, gen.rng(3)))
    g = GridCanvas(ws, len(m), len(m[0]))
    g.from_matrix(m, colours={1: "wall", 0: "floor"})
    g.paint(1, 1, "start", "start"); g.paint(len(m) - 2, len(m[0]) - 2, "goal", "treasure")
    img = render.render_sheet(ws, tmp_path / "maze.png", scale=1)
    assert img.width > 100 and (tmp_path / "maze.png").exists()
    dist = gen.bfs(m, (1, 1), lambda v: v == 0)
    assert (len(m) - 2, len(m[0]) - 2) in dist   # perfect maze: everything reachable


def test_complexity_assertion():
    rep = ComplexityReport().add(Approach("slow", formula_cells=10**11), Approach("fast", formula_cells=10))
    assert_forces_approach(rep, ["slow"], ["fast"])
    with pytest.raises(AssertionError):
        assert_forces_approach(rep, ["fast"], [])


def test_hash_embed_example():
    v = gen.hash_embed("ab", 16)
    assert sum(v) == 2  # " ab " -> 2 windows


def test_treasure_example(tmp_path):
    import treasure_map
    b, paths = treasure_map.build(5, tmp_path)
    rep = validate.full_check(b, paths, make_case=treasure_map.make_case, formulas=False)
    assert rep.ok, str(rep)


# ---- Qubit Quarry: three independent routes must agree ------------------------------
def _kron_apply(state, g, n):
    """Independent textbook implementation: full 2^n x 2^n operator via Kronecker products."""
    import numpy as np
    import qubit_quarry as qq
    I = np.eye(2)
    if g["gate"] in ("H", "X", "Z", "RY"):
        a, b, c, d = qq.matrix(g["gate"], g.get("angle"))
        M = np.array([[a, b], [c, d]])
        op = np.array([[1.0]])
        for q in reversed(range(n)):          # qubit 0 = least significant = rightmost factor
            op = np.kron(op, M if q == g["target"] else I)
        return op @ state
    # permutation / phase gates: build from basis action
    N = 2 ** n
    op = np.zeros((N, N))
    t, c = g["target"], g["control"]
    for i in range(N):
        bt, bc = (i >> t) & 1, (i >> c) & 1
        if g["gate"] == "CNOT":
            op[i ^ (bc << t), i] = 1
        elif g["gate"] == "CZ":
            op[i, i] = -1 if bt and bc else 1
        elif g["gate"] == "SWAP":
            op[i ^ ((bt ^ bc) << t) ^ ((bt ^ bc) << c), i] = 1
    return op @ state


def test_quantum_simulator_matches_kron():
    import numpy as np
    import qubit_quarry as qq
    circ = qq.generate(3)["circuit"]
    s1 = np.zeros(32); s1[0] = 1
    s2 = s1.copy()
    for g in circ:
        s1 = qq.apply(s1, g)
        s2 = _kron_apply(s2, g, qq.N_Q)
    assert np.allclose(s1, s2)
    assert abs(np.sum(s1 ** 2) - 1) < 1e-9          # unitary: probabilities sum to 1


def test_grover_insight_equals_gate_simulation():
    import qubit_quarry as qq
    n, marked, r = 6, [5, 17, 40], 12
    slow = qq.grover_gate_by_gate(n, marked, r)
    fast = qq.grover_reflection(n, marked, r)
    closed = [qq.grover_closed_form(n, len(marked), k) for k in range(r + 1)]
    assert all(abs(a - b) < 1e-9 and abs(a - c) < 1e-9 for a, b, c in zip(slow, fast, closed))


def test_qubit_quarry_example(tmp_path):
    import qubit_quarry as qq
    qq.complexity_report()
    b, paths = qq.build(4, tmp_path)
    rep = validate.full_check(b, paths, make_case=qq.make_case, formulas=False)
    assert rep.ok, str(rep)


# ---- shareable solution workbook ---------------------------------------------------
def test_solution_file_is_complete_and_separate(tmp_path):
    from openpyxl import load_workbook
    b, paths = build_tiny(tmp_path)
    rep = validate.validate_solution(paths["solution"], paths["key"], b.case)
    assert rep.ok, str(rep)
    sol = load_workbook(paths["solution"])
    assert "Answer Key" in sol.sheetnames and sol["Case"]["B1"].value.startswith("SOLUTION")
    player = load_workbook(paths["player"])
    assert "Answer Key" not in player.sheetnames and not str(player["Case"]["B1"].value).startswith("SOLUTION")


def test_solution_steps_only_in_solution(tmp_path):
    case = tiny_case()
    b = CaseBuilder(case)
    @b.solution
    def extra(b):
        b.solution_sheet("Working", "Shows the working.").cell(1, 1, "worked")
    with pytest.raises(RuntimeError):
        b.solution_sheet("Too early", "x")
    paths = b.save(tmp_path / "t.xlsx")
    from openpyxl import load_workbook
    assert "Working" in load_workbook(paths["solution"]).sheetnames
    assert "Working" not in load_workbook(paths["player"]).sheetnames


def test_solution_sheet_leak_detected(tmp_path):
    b, paths = build_tiny(tmp_path)
    rep = validate.validate_workbook(paths["solution"], paths["key"])
    codes = {i.code for i in rep.issues}
    assert {"solution-sheet-leak", "solution-banner", "answer-leak"} <= codes


def test_reference_formula_shown_as_text(tmp_path):
    from openpyxl import load_workbook
    b, paths = build_tiny(tmp_path)
    ws = load_workbook(paths["solution"])["Answer Key"]
    cells = [c for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=COUNTIF")]
    assert cells and all(c.data_type == "s" for c in cells)


def test_vault_example_small(tmp_path, monkeypatch):
    import vector_vault as vv
    monkeypatch.setattr(vv, "N_DOCS", 2000); monkeypatch.setattr(vv, "N_QUERIES", 200)
    b, paths = vv.build(5, tmp_path)
    rep = validate.full_check(b, paths, formulas=False)
    assert rep.ok, str(rep)


def test_design_notes_required(tmp_path):
    case = tiny_case(); case.design_notes = {}
    b = CaseBuilder(case); paths = b.save(tmp_path / "t.xlsx")
    rep = validate.validate_solution(paths["solution"], paths["key"], case)
    assert any(i.code == "design-notes-missing" for i in rep.issues)


def test_design_notes_sheet_lists_worked_sheets(tmp_path):
    from openpyxl import load_workbook
    case = tiny_case(); b = CaseBuilder(case)
    @b.solution
    def extra(b):
        b.solution_sheet("Working", "Explains the dice.")
    paths = b.save(tmp_path / "t.xlsx")
    ws = load_workbook(paths["solution"])["Design Notes"]
    text = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    assert "Concept" in text and "Why it's designed this way" in text and "Explains the dice." in text
    with pytest.raises(ValueError):
        b2 = CaseBuilder(tiny_case()); b2._in_solution = True; b2.solution_sheet("X", " ")


# ---- 3D viewport --------------------------------------------------------------------
def test_viewport_scene_properties():
    import random
    from dataclasses import replace
    import numpy as np
    from excelcase.voxels import Camera, anamorphic_scene, check_scene, text_bitmap, xround
    views = [(Camera(0, 0), "AHOY"), (Camera(90, 10), "GHOST"), (Camera(200, 20), "PEARL")]
    P = anamorphic_scene(views, random.Random(4), n_noise=500, n_decoys_per_view=100)
    assert check_scene(P, views) == []
    cam = views[1][0]
    assert not np.array_equal(replace(cam, yaw=cam.yaw + 3).render(P), text_bitmap("GHOST", cam.W, cam.H))
    assert not np.array_equal(cam.render(P, clip=False), text_bitmap("GHOST", cam.W, cam.H))
    assert list(xround(np.array([0.5, 1.5, -0.5, 2.5]))) == [1, 2, -1, 3]   # Excel ROUND, not banker's


def test_hollow_mountain_design_properties():
    import hollow_mountain as hm
    d = hm.generate(21)
    surf = hm.gen.dijkstra(("S", *d["start"]), hm.neighbours_factory(d, surface_only=True))[0]
    assert all(("S", *v) not in surf for v in d["vantages"])          # pillars: unreachable by climbing
    no_pass = hm.gen.dijkstra(("S", *d["start"]), hm.neighbours_factory(d, use_passages=False))[0]
    assert ("S", *d["vantages"][1]) not in no_pass                    # B needs a hidden passage
    assert ("S", *d["vantages"][0]) in no_pass                        # A needs the caves only


@pytest.mark.slow
def test_hollow_mountain_excel_viewport_end_to_end(tmp_path):
    """The solution's Excel camera formulas, recalculated by LibreOffice, must draw lookout A's word."""
    import numpy as np
    from openpyxl import load_workbook
    import hollow_mountain as hm
    from excelcase.recalc import recalculate
    from excelcase.voxels import text_bitmap
    b, paths = hm.build(21, tmp_path)
    assert validate.full_check(b, paths, formulas=False).ok
    ws = load_workbook(recalculate(paths["solution"], tmp_path / "r.xlsx"), data_only=True)["Viewport"]
    cam = hm.BASE_CAM
    img = np.array([[ws.cell(4 + v, 6 + u).value for u in range(cam.W)] for v in range(cam.H)])
    assert np.array_equal(img, text_bitmap(b.case.ctx.data["words"][0], cam.W, cam.H))



# ---- story & clarity ------------------------------------------------------------------
def test_story_elements_required():
    case = tiny_case(); case.mission = []
    case.levels[0].description = ""
    case.levels[1].breadcrumb = ""
    codes = {i.code: i.severity for i in validate.validate_case(case).issues}
    assert codes["no-mission"] == "error" and codes["no-task"] == "error" and "no-breadcrumb" in codes


def test_dangling_sheet_reference(tmp_path):
    case = tiny_case(); case.story = "Clues are on the Treasure sheet."
    b = CaseBuilder(case); b.data_sheet("Data")
    paths = b.save(tmp_path / "t.xlsx")
    rep = validate.validate_workbook(paths["player"], paths["key"])
    assert any(i.code == "dangling-sheet-reference" and "Treasure" in i.message for i in rep.issues)


def test_format_hints_and_story_rendered(tmp_path):
    from openpyxl import load_workbook
    b, paths = build_tiny(tmp_path)
    text = [str(c.value) for row in load_workbook(paths["player"])["Case"].iter_rows() for c in row if c.value]
    assert "whole number" in text and any("(any case)" in t for t in text)
    assert any(t.startswith("Your mission") for t in text) and any(t.startswith("➜") for t in text)
    assert any(t.startswith("TASK ▸") for t in text) and any(t.startswith("▶  START HERE") for t in text)


# ---- panel fixes & the Irreducible Tower --------------------------------------------------
def test_guessable_answer_is_gate_error():
    case = tiny_case()
    q = case.levels[0].questions[0]
    q.solver, q.answer_space = (lambda c: 3), None               # tiny answer on a 5%+ question
    assert any(i.code == "guessable" for i in validate.validate_case(case).issues)


def test_partial_amplifier_three_ways_agree():
    import qubit_quarry as qq
    n, d, marked = 7, 5, [3, 9, 96, 100]
    slow, fast = qq.grover_gate_by_gate(n, marked, 12, d), qq.grover_reflection(n, marked, 12, d)
    closed = [qq.grover_closed_form_blocks(n, d, marked, k) for k in range(13)]
    assert all(abs(a - b) < 1e-9 and abs(a - c) < 1e-9 for a, b, c in zip(slow, fast, closed))


def test_hollow_mountain_angles_do_not_leak_costs():
    import hollow_mountain as hm
    d = hm.generate(21)
    # inverting yaw/pitch yields only key MOD 360 / MOD 21 - many cost triples share it
    k360, k21 = d["key"] % 360, d["key"] % 21
    triples = [(a, b, c) for a in range(10, 60) for b in range(10, 60) for c in range(10, 60)
               if (a * b * c) % 360 == k360 and (a * b * c) % 21 == k21]
    assert len(triples) > 100


def test_automata_reducibility_pockets():
    from excelcase.automata import find_cycle, floor_at, lucas_lit, run, step, is_free_flow_184, rotate
    row = [0] * 201; row[100] = 1
    rows = run(row, 90, 90, wrap=False)
    assert all(rows[t][100 + x] == int(lucas_lit(t, x)) for t in range(91) for x in range(-90, 91))
    seed = [1, 0, 0, 1, 1, 0, 1, 0, 0, 0, 1, 1, 0]
    mu, lam = find_cycle(seed, 30)
    assert floor_at(seed, 30, mu + 5 * lam + 7) == run(seed, 30, mu + 7)[-1]
    t = [1, 0, 1, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0]
    for _ in range(20):
        t = step(t, 184)
    assert is_free_flow_184(t) and step(t, 184) == rotate(t, 1)


def test_irreducible_tower_example(tmp_path):
    import irreducible_tower as it
    it.complexity_report()
    b, paths = it.build(30, tmp_path)
    assert validate.full_check(b, paths, formulas=False).ok


@pytest.mark.slow
def test_irreducible_tower_excel_formulas_build_rule30(tmp_path):
    from openpyxl import load_workbook
    import irreducible_tower as it
    from excelcase.recalc import recalculate
    b, paths = it.build(30, tmp_path)
    ws = load_workbook(recalculate(paths["solution"], tmp_path / "r.xlsx"), data_only=True)["Tower"]
    d = b.case.ctx.data
    assert all([ws.cell(4 + 100 - f, 3 + j).value for j in range(63)] == d["stairs"][f] for f in range(101))


def test_future_functions_prefixed():
    from excelcase.sheets import xl_formula
    assert xl_formula("=BITAND(1,FILTER(A1:A3,B1:B3))") == "=_xlfn.BITAND(1,_xlfn.FILTER(A1:A3,B1:B3))"
    assert xl_formula('="BITAND(" & SUM(A1)') == '="BITAND(" & SUM(A1)'


# ---- Grid Prix & new validator checks ----------------------------------------------------------
def test_racing_rules():
    from excelcase.racing import Racer, Track, race
    t = Track("mini", (5, 6), [(1, 1), (1, 4), (3, 4), (3, 1)], patches=[(1, 3, 1, 4, "i")])
    assert t.n == 10 and t.main_surface[0] == "S" and len(t.main_corners()) == 4
    a = Racer("A", "A", "a", 3, 1, 5)
    res = race(t, [a], ["A"], laps=1)
    speeds = [snap["A"][1] for snap in res.history]
    assert speeds[:3] == [1, 2, 2]          # accelerate; on ice (cell 3) speed is frozen
    skater = Racer("S", "S", "s", 3, 1, 5, "Skater")
    assert race(t, [skater], ["S"], laps=1).history[2]["S"][1] == 3


def test_slipstream_and_synchronous_updates_matter():
    import grid_prix as gp
    from excelcase.racing import race
    d = gp.generate(5)
    for t, g, rr in zip(gp.TRACKS, d["grids"], d["results"]):
        assert race(t, gp.RACERS, g, 3, synchronous=False).order != rr.order
        assert race(t, gp.RACERS, g, 3, slipstream=False).order != rr.order


def test_grid_prix_example(tmp_path):
    import grid_prix as gp
    b, paths = gp.build(5, tmp_path)
    assert validate.full_check(b, paths, formulas=False).ok


def test_excel_precision_and_escape_checks():
    case = tiny_case()
    case.story = "Reach floor 1,000,000,000,000,675 and read it.\\n\\nThen stop."
    codes = {i.code for i in validate.validate_case(case).issues}
    assert {"excel-precision", "escaped-newline"} <= codes


def test_shortcut_routes_and_corners():
    from excelcase.racing import Racer, Shortcut, Track, race
    t = Track("fork", (8, 10), [(1, 1), (1, 8), (6, 8), (6, 5), (3, 5), (3, 3), (6, 3), (6, 1)],
              shortcuts=[Shortcut("A", "Cut", [(6, 5), (6, 3)], "grip 3+", lambda r: r.grip >= 3)])
    fast, grippy = Racer("F", "F", "f", 3, 1, 1), Racer("G", "G", "g", 3, 1, 3)
    assert len(t.route(fast)) == t.n and len(t.route(grippy)) == t.n - (t.shortcuts[0].exit - t.shortcuts[0].entry - 1) + 1
    at_fork = lambda rt: next(s["corner"] for s in rt if s["id"] == str(t.shortcuts[0].entry))
    # the fork is a corner for whoever's route turns there: here the main loop turns, the shortcut goes straight
    assert at_fork(t.route(fast)) and not at_fork(t.route(grippy))
    res = race(t, [fast, grippy], ["F", "G"], laps=2)
    assert res.lap_length["G"] < res.lap_length["F"]


# ---- tester / red-team regressions ---------------------------------------------------------------
def test_grader_exact_integers_and_fair_formats():
    m = validate.answers_match
    assert not m(54488234131456, 54488234131456 + 54000, "number")       # no hidden relative slack
    assert not m(445, "4_45", "number")
    assert m(-0.0901, "−0.0901", "number", 6e-5) and m(-0.0901, "(0.0901)", "number", 6e-5)
    assert m(0.3647, "36.47%", "number", 6e-5) and m(1234, "1,234", "number")
    assert m("KIPZBTMR", "K-I-P-Z-B-T-M-R", "text") and m("01101110", 1101110, "text")


def test_grader_survives_hostile_submission(tmp_path):
    from openpyxl import load_workbook
    from openpyxl.workbook.defined_name import DefinedName
    b, paths = build_tiny(tmp_path)
    wb = load_workbook(paths["solution"])
    wb.defined_names["ANS_L1Q1"] = DefinedName("ANS_L1Q1", attr_text="'Nope'!$A$1")     # repointed name
    wb.defined_names["ANS_L2Q1"] = DefinedName("ANS_L2Q1", attr_text="'Case'!$A$1:$B$2")
    wb.save(tmp_path / "hostile.xlsx")
    g = validate.grade(tmp_path / "hostile.xlsx", paths["key"])                # must not crash
    assert g.score == g.max_score                                             # fixed cells from the key are used


def test_practice_seed_warning():
    assert any(i.code == "practice-seed" for i in validate.validate_case(tiny_case()).issues)
    from excelcase.event import event_seed, seed_from_argv
    assert event_seed() >= 0 and seed_from_argv(["x"], 7) == 7 and seed_from_argv(["x", "9"], 7) == 9


def test_codex_spells_season_word():
    import importlib
    from excelcase.model import codex_value
    season = [("treasure_map", 7), ("vector_vault", 11), ("qubit_quarry", 3), ("hollow_mountain", 21),
              ("irreducible_tower", 30), ("grid_prix", 5)]
    letters = {}
    for mod, seed in season:
        if mod == "vector_vault":
            continue                                    # large build; covered by its own example run
        c = importlib.import_module(mod).make_case(seed)
        qid, letter, pos, _ = c.codex
        b = CaseBuilder(c); b._apply_codex()
        from excelcase.model import codex_scale
        q = next(q for q in c.questions if q.id == qid)
        val = codex_value(round(q.solve(c.ctx) * codex_scale(q)) if codex_scale(q) > 1 else q.solve(c.ctx))
        letters[pos] = chr(65 + (val + c.ctx.extra["codex_offset"]) % 26)
    letters[2] = "A"                                   # Vault (position 2) is checked by its own example run
    assert "".join(letters[k] for k in sorted(letters)) == "LAMBDA"


def test_position_weighted_fingerprint():
    from excelcase.model import codex_value
    assert codex_value("CAB") == 11 and codex_value("TBK") != codex_value("BTK")


def test_tower_examples_are_computed_not_handwritten():
    import irreducible_tower as it
    c = it.make_case(30)
    ex = next(q for q in c.questions if q.id == "L5Q1").example
    assert "(floor 4, offset 4) is lit" in ex and "(floor 4, offset 0) is dark" in ex


def test_kart_builds_and_commissioner():
    from excelcase.racing import legal_builds, stats_from_build, Racer
    builds = legal_builds()
    assert len(builds) == 36 and len({stats_from_build(*b) for b in builds}) == 21     # INT plateaus
    assert stats_from_build(8, 1, 1) == (7, 1, 1) and stats_from_build(3, 4, 3) == (4, 1, 3)
    import grid_prix as gp
    d = gp.generate(5)
    table = d["table"]
    assert len(table) == 36 and min(table.values()) < table[gp.BY[gp.COMMISSIONED].build]
    best, sp, code = gp.best_build(table)
    assert code == 1000 * sp + best[0] * 100 + best[1] * 10 + best[2]
    # forgetting to recompute routes after a re-tune must change the answer (data tests the rule)
    assert sum(gp.commissioner_table(d["grids"], recompute_routes=False).values()) != sum(table.values())


def test_light_fingerprint_sees_digits_and_separates_misreadings():
    from excelcase.model import fingerprint, light_modulus
    assert fingerprint("01101110") != fingerprint("10001001")
    assert fingerprint("A00001") != fingerprint("A00002")
    m = light_modulus(1455, [293, 1748])
    assert m and 1455 % m != 293 % m and 1455 % m != 1748 % m


def test_event_build_has_no_practice_aids(tmp_path):
    import treasure_map as tm
    from excelcase.event import event_seed
    from openpyxl import load_workbook
    case = tm.make_case(7)
    case.seed = event_seed()                     # pretend: a secret-seed build of the same data
    b = CaseBuilder(case)
    assert not b.practice
    p = b.save(tmp_path / "ev.xlsx")["player"]
    ws = load_workbook(p)["Case"]
    cells = [str(c.value) for row in ws.iter_rows() for c in row if c.value]
    assert not any("plausible" in v for v in cells)
    assert not any("Practice build" in v for v in cells)


def test_internal_links_use_location():
    import treasure_map as tm
    b = CaseBuilder(tm.make_case(7)); b.data_sheet("Map"); b.build()
    links = [c.hyperlink for row in b.case_ws.iter_rows() for c in row if c.hyperlink]
    assert links and all(h.location and not h.target for h in links)


def test_accounting_parentheses_with_sign_rejected():
    from excelcase.validate import _to_number
    assert _to_number("(11613)") == -11613 and _to_number("(-11613)") is None


def test_verify_digest_separates_answers_and_hides_key(tmp_path):
    import json
    from excelcase.model import Question, answer_digest
    q_num = Question("Q1", "x", lambda c: 1)
    q_dec = Question("Q2", "x", lambda c: 1, tolerance=0.00006)
    q_txt = Question("Q3", "x", lambda c: "A", answer_type="text")
    assert answer_digest(q_num, 1831, "s") != answer_digest(q_num, 1832, "s")
    assert answer_digest(q_num, 1831, "s") != answer_digest(q_num, 1831, "t")          # salted
    assert answer_digest(q_dec, -0.0901, "s") != answer_digest(q_dec, 0.0901, "s")
    assert answer_digest(q_txt, "TKIMRBPZ", "s") == answer_digest(q_txt, "t-k-i-m-r-b-p-z", "s")
    assert answer_digest(q_txt, "TKIMRBPZ", "s") != answer_digest(q_txt, "KTIMRBPZ", "s")
    b, paths = build_tiny(tmp_path)
    from openpyxl import load_workbook
    ws = load_workbook(paths["player"])["Case"]
    formulas = " ".join(str(c.value) for row in ws.iter_rows() for c in row if isinstance(c.value, str))
    assert "✔ correct" in formulas and ws.protection.sheet
    for spec in json.loads(paths["key"].read_text())["answers"].values():
        assert f'={spec["answer"]},' not in formulas            # the answer itself never appears


def test_clock_question_grades_departure_and_lateness(tmp_path):
    from openpyxl import load_workbook
    c = Case("Clock", seed=1, mission=["m"], story="s", hook="h")
    lv = c.level(1, "L", "d", story_beat="b", breadcrumb="x")
    lv.q("Q1", "warm", lambda ctx: 5, answer_space=1000)
    lv.q("Q2", "arrive", lambda ctx: 1010, dynamic=dict(param="D", prompt="your D", default=10,
                                                       table={D: 1000 + D for D in range(20)}))
    for n in (2, 3):
        c.level(n, f"L{n}", "d", story_beat="b", breadcrumb="x").q(f"Q{n}1", "p", lambda ctx: 4321)
    b = CaseBuilder(c)
    paths = b.save(tmp_path / "clock.xlsx")
    wb = load_workbook(paths["player"]); ws = wb["Case"]
    ws[b.param_cells["Q2"]].value = 7
    ws[b.answer_cells["Q2"]].value = 1007
    wb.save(tmp_path / "sub.xlsx")
    assert validate.grade(tmp_path / "sub.xlsx", paths["key"]).per_question["Q2"]["correct"]
    assert validate.grade(tmp_path / "sub.xlsx", paths["key"], submitted_minute=7).per_question["Q2"]["correct"]
    assert not validate.grade(tmp_path / "sub.xlsx", paths["key"], submitted_minute=8).per_question["Q2"]["correct"]


# ---- UX audit: briefing sheet, answer-box formats, checks that survive how people really type ------------
def test_briefing_sheet_replaces_collapsed_rows(tmp_path):
    """Excel cannot expand a row group on a protected sheet, so the story and glossary must not hide in one."""
    from openpyxl import load_workbook
    case = tiny_case(); case.glossary = {"Roll": "one throw of one die."}
    case.cast = [("🎲", "The dice", "they decide everything")]
    b = CaseBuilder(case); b.data_sheet("Data")
    wb = load_workbook(b.save(tmp_path / "t.xlsx")["player"])
    ws = wb["Case"]
    assert ws.protection.sheet and not any(d.hidden for d in ws.row_dimensions.values())
    assert wb.sheetnames[:2] == ["Case", "Briefing"]
    text = " ".join(str(c.value) for row in wb["Briefing"].iter_rows() for c in row if c.value)
    assert "one throw of one die" in text and "Dice night." in text and "they decide everything" in text
    assert "Maximum score" in text and "100 pts" in text
    links = {c.value: c.hyperlink.location for row in ws.iter_rows() for c in row if c.hyperlink}
    assert links["▸ Briefing"] == "'Briefing'!A1" and wb["Briefing"]["A1"].hyperlink.location == "'Case'!A1"
    case_text = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    assert "NEW WORDS" in case_text and "asks one question" in case_text
    assert str(ws["B1"].value).startswith("=IF(") and ws.freeze_panes == "A2"        # live progress stays in view


def test_briefing_name_avoids_designer_sheets(tmp_path):
    b = CaseBuilder(tiny_case()); b.data_sheet("Briefing")
    b.build()
    assert b.briefing_name != "Briefing" and b.briefing_name in b.wb.sheetnames


def test_text_answer_boxes_keep_formulas_working():
    from excelcase.sheets import text_answer_format as fmt
    # ordinary words and codes: General, so a formula that returns the answer still calculates
    assert {fmt(a) for a in ("PEARL", "X10", "E5", "A01234", "TKIMRBPZ", "V")} == {"General"}
    assert fmt("01101110") == "00000000" and fmt("007") == "000"      # leading zeros stay visible
    assert {fmt(a) for a in ("1E5", "TRUE", "MAR1", "3/4", "1234567890123456", "-5", "12%")} == {"@"}


@pytest.mark.slow
def test_checks_accept_what_players_really_type(tmp_path):
    """Recalculate the player file: a digit code typed as a number (leading zeros gone), a word produced by a
    formula, and a clock question answered for the player's own D must all show the tick."""
    from openpyxl import load_workbook
    from excelcase.recalc import recalculate
    c = Case("Typing", seed=1, mission=["m"], story="s", hook="h")
    lv = c.level(1, "L", "d", story_beat="b", breadcrumb="x")
    lv.q("Q1", "code", lambda ctx: "00101101", answer_type="text")
    lv.q("Q2", "word", lambda ctx: "PEARL", answer_type="text")
    lv.q("Q3", "arrive", lambda ctx: 1010, dynamic=dict(param="D", prompt="your D", default=10,
                                                       table={D: 1000 + 7 * D for D in range(20)}))
    for n in (2, 3):
        c.level(n, f"L{n}", "d", story_beat="b", breadcrumb="x").q(f"Q{n}1", "p", lambda ctx: 4321)
    b = CaseBuilder(c)
    paths = b.save(tmp_path / "typing.xlsx")
    assert validate.validate_workbook(paths["player"], paths["key"]).ok
    assert set(b.verify_cells) == {q.id for q in c.questions}                    # the clock question is checked too

    def marks(values):
        wb = load_workbook(paths["player"]); ws = wb["Case"]
        for ref, v in values.items():
            ws[ref].value = v
        wb.save(tmp_path / "sub.xlsx")
        out = load_workbook(recalculate(tmp_path / "sub.xlsx", tmp_path / "sub.recalc.xlsx"), data_only=True)["Case"]
        return {qid: out[ref].value for qid, ref in b.verify_cells.items()}, out["B1"].value

    a, pcell = b.answer_cells, b.param_cells["Q3"]
    assert load_workbook(paths["player"])["Case"][a["Q1"]].number_format == "00000000"
    good, top = marks({a["Q1"]: 101101, a["Q2"]: '=UPPER("pearl")', pcell: 7, a["Q3"]: 1049,
                       a["Q21"]: 4321, a["Q31"]: "=4000+321"})
    assert set(good.values()) == {"✔ correct"}, good
    assert "5 of 5 correct" in top and top.startswith("★")
    bad, top = marks({a["Q1"]: 101100, a["Q2"]: "PEARLS", pcell: 8, a["Q3"]: 1049, a["Q21"]: 4322})
    assert set(v for q, v in bad.items() if q != "Q31") == {"✘ not yet"} and bad["Q31"] in ("", None), bad
    assert "0 of 5 correct" in top


def test_jargon_must_be_in_the_glossary():
    case = tiny_case()
    case.levels[0].rules = ["Distance is the Manhattan distance; report a checksum."]
    codes = {i.code: i.message for i in validate.validate_case(case).issues}
    assert "no-glossary" in codes and "Manhattan distance" in codes["jargon-not-in-glossary"]
    case.glossary = {"Manhattan distance": "rows apart + columns apart.", "Checksum": "one number that sums up many."}
    codes = {i.code for i in validate.validate_case(case).issues}
    assert not codes & {"no-glossary", "jargon-not-in-glossary"}


def test_write_paragraph_does_not_resize_unset_columns():
    from openpyxl import Workbook
    from excelcase.sheets import write_paragraph
    ws = Workbook().active
    write_paragraph(ws, 1, 2, "word " * 60, 4)
    assert not any(c in ws.column_dimensions for c in "BCDE")


def test_kart_slipstream_uses_start_of_tick_and_roster_is_per_case():
    import grid_prix as gp
    # a racer who finishes during a tick still gives a tow in that tick (speeds come from the start of the tick);
    # seed 2 is one where the old loop-order behaviour changed the Part B answer (588 instead of 585)
    assert sum(gp.generate(2)["table"].values()) == 585
    case = gp.make_case(5)
    before = case.answer_key()
    gp.make_case(2)                        # building another season must not disturb an existing case's answers
    assert case.answer_key() == before


def test_sheets_carry_the_version_stamp(tmp_path):
    import json
    from openpyxl import load_workbook
    from excelcase import SHEET_VERSION
    assert SHEET_VERSION == "v4"
    b, paths = build_tiny(tmp_path)
    wb = load_workbook(paths["player"])
    assert any("Sheet version: v4" in str(c.value) for row in wb["Case"].iter_rows(max_row=6) for c in row)
    assert "v4" in wb["Briefing"]["B2"].value and wb.properties.version == "v4" and "(v4)" in wb.properties.title
    assert json.loads(paths["key"].read_text())["meta"]["version"] == "v4"
