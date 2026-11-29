"""Complexity budgeting: prove a case forces a *different* approach.

To design a challenge where "the normal way" fails (e.g. pairwise brute force
over an embedding corpus), state each candidate approach as a cost model and
check it against Excel's hard limits and a practical recalculation budget.
``assert_forces_approach`` makes that a test: the brute-force approach must
be infeasible, the intended one feasible.

Throughput numbers are deliberately conservative rule-of-thumb figures for a
modern laptop in desktop Excel; tune ``Budget`` for your audience.
"""
from __future__ import annotations

from dataclasses import dataclass, field

EXCEL_LIMITS = dict(
    rows=1_048_576, cols=16_384, cells_per_sheet=1_048_576 * 16_384,
    chars_per_cell=32_767, formula_length=8_192, nested_levels=64, function_args=255,
    sheet_name_length=31, lambda_params=253,
)


@dataclass
class Budget:
    max_formula_cells: int = 2_000_000       # beyond this, workbooks crawl / bloat to 100s of MB
    max_array_elements: int = 50_000_000     # largest single dynamic-array intermediate that stays usable
    ops_per_second: float = 20_000_000       # elementwise array ops/s (MMULT is ~10x faster)
    max_recalc_seconds: float = 30.0         # within a 30-minute case, a recalc should be seconds
    max_manual_actions: int = 200            # cells a human can sensibly fill/type by hand


@dataclass
class Approach:
    name: str
    formula_cells: int = 0                   # helper cells the approach needs
    array_elements: int = 0                  # largest in-memory array it materialises
    ops: float = 0                           # total arithmetic operations per recalc
    manual_actions: int = 0                  # hand edits / copy-pastes / lookups by eye
    matches_definition: bool = True          # False => computes something other than what the case defines
    notes: str = ""

    def problems(self, b: Budget = Budget()) -> list[str]:
        p = []
        if self.formula_cells > EXCEL_LIMITS["cells_per_sheet"]:
            p.append(f"needs {self.formula_cells:,} cells (> sheet capacity)")
        elif self.formula_cells > b.max_formula_cells:
            p.append(f"needs {self.formula_cells:,} formula cells (> {b.max_formula_cells:,})")
        if self.array_elements > b.max_array_elements:
            p.append(f"materialises {self.array_elements:,}-element array (> {b.max_array_elements:,})")
        secs = self.ops / b.ops_per_second
        if secs > b.max_recalc_seconds:
            p.append(f"~{secs:,.0f}s recalc (> {b.max_recalc_seconds:.0f}s)")
        if not self.matches_definition:
            p.append("answers a different question than the case defines" + (f" ({self.notes})" if self.notes else ""))
        if self.manual_actions > b.max_manual_actions:
            p.append(f"{self.manual_actions:,} manual actions (> {b.max_manual_actions})")
        return p

    def feasible(self, b: Budget = Budget()) -> bool:
        return not self.problems(b)


@dataclass
class ComplexityReport:
    approaches: list[Approach] = field(default_factory=list)
    budget: Budget = field(default_factory=Budget)

    def add(self, *a: Approach) -> "ComplexityReport":
        self.approaches.extend(a); return self

    def table(self) -> str:
        lines = [f"{'approach':32} {'cells':>14} {'array':>14} {'ops':>16}  verdict"]
        for a in self.approaches:
            pr = a.problems(self.budget)
            lines.append(f"{a.name:32} {a.formula_cells:>14,} {a.array_elements:>14,} {a.ops:>16,.0f}  "
                         + ("OK" if not pr else "FAIL: " + "; ".join(pr)))
        return "\n".join(lines)


TIME_BOX = Budget(max_formula_cells=EXCEL_LIMITS["cells_per_sheet"], max_array_elements=10 ** 12,
                  max_recalc_seconds=1800, max_manual_actions=1000)   # "impossible within the 30-minute case"


def assert_forces_approach(report: ComplexityReport, must_fail: list[str], must_pass: list[str],
                           fail_budget: Budget = TIME_BOX) -> None:
    """must_fail approaches must be infeasible even under the generous TIME_BOX budget (panel: 'slow' is not
    'impossible'); must_pass approaches must fit the normal budget."""
    by = {a.name: a for a in report.approaches}
    bad = [n for n in must_fail if by[n].feasible(fail_budget)]
    bad += [n for n in must_pass if not by[n].feasible(report.budget)]
    if bad:
        raise AssertionError(f"complexity design not enforced for {bad}\n{report.table()}")


# ---- common cost models -------------------------------------------------------------
def knn_bruteforce_cells(n_docs: int, n_queries: int, dims: int) -> Approach:
    """One cell per (query, doc) similarity, each a SUMPRODUCT over dims."""
    pairs = n_docs * n_queries
    return Approach("brute force: cell per pair", formula_cells=pairs, ops=pairs * dims * 2,
                    notes="the 'traditional' grid of similarities")


def knn_bruteforce_array(n_docs: int, n_queries: int, dims: int) -> Approach:
    """Single MMULT(queries, TRANSPOSE(docs)) - fast multiply but huge intermediate."""
    return Approach("brute force: one MMULT", formula_cells=1, array_elements=n_docs * n_queries,
                    ops=n_docs * n_queries * dims / 10)


def knn_centroid_pruned(n_docs: int, n_queries: int, dims: int, k: int, probe: int = 1) -> Approach:
    """IVF-style: compare to k centroids, then only to docs in the best `probe` clusters."""
    per_cluster = n_docs / k
    ops = n_queries * (k + probe * per_cluster) * dims * 2
    return Approach(f"centroid index (k={k}, probe={probe})", formula_cells=n_queries * 2 + k,
                    array_elements=int(max(n_queries * k, probe * per_cluster * dims)), ops=ops)


def by_hand(actions: int, name: str = "by hand / eyeballing") -> Approach:
    return Approach(name, manual_actions=actions)
