"""Example 2 - a complexity-forcing case: "The Vector Vault".

Part A makes players *program an embedding* (hashed character trigrams) with
string formulas. Part B is a nearest-neighbour search over 20,000 vectors for
2,000 queries. The search engine is *defined* as an IVF index (probe the single
nearest centroid, then search only that cluster), so:

* the brute-force grid (one cell per query x artifact) is 40M formula cells -
  impossible - and even exact search returns *different* answers than the
  engine for some queries, so brute force is both too slow and wrong;
* the intended approach (centroid lookup, then FILTER the cluster and MMULT/
  SUMPRODUCT, typically wrapped in LAMBDA/BYROW) is ~500x cheaper.

The ComplexityReport at the bottom turns that design claim into an assertion.

    python examples/vector_vault.py [seed]
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import dataclasses

import numpy as np

from excelcase import Case, CaseBuilder, ComplexityReport, assert_forces_approach, generators as gen, sheets
from excelcase.complexity import by_hand, knn_bruteforce_array, knn_bruteforce_cells, knn_centroid_pruned

N_DOCS, N_QUERIES, DIMS, K = 20_000, 2_000, 16, 100
LIB_DOCS, EMB_DIMS = 400, 16


def generate(seed: int, n_docs=N_DOCS, n_queries=N_QUERIES) -> dict:
    r = gen.rng(seed)
    vecs, ids, cents = gen.clustered_vectors(n_docs + n_queries, DIMS, K, r, spread=0.9)
    docs, queries = vecs[:n_docs], vecs[n_docs:]
    C = np.array(cents)
    # the index assigns each artifact to its nearest centroid (as the 'engine' did)
    D = np.array(docs)
    assign = (D @ C.T).argmax(1).tolist()
    titles = gen.sentences(LIB_DOCS, r, (3, 6))
    return dict(docs=docs, queries=queries, centroids=cents, assign=assign, titles=titles,
                doc_ids=[f"A{i:05d}" for i in range(n_docs)],
                query_ids=[f"Q{i:04d}" for i in range(n_queries)],
                cent_ids=[f"C{i:03d}" for i in range(K)],
                lib_ids=[f"T{i:03d}" for i in range(LIB_DOCS)])


def ivf_search(d: dict) -> list[int]:
    D, Q, C = np.array(d["docs"]), np.array(d["queries"]), np.array(d["centroids"])
    A = np.array(d["assign"])
    best_c = (Q @ C.T).argmax(1)
    out = []
    for qi, c in enumerate(best_c):
        members = np.flatnonzero(A == c)
        sims = D[members] @ Q[qi]
        out.append(int(members[sims.argmax()]))   # ties: first (lowest id) - argmax does that
    return out


def exact_search(d: dict) -> list[int]:
    return (np.array(d["queries"]) @ np.array(d["docs"]).T).argmax(1).tolist()


def make_case(seed: int = 11, **kw) -> Case:
    d = generate(seed, **kw)
    t0, t1, t2 = d["titles"][0], d["titles"][1], d["titles"][2]
    emb = lambda s: gen.hash_embed(s, EMB_DIMS)
    case = Case(title="The Vector Vault", tagline="Search 20,000 artifacts before the vault seals.",
                seed=seed, author="excelcase demo",
                story=("Part A – The Library: the archivists index each title with a home-made "
                       "embedding (rules in Level 1). Part B – The Vault: 20,000 artifacts are stored as "
                       f"{DIMS}-dimensional vectors. The vault's search engine is an index: it first finds the "
                       "nearest centroid to a query, then searches only the artifacts filed under that centroid.\n\n"
                       "Similarity is always the dot product (SUMPRODUCT) of two vectors. Ties go to the lowest ID."),
                rules=["Embedding: lower-case the title and add one space at each end. Slide a 3-character "
                       "window along it. For each window, bucket = (CODE(c1)*1 + CODE(c2)*2 + CODE(c3)*3) MOD 16. "
                       "The embedding is the count of windows per bucket, buckets 0..15.",
                       "Library cosine similarity = dot(a,b) / (|a| |b|).",
                       "Vault search = nearest centroid by dot product, then nearest artifact *in that "
                       "centroid's cluster* (column Cluster on the Vault sheet). This can differ from "
                       "the true nearest artifact – the engine's answer is the one that counts."])
    case.ctx.data.update(d)

    l1 = case.level(1, "Hash it", "Build the embedding one window at a time.")
    l1.q("L1Q1", f"What bucket does the window 'emb' fall into?",
         lambda c: (ord("e") + 2 * ord("m") + 3 * ord("b")) % EMB_DIMS,
         example=f"' am' → (32 + 2*97 + 3*109) MOD 16 = {(32 + 2*97 + 3*109) % 16}.")
    l1.q("L1Q2", f"How many windows does title T001 produce?", lambda c: len(t1) + 2 - 2,
         example=f"T000 '{t0}' produces {len(t0)} windows.")

    l2 = case.level(2, "Embed it", "Compute full embeddings for titles on the Library sheet.")
    l2.q("L2Q1", "For title T001, what is the count in bucket 5?", lambda c: emb(t1)[5],
         example=f"T000's embedding is {emb(t0)}.")
    l2.q("L2Q2", "Which bucket (0..15) has the highest count summed over ALL library titles? (ties: lowest)",
         lambda c: int(np.argmax(np.sum([emb(s) for s in c['titles']], axis=0))))

    l3 = case.level(3, "Compare it", "Cosine similarity between embeddings.")
    l3.q("L3Q1", "Cosine similarity of T001 and T002, rounded to 4 decimals?",
         lambda c: round(gen.cosine(emb(t1), emb(t2)), 4), tolerance=0.00005,
         example=f"T000 vs T001 = {gen.cosine(emb(t0), emb(t1)):.4f}.")
    l3.q("L3Q2", "Which library title is most similar to T000 (excluding itself)?",
         lambda c: c["lib_ids"][max(range(1, LIB_DOCS), key=lambda i: (gen.cosine(emb(t0), emb(c['titles'][i])), -i))],
         answer_type="text")

    q = np.array(d["queries"]); C = np.array(d["centroids"]); D = np.array(d["docs"])
    l4 = case.level(4, "Into the vault", "Use the Centroids and Vault sheets.")
    l4.q("L4Q1", "Which centroid is nearest to query Q0001?",
         lambda c: c["cent_ids"][int((q[1] @ C.T).argmax())], answer_type="text",
         example=f"Q0000's nearest centroid is {d['cent_ids'][int((q[0] @ C.T).argmax())]}.")
    l4.q("L4Q2", "How many artifacts are filed under that centroid?",
         lambda c: int(sum(a == int((q[1] @ C.T).argmax()) for a in c["assign"])))

    l5 = case.level(5, "Engine room", "Run the search engine.")
    ivf = ivf_search(d)
    case.ctx.extra["ivf"] = ivf
    l5.q("L5Q1", "What artifact does the engine return for Q0001?", lambda c: c["doc_ids"][ivf[1]],
         answer_type="text", example=f"for Q0000 the engine returns {d['doc_ids'][ivf[0]]}.")

    l6 = case.level(6, "Full sweep", "Run every query.")
    l6.q("L6Q1", "Sum the numeric part of the returned artifact ID over all 2,000 queries (A00042 → 42).",
         lambda c: int(sum(ivf)))
    l6.q("L6Q2", "For how many queries does the engine's answer differ from the true nearest artifact?",
         lambda c: int(sum(a != b for a, b in zip(ivf, exact_search(c.data)))))

    b = case.level(99, "Hot spot", "Load balancing.", bonus=True, points=50)
    b.q("B1", "Which centroid is chosen as nearest by the most queries? (ties: lowest)",
        lambda c: c["cent_ids"][int(np.bincount((q @ C.T).argmax(1), minlength=K).argmax())], answer_type="text")
    return case


def complexity_report() -> ComplexityReport:
    rep = ComplexityReport().add(
        knn_bruteforce_cells(N_DOCS, N_QUERIES, DIMS),
        # one giant MMULT fits the budget, but it finds the *exact* nearest artifact while
        # the case defines the engine's indexed answer, so it scores wrong on some queries
        dataclasses.replace(knn_bruteforce_array(N_DOCS, N_QUERIES, DIMS), matches_definition=False,
                            notes="exact != indexed search"),
        knn_centroid_pruned(N_DOCS, N_QUERIES, DIMS, K, probe=1),
        by_hand(N_QUERIES, "by hand per query"),
    )
    assert_forces_approach(rep, must_fail=["brute force: cell per pair", "brute force: one MMULT",
                                           "by hand per query"],
                           must_pass=[f"centroid index (k={K}, probe=1)"])
    return rep


def build(seed: int = 11, outdir: str | Path = "out/vector_vault"):
    case = make_case(seed)
    d = case.ctx.data
    b = CaseBuilder(case)
    dimh = [f"d{i}" for i in range(DIMS)]
    fmt = {h: "0.0000" for h in dimh}

    lib = b.data_sheet("Library", tab_colour="7030A0")
    sheets.set_widths(lib, {1: 2, 2: 8, 3: 48})
    sheets.write_table(lib, 2, 2, ["ID", "Title"], zip(d["lib_ids"], d["titles"]), name="Library")

    cen = b.data_sheet("Centroids", tab_colour="C55A11")
    sheets.write_table(cen, 2, 2, ["Centroid", *dimh], [(i, *v) for i, v in zip(d["cent_ids"], d["centroids"])],
                       name="Centroids", number_formats=fmt)

    vault = b.data_sheet("Vault", tab_colour="1F4E78")
    sheets.write_table(vault, 2, 2, ["Artifact", "Cluster", *dimh],
                       [(i, d["cent_ids"][a], *v) for i, a, v in zip(d["doc_ids"], d["assign"], d["docs"])],
                       name="Vault", number_formats=fmt)
    vault.freeze_panes = "D3"

    qs = b.data_sheet("Queries", tab_colour="548235")
    sheets.write_table(qs, 2, 2, ["Query", *dimh], [(i, *v) for i, v in zip(d["query_ids"], d["queries"])],
                       name="Queries", number_formats=fmt)
    qs.freeze_panes = "C3"
    return b, b.save(Path(outdir) / "vector_vault.xlsx")


if __name__ == "__main__":
    from excelcase import render, validate
    print(complexity_report().table(), "\n")
    seed = int(sys.argv[1]) if len(sys.argv) > 1 else 11
    builder, paths = build(seed)
    print(validate.full_check(builder, paths, make_case=make_case, formulas=False))
    out = Path(paths["player"]).parent
    render.render_sheet(paths["player"], out / "case.png", sheet="Case", cell_range="A1:K40", scale=1.5)
    render.render_sheet(paths["player"], out / "vault.png", sheet="Vault", cell_range="A1:S25", scale=1.5)
    print({k: str(v) for k, v in paths.items()})
