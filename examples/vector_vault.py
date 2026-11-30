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


def generate(seed: int, n_docs: int | None = None, n_queries: int | None = None) -> dict:
    n_docs, n_queries = n_docs or N_DOCS, n_queries or N_QUERIES
    for attempt in range(50):
        r = gen.rng(seed * 100 + attempt if attempt else seed)
        vecs, ids, cents = gen.clustered_vectors(n_docs + n_queries, DIMS, K, r, spread=0.9)
        docs, queries = vecs[:n_docs], vecs[n_docs:]
        C = np.array(cents)
        # the index assigns each artifact to its nearest centroid (as the 'engine' did)
        D = np.array(docs)
        assign = (D @ C.T).argmax(1).tolist()
        # gamer: B1's busiest shelf must not be a tie (MODE vs lowest-ID would both look 'right')
        counts = sorted(np.bincount((np.array(queries) @ C.T).argmax(1), minlength=K).tolist(), reverse=True)
        if counts[0] > counts[1]:
            break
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


def _fp_sum(text: str, w=(1, 2, 3)) -> int:
    """Checksum Σ(bucket+1) over all 3-char windows of `text` (used to model misreadings)."""
    return sum(((w[0] * ord(a) + w[1] * ord(b) + w[2] * ord(c)) % EMB_DIMS) + 1
               for a, b, c in zip(text, text[1:], text[2:]))


def make_case(seed: int = 11, **kw) -> Case:
    d = generate(seed, **kw)
    t0, t1, t2 = d["titles"][0], d["titles"][1], d["titles"][2]
    emb = lambda s: gen.hash_embed(s, EMB_DIMS)
    E = [emb(s) for s in d["titles"]]

    def cos_best(i):
        return max((j for j in range(LIB_DOCS) if j != i), key=lambda j: (gen.cosine(E[i], E[j]), -j))

    def words_tell(i):
        """True if the cosine-best title is also a top word-overlap title (guessable without embedding)."""
        w = set(d["titles"][i].split())
        ov = {j: len(w & set(d["titles"][j].split())) for j in range(LIB_DOCS) if j != i}
        return ov[cos_best(i)] >= max(ov.values()) or ov[cos_best(i)] >= 2
    REF = next((i for i in range(3, 60) if not words_tell(i)), 3)
    ivf_all, exact_all = ivf_search(d), exact_search(d)
    wrong_q = [i for i in range(1, len(d["queries"])) if ivf_all[i] != exact_all[i]]
    QI, EX = wrong_q[0], wrong_q[1]      # L4/L5 visitor: MUSE is wrong for them, so the global search can't skip L4
    case = Case(
        title="The Vector Vault", tagline="The Museum of Misplaced Things has 20,000 artifacts and one very lazy robot.",
        seed=seed,
        hook="MUSE, the museum's archive AI, has handed out the wrong artifact hundreds of times today. "
             "Your job is to predict exactly which ones.",
        story=("Welcome to your first day as an intern at the Museum of Misplaced Things. Every object here was "
               "lost by someone, and MUSE, the museum's archive AI, files them all by 'feel': each artifact is a list "
               f"of {DIMS} numbers, and similar things have similar numbers.\n\n"
               "MUSE is lazy. When a visitor asks for something, it walks to the one shelf (centroid) that feels "
               "closest and grabs the best match ON THAT SHELF, even if the perfect match is one aisle over. The "
               "complaints desk is on fire. The curator wants a full audit by closing time: what did MUSE hand "
               "every visitor, and how many got the wrong thing?\n\n"
               "First, though, the curator wants to be sure you understand how MUSE 'reads' text. The Library "
               "sheet holds the card catalogue, and you'll rebuild MUSE's text fingerprint by hand."),
        mission=["Rebuild MUSE's text fingerprint (an 'embedding') for library titles using the rule below.",
                 "Use fingerprints to measure how similar two titles are.",
                 "Replay MUSE's lazy search for visitor requests: nearest shelf first, then best item on that shelf.",
                 "Audit all 2,000 requests: total up what was handed out and count the visitors who got the wrong artifact."],
        rules=["Ties always go to the lowest ID (for titles, shelves and artifacts alike)."],
        epilogue=("Your audit lands on the curator's desk. She reads it, sighs, and slides a file across: 'Next "
                  "door, the quarry bought a QUANTUM drill. It's worse than MUSE.' (See: Qubit Quarry.)"))
    case.ctx.data.update(d)

    l1 = case.level(1, "Hash it", "Apply the fingerprint rule to single windows and count windows.", points=45,
                    rules=["Fingerprint rule: lower-case the title and add one space at each end. Slide a 3-character "
                           "window along it, one character at a time.",
                           "Each window lands in a bucket: (CODE(1st)×1 + CODE(2nd)×2 + CODE(3rd)×3) MOD 16, so "
                           "buckets run 0–15."],
                    story_beat="The curator hands you a pencil: 'Before you touch MUSE, show me you can read like it does.'",
                    breadcrumb="Window by window works, but there are 400 cards in the catalogue. You'll need a machine for this.")
    l1.q("L1Q1", f"What bucket does the window 'emb' fall into?",
         lambda c: (ord("e") + 2 * ord("m") + 3 * ord("b")) % EMB_DIMS,
         example=f"' am' → (32 + 2*97 + 3*109) MOD 16 = {(32 + 2*97 + 3*109) % 16}.",
         explanation="e=101, m=109, b=98 → (101 + 218 + 294) = 613, and 613 MOD 16 = 5.",
         excel_formula='MOD(CODE("e")+2*CODE("m")+3*CODE("b"),16)')
    l1.q("L1Q2", f"How many windows does title T001 produce?", lambda c: len(t1) + 2 - 2,
         example=f"T000 '{t0}' produces {len(t0)} windows.",
         explanation="Padding adds 2 characters and a 3-wide window fits len+2−3+1 times, so windows = LEN(title).",
         excel_formula='LEN(INDEX(Library[Title],2))')

    l2 = case.level(2, "Embed it", "Compute full fingerprints (16 counts) for titles on the Library sheet.\n\n"
                    "Tip: get one title right first (check it against the T000 example), then turn that working "
                    "into a LAMBDA and run it over all 400 titles with BYROW or MAKEARRAY.", points=95,
                    rules=["A title's fingerprint = how many of its windows land in each bucket: 16 counts, buckets 0–15."],
                    story_beat="A whole title becomes 16 numbers. Two titles with similar letters get similar numbers. That's all MUSE 'knows'.",
                    breadcrumb="If titles are vectors, 'similar' is just geometry...")
    fp_check = lambda v: sum((b + 1) * x for b, x in enumerate(v))
    l2.q("L2Q1", "Fingerprint checksum of title T001: Σ (bucket number + 1) × count, over buckets 0–15.",
         lambda c: fp_check(emb(t1)),
         example=f"T000's fingerprint is {emb(t0)}, so its checksum is {fp_check(emb(t0))}.",
         explanation=lambda c: f"T001's full fingerprint is {emb(t1)} (see the Embeddings sheet); "
                               f"SUMPRODUCT with 1..16 gives {fp_check(emb(t1))}.",
         solution_formula=('LET(t," "&LOWER(INDEX(Library[Title],2))&" ",i,SEQUENCE(LEN(t)-2),'
                           'b,MOD(CODE(MID(t,i,1))+2*CODE(MID(t,i+1,1))+3*CODE(MID(t,i+2,1)),16),SUM(b+1))'),
         misreadings={"no padding spaces": lambda c: _fp_sum(t1.lower()),
                      "weights reversed (3,2,1)": lambda c: _fp_sum(f" {t1.lower()} ", (3, 2, 1))})
    l2.q("L2Q2", "Which bucket (0..15) has the highest count summed over ALL library titles? (ties: lowest)",
         lambda c: int(np.argmax(np.sum([emb(s) for s in c['titles']], axis=0))),
         example=(lambda tot: f"over just the first 10 titles (T000–T009), the busiest bucket is {int(np.argmax(tot))} "
                              f"with {int(max(tot))} windows.")(np.sum([emb(s) for s in d["titles"][:10]], axis=0)),
         explanation=lambda c: ("Embed every title (wrap the L2Q1 logic in a LAMBDA and use BYROW/MAKEARRAY), add the "
                                f"columns: totals = {np.sum([emb(s) for s in c['titles']], axis=0).tolist()}."))

    l3 = case.level(3, "Compare it", "Measure cosine similarity between fingerprints.", points=145,
                    rules=["Cosine similarity of two fingerprints a and b = SUMPRODUCT(a, b) / (√SUMSQ(a) × √SUMSQ(b))."],
                    story_beat="A visitor asks for 'something like T000'. Which card would a perfect librarian pick?",
                    breadcrumb="The curator nods. 'Good. Now go and see what MUSE actually does down in the vault.'")
    l3.q("L3Q1", "Cosine similarity of T001 and T002, rounded to 4 decimals?",
         lambda c: round(gen.cosine(emb(t1), emb(t2)), 4), tolerance=0.00005,
         example=f"T000 vs T001 = {gen.cosine(emb(t0), emb(t1)):.4f}.",
         explanation="SUMPRODUCT(a,b)/SQRT(SUMSQ(a)*SUMSQ(b)) on the two embedding rows.")
    l3.q("L3Q2", f"Which library title is most similar to {d['lib_ids'][REF]} (excluding itself)? Give its ID, e.g. T123.",
         lambda c: c["lib_ids"][cos_best(REF)],
         answer_type="text",
         explanation=f"Cosine of {d['lib_ids'][REF]} against all 399 other embeddings. XMATCH the maximum (first "
                     "match = lowest ID). Shared whole words are a poor guide: the fingerprint sees letters, not words.")

    q = np.array(d["queries"]); C = np.array(d["centroids"]); D = np.array(d["docs"])
    QID = d["query_ids"][QI]
    fixed_shelf = next(k for k in range(K) if k != int((q[QI] @ C.T).argmax()) and k != int((q[EX] @ C.T).argmax()))
    l4 = case.level(4, "Into the vault", "Find a request's nearest shelf (Centroids sheet), and count what a shelf "
                    "holds (Vault sheet).", points=170,
                    rules=["In the vault, similarity = dot product (SUMPRODUCT) of the two 16-number vectors. Bigger = closer.",
                           "A request's nearest shelf is the centroid (Centroids sheet) with the biggest dot product. "
                           "Each artifact's shelf is in the Vault sheet's Cluster column."],
                    story_beat=f"Twenty thousand artifacts, a hundred shelves, and a robot that only ever checks one of them. "
                               f"Visitor {QID} is next in the queue.",
                    breadcrumb="Shelf found. Now: what does MUSE pull off it?")
    l4.q("L4Q1", f"Which shelf (centroid) is nearest to visitor request {QID}?",
         lambda c: c["cent_ids"][int((q[QI] @ C.T).argmax())], answer_type="text", points=120,
         example=f"request Q0000's nearest shelf is {d['cent_ids'][int((q[0] @ C.T).argmax())]}.",
         explanation="Dot the query with all 100 centroids at once using MMULT, then XMATCH the maximum.",
         solution_formula='INDEX(Centroids[Centroid],XMATCH(MAX(MMULT(Centroids[[d0]:[d15]],TRANSPOSE(q))),MMULT(Centroids[[d0]:[d15]],TRANSPOSE(q))))')
    l4.q("L4Q2", f"Shelf checksum: add up the numeric part of every artifact ID on shelf {d['cent_ids'][fixed_shelf]} "
                 "(A00042 → 42).",
         lambda c: int(sum(k for k, a in enumerate(c["assign"]) if a == fixed_shelf)), points=50,
         example=f"shelf {d['cent_ids'][fixed_shelf]} holds {sum(a == fixed_shelf for a in d['assign'])} artifacts.",
         explanation="SUMPRODUCT((Vault[Cluster]=shelf) * VALUE(MID(Vault[Artifact],2,5))). A fixed shelf, so a slip "
                     "in L4Q1 can't cost you twice.")

    l5 = case.level(5, "Engine room", "Replay MUSE's full search for one request.", points=200,
                    rules=["MUSE's search: go to the request's nearest shelf, then hand over the artifact with the "
                           "biggest dot product ON THAT SHELF. The truly nearest artifact may sit on another shelf; "
                           "MUSE's answer is what the visitor actually received."],
                    story_beat=f"Visitor {QID} is at the desk, tapping their foot.",
                    breadcrumb="One down. 1,999 visitors in the queue. The complaints desk wants numbers by closing.")
    ivf = ivf_all
    case.ctx.extra["ivf"] = ivf
    l5.q("L5Q1", f"Which artifact does MUSE hand to visitor {QID}?", lambda c: c["doc_ids"][ivf[QI]],
         answer_type="text",
         example=(f"for {d['query_ids'][EX]} MUSE returns {d['doc_ids'][ivf[EX]]}, even though the truly nearest "
                  f"artifact, {d['doc_ids'][exact_all[EX]]}, sits on a different shelf."),
         misreadings={"true nearest artifact (ignoring the shelf)": lambda c: c["doc_ids"][exact_all[QI]]},
         explanation="FILTER the vault to that cluster's rows, MMULT them with the query, take the first maximum.",
         solution_formula=('LET(c,<L4Q1>,m,FILTER(Vault[[d0]:[d15]],Vault[Cluster]=c),ids,FILTER(Vault[Artifact],'
                           'Vault[Cluster]=c),s,MMULT(m,TRANSPOSE(q)),INDEX(ids,XMATCH(MAX(s),s)))'))

    l6 = case.level(6, "Full sweep", "Run MUSE's search for every request on the Queries sheet.\n\n"
                    "Tip: a sheet has 16,384 columns, so a grid of 2,000 requests × 20,000 artifacts won't fit (and "
                    "would be the wrong search anyway). Requests × shelves (2,000 × 100) fits fine; then search each "
                    "request's one shelf.", points=345,
                    story_beat="The audit. Every request, every hand-out, and the count of visitors MUSE let down.")
    l6.q("L6Q1", "Audit checksum: sum the numeric part of every artifact MUSE handed out across all 2,000 requests (A00042 → 42).",
         lambda c: int(sum(ivf)),
         explanation=("Wrap the L5Q1 search in a LAMBDA and run it with BYROW over Queries (≈2,000 × 200 × 16 "
                      "multiplies). Sum VALUE(MID(id,2,5)). Every query's result is on the Engine trace sheet."))
    l6.q("L6Q2", "How many visitors got the wrong artifact (MUSE's answer differs from the true nearest artifact)?",
         lambda c: int(sum(a != b for a, b in zip(ivf, exact_search(c.data)))),
         explanation=("This is the one place exact search is needed: compare each engine answer with a full "
                      "MMULT over all 20,000 artifacts. The 'Differs' column on Engine trace marks each mismatch."))

    b = case.level(99, "Hot spot", "Find the busiest shelf.", bonus=True, points=50)
    b.q("B1", "Which shelf does MUSE walk to most often? (ties: lowest ID)",
        lambda c: c["cent_ids"][int(np.bincount((q @ C.T).argmax(1), minlength=K).argmax())], answer_type="text",
        explanation="Nearest centroid for every query (L4 logic in BYROW), then mode of the results: tally with COUNTIF, take the first maximum.")
    case.cast = [("🤖", "MUSE", "the museum's archive AI: brilliant, and lazy"),
                 ("👩‍💼", "The curator", "wants a full audit by closing time"),
                 ("🧑‍🎓", "You", "the intern, on day one")]
    case.glossary = {"Fingerprint (embedding)": "a list of 16 counts that describes a title, so similar titles get similar lists.",
                     "Dot product": "multiply two lists position by position and add up (SUMPRODUCT).",
                     "Cosine similarity": "dot product ÷ (length of a × length of b): 1 = same direction, 0 = unrelated.",
                     "Shelf (centroid)": "the 'average' artifact of a group; MUSE files every artifact under one shelf."}
    case.codex = ("L6Q1", "A", 2, 6)
    case.icon, case.accent = "🏛️", "5B2C87"
    case.finale = 'All answers in. The curator stamps your audit: APPROVED. MUSE sulks.'
    for _lv in case.levels:
        _lv.skills = {1: ['text functions'], 2: ['LAMBDA', 'text → vectors'], 3: ['similarity'], 4: ['MMULT', 'lookup'], 5: ['filtered search'], 6: ['scale', 'BYROW'], 99: ['mode']}.get(_lv.number, [])
    case.design_notes = {
        "Concept": ("Two ideas from modern search systems in a spreadsheet: build a text embedding from "
                    "string formulas, then run an approximate nearest-neighbour (IVF) index the way a vector "
                    "database does."),
        "Intended approach": [
            "Part A (L1–L3): one LAMBDA that embeds a title (MID/CODE/MOD/SEQUENCE), reused with BYROW for all titles; "
            "cosine similarity with SUMPRODUCT/SUMSQ.",
            "Part B (L4–L6): per query, MMULT against 100 centroids, FILTER the chosen cluster, MMULT again, XMATCH "
            "the best, wrapped in a LAMBDA and run with BYROW over 2,000 queries.",
        ],
        "Why it's designed this way": [
            "The answer is *defined* by the engine's algorithm (search only the nearest centroid's cluster). Exact "
            "brute force is not only slow (40M similarities) but also gives different answers for about a third of the "
            "queries, so it cannot be used as a shortcut. L6Q2 asks how often they differ, which makes the point "
            "explicit.",
            "The embedding is defined with operations Excel has (CODE, MOD), so it is learnable in 30 minutes but "
            "nobody will have a ready-made LAMBDA for it.",
            "The data is clustered on purpose; that structure is what makes the index meaningful.",
        ],
        "Traps & alternative routes": [
            "Using the cluster label of the *nearest artifact* instead of the nearest centroid gives wrong answers.",
            "Trigram windows include the padding spaces; forgetting them changes every count.",
            "Ties go to the lowest ID: XMATCH's first match handles this automatically.",
        ],
        "Fair difficulty": [
            "The mission says in plain words what MUSE does, and the rules give the exact fingerprint and search "
            "definitions. Nothing is hidden, so players know exactly what to compute from minute one.",
            "Difficulty is scale and plumbing: one title is easy by hand, 400 need a LAMBDA, 2,000 searches need "
            "MMULT + FILTER inside BYROW. Knowing what to do doesn't make it quick to do.",
            "The 'lazy robot' story explains why approximate search gives different answers, and it turns that "
            "theory into the most satisfying question: how many visitors got the wrong thing?",
        ],
        "Research background": [
            "Hashing-trick feature vectors (Weinberger et al., 2009).",
            "Inverted-file (IVF) approximate nearest-neighbour search, as used in FAISS and vector databases.",
        ],
    }
    return case


def complexity_report() -> ComplexityReport:
    rep = ComplexityReport().add(
        # slow-but-possible within the time box (panel round 4), and *also* exact search, not MUSE's answer
        dataclasses.replace(knn_bruteforce_cells(N_DOCS, N_QUERIES, DIMS), matches_definition=False,
                            notes="exact != indexed search"),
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
    @b.solution
    def worked(b: CaseBuilder):
        ws = b.solution_sheet("Embeddings", "The hashed-trigram embedding of every library title (Levels 1–3). "
                              "A player can compare any of their rows with these to find a bug in their "
                              "MID/CODE/MOD pipeline.")
        sheets.set_widths(ws, {1: 2, 2: 8, 3: 40})
        hdr = ["ID", "Title", *[f"b{i}" for i in range(EMB_DIMS)]]
        sheets.write_table(ws, 2, 2, hdr, [(i, t, *gen.hash_embed(t, EMB_DIMS)) for i, t in zip(d["lib_ids"], d["titles"])],
                           name="SolEmbeddings")
        ws.freeze_panes = "D3"

        tr = b.solution_sheet("Engine trace", "For every query: nearest centroid, cluster size, the engine's (indexed) "
                              "answer, its similarity, the true nearest artifact and whether they differ. It shows "
                              "why exact search gives different answers from the engine's index search (Levels 4–6).")
        sheets.set_widths(tr, {1: 2, 2: 9, 3: 11, 4: 11, 5: 11, 6: 11, 7: 11, 8: 9})
        Q, C, D = np.array(d["queries"]), np.array(d["centroids"]), np.array(d["docs"])
        best_c = (Q @ C.T).argmax(1)
        ivf, exact = case.ctx.extra["ivf"], exact_search(d)
        sizes = np.bincount(np.array(d["assign"]), minlength=K)
        rows = [(d["query_ids"][i], d["cent_ids"][best_c[i]], int(sizes[best_c[i]]), d["doc_ids"][ivf[i]],
                 round(float(D[ivf[i]] @ Q[i]), 6), d["doc_ids"][exact[i]], "YES" if ivf[i] != exact[i] else "")
                for i in range(len(Q))]
        sheets.write_table(tr, 2, 2, ["Query", "Centroid", "Cluster size", "Engine", "Engine sim", "Exact NN", "Differs"],
                           rows, name="SolEngine", number_formats={"Engine sim": "0.0000"})
        tr.freeze_panes = "C3"

    return b, b.save(Path(outdir) / "vector_vault.xlsx")


if __name__ == "__main__":
    from excelcase import render, validate
    print(complexity_report().table(), "\n")
    from excelcase.event import seed_from_argv
    seed = seed_from_argv(sys.argv, 11)
    builder, paths = build(seed)
    print(validate.full_check(builder, paths, make_case=make_case, formulas=False))
    out = Path(paths["player"]).parent
    render.render_sheet(paths["player"], out / "case.png", sheet="Case", cell_range="A1:K40", scale=1.5)
    render.render_sheet(paths["player"], out / "vault.png", sheet="Vault", cell_range="A1:S25", scale=1.5)
    render.render_sheet(paths["solution"], out / "solution_key.png", sheet="Answer Key", scale=1.2)
    render.render_sheet(paths["solution"], out / "solution_engine.png", sheet="Engine trace", cell_range="A1:H25", scale=1.5)
    print({k: str(v) for k, v in paths.items()})
