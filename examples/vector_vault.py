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
from openpyxl.styles import Font

from excelcase import Case, CaseBuilder, ComplexityReport, assert_forces_approach, generators as gen, sheets
from excelcase.complexity import by_hand, knn_bruteforce_array, knn_bruteforce_cells, knn_centroid_pruned

N_DOCS, N_QUERIES, DIMS, K = 20_000, 2_000, 16, 100
LIB_DOCS, EMB_DIMS = 400, 16


# Every vector is stored to 4 decimals, so (value x 10,000) is a whole number and a dot product of two of
# them is an exact whole number of 1e-8. Working in those integers makes the key exactly "biggest dot product,
# ties to the lowest ID", free of floating-point noise, and lets the generator measure how clearly each
# search was decided.
MIN_LEAD = 10          # x 1e-8: every search the key depends on must be won by at least 1e-7


def _ints(rows) -> np.ndarray:
    return np.rint(np.array(rows) * 10_000).astype(np.int64)


def _top(scores: np.ndarray) -> tuple[int, int]:
    """(index of the biggest score, ties to the first = lowest ID; its exact lead over the runner-up)."""
    i = int(scores.argmax())
    return i, (int(scores[i] - np.partition(scores, -2)[-2]) if len(scores) > 1 else 10**9)


def run_searches(docs, queries, cents, assign) -> dict | None:
    """Per request: nearest shelf, MUSE's pick on that shelf and the true nearest artifact, plus the smallest
    lead that decided any of them. None if some request's nearest shelf is empty (MUSE would hand out nothing)."""
    D, Q, C, A = _ints(docs), _ints(queries), _ints(cents), np.array(assign)
    members = [np.flatnonzero(A == k) for k in range(len(C))]
    near, muse, true, lead = [], [], [], 10**9
    for qv in Q:
        c, lead_c = _top(C @ qv)
        if not len(members[c]):
            return None
        sims = D @ qv
        j, lead_m = _top(sims[members[c]])
        t, lead_t = _top(sims)
        near.append(c); muse.append(int(members[c][j])); true.append(t)
        lead = min(lead, lead_c, lead_m, lead_t)
    return dict(near=near, ivf=muse, exact=true, lead=lead)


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
        found = run_searches(docs, queries, cents, assign)
        # fair by construction: no search may hinge on a (near-)tie. An exact tie between two different
        # vectors can fall either way in a player's double-precision sheet depending on how they add up.
        if found is None or found["lead"] < MIN_LEAD:
            continue
        # gamer: B1's busiest shelf must not be a tie (MODE vs lowest-ID would both look 'right')
        counts = sorted(np.bincount(found["near"], minlength=K).tolist(), reverse=True)
        # L4/L5 need two requests (not Q0000, the L4 example) that MUSE gets wrong
        wrong = sum(a != b for a, b in zip(found["ivf"][1:], found["exact"][1:]))
        if counts[0] > counts[1] and wrong >= 2:
            break
    else:
        raise RuntimeError(f"seed {seed}: no tie-free vault in 50 attempts")
    titles = gen.sentences(LIB_DOCS, r, (3, 6))
    return dict(docs=docs, queries=queries, centroids=cents, assign=assign, titles=titles, **found,
                doc_ids=[f"A{i:05d}" for i in range(n_docs)],
                query_ids=[f"Q{i:04d}" for i in range(n_queries)],
                cent_ids=[f"C{i:03d}" for i in range(K)],
                lib_ids=[f"T{i:03d}" for i in range(LIB_DOCS)])


def ivf_search(d: dict) -> list[int]:
    """MUSE's (indexed) answer for every request: best artifact on the request's nearest shelf."""
    return d["ivf"]


def exact_search(d: dict) -> list[int]:
    """The true nearest artifact for every request: best artifact in the whole vault."""
    return d["exact"]


def _fp_sum(text: str, w=(1, 2, 3)) -> int:
    """Checksum Σ(bucket+1) over all 3-char windows of `text` (used to model misreadings)."""
    return sum(((w[0] * ord(a) + w[1] * ord(b) + w[2] * ord(c)) % EMB_DIMS) + 1
               for a, b, c in zip(text, text[1:], text[2:]))


def make_case(seed: int = 11, **kw) -> Case:
    d = generate(seed, **kw)
    n_docs, n_q = len(d["docs"]), len(d["queries"])
    t0, t1, t2 = d["titles"][0], d["titles"][1], d["titles"][2]
    emb = lambda s: gen.hash_embed(s, EMB_DIMS)
    E = [emb(s) for s in d["titles"]]
    ranked: dict[int, list] = {}

    def cos_rank(i):
        """Every other title as (cosine with title i, index), most similar first; ties: lowest ID."""
        if i not in ranked:
            ranked[i] = sorted(((gen.cosine(E[i], E[j]), j) for j in range(LIB_DOCS) if j != i),
                               key=lambda x: (-x[0], x[1]))
        return ranked[i]

    def cos_best(i):
        return cos_rank(i)[0][1]

    def clear_winner(i):
        """The best match leads the runner-up by more than 0.0002. Exact cosine ties between different titles
        do occur (same dot product, same length) and a player's sheet may break them either way depending on
        how it normalises; a lead this size also survives rounding the cosines to 4 decimals first."""
        return cos_rank(i)[0][0] - cos_rank(i)[1][0] > 0.0002

    def words_tell(i):
        """True if the cosine-best title is also a top word-overlap title (guessable without embedding)."""
        w = set(d["titles"][i].split())
        ov = {j: len(w & set(d["titles"][j].split())) for j in range(LIB_DOCS) if j != i}
        return ov[cos_best(i)] >= max(ov.values()) or ov[cos_best(i)] >= 2
    REF = next((i for i in range(3, 60) if clear_winner(i) and not words_tell(i)), None)
    if REF is None:
        REF = next(i for i in range(3, LIB_DOCS) if clear_winner(i))
    EXT = next(i for i in range(LIB_DOCS) if i != REF and clear_winner(i))     # worked example for L3Q2
    RID, XID = d["lib_ids"][REF], d["lib_ids"][EXT]
    near, ivf_all, exact_all = d["near"], d["ivf"], d["exact"]
    wrong_q = [i for i in range(1, n_q) if ivf_all[i] != exact_all[i]]
    QI, EX = wrong_q[0], wrong_q[1]      # L4/L5 visitor: MUSE is wrong for them, so the global search can't skip L4
    last = lambda ids: f"{ids[0]}–{ids[-1]}"
    case = Case(
        title="The Vector Vault",
        tagline=f"The Museum of Misplaced Things has {n_docs:,} artifacts and one very lazy robot.",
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
        mission=["Rebuild MUSE's text fingerprint (an 'embedding': 16 numbers that describe a title) for the library "
                 "titles. Level 1 gives the rule.",
                 "Use fingerprints to measure how similar two titles are.",
                 "Replay MUSE's lazy search for visitor requests: nearest shelf first, then best item on that shelf.",
                 f"Audit all {n_q:,} requests: total up what was handed out and count the visitors who got the wrong artifact."],
        rules=["Ties always go to the lowest ID (for titles, shelves and artifacts alike).",
               f"Where things live: titles {last(d['lib_ids'])} on the Library sheet, shelves {last(d['cent_ids'])} "
               f"on Centroids, artifacts {last(d['doc_ids'])} on Vault, visitor requests {last(d['query_ids'])} on "
               "Queries. Each is an Excel Table named after its sheet, so references like Library[Title] or "
               "Vault[Cluster] work."],
        epilogue=("Your audit lands on the curator's desk. She reads it, sighs, and slides a file across: 'Next "
                  "door, the quarry bought a QUANTUM drill. It's worse than MUSE.' (See: Qubit Quarry.)"))
    case.objective = ("Work out which artifact MUSE, a lazy search robot, hands to each visitor, and how often it is "
                      "the wrong one. Levels 1–3 warm up by turning text into numbers.")
    case.ctx.data.update(d)

    demo = "ice age"
    demo_w = [f" {demo} "[i:i + 3] for i in range(len(demo))]
    l1 = case.level(1, "Hash it", "Find the bucket of one 3-character window, then count the windows of one title "
                    "from the Library sheet.", points=45,
                    rules=["Fingerprint rule (how MUSE reads a title): take the title in lower case and add one space "
                           "at each end. Slide a 3-character window along it, one character at a time; spaces count as "
                           "characters.",
                           f"So '{demo}' becomes ' {demo} ' and gives {len(demo_w)} windows: "
                           + ", ".join(f"'{w}'" for w in demo_w) + ".",
                           "Each window lands in one of 16 buckets, numbered 0–15: bucket = (CODE(1st character)×1 + "
                           "CODE(2nd)×2 + CODE(3rd)×3) MOD 16. CODE is Excel's character code: space = 32, a = 97, "
                           "b = 98, … z = 122."],
                    story_beat="The curator hands you a pencil: 'Before you touch MUSE, show me you can read like it does.'",
                    breadcrumb=f"Window by window works, but there are {LIB_DOCS} cards in the catalogue. You'll need a machine for this.")
    l1.q("L1Q1", "Which bucket does the window 'emb' land in?",
         lambda c: (ord("e") + 2 * ord("m") + 3 * ord("b")) % EMB_DIMS,
         example=f"' am' (space, a, m) → (32×1 + 97×2 + 109×3) MOD 16 = {32 + 2*97 + 3*109} MOD 16 = {(32 + 2*97 + 3*109) % 16}.",
         explanation="e=101, m=109, b=98 → (101 + 218 + 294) = 613, and 613 MOD 16 = 5.",
         excel_formula='MOD(CODE("e")+2*CODE("m")+3*CODE("b"),16)')
    l1.q("L1Q2", "How many windows does title T001 (Library sheet) produce?", lambda c: len(t1) + 2 - 2,
         example=f"T000 '{t0}' produces {len(t0)} windows.",
         explanation="Padding adds 2 characters and a 3-wide window fits len+2−3+1 times, so windows = LEN(title).",
         excel_formula='LEN(INDEX(Library[Title],2))')

    l2 = case.level(2, "Embed it", "Build the full fingerprint (16 counts) of titles on the Library sheet.\n\n"
                    "Tip: get one title right first (check it against the T000 example), then repeat it for all "
                    f"{LIB_DOCS} titles: a {LIB_DOCS} × 16 block of counts. With LAMBDA, MAKEARRAY can build the block in "
                    "one formula (BYROW cannot: it returns one value per row).", points=95,
                    rules=["A title's fingerprint (its 'embedding') is a list of 16 counts: how many of its windows "
                           "land in bucket 0, in bucket 1, … in bucket 15. The 16 counts add up to its number of windows."],
                    story_beat="A whole title becomes 16 numbers. Two titles with similar letters get similar numbers. That's all MUSE 'knows'.",
                    breadcrumb="If titles are lists of numbers, 'similar' is just geometry...")
    fp_check = lambda v: sum((b + 1) * x for b, x in enumerate(v))
    e0 = emb(t0)
    l2.q("L2Q1", "Fingerprint checksum of title T001: multiply each bucket's count by (bucket number + 1) and add up "
                 "the 16 results, i.e. SUMPRODUCT(counts, {1,2,…,16}).",
         lambda c: fp_check(emb(t1)),
         example=f"T000's fingerprint (buckets 0 to 15) is {e0}, so its checksum is 1×{e0[0]} + 2×{e0[1]} + … + "
                 f"16×{e0[15]} = {fp_check(e0)}.",
         explanation=lambda c: f"T001's full fingerprint is {emb(t1)} (see the Embeddings sheet); "
                               f"SUMPRODUCT with 1..16 gives {fp_check(emb(t1))}.",
         solution_formula=('LET(t," "&LOWER(INDEX(Library[Title],2))&" ",i,SEQUENCE(LEN(t)-2),'
                           'b,MOD(CODE(MID(t,i,1))+2*CODE(MID(t,i+1,1))+3*CODE(MID(t,i+2,1)),16),SUM(b+1))'),
         misreadings={"no padding spaces": lambda c: _fp_sum(t1.lower()),
                      "weights reversed (3,2,1)": lambda c: _fp_sum(f" {t1.lower()} ", (3, 2, 1))})
    l2.q("L2Q2", f"Add up the fingerprints of ALL {LIB_DOCS} library titles, bucket by bucket. Which bucket (0–15) has "
                 "the biggest total? (ties: lowest bucket)",
         lambda c: int(np.argmax(np.sum([emb(s) for s in c['titles']], axis=0))),
         example=(lambda tot: f"over just the first 10 titles (T000–T009), the busiest bucket is {int(np.argmax(tot))} "
                              f"with {int(max(tot))} windows"
                              + (" (a tie with bucket " + ", ".join(str(k) for k in np.flatnonzero(tot == tot.max())[1:])
                                 + ": the lowest wins)." if (tot == tot.max()).sum() > 1 else "."))(
             np.sum([emb(s) for s in d["titles"][:10]], axis=0)),
         explanation=lambda c: ("Embed every title (a block of counts, or the L2Q1 logic in a LAMBDA with MAKEARRAY), add "
                                f"the columns: totals = {np.sum([emb(s) for s in c['titles']], axis=0).tolist()}."))

    l3 = case.level(3, "Compare it", "Measure how alike two titles are: the cosine similarity of their fingerprints.",
                    points=145,
                    rules=["Cosine similarity of two fingerprints a and b = SUMPRODUCT(a, b) / (SQRT(SUMSQ(a)) × "
                           "SQRT(SUMSQ(b))). It runs from 0 (no bucket in common) to 1 (the same mix of buckets): "
                           "bigger = more similar."],
                    story_beat=f"A visitor asks for 'something like {RID}'. Which card would a perfect librarian pick?",
                    breadcrumb="The curator nods. 'Good. Now go and see what MUSE actually does down in the vault.'")
    l3.q("L3Q1", "Cosine similarity of the fingerprints of T001 and T002, rounded to 4 decimals?",
         lambda c: round(gen.cosine(emb(t1), emb(t2)), 4), tolerance=0.00005,
         example=f"T000 vs T001 = {gen.cosine(emb(t0), emb(t1)):.4f}.",
         explanation="SUMPRODUCT(a,b)/SQRT(SUMSQ(a)*SUMSQ(b)) on the two embedding rows.")
    l3.q("L3Q2", f"Which library title is most similar to {RID}: the highest cosine similarity with {RID}, not "
                 f"counting {RID} itself? Give its ID (T and 3 digits).",
         lambda c: c["lib_ids"][cos_best(REF)],
         answer_type="text",
         example=f"the title most similar to {XID} is {d['lib_ids'][cos_best(EXT)]} (cosine {cos_rank(EXT)[0][0]:.4f}).",
         explanation=f"Cosine of {RID} against all {LIB_DOCS - 1} other embeddings. XMATCH the maximum (first "
                     "match = lowest ID). Shared whole words are a poor guide: the fingerprint sees letters, not words. "
                     f"The winner leads the runner-up by {cos_rank(REF)[0][0] - cos_rank(REF)[1][0]:.4f}, so no rounding "
                     "or tie-break decides it.")

    QID, EXID = d["query_ids"][QI], d["query_ids"][EX]
    fixed_shelf = next(k for k in range(K) if k not in (near[QI], near[EX]))
    FS = d["cent_ids"][fixed_shelf]
    l4 = case.level(4, "Into the vault", "Find the nearest shelf for one visitor request (Queries and Centroids "
                    "sheets), then add up what one shelf holds (Vault sheet).", points=170,
                    rules=["From here on everything is a ready-made vector: a row of 16 numbers in columns d0–d15. "
                           "Artifacts are on the Vault sheet, visitor requests on Queries, shelves on Centroids. "
                           "(These are not text fingerprints: nothing to hash.)",
                           "In the vault, how close two vectors are = their dot product: multiply them position by "
                           "position and add up, e.g. SUMPRODUCT(row1, row2). Bigger = closer. Do not divide by "
                           "lengths (no cosine here).",
                           f"MUSE keeps the artifacts on {K} shelves (also called clusters), {last(d['cent_ids'])}. A "
                           "shelf's row on the Centroids sheet is its centroid: the typical vector of that shelf. A "
                           "request's nearest shelf = the centroid with the biggest dot product with the request.",
                           "The Vault sheet's Cluster column says which shelf each artifact is filed on. Use it as given."],
                    story_beat=f"{n_docs:,} artifacts, {K} shelves, and a robot that only ever checks one of them. "
                               f"Visitor {QID} is next in the queue.",
                    breadcrumb="Shelf found. Now: what does MUSE pull off it?")
    q_row = f'XLOOKUP("{QID}",Queries[Query],Queries[[d0]:[d15]])'
    l4.q("L4Q1", f"Which shelf (centroid) is nearest to visitor request {QID}? Give its ID (C and 3 digits).",
         lambda c: c["cent_ids"][near[QI]], answer_type="text", points=120,
         example=f"request Q0000's nearest shelf is {d['cent_ids'][near[0]]}.",
         explanation="Dot the query with all 100 centroids at once using MMULT, then XMATCH the maximum.",
         solution_formula=f'LET(q,{q_row},s,MMULT(Centroids[[d0]:[d15]],TRANSPOSE(q)),'
                          'INDEX(Centroids[Centroid],XMATCH(MAX(s),s)))')
    l4.q("L4Q2", f"Shelf checksum: add up the numeric part of the ID of every artifact filed on shelf {FS} "
                 "(A00042 counts as 42).",
         lambda c: int(sum(k for k, a in enumerate(c["assign"]) if a == fixed_shelf)), points=50,
         example=f"shelf {FS} holds {sum(a == fixed_shelf for a in d['assign'])} artifacts.",
         explanation="SUMPRODUCT((Vault[Cluster]=shelf) * VALUE(MID(Vault[Artifact],2,5))). A fixed shelf, so a slip "
                     "in L4Q1 can't cost you twice.",
         solution_formula=f'SUMPRODUCT((Vault[Cluster]="{FS}")*VALUE(MID(Vault[Artifact],2,5)))')

    l5 = case.level(5, "Engine room", "Replay MUSE's full search for one request.", points=200,
                    rules=["MUSE's search: go to the request's nearest shelf, then hand over the artifact ON THAT SHELF "
                           "with the biggest dot product with the request. MUSE never looks at the other shelves.",
                           "The true nearest artifact is the one with the biggest dot product in the WHOLE Vault. It "
                           "may sit on another shelf, and then the visitor gets the wrong artifact. Your answer is "
                           "what MUSE hands over."],
                    story_beat=f"Visitor {QID} is at the desk, tapping their foot.",
                    breadcrumb=f"One down. {n_q - 1:,} visitors in the queue. The complaints desk wants numbers by closing.")
    ivf = ivf_all
    case.ctx.extra["ivf"] = ivf
    l5.q("L5Q1", f"Which artifact does MUSE hand to visitor {QID}? Give its ID (A and 5 digits).",
         lambda c: c["doc_ids"][ivf[QI]],
         answer_type="text",
         example=(f"for {EXID} MUSE hands over {d['doc_ids'][ivf[EX]]}, even though the true nearest "
                  f"artifact, {d['doc_ids'][exact_all[EX]]}, sits on a different shelf."),
         misreadings={"true nearest artifact (ignoring the shelf)": lambda c: c["doc_ids"][exact_all[QI]]},
         explanation="FILTER the vault to that cluster's rows, MMULT them with the query, take the first maximum.",
         solution_formula=(f'LET(q,{q_row},sc,MMULT(Centroids[[d0]:[d15]],TRANSPOSE(q)),'
                           'c,INDEX(Centroids[Centroid],XMATCH(MAX(sc),sc)),'
                           'm,FILTER(Vault[[d0]:[d15]],Vault[Cluster]=c),ids,FILTER(Vault[Artifact],'
                           'Vault[Cluster]=c),s,MMULT(m,TRANSPOSE(q)),INDEX(ids,XMATCH(MAX(s),s)))'))

    first = min(10, n_q)
    first_ids = f"{d['query_ids'][0]}–{d['query_ids'][first - 1]}"
    l6 = case.level(6, "Full sweep", "Run MUSE's search for every request on the Queries sheet.\n\n"
                    f"Tip: do not build one cell per request × artifact pair (that is {n_q * n_docs:,} cells). For "
                    f"MUSE's answers, score requests × shelves ({n_q:,} × {K}), then search only each request's own "
                    "shelf. L6Q2 also needs each request's true nearest artifact in the whole Vault: work that out "
                    "inside one formula per request (for example BYROW with MMULT and MAX), so only one result per "
                    "request lands on the sheet.", points=345,
                    story_beat="The audit. Every request, every hand-out, and the count of visitors MUSE let down.")
    l6.q("L6Q1", f"Audit checksum: for each of the {n_q:,} requests take the numeric part of the artifact MUSE hands "
                 "over (A00042 counts as 42) and add them all up. An artifact handed to several visitors counts "
                 "every time.",
         lambda c: int(sum(ivf)),
         example=f"for just the first {first} requests ({first_ids}) the checksum is {sum(ivf[:first])}.",
         explanation=("Wrap the L5Q1 search in a LAMBDA and run it with BYROW over Queries (≈2,000 × 200 × 16 "
                      "multiplies). Sum VALUE(MID(id,2,5)). Every query's result is on the Engine trace sheet."))
    l6.q("L6Q2", f"How many of the {n_q:,} visitors got the wrong artifact, i.e. MUSE's hand-out is not the true "
                 "nearest artifact in the whole Vault?",
         lambda c: int(sum(a != b for a, b in zip(ivf, exact_search(c.data)))),
         example=(f"of the first {first} requests ({first_ids}), "
                  f"{sum(a != b for a, b in zip(ivf[:first], exact_all[:first]))} got the wrong artifact."),
         explanation=("This is the one place exact search is needed: compare each engine answer with a full "
                      "MMULT over all 20,000 artifacts (per request inside BYROW, so nothing 40-million-cells big "
                      "lands on the sheet). The 'Differs' column on Engine trace marks each mismatch."))

    visits = np.bincount(near, minlength=K)
    other = next(k for k in range(K) if k != int(visits.argmax()))      # an example shelf that is not the answer
    b = case.level(99, "Hot spot", "Find the busiest shelf.", bonus=True, points=50)
    b.q("B1", f"Which shelf does MUSE walk to most often? For each shelf count the requests (out of all {n_q:,}) "
              "whose nearest shelf it is, and give the shelf with the biggest count. (ties: lowest ID)",
        lambda c: c["cent_ids"][int(visits.argmax())], answer_type="text",
        example=f"shelf {d['cent_ids'][other]} is the nearest shelf for {int(visits[other])} of the {n_q:,} requests.",
        explanation="Nearest centroid for every query (L4 logic in BYROW), then mode of the results: tally with COUNTIF, take the first maximum.")
    case.cast = [("🤖", "MUSE", "the museum's archive AI: brilliant, and lazy"),
                 ("👩‍💼", "The curator", "wants a full audit by closing time"),
                 ("🧑‍🎓", "You", "the intern, on day one")]
    case.glossary = {"Window / bucket": "a window is 3 neighbouring characters of a title; the rule in Level 1 turns each "
                                        "window into a bucket number 0–15.",
                     "Fingerprint (embedding)": "a list of 16 counts that describes a title, so similar titles get similar lists.",
                     "Vector": "a list of numbers; here always 16 of them, in one row.",
                     "Dot product": "multiply two lists position by position and add up (SUMPRODUCT).",
                     "Cosine similarity": "dot product ÷ (length of a × length of b), where length = SQRT(SUMSQ(list)): "
                                          "1 = same direction, 0 = nothing in common.",
                     "Shelf (centroid, cluster)": "a group of artifacts. Its centroid is the 'typical' vector of the "
                                                  "group; MUSE files every artifact on exactly one shelf.",
                     "True nearest artifact": "the artifact with the biggest dot product in the whole Vault (what a "
                                              "perfect search would hand over).",
                     "Checksum": "one number that adds up many answers, so a single box can check them all."}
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
            "Part A (L1–L3): one LAMBDA that embeds a title (MID/CODE/MOD/SEQUENCE), reused for all titles (MAKEARRAY, "
            "or a filled-down block of counts); cosine similarity with SUMPRODUCT/SUMSQ.",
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
            "No answer hinges on a tie. Vault vectors have 4 decimals, so dot products are exact multiples of 1e-8; "
            "the generator works in those integers and re-rolls the data unless every shelf choice, every MUSE pick "
            "and every true nearest artifact wins by at least 1e-7 (double-precision noise is about 1e-15). In the "
            "library, different titles can have exactly equal cosines (same dot product and length), and a sheet "
            "that normalises the fingerprints first can break such a tie the other way, so L3Q2's title is chosen to "
            "have a winner that leads by more than 0.0002.",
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

    def note(ws, text, widths, freeze):
        """One line above the table saying what the sheet holds; frozen header; readable widths."""
        c = ws.cell(1, 2, text)
        c.font = Font(italic=True, color="595959")
        sheets.set_widths(ws, widths)
        ws.freeze_panes = freeze

    vec_w = {1: 3, 2: 10, **{c: 9 for c in range(3, 4 + DIMS)}}
    lib = b.data_sheet("Library", tab_colour="7030A0")
    sheets.write_table(lib, 2, 2, ["ID", "Title"], zip(d["lib_ids"], d["titles"]), name="Library")
    note(lib, f"Card catalogue: {LIB_DOCS} titles, all lower case, one space between words. Table name: Library.",
         {1: 3, 2: 8, 3: 48}, "A3")

    cen = b.data_sheet("Centroids", tab_colour="C55A11")
    sheets.write_table(cen, 2, 2, ["Centroid", *dimh], [(i, *v) for i, v in zip(d["cent_ids"], d["centroids"])],
                       name="Centroids", number_formats=fmt)
    note(cen, f"One row per shelf ({K} shelves). Centroid = the shelf's ID; d0–d15 = its centroid (a vector of 16 "
              "numbers). Table name: Centroids.", vec_w, "C3")

    vault = b.data_sheet("Vault", tab_colour="1F4E78")
    sheets.write_table(vault, 2, 2, ["Artifact", "Cluster", *dimh],
                       [(i, d["cent_ids"][a], *v) for i, a, v in zip(d["doc_ids"], d["assign"], d["docs"])],
                       name="Vault", number_formats=fmt)
    note(vault, f"One row per artifact ({len(d['docs']):,} artifacts). Cluster = the shelf it is filed on; d0–d15 = "
                "its vector (16 numbers). Table name: Vault.", vec_w, "D3")

    qs = b.data_sheet("Queries", tab_colour="548235")
    sheets.write_table(qs, 2, 2, ["Query", *dimh], [(i, *v) for i, v in zip(d["query_ids"], d["queries"])],
                       name="Queries", number_formats=fmt)
    note(qs, f"One row per visitor request ({len(d['queries']):,} requests). Query = the request's ID; d0–d15 = its "
             "vector (16 numbers). Table name: Queries.", vec_w, "C3")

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
