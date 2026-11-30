"""Seeded generators for case data.

Every generator takes an ``rng`` (``random.Random``) so a case is fully
reproducible from its seed - essential for regenerating a broken case, making
practice variants ("same case, different data"), and validating determinism.
"""
from __future__ import annotations

import math
import random
import string
from typing import Any, Sequence

DIRS = {"N": (-1, 0), "S": (1, 0), "E": (0, 1), "W": (0, -1)}
DIRS8 = {**DIRS, "NE": (-1, 1), "NW": (-1, -1), "SE": (1, 1), "SW": (1, -1)}


def rng(seed: int | None) -> random.Random:
    return random.Random(seed)


# ---- grids & maps -------------------------------------------------------------------
def empty(rows: int, cols: int, value: Any = None) -> list[list[Any]]:
    return [[value] * cols for _ in range(rows)]


def value_noise(rows: int, cols: int, r: random.Random, scale: float = 6.0, octaves: int = 3) -> list[list[float]]:
    """Smooth 0..1 noise (bilinear value noise) - good for natural-looking terrain."""
    out = empty(rows, cols, 0.0)
    amp_total = 0.0
    for o in range(octaves):
        s = max(scale / (2 ** o), 1.0)
        gh, gw = int(rows / s) + 2, int(cols / s) + 2
        lattice = [[r.random() for _ in range(gw)] for _ in range(gh)]
        amp = 0.5 ** o
        amp_total += amp
        for i in range(rows):
            for j in range(cols):
                y, x = i / s, j / s
                y0, x0 = int(y), int(x)
                fy, fx = y - y0, x - x0
                fy, fx = fy * fy * (3 - 2 * fy), fx * fx * (3 - 2 * fx)  # smoothstep
                a = lattice[y0][x0] * (1 - fx) + lattice[y0][x0 + 1] * fx
                b = lattice[y0 + 1][x0] * (1 - fx) + lattice[y0 + 1][x0 + 1] * fx
                out[i][j] += amp * (a * (1 - fy) + b * fy)
    return [[v / amp_total for v in row] for row in out]


def terrain(rows: int, cols: int, r: random.Random,
            bands: Sequence[tuple[float, str]] = ((0.35, "deep"), (0.45, "water"), (0.5, "sand"),
                                                   (0.65, "grass"), (0.78, "forest"), (0.9, "mountain"),
                                                   (1.01, "snow")), **noise_kw) -> list[list[str]]:
    """Height-banded terrain codes from value noise."""
    h = value_noise(rows, cols, r, **noise_kw)
    lo = min(min(row) for row in h); hi = max(max(row) for row in h)
    def band(v):
        v = (v - lo) / ((hi - lo) or 1)
        return next(code for limit, code in bands if v < limit)
    return [[band(v) for v in row] for row in h]


def scatter(grid: list[list[Any]], code: Any, n: int, r: random.Random,
            allowed: Sequence[Any] | None = None, avoid: set[tuple[int, int]] | None = None) -> list[tuple[int, int]]:
    """Place ``code`` in n random cells (optionally only on ``allowed`` codes). Returns positions."""
    avoid = avoid or set()
    cand = [(i, j) for i, row in enumerate(grid) for j, v in enumerate(row)
            if (allowed is None or v in allowed) and (i, j) not in avoid]
    picks = r.sample(cand, min(n, len(cand)))
    for i, j in picks:
        grid[i][j] = code
    return picks


def maze(rows: int, cols: int, r: random.Random, braid: float = 0.0) -> list[list[str]]:
    """Perfect maze via randomised DFS. Returns per-cell open sides as 'nesw' strings
    (letters present = passage open). ``braid`` > 0 knocks out extra walls to add loops."""
    opp = {"n": "s", "s": "n", "e": "w", "w": "e"}
    step = {"n": (-1, 0), "s": (1, 0), "e": (0, 1), "w": (0, -1)}
    open_ = [[set() for _ in range(cols)] for _ in range(rows)]
    seen = {(0, 0)}
    stack = [(0, 0)]
    while stack:
        i, j = stack[-1]
        nbrs = [(d, i + di, j + dj) for d, (di, dj) in step.items()
                if 0 <= i + di < rows and 0 <= j + dj < cols and (i + di, j + dj) not in seen]
        if not nbrs:
            stack.pop(); continue
        d, ni, nj = r.choice(nbrs)
        open_[i][j].add(d); open_[ni][nj].add(opp[d])
        seen.add((ni, nj)); stack.append((ni, nj))
    for i in range(rows):
        for j in range(cols):
            if r.random() < braid:
                opts = [d for d, (di, dj) in step.items() if 0 <= i + di < rows and 0 <= j + dj < cols]
                d = r.choice(opts); di, dj = step[d]
                open_[i][j].add(d); open_[i + di][j + dj].add(opp[d])
    return [["".join(d for d in "nesw" if d in cell) for cell in row] for row in open_]


def maze_to_blocks(m: list[list[str]], wall: Any = 1, floor: Any = 0) -> list[list[Any]]:
    """Convert an open-sides maze to a (2R+1)x(2C+1) block grid (walls are whole cells) -
    this is the form that is easiest to work with in Excel formulas."""
    R, C = len(m), len(m[0])
    g = empty(2 * R + 1, 2 * C + 1, wall)
    for i in range(R):
        for j in range(C):
            g[2 * i + 1][2 * j + 1] = floor
            if "e" in m[i][j]: g[2 * i + 1][2 * j + 2] = floor
            if "s" in m[i][j]: g[2 * i + 2][2 * j + 1] = floor
    return g


def walk_instructions(n: int, r: random.Random, dirs: Sequence[str] = ("N", "S", "E", "W"),
                      max_steps: int = 5) -> list[tuple[str, int]]:
    return [(r.choice(dirs), r.randint(1, max_steps)) for _ in range(n)]


def bfs(grid: list[list[Any]], start: tuple[int, int], passable) -> dict[tuple[int, int], int]:
    """Shortest step counts from start over 4-neighbour cells where passable(value) is True."""
    from collections import deque
    dist = {start: 0}
    q = deque([start])
    R, C = len(grid), len(grid[0])
    while q:
        i, j = q.popleft()
        for di, dj in DIRS.values():
            ni, nj = i + di, j + dj
            if 0 <= ni < R and 0 <= nj < C and (ni, nj) not in dist and passable(grid[ni][nj]):
                dist[(ni, nj)] = dist[(i, j)] + 1
                q.append((ni, nj))
    return dist


def bfs_path(grid: list[list[Any]], start: tuple[int, int], goal: tuple[int, int], passable) -> list[tuple[int, int]]:
    """One shortest 4-neighbour path start..goal (inclusive), or [] if unreachable.
    Neighbour order N,S,E,W makes the chosen path deterministic."""
    from collections import deque
    prev = {start: None}
    q = deque([start])
    R, C = len(grid), len(grid[0])
    while q:
        cur = q.popleft()
        if cur == goal:
            break
        for di, dj in DIRS.values():
            n = (cur[0] + di, cur[1] + dj)
            if 0 <= n[0] < R and 0 <= n[1] < C and n not in prev and (n == goal or passable(grid[n[0]][n[1]])):
                prev[n] = cur
                q.append(n)
    if goal not in prev:
        return []
    path, cur = [], goal
    while cur is not None:
        path.append(cur); cur = prev[cur]
    return path[::-1]


def dijkstra(start, neighbours) -> tuple[dict, dict]:
    """Generic weighted shortest paths. ``neighbours(node)`` yields (next_node, cost, label).
    Returns (dist, prev) where prev[node] = (previous_node, label). Ties are broken by
    insertion order, so results are deterministic."""
    import heapq
    dist, prev, seq = {start: 0}, {start: None}, 0
    heap = [(0, 0, start)]
    while heap:
        d, _, node = heapq.heappop(heap)
        if d > dist[node]:
            continue
        for nxt, cost, label in neighbours(node):
            nd = d + cost
            if nd < dist.get(nxt, float("inf")):
                dist[nxt], prev[nxt] = nd, (node, label)
                seq += 1
                heapq.heappush(heap, (nd, seq, nxt))
    return dist, prev


def path_to(prev: dict, goal) -> list[tuple]:
    """[(node, label_of_edge_into_node), ...] from start to goal using dijkstra's prev map."""
    out = []
    while goal is not None and goal in prev:
        p = prev[goal]
        out.append((goal, p[1] if p else None))
        goal = p[0] if p else None
    return out[::-1]


# ---- tabular / game data ------------------------------------------------------------
FIRST = ["Ada", "Bo", "Cyd", "Dee", "Eli", "Fay", "Gus", "Hal", "Ivy", "Jo", "Kit", "Lux",
         "Max", "Nia", "Oz", "Pip", "Quin", "Rae", "Sol", "Tam", "Uma", "Vic", "Wren", "Xan", "Yuri", "Zed"]
LAST = ["Abbott", "Byrne", "Cole", "Drake", "Ennis", "Frost", "Grey", "Hale", "Irwin", "Jett",
        "Knox", "Lane", "Moss", "Nash", "Orr", "Pike", "Quill", "Reed", "Stone", "Thorn", "Vale", "West"]


def names(n: int, r: random.Random, unique: bool = True) -> list[str]:
    pool = [f"{a} {b}" for a in FIRST for b in LAST]
    return r.sample(pool, n) if unique else [r.choice(pool) for _ in range(n)]


def codes(n: int, r: random.Random, length: int = 6, alphabet: str = string.ascii_uppercase + string.digits) -> list[str]:
    out: set[str] = set()
    while len(out) < n:
        out.add("".join(r.choice(alphabet) for _ in range(length)))
    return sorted(out, key=lambda _: r.random())


def dice(n: int, r: random.Random, sides: int = 6) -> list[int]:
    return [r.randint(1, sides) for _ in range(n)]


def deck(r: random.Random, shuffled: bool = True) -> list[str]:
    cards = [f"{rank}{suit}" for suit in "SHDC" for rank in ["A", *map(str, range(2, 11)), "J", "Q", "K"]]
    if shuffled:
        r.shuffle(cards)
    return cards


WORDS = ("amber anchor apple arrow atlas badge banner basin beacon bison blade bloom bolt bramble breeze "
         "bridge cactus candle canyon carbon castle cedar cinder cliff clock cobalt comet copper coral "
         "crater crown crystal dagger delta desert dune eagle echo ember engine falcon feather fern "
         "flint forest fossil frost galaxy garnet glacier granite harbor hawk hollow honey island ivory "
         "jade jungle kernel lagoon lantern lava lemon lotus magnet maple marble meadow meteor mirror "
         "moss nebula needle oasis ocean onyx orbit otter pebble pepper pine planet prairie prism quartz "
         "quill raven reef ridge river rocket saddle sapphire shadow silver spark spire spruce storm "
         "summit thunder tide timber topaz torch tundra valley velvet violet volcano walnut willow zephyr").split()


def sentences(n: int, r: random.Random, words_per: tuple[int, int] = (4, 9),
              vocab: Sequence[str] = WORDS) -> list[str]:
    return [" ".join(r.choice(vocab) for _ in range(r.randint(*words_per))) for _ in range(n)]


# ---- vectors / embeddings -----------------------------------------------------------
def unit(v: Sequence[float]) -> list[float]:
    n = math.sqrt(sum(x * x for x in v)) or 1.0
    return [x / n for x in v]


def clustered_vectors(n: int, dims: int, k: int, r: random.Random, spread: float = 0.35,
                      decimals: int = 4) -> tuple[list[list[float]], list[int], list[list[float]]]:
    """n unit vectors around k random centroids. Returns (vectors, cluster_ids, centroids).
    Clustered data makes approximate/indexed search (centroid pruning, IVF) genuinely work."""
    cents = [unit([r.gauss(0, 1) for _ in range(dims)]) for _ in range(k)]
    vecs, ids = [], []
    for _ in range(n):
        c = r.randrange(k)
        v = unit([cents[c][d] + r.gauss(0, spread / math.sqrt(dims)) * math.sqrt(dims) * 0.3
                  for d in range(dims)])
        vecs.append([round(x, decimals) for x in v]); ids.append(c)
    return vecs, ids, [[round(x, decimals) for x in c] for c in cents]


def hash_embed(text: str, dims: int = 16, n: int = 3) -> list[int]:
    """Excel-implementable text embedding: hashed character n-gram counts.

    Rule (as told to players): lower-case the text, pad with one space each side,
    slide a window of n characters; bucket = (sum over window of CODE(char) * position) MOD dims
    where position is 1..n; the vector is the count per bucket (0-based buckets).
    Every step maps to MID/CODE/SEQUENCE/MOD/COUNTIF in Excel.
    """
    t = f" {text.lower()} "
    v = [0] * dims
    for i in range(len(t) - n + 1):
        h = sum(ord(ch) * (k + 1) for k, ch in enumerate(t[i:i + n])) % dims
        v[h] += 1
    return v


def cosine(a: Sequence[float], b: Sequence[float]) -> float:
    na = math.sqrt(sum(x * x for x in a)); nb = math.sqrt(sum(x * x for x in b))
    return sum(x * y for x, y in zip(a, b)) / ((na * nb) or 1.0)
