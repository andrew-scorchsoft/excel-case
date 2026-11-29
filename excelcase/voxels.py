"""3D voxel scenes viewed through a cell-pixel "viewport".

The idea: a cloud of 3D points (voxels) is stored as plain X/Y/Z rows. Players
implement a camera projection (yaw, pitch, perspective divide, pixel rounding,
near/far clipping). A grid of formula cells then lights a "pixel" wherever a
visible voxel lands, so changing the yaw cell walks the camera around the
scene (live, in Excel).

``anamorphic_scene`` hides words that only resolve from specific camera poses:
every lit pixel of a word is back-projected along its camera ray to a random
depth *inside* the clipping slab of that view, then checked to be invisible from
every other secret view. Noise voxels are invisible from all secret views, and
decoy voxels sit on the same rays but just *outside* the slab. Skip the clipping
and the decoys bury the word; get the rotation order wrong and it smears.

Every operation maps 1:1 to an Excel formula (see ``EXCEL_STEPS``).
"""
from __future__ import annotations

import math
import random
from dataclasses import dataclass
from typing import Sequence

import numpy as np

FONT_5x7 = {
    "A": [" ### ", "#   #", "#   #", "#####", "#   #", "#   #", "#   #"],
    "B": ["#### ", "#   #", "#   #", "#### ", "#   #", "#   #", "#### "],
    "C": [" ### ", "#   #", "#    ", "#    ", "#    ", "#   #", " ### "],
    "D": ["#### ", "#   #", "#   #", "#   #", "#   #", "#   #", "#### "],
    "E": ["#####", "#    ", "#    ", "#### ", "#    ", "#    ", "#####"],
    "F": ["#####", "#    ", "#    ", "#### ", "#    ", "#    ", "#    "],
    "G": [" ### ", "#   #", "#    ", "# ###", "#   #", "#   #", " ### "],
    "H": ["#   #", "#   #", "#   #", "#####", "#   #", "#   #", "#   #"],
    "I": [" ### ", "  #  ", "  #  ", "  #  ", "  #  ", "  #  ", " ### "],
    "J": ["  ###", "   # ", "   # ", "   # ", "   # ", "#  # ", " ##  "],
    "K": ["#   #", "#  # ", "# #  ", "##   ", "# #  ", "#  # ", "#   #"],
    "L": ["#    ", "#    ", "#    ", "#    ", "#    ", "#    ", "#####"],
    "M": ["#   #", "## ##", "# # #", "# # #", "#   #", "#   #", "#   #"],
    "N": ["#   #", "##  #", "# # #", "#  ##", "#   #", "#   #", "#   #"],
    "O": [" ### ", "#   #", "#   #", "#   #", "#   #", "#   #", " ### "],
    "P": ["#### ", "#   #", "#   #", "#### ", "#    ", "#    ", "#    "],
    "Q": [" ### ", "#   #", "#   #", "#   #", "# # #", "#  # ", " ## #"],
    "R": ["#### ", "#   #", "#   #", "#### ", "# #  ", "#  # ", "#   #"],
    "S": [" ####", "#    ", "#    ", " ### ", "    #", "    #", "#### "],
    "T": ["#####", "  #  ", "  #  ", "  #  ", "  #  ", "  #  ", "  #  "],
    "U": ["#   #", "#   #", "#   #", "#   #", "#   #", "#   #", " ### "],
    "V": ["#   #", "#   #", "#   #", "#   #", "#   #", " # # ", "  #  "],
    "W": ["#   #", "#   #", "#   #", "# # #", "# # #", "# # #", " # # "],
    "X": ["#   #", "#   #", " # # ", "  #  ", " # # ", "#   #", "#   #"],
    "Y": ["#   #", "#   #", " # # ", "  #  ", "  #  ", "  #  ", "  #  "],
    "Z": ["#####", "    #", "   # ", "  #  ", " #   ", "#    ", "#####"],
    " ": ["     "] * 7,
}

EXCEL_STEPS = [
    ("X1", "X·cos(yaw) − Z·sin(yaw)", "=X*COS(RADIANS(Yaw))-Z*SIN(RADIANS(Yaw))"),
    ("Z1", "X·sin(yaw) + Z·cos(yaw)", "=X*SIN(RADIANS(Yaw))+Z*COS(RADIANS(Yaw))"),
    ("Y2", "Y·cos(pitch) − Z1·sin(pitch)", "=Y*COS(RADIANS(Pitch))-Z1*SIN(RADIANS(Pitch))"),
    ("D", "R + Y·sin(pitch) + Z1·cos(pitch)   (depth)", "=R+Y*SIN(RADIANS(Pitch))+Z1*COS(RADIANS(Pitch))"),
    ("U", "ROUND(F·X1/D) + CX   (pixel column)", "=ROUND(F*X1/D,0)+CX"),
    ("V", "CY − ROUND(F·Y2/D)   (pixel row)", "=CY-ROUND(F*Y2/D,0)"),
    ("Vis", "1 if NEAR ≤ D ≤ FAR and 1 ≤ U ≤ W and 1 ≤ V ≤ H, else 0", "=IF(AND(D>=NEAR,D<=FAR,U>=1,U<=W,V>=1,V<=H),1,0)"),
]


def xround(x: np.ndarray | float):
    """Excel ROUND(x,0): halves away from zero (Python's round() is banker's)."""
    return np.sign(x) * np.floor(np.abs(x) + 0.5)


@dataclass(frozen=True)
class Camera:
    yaw: float = 0.0          # degrees, rotation about the vertical (Y) axis
    pitch: float = 0.0        # degrees, tilt about the X axis
    R: float = 20.0           # orbit distance from the origin
    F: float = 60.0           # focal length in pixels
    near: float = 8.0         # the clipping slab sits well in front of the origin: points near the
    far: float = 12.0         # origin are at depth ~R from *every* orbit angle and could not be hidden
    W: int = 33               # viewport width (pixels = cells)
    H: int = 11
    CX: int = 17              # pixel coordinate of the optical centre (1-based)
    CY: int = 6

    def project(self, P: np.ndarray):
        """P: (n,3) world XYZ -> (u, v, depth, visible) arrays, exactly as EXCEL_STEPS."""
        X, Y, Z = P[:, 0], P[:, 1], P[:, 2]
        cy, sy = math.cos(math.radians(self.yaw)), math.sin(math.radians(self.yaw))
        cp, sp = math.cos(math.radians(self.pitch)), math.sin(math.radians(self.pitch))
        x1 = X * cy - Z * sy
        z1 = X * sy + Z * cy
        y2 = Y * cp - z1 * sp
        d = self.R + Y * sp + z1 * cp
        with np.errstate(divide="ignore", invalid="ignore"):
            u = xround(self.F * x1 / d) + self.CX
            v = self.CY - xround(self.F * y2 / d)
        vis = (d >= self.near) & (d <= self.far) & (u >= 1) & (u <= self.W) & (v >= 1) & (v <= self.H)
        return u, v, d, vis

    def unproject(self, u: int, v: int, depth: float) -> np.ndarray:
        """World point that projects to pixel (u, v) at the given depth."""
        x1 = (u - self.CX) * depth / self.F
        y2 = (self.CY - v) * depth / self.F
        z2 = depth - self.R
        cy, sy = math.cos(math.radians(self.yaw)), math.sin(math.radians(self.yaw))
        cp, sp = math.cos(math.radians(self.pitch)), math.sin(math.radians(self.pitch))
        Y = y2 * cp + z2 * sp
        z1 = -y2 * sp + z2 * cp
        return np.array([x1 * cy + z1 * sy, Y, -x1 * sy + z1 * cy])

    @property
    def position(self) -> np.ndarray:
        """Where the camera sits in world space (the eye)."""
        return self.unproject(self.CX, self.CY, 0.0)

    def render(self, P: np.ndarray, clip: bool = True) -> np.ndarray:
        """H x W 0/1 image of which pixels contain at least one (visible) voxel."""
        u, v, d, vis = self.project(P)
        if not clip:
            vis = (u >= 1) & (u <= self.W) & (v >= 1) & (v <= self.H) & (d > 0)
        img = np.zeros((self.H, self.W), dtype=int)
        img[(v[vis] - 1).astype(int), (u[vis] - 1).astype(int)] = 1
        return img


def text_bitmap(word: str, W: int, H: int) -> np.ndarray:
    """Centre ``word`` (5x7 glyphs, 1px spacing) in an H x W 0/1 image."""
    glyphs = [FONT_5x7[ch] for ch in word.upper()]
    tw = 6 * len(glyphs) - 1
    if tw > W or H < 7:
        raise ValueError(f"{word!r} does not fit a {W}x{H} viewport")
    img = np.zeros((H, W), dtype=int)
    x0, y0 = (W - tw) // 2, (H - 7) // 2
    for k, g in enumerate(glyphs):
        for r, row in enumerate(g):
            for c, ch in enumerate(row):
                if ch == "#":
                    img[y0 + r, x0 + 6 * k + c] = 1
    return img


def anamorphic_scene(views: Sequence[tuple[Camera, str]], r: random.Random, n_noise: int = 1200,
                     n_decoys_per_view: int = 120, extent: float = 11.0, decimals: int = 4,
                     max_tries: int = 400, return_labels: bool = False,
                     noise_radius: tuple[float, float] | None = None):
    """Voxels that spell each word only from its camera. Returns (n,3) array, shuffled.
    With ``return_labels`` also returns what each voxel is for: 'word:<k>', 'decoy:<k>' or 'noise'
    (diagnostics only - labels are never written to the workbook)."""
    cams = [c for c, _ in views]
    pts: list[np.ndarray] = []
    labels: list[str] = []

    def hidden_from(p, others) -> bool:
        P = np.round(p[None, :], decimals)
        return not any(o.project(P)[3][0] for o in others)

    for k, (cam, word) in enumerate(views):
        others = cams[:k] + cams[k + 1:]
        bm = text_bitmap(word, cam.W, cam.H)
        lit = list(zip(*np.nonzero(bm)))
        for (row, colm) in lit:
            for _ in range(max_tries):
                p = cam.unproject(colm + 1, row + 1, r.uniform(cam.near + 0.2, cam.far - 0.2))
                if hidden_from(p, others):
                    pts.append(p); labels.append(f"word:{k}"); break
            else:
                raise RuntimeError(f"could not hide a voxel of {word!r}; separate the views more")
        # decoys: on screen in this view but just outside the clipping slab
        unlit = [(a, b) for a in range(cam.H) for b in range(cam.W) if not bm[a, b]]
        made = 0
        while made < n_decoys_per_view:
            row, colm = r.choice(unlit + lit)
            depth = r.choice([r.uniform(cam.near - 5, cam.near - 0.3), r.uniform(cam.far + 0.3, cam.far + 5)])
            p = cam.unproject(colm + 1, row + 1, depth)
            if hidden_from(p, others):
                pts.append(p); labels.append(f"decoy:{k}"); made += 1
    made = 0
    while made < n_noise:
        p = np.array([r.uniform(-extent, extent) for _ in range(3)])
        if noise_radius is not None:            # match the word crystals' distance band (no radius tell)
            n = np.linalg.norm(p) or 1.0
            p = p / n * r.uniform(*noise_radius)
        if hidden_from(p, cams):
            pts.append(p); labels.append("noise"); made += 1
    P = np.round(np.array(pts), decimals)
    idx = list(range(len(P)))
    r.shuffle(idx)
    return (P[idx], [labels[i] for i in idx]) if return_labels else P[idx]


def check_scene(P: np.ndarray, views: Sequence[tuple[Camera, str]]) -> list[str]:
    """Problems with a scene: each view must render its word *exactly*, and should be
    unreadable without clipping (otherwise the clipping rule isn't being tested)."""
    issues = []
    for cam, word in views:
        want = text_bitmap(word, cam.W, cam.H)
        got = cam.render(P)
        if not np.array_equal(want, got):
            issues.append(f"view yaw={cam.yaw} pitch={cam.pitch}: {int(np.sum(want != got))} pixels differ from {word!r}")
        noclip = cam.render(P, clip=False)
        extra = int(np.sum((noclip == 1) & (want == 0)))
        if extra < 0.15 * want.size * 0.5:
            issues.append(f"view {word!r}: only {extra} stray pixels without clipping - decoys too weak")
    return issues


# ---- pictures -------------------------------------------------------------------------
def image(img: np.ndarray, px: int = 12, on=(57, 255, 120), off=(16, 24, 32), grid=(28, 40, 52)):
    """0/1 array -> PIL image styled like the Excel viewport."""
    from PIL import Image, ImageDraw
    H, W = img.shape
    im = Image.new("RGB", (W * px + 1, H * px + 1), grid)
    d = ImageDraw.Draw(im)
    for y in range(H):
        for x in range(W):
            d.rectangle([x * px + 1, y * px + 1, (x + 1) * px - 1, (y + 1) * px - 1], fill=on if img[y, x] else off)
    return im


def animate(P: np.ndarray, base: Camera, yaws: Sequence[float], out, px: int = 10, ms: int = 80,
            caption: bool = True):
    """Animated GIF of the camera orbiting (one frame per yaw)."""
    from PIL import ImageDraw
    from dataclasses import replace
    frames = []
    for y in yaws:
        fr = image(replace(base, yaw=y).render(P), px)
        if caption:
            ImageDraw.Draw(fr).text((4, 2), f"yaw {y:.0f}°", fill=(200, 200, 200))
        frames.append(fr)
    frames[0].save(out, save_all=True, append_images=frames[1:], duration=ms, loop=0)
    return out
