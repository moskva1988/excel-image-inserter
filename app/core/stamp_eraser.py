"""Find the date a camera printed on a photo and paint it out.

How it works
  * Dates are found automatically: a printed date is a row of glyphs of one
    height and exactly one colour, which things in the scene almost never are.
    The user can drop a found area or mark an area by hand.
  * A stamp is then traced by its colour, glyph by glyph along its line.
  * Only the glyph strokes are erased, not the rectangle around them: the
    photo between the digits stays real, which is what makes the repair hard
    to see.
  * The strokes are filled by frequency-selective reconstruction, which
    continues the texture and the lines under the digits.

Images are numpy RGB arrays (H×W×3, uint8), upright and at full resolution.
"""

from __future__ import annotations

import json
import os
from collections import OrderedDict
from dataclasses import dataclass, replace

import cv2
import numpy as np

DEFAULT_TOLERANCE = 40          # colour distance; larger finds more
_CACHE_BYTES = 160 * 1024 * 1024
# What keeps the automatic search quick and modest. A photo of a nameplate, of
# a page or of a row of bolts is full of "lines of glyphs"; taking each for a
# date erased the wrong things and took minutes.
_MAX_AUTO = 3                   # dates offered on one photo
_MAX_LINES = 40                 # lines of text looked at in one band
_FILL_PIXELS = 60_000           # more erased pixels than this are repaired on a smaller copy


@dataclass
class StampHit:
    box: tuple[int, int, int, int]        # erased area (l, t, r, b)
    ink_box: tuple[int, int, int, int]    # the glyphs themselves
    glyph_h: int                          # height of the tallest glyph
    color: tuple[int, int, int]           # stamp colour, RGB
    region: tuple[int, int, int, int]     # padded area the patch replaces
    mask: np.ndarray                      # region-sized, 255 where erased
    patch: np.ndarray | None = None       # region-sized RGB with the stamp gone
    kind: str = "auto"                    # "auto" | "manual" | "shared"
    index: int = -1                       # position in its list, for manual areas
    strokes: bool = True                  # False: the whole rectangle is erased

    @property
    def size(self) -> tuple[int, int]:
        l, t, r, b = self.ink_box
        return r - l, b - t


# ── Colour ────────────────────────────────────────────────────────────────────
def _similar(rgb: np.ndarray, color, tolerance: float) -> np.ndarray:
    """255 where a pixel is within ``tolerance`` of ``color`` (Lab distance,
    brightness counted at half weight — JPEG changes it the most)."""
    lab = cv2.cvtColor(np.ascontiguousarray(rgb), cv2.COLOR_RGB2LAB).astype(np.int16)
    ref = cv2.cvtColor(np.uint8([[list(color)]]), cv2.COLOR_RGB2LAB)[0, 0].astype(np.int16)
    d = lab - ref
    dist2 = (d[..., 0] // 2) ** 2 + d[..., 1] ** 2 + d[..., 2] ** 2
    return (dist2 <= tolerance * tolerance).astype(np.uint8) * 255


# ── Collecting the glyphs of one line ─────────────────────────────────────────
def _chain(stats: np.ndarray, seed: int, h0: float) -> list[int]:
    """Components that sit on the same text line as ``seed`` and follow one
    another without a gap wider than about a character and a half."""
    x, y, w, h = (int(v) for v in stats[seed, :4])
    top, bottom, left, right = y, y + h, x, x + w
    slack = 0.3 * h0
    candidates = []
    for i in range(1, len(stats)):
        cx, cy, cw, ch, area = (int(v) for v in stats[i])
        if i == seed or area < 3 or ch > 1.6 * h0 or cw > 6 * h0:
            continue
        if cy >= top - slack and cy + ch <= bottom + slack:
            candidates.append((cx, cx + cw, i))
    members = [seed]
    changed = True
    while changed:
        changed = False
        for item in list(candidates):
            cl, cr, i = item
            gap = max(cl - right, left - cr, 0)
            if gap <= 1.4 * h0:
                members.append(i)
                candidates.remove(item)
                left, right = min(left, cl), max(right, cr)
                changed = True
    return members


def _grow_line(rgb, color, seed_box, tolerance) -> StampHit | None:
    """Build the full stamp from one glyph at ``seed_box`` (l, t, r, b)."""
    H, W = rgb.shape[:2]
    sl, st, sr, sb = seed_box
    h0 = max(3, sb - st)
    line = (sl, st, sr, sb)
    strip_top = labels = members = None
    for _ in range(2):          # second pass uses the real line height
        l, t, r, b = line
        strip_top, strip_bottom = max(0, t - h0), min(H, b + h0)
        sim = _similar(rgb[strip_top:strip_bottom], color, tolerance)
        n, labels, stats, _ = cv2.connectedComponentsWithStats(sim, 8)
        if n <= 1:
            return None
        inside = labels[max(0, st - strip_top):sb - strip_top, sl:sr]
        ids = inside[inside > 0]
        if ids.size == 0:
            return None
        seed = int(np.bincount(ids).argmax())
        members = _chain(stats, seed, h0)
        xs, ys = stats[members, 0], stats[members, 1]
        ws, hs = stats[members, 2], stats[members, 3]
        line = (int(xs.min()), int(ys.min()) + strip_top,
                int((xs + ws).max()), int((ys + hs).max()) + strip_top)
        h0 = int(hs.max())

    ink = np.isin(labels, members).astype(np.uint8) * 255
    # the colour as it is on the photo: what was asked for may come from a
    # smaller, blurred copy
    color = np.median(rgb[strip_top:strip_top + ink.shape[0]][ink > 0], axis=0)
    grow = max(2, round(0.08 * h0))     # covers the JPEG halo and a thin outline
    kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (2 * grow + 1, 2 * grow + 1))
    erased = cv2.dilate(ink, kernel)
    ys, xs = np.nonzero(erased)
    box = (int(xs.min()), int(ys.min()) + strip_top, int(xs.max()) + 1, int(ys.max()) + 1 + strip_top)

    pad = max(16, h0)
    region = (max(0, box[0] - pad), max(0, box[1] - pad), min(W, box[2] + pad), min(H, box[3] + pad))
    mask = np.zeros((region[3] - region[1], region[2] - region[0]), np.uint8)
    top = max(region[1], strip_top)
    bottom = min(region[3], strip_top + erased.shape[0])
    mask[top - region[1]:bottom - region[1], :] = \
        erased[top - strip_top:bottom - strip_top, region[0]:region[2]]
    return StampHit(box=box, ink_box=line, glyph_h=h0,
                    color=tuple(int(c) for c in color), region=region, mask=mask)


def detect_at(rgb: np.ndarray, x: float, y: float,
              tolerance: float = DEFAULT_TOLERANCE) -> StampHit | None:
    """Find the stamp the user pointed at. None when the point is not on a
    glyph (for example on a large area of one colour)."""
    H, W = rgb.shape[:2]
    x, y = int(min(max(x, 0), W - 1)), int(min(max(y, 0), H - 1))
    hit = _detect_from(rgb, x, y, tolerance)
    if hit is not None:
        return hit
    # The click may have landed between the strokes. Look a few pixels around
    # for the pixel that stands out most from its surroundings and start there.
    r = 6
    l, t = max(0, x - r), max(0, y - r)
    near = rgb[t:y + r + 1, l:x + r + 1]
    wide = rgb[max(0, y - 40):y + 41, max(0, x - 40):x + 41].reshape(-1, 3)
    lab = cv2.cvtColor(np.ascontiguousarray(near), cv2.COLOR_RGB2LAB).astype(np.int16)
    background = cv2.cvtColor(np.uint8([[np.median(wide, axis=0)]]), cv2.COLOR_RGB2LAB)[0, 0]
    dist = ((lab - background.astype(np.int16)) ** 2).sum(axis=2)
    if dist.max() <= tolerance * tolerance:
        return None
    ny, nx = np.unravel_index(int(dist.argmax()), dist.shape)
    return _detect_from(rgb, l + int(nx), t + int(ny), tolerance)


def _detect_from(rgb: np.ndarray, x: int, y: int, tolerance: float) -> StampHit | None:
    H, W = rgb.shape[:2]
    win = max(64, int(0.12 * max(H, W)))
    l, t, r, b = max(0, x - win), max(0, y - win), min(W, x + win), min(H, y + win)
    sub = rgb[t:b, l:r]
    color = np.median(rgb[max(0, y - 1):y + 2, max(0, x - 1):x + 2].reshape(-1, 3), axis=0)
    seed_box = None
    for _ in range(2):          # second pass with the glyph's true colour
        sim = _similar(sub, color, tolerance)
        n, labels, stats, _ = cv2.connectedComponentsWithStats(sim, 8)
        label = int(labels[y - t, x - l])
        if label == 0:          # a near miss: take the glyph within a few pixels
            near = labels[max(0, y - t - 6):y - t + 7, max(0, x - l - 6):x - l + 7]
            ids = near[near > 0]
            if ids.size == 0:
                return None
            label = int(np.bincount(ids).argmax())
        cx, cy, cw, ch, _area = (int(v) for v in stats[label])
        if cx == 0 or cy == 0 or cx + cw >= sub.shape[1] or cy + ch >= sub.shape[0]:
            return None         # runs out of the window: background, not a glyph
        comp = (labels == label).astype(np.uint8)
        core = cv2.erode(comp, np.ones((3, 3), np.uint8))
        pixels = sub[(core if core.any() else comp) > 0]
        color = np.median(pixels, axis=0)
        seed_box = (cx + l, cy + t, cx + cw + l, cy + ch + t)
    return _grow_line(rgb, color, seed_box, tolerance)


# ── The same stamp on other photos ────────────────────────────────────────────
def make_ref(hit: StampHit, width: int, height: int) -> dict:
    """Describe where a stamp sits, so it can be looked for on other photos
    from the same camera: its corner, offsets, size and colour."""
    l, t, r, b = hit.ink_box
    right_side = (l + r) / 2 > width / 2
    bottom_side = (t + b) / 2 > height / 2
    return {
        "anchor": ("b" if bottom_side else "t") + ("r" if right_side else "l"),
        "dx": (width - r) if right_side else l,
        "dy": (height - b) if bottom_side else t,
        "w": r - l, "h": b - t,
        "glyph_h": hit.glyph_h,
        "color": list(hit.color),
        "long_side": max(width, height),
    }


def expected_box(ref: dict, width: int, height: int) -> tuple[int, int, int, int]:
    """Where the stamp of ``ref`` should be on a width×height photo."""
    s = max(width, height) / ref["long_side"]
    w, h, dx, dy = ref["w"] * s, ref["h"] * s, ref["dx"] * s, ref["dy"] * s
    left = width - dx - w if "r" in ref["anchor"] else dx
    top = height - dy - h if "b" in ref["anchor"] else dy
    return int(left), int(top), int(left + w), int(top + h)


def detect_like(rgb: np.ndarray, ref: dict,
                tolerance: float = DEFAULT_TOLERANCE) -> StampHit | None:
    """Find a stamp like ``ref`` (see ``make_ref``) on another photo."""
    H, W = rgb.shape[:2]
    s = max(H, W) / ref["long_side"]
    gh = max(3.0, ref["glyph_h"] * s)
    l, t, r, b = expected_box(ref, W, H)
    l, r = max(0, int(l - 3 * gh)), min(W, int(r + 3 * gh))
    t, b = max(0, int(t - 1.2 * gh)), min(H, int(b + 1.2 * gh))
    if r - l < 4 or b - t < 4:
        return None
    sim = _similar(rgb[t:b, l:r], ref["color"], tolerance)
    n, _labels, stats, _ = cv2.connectedComponentsWithStats(sim, 8)
    best, best_area = None, 0
    for i in range(1, n):
        _cx, _cy, cw, ch, area = (int(v) for v in stats[i])
        if 0.5 * gh <= ch <= 1.5 * gh and cw <= 2 * gh and area > best_area:
            best, best_area = i, area
    if best is None:
        return None
    cx, cy, cw, ch = (int(v) for v in stats[best, :4])
    hit = _grow_line(rgb, ref["color"], (cx + l, cy + t, cx + cw + l, cy + ch + t), tolerance)
    if hit is None or hit.size[0] < 0.35 * ref["w"] * s:
        return None             # a lone speck of the same colour is not a date
    return hit


# ── Filling ───────────────────────────────────────────────────────────────────
def _inpaint(bgr: np.ndarray, mask: np.ndarray, radius: int) -> np.ndarray:
    try:
        out = np.zeros_like(bgr)
        # xphoto wants the opposite mask: non-zero marks pixels to keep
        cv2.xphoto.inpaint(bgr, cv2.bitwise_not(mask), out, cv2.xphoto.INPAINT_FSR_FAST)
        return out
    except Exception:           # contrib module missing or it refused the input
        return cv2.inpaint(bgr, mask, max(3, radius), cv2.INPAINT_TELEA)


def fill(rgb: np.ndarray, hit: StampHit) -> np.ndarray:
    """RGB patch for ``hit.region`` with the stamp painted out.

    The repair takes time in proportion to the number of erased pixels (about
    half a minute per million), so when there are more than ``_FILL_PIXELS``
    of them (a date on a very large photo, a big marked rectangle) it is done
    on a smaller copy and the result is enlarged."""
    l, t, r, b = hit.region
    bgr = np.ascontiguousarray(rgb[t:b, l:r, ::-1])
    h, w = hit.mask.shape
    k = min(1.0, (_FILL_PIXELS / max(1, cv2.countNonZero(hit.mask))) ** 0.5)
    if k < 1.0:
        size = (max(8, round(w * k)), max(8, round(h * k)))
        small = cv2.resize(bgr, size, interpolation=cv2.INTER_AREA)
        small_mask = (cv2.resize(hit.mask, size, interpolation=cv2.INTER_AREA) > 0).astype(np.uint8) * 255
        out = _inpaint(small, small_mask, int(hit.glyph_h * k) // 12)
        out = cv2.resize(out, (w, h), interpolation=cv2.INTER_CUBIC)
    else:
        out = _inpaint(bgr, hit.mask, hit.glyph_h // 12)
    out = np.where(hit.mask[..., None] > 0, out, bgr)
    return np.ascontiguousarray(out[..., ::-1])


# ── Finding dates without being told where ───────────────────────────────────
def _text_lines(rgb: np.ndarray, hmin: float, hmax: float, min_glyphs: int,
                min_aspect: float = 0.0, min_width: float = 0.0) -> list[tuple]:
    """Rows of same-height, same-colour glyphs in ``rgb``, at least
    ``min_aspect`` times as wide as they are tall and ``min_width`` px wide.
    Returns [(colour RGB, glyph box (l, t, r, b), glyph count)], best first."""
    k = int(1.6 * hmax) | 1                       # wide enough to wipe the strokes out
    background = cv2.medianBlur(np.ascontiguousarray(rgb), max(3, k))
    lab = cv2.cvtColor(np.ascontiguousarray(rgb), cv2.COLOR_RGB2LAB).astype(np.int16)
    d = lab - cv2.cvtColor(background, cv2.COLOR_RGB2LAB).astype(np.int16)
    standout = ((d ** 2).sum(axis=2) > 30 * 30).astype(np.uint8)
    n, labels, stats, _ = cv2.connectedComponentsWithStats(standout, 8)

    glyphs = []
    for i in range(1, n):
        x, y, w, h, area = (int(v) for v in stats[i])
        # up to 6 heights wide: neighbours can be joined by a scratch or by blur
        if not (hmin <= h <= hmax and 0.12 * h <= w <= 6 * h and area >= 0.12 * w * h):
            continue
        comp = (labels[y:y + h, x:x + w] == i).astype(np.uint8)
        core = cv2.erode(comp, np.ones((3, 3), np.uint8))
        pixels = lab[y:y + h, x:x + w][(core if core.sum() >= 4 else comp) > 0]
        glyphs.append((x, y, w, h, area, np.median(pixels, axis=0)))
    glyphs.sort(key=lambda g: -g[4])

    lines, used = [], set()
    for si, seed in enumerate(glyphs):
        if si in used:
            continue
        x, y, w, h, _area, colour = seed
        left, right, members = x, x + w, [si]
        changed = True
        while changed:
            changed = False
            for gi, (gx, gy, gw, gh, _ga, gc) in enumerate(glyphs):
                if gi in used or gi in members:
                    continue
                same_size = abs(gh - h) <= 0.25 * h and abs(gy - y) <= 0.25 * h
                # glyphs joined to something crossing them (a scratch, a seam):
                # taller, but spanning the line from top to bottom
                spans = gh <= 2.5 * h and gy <= y + 0.25 * h and gy + gh >= y + 0.75 * h
                if not (same_size or spans):
                    continue
                if ((gc - colour) ** 2).sum() > 24 * 24:
                    continue
                if max(gx - right, left - (gx + gw), 0) > 2.4 * h:
                    continue
                members.append(gi)
                left, right = min(left, gx), max(right, gx + gw)
                changed = True
        joined = sum(max(0, round(glyphs[m][2] / (0.62 * h)) - 1) for m in members)
        if len(members) + joined >= min_glyphs and right - left >= max(min_aspect * h, min_width):
            used.update(members)
            median_lab = np.median([glyphs[m][5] for m in members], axis=0)
            rgb_colour = cv2.cvtColor(np.uint8([[median_lab]]), cv2.COLOR_LAB2RGB)[0, 0]
            lines.append((tuple(int(c) for c in rgb_colour), (x, y, x + w, y + h), len(members)))
    lines.sort(key=lambda item: -item[2])
    return lines


def _overlaps(a, b) -> bool:
    return a[0] < b[2] and b[0] < a[2] and a[1] < b[3] and b[1] < a[3]


def _date_like(hit: StampHit, width: int, height: int) -> bool:
    """A camera prints the date short and close to the edge. "2024/10/06
    10:51:33" is some 13 glyph heights wide; a line across most of the photo,
    or one far from the edge, is something in the scene."""
    w, _h = hit.size
    _l, t, _r, b = hit.ink_box
    return 4 * hit.glyph_h <= w <= min(0.6 * width, 16 * hit.glyph_h) \
        and min(t, height - b) <= 0.12 * height


def _alone(hit: StampHit, lines: list) -> bool:
    """A date stands by itself, or with the time next to it. Three or more
    lines of one size and colour are text in the scene: a page, a nameplate."""
    alike = 0
    for other in lines:
        if other is hit or abs(other.glyph_h - hit.glyph_h) > 0.35 * hit.glyph_h:
            continue
        if sum((a - b) ** 2 for a, b in zip(other.color, hit.color)) <= 60 * 60:
            alike += 1
    return alike <= 1


def _same_line(a: StampHit, b: StampHit) -> bool:
    """Found twice. A date printed over text in the scene overlaps that text,
    but is of another colour."""
    return _overlaps(a.box, b.box) and \
        sum((x - y) ** 2 for x, y in zip(a.color, b.color)) <= 60 * 60


def _corner_distance(hit: StampHit, width: int, height: int) -> float:
    l, t, r, b = hit.ink_box
    x, y = (l + r) / 2, (t + b) / 2
    return min(x, width - x) + min(y, height - y)


def detect_auto(rgb: np.ndarray, tolerance: float = DEFAULT_TOLERANCE) -> list[StampHit]:
    """Date-like lines of text near the top or the bottom edge: the ones
    nearest to a corner first, at most ``_MAX_AUTO``."""
    H, W = rgb.shape[:2]
    long_side = max(H, W)
    lines: list[StampHit] = []              # every line of text found, a date or not
    band = int(0.3 * H)
    for top in (H - band, 0):
        strip = rgb[top:top + band]
        f = min(1.0, 1400 / W)              # search on a smaller copy, trace at full size
        small = strip if f == 1.0 else cv2.resize(
            strip, (int(W * f), max(1, int(band * f))), interpolation=cv2.INTER_AREA)
        hmin, hmax = 0.011 * long_side * f, 0.075 * long_side * f
        found = _text_lines(small, max(6, hmin), hmax, 6, 4.0)
        for colour, (l, t, r, b), _count in found[:_MAX_LINES]:
            seed = (int(l / f), int(t / f) + top, int(r / f) + 1, int(b / f) + 1 + top)
            hit = _grow_line(rgb, colour, seed, tolerance)
            if hit is not None and not any(_same_line(hit, other) for other in lines):
                lines.append(hit)
        if H <= 2 * band:                   # the two bands would cover the same rows
            break
    dates = [hit for hit in lines if _date_like(hit, W, H) and _alone(hit, lines)]
    dates.sort(key=lambda hit: _corner_distance(hit, W, H))
    return dates[:_MAX_AUTO]


# ── Areas the user marks ──────────────────────────────────────────────────────
def rect_ref(box, width: int, height: int) -> dict:
    """A marked rectangle, tied to its nearest corner so it can be reused on
    photos of another size."""
    l, t, r, b = box
    right_side = (l + r) / 2 > width / 2
    bottom_side = (t + b) / 2 > height / 2
    return {
        "anchor": ("b" if bottom_side else "t") + ("r" if right_side else "l"),
        "dx": (width - r) if right_side else l,
        "dy": (height - b) if bottom_side else t,
        "w": r - l, "h": b - t, "long_side": max(width, height),
    }


def detect_in_rect(rgb: np.ndarray, box, tolerance: float = DEFAULT_TOLERANCE) -> StampHit | None:
    """What to erase for a rectangle the user marked: just the glyphs when the
    rectangle frames a line of text, otherwise the whole rectangle."""
    H, W = rgb.shape[:2]
    l, t, r, b = (int(v) for v in box)
    l, t, r, b = max(0, l), max(0, t), min(W, r), min(H, b)
    if r - l < 4 or b - t < 4:
        return None
    sub = rgb[t:b, l:r]
    # Text counts only when it is at least a fifth of the rectangle's height,
    # so 220 rows are enough to see it; a larger copy only takes longer.
    f = min(1.0, 1200 / (r - l), 220 / (b - t))
    small = sub if f == 1.0 else cv2.resize(
        sub, (int((r - l) * f), max(1, int((b - t) * f))), interpolation=cv2.INTER_AREA)
    # Text counts only if it fills the rectangle: at least half its width,
    # and what is traced from it must stay about the rectangle's own size.
    for colour, (gl, gt, gr, gb), _count in _text_lines(
            small, max(5, 0.22 * small.shape[0]), small.shape[0], 3,
            min_width=0.5 * small.shape[1]):
        seed = (int(gl / f) + l, int(gt / f) + t, int(gr / f) + 1 + l, int(gb / f) + 1 + t)
        hit = _grow_line(rgb, colour, seed, tolerance)
        if hit is not None and hit.size[1] <= 1.2 * (b - t) \
                and 0.5 * (r - l) <= hit.size[0] <= 2.5 * (r - l):
            return hit
    pad = max(16, min(b - t, 48))
    region = (max(0, l - pad), max(0, t - pad), min(W, r + pad), min(H, b + pad))
    mask = np.zeros((region[3] - region[1], region[2] - region[0]), np.uint8)
    mask[t - region[1]:b - region[1], l - region[0]:r - region[0]] = 255
    return StampHit(box=(l, t, r, b), ink_box=(l, t, r, b), glyph_h=b - t, color=(0, 0, 0),
                    region=region, mask=mask, strokes=False)


# ── One call for the pipeline, with a cache ───────────────────────────────────
_cache: "OrderedDict[tuple, list]" = OrderedDict()
_auto_cache: "OrderedDict[tuple, list]" = OrderedDict()
_cache_bytes = 0


def _hits_bytes(hits) -> int:
    return 64 + sum(h.mask.nbytes + (h.patch.nbytes if h.patch is not None else 0) for h in hits)


def _cache_put(key, hits):
    global _cache_bytes
    _cache[key] = hits
    _cache_bytes += _hits_bytes(hits)
    while _cache_bytes > _CACHE_BYTES and len(_cache) > 1:
        _old_key, old = _cache.popitem(last=False)
        _cache_bytes -= _hits_bytes(old)


def clear_cache():
    global _cache_bytes
    _cache.clear()
    _auto_cache.clear()
    _cache_bytes = 0


def is_active(erase: dict | None) -> bool:
    return bool(erase) and bool(
        erase.get("auto", True) or erase.get("rects") or erase.get("shared_rects"))


def find_and_fill(path, erase: dict | None, load_rgb) -> list[StampHit]:
    """Areas to erase on one photo, each with its repaired patch.

    ``erase``: {"auto": bool, "tolerance": int,
                "excluded": {path: [(x, y), ...]},   found areas the user dropped
                "rects": {path: [rect_ref, ...]},    areas marked on this photo
                "shared_rects": [rect_ref, ...]}     areas marked for every photo
    ``load_rgb()`` returns the photo; it is only called when the answer is not
    cached. Patches are made one after another, so overlapping areas agree.
    """
    if not is_active(erase):
        return []
    path = str(path)
    tolerance = int(erase.get("tolerance", DEFAULT_TOLERANCE))
    auto = bool(erase.get("auto", True))
    excluded = [tuple(p) for p in (erase.get("excluded") or {}).get(path, [])]
    own = (erase.get("rects") or {}).get(path, [])
    shared = erase.get("shared_rects") or []
    try:
        stamp = os.path.getmtime(path)
    except OSError:
        stamp = 0.0
    key = (path, stamp, tolerance, auto, tuple(excluded),
           json.dumps([own, shared], sort_keys=True))
    if key in _cache:
        _cache.move_to_end(key)
        return _cache[key]

    rgb = load_rgb()
    H, W = rgb.shape[:2]
    hits: list[StampHit] = []
    if auto:
        auto_key = (path, stamp, tolerance)
        if auto_key not in _auto_cache:
            _auto_cache[auto_key] = detect_auto(rgb, tolerance)
            while len(_auto_cache) > 512:
                _auto_cache.popitem(last=False)
        for hit in _auto_cache[auto_key]:
            l, t, r, b = hit.box
            if not any(l <= x < r and t <= y < b for x, y in excluded):
                hits.append(replace(hit, kind="auto"))
    for kind, refs in (("manual", own), ("shared", shared)):
        for i, ref in enumerate(refs):
            hit = detect_in_rect(rgb, expected_box(ref, W, H), tolerance)
            if hit is not None:
                hits.append(replace(hit, kind=kind, index=i))

    work = rgb if len(hits) < 2 else rgb.copy()
    for hit in hits:
        hit.patch = fill(work, hit)
        if work is not rgb:
            l, t, r, b = hit.region
            work[t:b, l:r] = hit.patch
    _cache_put(key, hits)
    return hits
