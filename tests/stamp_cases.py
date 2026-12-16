"""Photos with a camera-style date printed on them, for the eraser tests."""

import io

import cv2
import numpy as np
from PIL import Image, ImageDraw

from app.core.imaging import resolve_font

ORANGE = (255, 150, 20)


def surface(width=1600, height=1200, seed=3):
    """A grainy painted surface with blotches and scratches."""
    rng = np.random.default_rng(seed)

    def octave(scale, amp):
        small = rng.random((height // scale + 2, width // scale + 2)).astype(np.float32)
        return cv2.resize(small, (width, height), interpolation=cv2.INTER_CUBIC) * amp

    n = sum(octave(s, a) for s, a in ((200, 1.0), (50, 0.6), (12, 0.4), (3, 0.3)))
    n = (n - n.min()) / (n.max() - n.min())
    img = np.zeros((height, width, 3), np.float32)
    img[..., 0] = 70 + 90 * n            # a grey-blue paint going lighter
    img[..., 1] = 90 + 80 * n
    img[..., 2] = 110 + 70 * n
    for _ in range(120):
        x1, y1 = int(rng.integers(0, width)), int(rng.integers(0, height))
        angle, length = rng.normal(0.2, 0.5), int(rng.integers(40, 300))
        x2, y2 = int(x1 + length * np.cos(angle)), int(y1 + length * np.sin(angle))
        c = float(rng.integers(40, 220))
        cv2.line(img, (x1, y1), (x2, y2), (c, c, c), int(rng.integers(1, 3)), cv2.LINE_AA)
    img += rng.normal(0, 5, img.shape)
    return Image.fromarray(np.clip(img, 0, 255).astype(np.uint8))


def jpeg(img, quality=85):
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=quality)
    return Image.open(io.BytesIO(buf.getvalue())).convert("RGB")


def stamped(base, text="2024/10/06 10:51", color=ORANGE, size_pct=3.2, margin=(40, 36)):
    """(photo with the date as a camera would save it, the same photo without it,
    box of the visible glyphs (l, t, r, b), a point on a glyph)."""
    img = base.copy()
    draw = ImageDraw.Draw(img)
    font = resolve_font("Arial Bold", base.width * size_pct / 100)
    l, t, r, b = draw.textbbox((0, 0), text, font=font)
    x, y = base.width - margin[0] - r, base.height - margin[1] - b
    draw.text((x, y), text, font=font, fill=color)
    with_date, clean = jpeg(img), jpeg(base)
    diff = np.abs(np.asarray(with_date).astype(int) - np.asarray(clean).astype(int)).sum(2)
    glyphs = diff > 150
    ys, xs = np.nonzero(glyphs)          # the font's own box is wider than what is drawn
    box = (int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1)
    core = cv2.erode(glyphs.astype(np.uint8), np.ones((5, 5), np.uint8))
    ys, xs = np.nonzero(core)
    i = len(xs) // 3
    return with_date, clean, box, (int(xs[i]), int(ys[i]))


def psnr(a, b, box):
    l, t, r, b_ = box
    x = np.asarray(a)[t:b_, l:r].astype(float)
    y = np.asarray(b)[t:b_, l:r].astype(float)
    mse = ((x - y) ** 2).mean()
    return 99.0 if mse == 0 else 10 * np.log10(255 ** 2 / mse)


def with_text_all_over(base, size_pct=1.6, color=(25, 25, 25), seed=7):
    """The photo with lines of words across it from top to bottom, as on a
    nameplate, a notice or a page."""
    rng = np.random.default_rng(seed)
    img = base.copy()
    draw = ImageDraw.Draw(img)
    size = base.width * size_pct / 100
    font = resolve_font("Arial Bold", size)
    words = "SAFETY FIRST NO SMOKING PUMP ROOM VALVE 12 TANK 4P SWL 25T 2019 INSPECTED".split()
    y = size
    while y < base.height - 2 * size:
        x = size
        while x < base.width * 0.9:
            word = words[int(rng.integers(len(words)))]
            draw.text((x, y), word, font=font, fill=color)
            x += draw.textlength(word + " ", font=font)
        y += 1.6 * size
    return img


def with_rows_of_bolts(base, step_pct=2.6, color=(35, 35, 40)):
    img = base.copy()
    draw = ImageDraw.Draw(img)
    step = int(base.width * step_pct / 100)
    r = step // 3
    for y in range(step, base.height - step, step):
        for x in range(step, base.width - step, step):
            draw.ellipse((x - r, y - r, x + r, y + r), fill=color)
    return img
