"""Image operations shared by every section of the app.

Pure Pillow, no Qt: the Photos section, the Excel export and the live preview
all call the same functions, so a photo looks the same wherever it goes.

Settings travel as a plain dict (see ``DEFAULTS`` for every key).
"""

from __future__ import annotations

import os
import platform
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont, ImageOps

SUPPORTED_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}

# (label, strftime pattern, uppercase the result)
DATE_FORMATS = [
    ("2024/10/06 (YYYY/MM/DD)",             "%Y/%m/%d",           False),
    ("06/10/2024 (DD/MM/YYYY)",             "%d/%m/%Y",           False),
    ("10/06/2024 (MM/DD/YYYY)",             "%m/%d/%Y",           False),
    ("2024-10-06 (ISO)",                    "%Y-%m-%d",           False),
    ("06.10.2024 (DD.MM.YYYY)",             "%d.%m.%Y",           False),
    ("13/JAN/2025 (DD/MMM/YYYY)",           "%d/%b/%Y",           True),
    ("13-Jan-2025 (DD-MMM-YYYY)",           "%d-%b-%Y",           False),
    ("Jan 13, 2025",                        "%b %d, %Y",          False),
    ("September 13, 2024",                  "%B %d, %Y",          False),
    ("13 September 2024",                   "%d %B %Y",           False),
    ("September 13, 2024 10:51 AM",         "%B %d, %Y %I:%M %p", False),
    ("2024-10-06 10:51 (ISO + time)",       "%Y-%m-%d %H:%M",     False),
    ("06.10.2024 10:51 (DD.MM.YYYY + time)", "%d.%m.%Y %H:%M",    False),
]

POSITIONS = [
    "Bottom-right", "Bottom-left", "Bottom-center",
    "Top-right", "Top-left", "Top-center",
    "Center",
]

# Font family -> file names to try, most specific first.
FONTS = {
    "Arial": ["arial.ttf", "Arial.ttf", "/System/Library/Fonts/Supplemental/Arial.ttf",
              "/Library/Fonts/Arial.ttf"],
    "Arial Bold": ["arialbd.ttf", "Arial Bold.ttf",
                   "/System/Library/Fonts/Supplemental/Arial Bold.ttf"],
    "Courier New": ["cour.ttf", "Courier New.ttf",
                    "/System/Library/Fonts/Supplemental/Courier New.ttf"],
    "Times New Roman": ["times.ttf", "Times New Roman.ttf",
                        "/System/Library/Fonts/Supplemental/Times New Roman.ttf"],
    "Verdana": ["verdana.ttf", "Verdana.ttf",
                "/System/Library/Fonts/Supplemental/Verdana.ttf"],
}
_FALLBACK_FONTS = [
    "arial.ttf", "Arial.ttf", "/System/Library/Fonts/Helvetica.ttc",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "DejaVuSans.ttf",
]

OUTPUT_FORMATS = {"same": None, "jpeg": "JPEG", "png": "PNG", "webp": "WEBP"}
_FORMAT_EXT = {"JPEG": ".jpg", "PNG": ".png", "WEBP": ".webp", "BMP": ".bmp", "TIFF": ".tif"}

DEFAULTS = {
    # crop — (w, h) ratio or None
    "crop_ratio": None,
    # resize — "none" | "long_side" | "percent" | "exact"
    "resize_mode": "none",
    "resize_long_side": 1920,
    "resize_percent": 100,
    "resize_w": 1920,
    "resize_h": 1080,
    "resize_keep_aspect": True,
    # erase printed dates — None, or the settings of stamp_eraser.find_and_fill
    "erase": None,
    # stamp — "none" | "date" | "image"
    "watermark_mode": "none",
    "wm_match_erased": False,    # new date in place of the erased one: its spot, size and colour
    "wm_date_source": "fixed",   # "fixed" | "taken" (each photo's own date) | "file" (the dates set below)
    "wm_date_dt": None,
    "wm_date_format_index": 0,
    "wm_color": (255, 255, 255),
    "wm_font": "Arial",
    "wm_font_size_pct": 5,       # % of image width
    "wm_position": "Bottom-right",
    "wm_shadow": False,
    "wm_opacity": 100,
    "wm_margin": 20,             # px in the final image
    "wm_image_path": "",
    "wm_image_size_pct": 15,     # % of image width
    # file dates — "keep" (copy from the source file) | "set"
    "date_mode": "keep",
    "created_dt": None,
    "modified_dt": None,
    "write_exif": False,
    # output — "same" | "jpeg" | "png" | "webp"
    "out_format": "same",
    "jpeg_quality": 92,
}


def with_defaults(cfg: dict | None) -> dict:
    out = dict(DEFAULTS)
    if cfg:
        out.update(cfg)
    return out


def is_supported(path) -> bool:
    return Path(path).suffix.lower() in SUPPORTED_EXT


def format_date(dt: datetime, fmt_index: int) -> str:
    if not 0 <= fmt_index < len(DATE_FORMATS):
        fmt_index = 0
    _label, pattern, upper = DATE_FORMATS[fmt_index]
    text = dt.strftime(pattern)
    return text.upper() if upper else text


# ── Loading ───────────────────────────────────────────────────────────────────
@dataclass
class SourceInfo:
    """What must survive from the original file into the saved one."""
    format: str = "JPEG"
    exif: Image.Exif | None = None
    icc_profile: bytes | None = None


def open_image(path, max_side: int | None = None) -> tuple[Image.Image, SourceInfo]:
    """Open a photo the way a viewer shows it.

    The camera's rotation flag is applied to the pixels (and cleared from the
    kept EXIF), so a portrait phone photo stays portrait through every step.
    ``max_side`` asks the JPEG decoder for a smaller image — for previews.
    """
    img = Image.open(path)
    fmt = (img.format or "JPEG").upper()
    if fmt == "MPO":            # multi-picture JPEG from some phones/cameras
        fmt = "JPEG"
    if max_side and fmt == "JPEG":
        img.draft("RGB", (max_side, max_side))
    icc = img.info.get("icc_profile")
    img = ImageOps.exif_transpose(img)
    try:
        exif = img.getexif()
    except Exception:
        exif = None
    if img.mode not in ("RGB", "RGBA"):
        has_alpha = "A" in img.mode or "transparency" in img.info
        img = img.convert("RGBA" if has_alpha else "RGB")
    if max_side and max(img.size) > max_side:
        img.thumbnail((max_side, max_side), Image.LANCZOS)
    return img, SourceInfo(format=fmt, exif=exif, icc_profile=icc)


def image_size(path) -> tuple[int, int]:
    """Upright (width, height) without decoding the pixels."""
    with Image.open(path) as img:
        w, h = img.size
        try:
            if img.getexif().get(0x0112) in (5, 6, 7, 8):
                w, h = h, w
        except Exception:
            pass
        return w, h


# ── Geometry ──────────────────────────────────────────────────────────────────
def crop_box(w: int, h: int, ratio) -> tuple[int, int, int, int]:
    """Centered box of the given (w, h) ratio inside a w×h image."""
    if not ratio or not ratio[0] or not ratio[1] or not w or not h:
        return 0, 0, w, h
    target = ratio[0] / ratio[1]
    if w / h > target:
        new_w = max(1, int(h * target))
        left = (w - new_w) // 2
        return left, 0, left + new_w, h
    new_h = max(1, int(w / target))
    top = (h - new_h) // 2
    return 0, top, w, top + new_h


def crop_center(img: Image.Image, ratio) -> Image.Image:
    box = crop_box(img.width, img.height, ratio)
    if box == (0, 0, img.width, img.height):
        return img
    return img.crop(box)


def resized_size(w: int, h: int, cfg: dict) -> tuple[int, int]:
    """Size after the resize step of ``cfg`` for a w×h image."""
    mode = cfg.get("resize_mode", "none")
    if mode == "none" or not w or not h:
        return w, h
    if mode == "long_side":
        k = int(cfg.get("resize_long_side", 1920)) / max(w, h)
    elif mode == "percent":
        k = int(cfg.get("resize_percent", 100)) / 100
    elif mode == "exact":
        tw = int(cfg.get("resize_w", w))
        th = int(cfg.get("resize_h", h))
        if not cfg.get("resize_keep_aspect", True):
            return max(1, tw), max(1, th)
        k = min(tw / w, th / h)
    else:
        return w, h
    return max(1, round(w * k)), max(1, round(h * k))


def final_size(w: int, h: int, cfg: dict) -> tuple[int, int]:
    """Size of the saved image for a w×h source: crop, then resize."""
    l, t, r, b = crop_box(w, h, cfg.get("crop_ratio"))
    return resized_size(r - l, b - t, cfg)


def resize(img: Image.Image, cfg: dict) -> Image.Image:
    size = resized_size(img.width, img.height, cfg)
    if size == img.size:
        return img
    return img.resize(size, Image.LANCZOS)


def fit_within(img: Image.Image, max_w: int | None, max_h: int | None) -> Image.Image:
    """Shrink (never enlarge) to fit a width and/or height limit."""
    if not max_w and not max_h:
        return img
    w, h = img.size
    k = min(x for x in ((max_w / w) if max_w else None, (max_h / h) if max_h else None)
            if x is not None)
    if k >= 1:
        return img
    return img.resize((max(1, int(w * k)), max(1, int(h * k))), Image.LANCZOS)


# ── Stamps ────────────────────────────────────────────────────────────────────
def resolve_font(family: str, size: int):
    size = max(6, int(size))
    for name in FONTS.get(family, [family, f"{family}.ttf"]) + _FALLBACK_FONTS:
        try:
            return ImageFont.truetype(name, size)
        except Exception:
            continue
    try:
        return ImageFont.load_default(size)
    except TypeError:               # Pillow < 10.1 has no sized default
        return ImageFont.load_default()


def _anchor_xy(img_w, img_h, w, h, position, margin):
    pos = (position or "").lower()
    if "bottom" in pos:
        y = img_h - h - margin
    elif "top" in pos:
        y = margin
    else:
        y = (img_h - h) // 2
    if "right" in pos:
        x = img_w - w - margin
    elif "left" in pos:
        x = margin
    else:
        x = (img_w - w) // 2
    return int(x), int(y)


def _text_tile(text, font, color, alpha, shadow: bool):
    """The text on a transparent tile trimmed to its ink, so positions are
    measured from what is actually visible, not from the font's line box."""
    probe = ImageDraw.Draw(Image.new("RGBA", (1, 1)))
    left, top, right, bottom = probe.textbbox((0, 0), text, font=font)
    off = max(1, round(getattr(font, "size", 24) / 24)) if shadow else 0
    pad = off + 4
    tile = Image.new("RGBA", (right - left + 2 * pad, bottom - top + 2 * pad), (0, 0, 0, 0))
    draw = ImageDraw.Draw(tile)
    origin = (pad - left, pad - top)
    for dx, dy in ((-off, 0), (off, 0), (0, -off), (0, off)) if off else ():
        draw.text((origin[0] + dx, origin[1] + dy), text, font=font, fill=(0, 0, 0, alpha))
    draw.text(origin, text, font=font, fill=(*color, alpha))
    ink = tile.getbbox()
    return tile.crop(ink) if ink else None


def _paste_tile(img, tile, x, y):
    base = img if img.mode == "RGBA" else img.convert("RGBA")
    layer = Image.new("RGBA", base.size, (0, 0, 0, 0))
    layer.paste(tile, (int(round(x)), int(round(y))))
    out = Image.alpha_composite(base, layer)
    return out if img.mode == "RGBA" else out.convert("RGB")


def stamp_text(img, text, cfg, px_scale: float = 1.0, place=None):
    """Draw ``text`` on the image. ``px_scale`` shrinks pixel settings for a
    preview that is smaller than the final image.

    ``place`` = ((l, t, r, b), colour): put the text where an erased date was —
    same height, same colour, against the same side of the photo.
    """
    if not text:
        return img
    alpha = max(0, min(255, int(int(cfg.get("wm_opacity", 100)) * 255 / 100)))
    family = cfg.get("wm_font", "Arial")
    shadow = bool(cfg.get("wm_shadow"))

    if place is not None:
        (l, t, r, b), color = place
        target = max(4.0, b - t)
        size = target * 1.4
        tile = None
        for _ in range(3):              # settle the font size on the old glyph height
            tile = _text_tile(text, resolve_font(family, size), tuple(color)[:3], alpha, shadow)
            if tile is None or abs(tile.height - target) <= 1:
                break
            size *= target / tile.height
        if tile is None:
            return img
        x = r - tile.width if (l + r) / 2 > img.width / 2 else l
        return _paste_tile(img, tile, x, b - tile.height)

    color = tuple(cfg.get("wm_color", (255, 255, 255)))[:3]
    font = resolve_font(family, img.width * int(cfg.get("wm_font_size_pct", 5)) / 100)
    margin = int(round(int(cfg.get("wm_margin", 20)) * px_scale))
    tile = _text_tile(text, font, color, alpha, shadow)
    if tile is None:
        return img
    x, y = _anchor_xy(img.width, img.height, tile.width, tile.height,
                      cfg.get("wm_position"), margin)
    return _paste_tile(img, tile, x, y)


def stamp_image(img, cfg, px_scale: float = 1.0):
    path = cfg.get("wm_image_path", "")
    if not path or not os.path.exists(path):
        return img
    try:
        mark = Image.open(path).convert("RGBA")
    except Exception:
        return img
    target_w = max(1, int(img.width * int(cfg.get("wm_image_size_pct", 15)) / 100))
    target_h = max(1, int(mark.height * target_w / mark.width))
    mark = mark.resize((target_w, target_h), Image.LANCZOS)
    opacity = int(cfg.get("wm_opacity", 100))
    if opacity < 100:
        mark.putalpha(mark.getchannel("A").point(lambda v: int(v * opacity / 100)))
    margin = int(round(int(cfg.get("wm_margin", 20)) * px_scale))
    x, y = _anchor_xy(img.width, img.height, mark.width, mark.height,
                      cfg.get("wm_position"), margin)
    base = img if img.mode == "RGBA" else img.convert("RGBA")
    layer = Image.new("RGBA", base.size, (0, 0, 0, 0))
    layer.paste(mark, (x, y), mark)
    out = Image.alpha_composite(base, layer)
    return out if img.mode == "RGBA" else out.convert("RGB")


def date_taken(path, exif: Image.Exif | None = None) -> datetime:
    """When the photo was shot: EXIF date, else the file's modification time."""
    try:
        if exif is None:
            with Image.open(path) as img:
                exif = img.getexif()
        raw = exif.get_ifd(0x8769).get(0x9003) or exif.get(0x0132)   # DateTimeOriginal, DateTime
        if raw:
            return datetime.strptime(str(raw).strip("\x00 ")[:19], "%Y:%m:%d %H:%M:%S")
    except Exception:
        pass
    try:
        return datetime.fromtimestamp(os.path.getmtime(path))
    except OSError:
        return datetime.now()


def stamp_datetime(cfg: dict, taken: datetime | None) -> datetime:
    """The date a date stamp shows for one photo."""
    source = cfg.get("wm_date_source", "fixed")
    if source == "file" and cfg.get("date_mode") == "set" and cfg.get("created_dt"):
        return cfg["created_dt"]
    if source in ("taken", "file") and taken is not None:
        return taken
    return cfg.get("wm_date_dt") or taken or datetime.now()


def apply_stamp(img, cfg, px_scale: float = 1.0, taken: datetime | None = None, place=None):
    mode = cfg.get("watermark_mode", "none")
    if mode == "date":
        dt = stamp_datetime(cfg, taken)
        return stamp_text(img, format_date(dt, int(cfg.get("wm_date_format_index", 0))),
                          cfg, px_scale, place if cfg.get("wm_match_erased") else None)
    if mode == "image":
        return stamp_image(img, cfg, px_scale)
    return img


# ── Erasing printed dates ─────────────────────────────────────────────────────
def erase_hits(path, cfg: dict, img: Image.Image | None = None) -> list:
    """Areas to erase on this photo with their repaired patches (see
    stamp_eraser). ``img`` is the upright full-size photo if already open."""
    erase = cfg.get("erase")
    if not erase:
        return []
    import numpy as np
    from app.core import stamp_eraser
    if not stamp_eraser.is_active(erase):
        return []

    def load():
        full = img if img is not None else open_image(path)[0]
        return np.asarray(full.convert("RGB"))

    return stamp_eraser.find_and_fill(path, erase, load)


def paste_hits(img: Image.Image, hits, scale: float = 1.0) -> Image.Image:
    """Put the repaired patches into the photo (``scale`` < 1 for a preview).
    Only the erased pixels are replaced."""
    for hit in hits:
        l, t, r, b = hit.region
        patch, mask = Image.fromarray(hit.patch), Image.fromarray(hit.mask)
        if scale != 1.0:
            size = (max(1, round((r - l) * scale)), max(1, round((b - t) * scale)))
            patch, mask = patch.resize(size, Image.LANCZOS), mask.resize(size, Image.LANCZOS)
        img.paste(patch, (round(l * scale), round(t * scale)), mask)
    return img


def match_place(hits, src_w: int, src_h: int, cfg: dict, scale: float = 1.0):
    """Where a new date goes to take the place of the erased one, in the
    coordinates of the final image times ``scale``; None if there is no erased
    date or the crop removes its spot."""
    hit = next((h for h in hits if h.strokes), None)
    if hit is None:
        return None
    cl, ct, cr, cb = crop_box(src_w, src_h, cfg.get("crop_ratio"))
    l, t, r, b = hit.ink_box
    if l < cl or t < ct or r > cr or b > cb:
        return None
    fw, fh = resized_size(cr - cl, cb - ct, cfg)
    sx, sy = fw / (cr - cl) * scale, fh / (cb - ct) * scale
    return ((l - cl) * sx, (t - ct) * sy, (r - cl) * sx, (b - ct) * sy), hit.color


# ── Pipelines ─────────────────────────────────────────────────────────────────
def process_image(img: Image.Image, cfg: dict, taken: datetime | None = None,
                  hits=()) -> Image.Image:
    """Full-quality result: erase → crop → resize → stamp."""
    src_w, src_h = img.size
    img = paste_hits(img, hits)
    img = crop_center(img, cfg.get("crop_ratio"))
    img = resize(img, cfg)
    return apply_stamp(img, cfg, taken=taken, place=match_place(hits, src_w, src_h, cfg))


def _area_list(hits) -> list[dict]:
    return [{"box": h.box, "kind": h.kind, "index": h.index, "strokes": h.strokes} for h in hits]


def _labelled(img: Image.Image, text: str) -> Image.Image:
    draw = ImageDraw.Draw(img)
    font = resolve_font("Arial", max(13, img.height * 0.09))
    l, t, r, b = draw.textbbox((0, 0), text, font=font)
    draw.rectangle((0, 0, r - l + 16, b - t + 12), fill=(0, 0, 0))
    draw.text((8 - l, 6 - t), text, font=font, fill=(255, 255, 255))
    return img


def render_loupe(path, cfg: dict):
    """The erased date up close: the photo before, above the photo after.
    None when nothing is erased on this photo."""
    full, info = open_image(path)
    hits = erase_hits(path, cfg, full)
    if not hits:
        return None
    hit = hits[0]
    l, t, r, b = hit.ink_box
    pad_x, pad_y = max(60, int(2.5 * hit.glyph_h)), max(40, int(1.6 * hit.glyph_h))
    if not hit.strokes:
        pad_x, pad_y = max(60, (r - l) // 3), max(40, (b - t) // 2)
    area = (max(0, l - pad_x), max(0, t - pad_y), min(full.width, r + pad_x), min(full.height, b + pad_y))
    before = full.convert("RGB").crop(area)
    after = paste_hits(full.copy(), hits)
    out_w, out_h = final_size(full.width, full.height, cfg)
    cl, ct, cr, cb = crop_box(full.width, full.height, cfg.get("crop_ratio"))
    if (cl, ct, cr, cb) == (0, 0, full.width, full.height):
        # same framing as the result, so the new stamp can be shown too
        k = full.width / out_w
        place = match_place(hits, full.width, full.height, cfg, scale=k)
        after = apply_stamp(after, cfg, k, taken=date_taken(path, info.exif), place=place)
    after = after.convert("RGB").crop(area)
    gap = 6
    sheet = Image.new("RGB", (before.width, before.height * 2 + gap), (128, 128, 128))
    sheet.paste(_labelled(before, "Before"), (0, 0))
    sheet.paste(_labelled(after, "After"), (0, before.height + gap))
    return sheet


def render_preview(path, cfg: dict, max_side: int = 1400, mode: str = "result"):
    """Fast look-alike of ``process_file`` for the screen.

    Returns (image, size the saved file will have, meta). The stamp is drawn at
    preview scale, so its proportions match the final image. ``mode``:
    "result", "original" (the untouched photo) or "loupe" (the erased date up
    close, before above after). ``meta`` tells the view what it is showing:
    "src_size", "view_box" (the part of the original in the image, or None)
    and "areas" (what is erased on this photo).
    """
    full_w, full_h = image_size(path)
    out_w, out_h = final_size(full_w, full_h, cfg)
    hits = erase_hits(path, cfg)
    meta = {"src_size": (full_w, full_h), "areas": _area_list(hits), "view_box": None}

    if mode == "loupe" and hits:
        sheet = render_loupe(path, cfg)
        if sheet is not None:
            return sheet, (out_w, out_h), meta
    img, info = open_image(path, max_side=max_side)
    if mode == "original":
        meta["view_box"] = (0, 0, full_w, full_h)
        return img, (full_w, full_h), meta

    img = paste_hits(img, hits, scale=img.width / full_w)
    meta["view_box"] = crop_box(full_w, full_h, cfg.get("crop_ratio"))
    img = crop_center(img, cfg.get("crop_ratio"))
    # The preview can't show more pixels than the result will have.
    limit = min(max_side, max(out_w, out_h))
    if max(img.size) > limit:
        k = limit / max(img.size)
        img = img.resize((max(1, round(img.width * k)), max(1, round(img.height * k))),
                         Image.LANCZOS)
    if cfg.get("resize_mode") == "exact" and not cfg.get("resize_keep_aspect", True):
        k = min(img.width / out_w, img.height / out_h)
        img = img.resize((max(1, round(out_w * k)), max(1, round(out_h * k))), Image.LANCZOS)
    px_scale = img.width / out_w if out_w else 1.0
    place = match_place(hits, full_w, full_h, cfg, scale=px_scale)
    img = apply_stamp(img, cfg, px_scale, taken=date_taken(path, info.exif), place=place)
    return img, (out_w, out_h), meta


def output_path(src, out_dir, cfg: dict) -> Path:
    """Where ``src`` is written: ``out_dir`` (or next to itself when None),
    with the extension of the chosen output format."""
    src = Path(src)
    folder = Path(out_dir) if out_dir else src.parent
    fmt = OUTPUT_FORMATS.get(cfg.get("out_format", "same"))
    name = src.stem + _FORMAT_EXT[fmt] if fmt else src.name
    return folder / name


def save_image(img: Image.Image, dst, info: SourceInfo, cfg: dict) -> None:
    fmt = OUTPUT_FORMATS.get(cfg.get("out_format", "same")) or info.format
    if fmt not in ("JPEG", "PNG", "WEBP", "BMP", "TIFF"):
        fmt = "JPEG"
    kwargs = {}
    if fmt in ("JPEG", "BMP") and img.mode != "RGB":
        if img.mode == "RGBA":      # flatten transparency onto white
            flat = Image.new("RGB", img.size, (255, 255, 255))
            flat.paste(img, mask=img.getchannel("A"))
            img = flat
        else:
            img = img.convert("RGB")
    if fmt == "JPEG":
        kwargs.update(quality=int(cfg.get("jpeg_quality", 92)), optimize=True)
    elif fmt == "WEBP":
        kwargs.update(quality=int(cfg.get("jpeg_quality", 92)))
    elif fmt == "PNG":
        kwargs.update(optimize=True)
    if fmt in ("JPEG", "PNG", "WEBP", "TIFF"):
        if info.exif is not None and len(info.exif):
            try:
                kwargs["exif"] = info.exif.tobytes()
            except Exception:
                pass
        if info.icc_profile:
            kwargs["icc_profile"] = info.icc_profile
    dst = Path(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    img.save(dst, format=fmt, **kwargs)


def _file_times(path) -> tuple[float, float, float | None]:
    st = os.stat(path)
    created = getattr(st, "st_birthtime", None)
    if created is None and platform.system() == "Windows":
        created = st.st_ctime
    return st.st_atime, st.st_mtime, created


def _set_windows_created(path, ts: float) -> None:
    import pywintypes  # type: ignore
    import win32con    # type: ignore
    import win32file   # type: ignore
    handle = win32file.CreateFile(
        str(path), win32con.GENERIC_WRITE,
        win32con.FILE_SHARE_READ | win32con.FILE_SHARE_WRITE,
        None, win32con.OPEN_EXISTING, 0, None,
    )
    try:
        win32file.SetFileTime(handle, pywintypes.Time(ts), None, None)
    finally:
        handle.close()


def _write_exif_dates(path, dt: datetime) -> None:
    if Path(path).suffix.lower() not in (".jpg", ".jpeg", ".tif", ".tiff"):
        return
    import piexif  # type: ignore
    stamp = dt.strftime("%Y:%m:%d %H:%M:%S").encode("ascii")
    try:
        data = piexif.load(str(path))
    except Exception:
        data = {"0th": {}, "Exif": {}, "GPS": {}, "1st": {}, "thumbnail": None}
    data.setdefault("0th", {})[piexif.ImageIFD.DateTime] = stamp
    data.setdefault("Exif", {})[piexif.ExifIFD.DateTimeOriginal] = stamp
    data["Exif"][piexif.ExifIFD.DateTimeDigitized] = stamp
    piexif.insert(piexif.dump(data), str(path))


def apply_file_dates(dst, cfg: dict, source_times=None) -> None:
    """Set the saved file's dates.

    "keep": the dates the source file had (``source_times`` from before the
    save — the source may be the very file that was just overwritten).
    "set": the dates chosen in the settings; optionally the EXIF dates too.
    Creation date can only be changed on Windows.
    """
    if cfg.get("date_mode", "keep") == "set":
        created, modified = cfg.get("created_dt"), cfg.get("modified_dt")
        if cfg.get("write_exif") and created is not None:
            try:
                _write_exif_dates(dst, created)
            except Exception:
                pass
        created_ts = created.timestamp() if created else None
        modified_ts = modified.timestamp() if modified else None
        access_ts = modified_ts
    elif source_times:
        access_ts, modified_ts, created_ts = source_times
    else:
        return
    if created_ts is not None and platform.system() == "Windows":
        try:
            _set_windows_created(dst, created_ts)
        except Exception:
            pass
    if modified_ts is not None:
        try:
            os.utime(dst, (access_ts or modified_ts, modified_ts))
        except Exception:
            pass


def process_file(src, dst, cfg: dict) -> dict:
    """Read ``src``, apply every enabled step, write ``dst`` (may equal ``src``).
    Returns {"erase_wanted": bool, "erased": number of areas erased}."""
    cfg = with_defaults(cfg)
    times = _file_times(src)
    img, info = open_image(src)
    hits = erase_hits(src, cfg, img)
    img = process_image(img, cfg, taken=date_taken(src, info.exif), hits=hits)
    save_image(img, dst, info, cfg)
    apply_file_dates(dst, cfg, source_times=times)
    return {"erase_wanted": bool(cfg.get("erase")), "erased": len(hits)}


def estimate_size(path, max_w, max_h):
    """(file size MB, rough size MB once embedded at the limits, width, height)."""
    size_mb = os.path.getsize(path) / (1024 * 1024)
    try:
        w, h = image_size(path)
    except Exception:
        return size_mb, size_mb, 0, 0
    if not max_w and not max_h:
        return size_mb, size_mb, w, h
    k = min(x for x in ((max_w / w) if max_w else None, (max_h / h) if max_h else None)
            if x is not None)
    if k >= 1:                  # nothing to shrink — about the size it has now
        return size_mb, size_mb, w, h
    estimate = int(w * k) * int(h * k) * 0.5 / (1024 * 1024)
    return size_mb, min(size_mb, estimate), w, h
