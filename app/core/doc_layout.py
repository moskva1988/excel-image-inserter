"""Where everything goes on the pages of a Word document.

One plan serves both the Word writer and the on-screen preview, so the
preview shows the pages the way the file is built: a grid of photos with
captions, a title on the first page and a heading before every group.

The writer puts every page break itself and gives every row an exact height,
so Word has nothing left to decide and the pages come out as planned.

All sizes are points (1/72 inch); positions are measured from the top-left
corner of the page.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

CM = 72 / 2.54
PAGE_SIZES = {"A4": (595.3, 841.9), "Letter": (612.0, 792.0)}

TITLE_H = 30.0          # the document title on the first page
HEADING_H = 24.0        # a group heading
SPACER_H = 2.0          # the tiny paragraph Word needs before a table
TAIL_H = 4.0            # kept free at the bottom so nothing spills to a blank page
CELL_PAD_X = 4.0        # around the photo inside its cell
CELL_PAD_Y = 3.0
CAPTION_LINE = 1.45     # caption height in lines of its font size

CAPTIONS = [
    ("None", "none"),
    ("Photo number", "number"),
    ("File name", "name"),
    ("Number and file name", "number_name"),
    ("Date taken", "date"),
]


@dataclass
class PhotoBox:
    path: str
    index: int              # 1-based number of the photo in the document
    page: int               # 0-based
    row: int                # row and column inside its table
    col: int
    cell: tuple             # (x, y, w, h) of the table cell
    rect: tuple             # (x, y, w, h) of the picture itself
    caption: str
    caption_rect: tuple | None
    crop: tuple | None      # aspect (w, h) the photo is cropped to, or None


@dataclass
class TextLine:
    page: int
    text: str
    kind: str               # "title" | "heading"
    rect: tuple


@dataclass
class TableBlock:
    """Consecutive photo rows on one page: one table in the document."""
    page: int
    top: float
    lead: str               # what stands right above it: "title", "heading" or "spacer"
    rows: list = field(default_factory=list)     # each row: list of PhotoBox


@dataclass
class DocPlan:
    page_w: float
    page_h: float
    margins: tuple          # left, top, right, bottom
    cols: int
    row_h: float
    cell_w: float
    caption_h: float
    photos: list = field(default_factory=list)
    texts: list = field(default_factory=list)
    blocks: list = field(default_factory=list)
    sequence: list = field(default_factory=list)    # TextLine and TableBlock, in document order
    pages: int = 1
    # Filled by the writer, for a document that existed before. Positions are
    # counted among the top-level items of the finished document's body.
    inserted: list = field(default_factory=list)    # every item the writer added
    anchored: dict = field(default_factory=dict)    # a table of photos put under a paragraph ->
    #                                                 that paragraph's position in the original


def page_size(p: dict) -> tuple[float, float]:
    """Page width and height for the settings (or the document's own page)."""
    if p.get("page_w") and p.get("page_h"):
        return float(p["page_w"]), float(p["page_h"])
    w, h = PAGE_SIZES.get(p.get("page", "A4"), PAGE_SIZES["A4"])
    return (h, w) if p.get("landscape") else (w, h)


def margins(p: dict) -> tuple[float, float, float, float]:
    if p.get("margins"):
        return tuple(float(m) for m in p["margins"])
    m = float(p.get("margin_cm", 2.0)) * CM
    return m, m, m, m


def caption_for(kind: str, path: str, index: int, taken: datetime | None) -> str:
    name = Path(path).stem
    if kind == "number":
        return f"Photo {index}"
    if kind == "name":
        return name
    if kind == "number_name":
        return f"{index}. {name}"
    if kind == "date":
        return taken.strftime("%d.%m.%Y") if taken else ""
    return ""


def photo_frame(p: dict) -> tuple[int, float, float, float, float]:
    """For photos put under a paragraph of an existing document: (columns,
    cell width, picture width, picture height, caption height). The same
    Columns and Rows settings as for the new pages, so the photos come out
    the same size in both places."""
    page_w, page_h = page_size(p)
    ml, mt, mr, mb = margins(p)
    cols, rows = max(1, int(p.get("cols", 2))), max(1, int(p.get("rows", 3)))
    caption_h = float(p.get("caption_pt", 9)) * CAPTION_LINE if p.get("caption", "none") != "none" else 0.0
    row_h = max(20.0, (page_h - mt - mb - SPACER_H - TAIL_H) / rows)
    cell_w = (page_w - ml - mr) / cols
    return cols, cell_w, cell_w - 2 * CELL_PAD_X, max(12.0, row_h - caption_h - 2 * CELL_PAD_Y), caption_h


def _fit(box_w: float, box_h: float, img_w: float, img_h: float) -> tuple[float, float]:
    if img_w <= 0 or img_h <= 0:
        return box_w, box_h
    k = min(box_w / img_w, box_h / img_h)
    return img_w * k, img_h * k


def plan_document(p: dict, image_size, date_taken=None) -> DocPlan:
    """Lay the photo groups out on pages.

    ``image_size(path)`` gives a photo's upright pixel size; ``date_taken(path)``
    its date for date captions. Settings: page / landscape / margin_cm (or
    page_w, page_h, margins of an existing document), cols, rows (per page),
    fill (crop photos to fill their frame), caption, caption_pt, title,
    use_groups, groups, first_number (of the first photo, when others stand
    earlier in the document).
    """
    page_w, page_h = page_size(p)
    ml, mt, mr, mb = margins(p)
    usable_w, usable_h = page_w - ml - mr, page_h - mt - mb
    cols, rows = max(1, int(p.get("cols", 2))), max(1, int(p.get("rows", 3)))
    use_groups = bool(p.get("use_groups"))
    caption_kind = p.get("caption", "none")
    caption_h = float(p.get("caption_pt", 9)) * CAPTION_LINE if caption_kind != "none" else 0.0
    fill = bool(p.get("fill"))

    # Room is kept on every page for what may stand above or between its rows —
    # the title, Word's own paragraph, and two group headings (one group ending
    # and the next beginning) — so such a page still holds all its rows.
    title = (p.get("title") or "").strip()
    headings = min(2, len(p["groups"])) if use_groups else 0
    lead = SPACER_H + headings * HEADING_H + (TITLE_H if title else 0.0)
    row_h = max(20.0, (usable_h - lead - TAIL_H) / rows)
    cell_w = usable_w / cols
    pic_w, pic_h = cell_w - 2 * CELL_PAD_X, row_h - caption_h - 2 * CELL_PAD_Y
    limit = usable_h - TAIL_H + 0.05     # a full page fills it exactly: don't lose a row to rounding

    plan = DocPlan(page_w, page_h, (ml, mt, mr, mb), cols, row_h, cell_w, caption_h)
    page, y = 0, 0.0
    block: TableBlock | None = None
    index = max(1, int(p.get("first_number") or 1)) - 1

    def new_page():
        nonlocal page, y, block
        page, y, block = page + 1, 0.0, None

    def text_line(text, kind, height):
        nonlocal y, block
        line = TextLine(page, text, kind, (ml, mt + y, usable_w, height))
        plan.texts.append(line)
        plan.sequence.append(line)
        y += height
        block = None
        return kind

    pending = None                      # the line standing right above the next table
    if title:
        pending = text_line(title, "title", TITLE_H)

    for group in p["groups"]:
        images = list(group["images"])
        if use_groups:
            if y + HEADING_H + row_h > limit and y > 0:     # a heading never ends a page
                new_page()
            pending = text_line(group["title"], "heading", HEADING_H)
        for start in range(0, len(images), cols):
            if y + row_h > limit and y > 0:
                new_page()
            if block is None:
                if pending is None:                 # nothing above the table: Word's own paragraph
                    y += SPACER_H
                block = TableBlock(page, mt + y, pending or "spacer")
                plan.blocks.append(block)
                plan.sequence.append(block)
                pending = None
            row_boxes = []
            for c, path in enumerate(images[start:start + cols]):
                index += 1
                cx, cy = ml + c * cell_w, mt + y
                iw, ih = image_size(path)
                if fill:
                    w, h, crop = pic_w, pic_h, (pic_w, pic_h)
                else:
                    (w, h), crop = _fit(pic_w, pic_h, iw, ih), None
                px = cx + (cell_w - w) / 2
                py = cy + CELL_PAD_Y + (pic_h - h) / 2
                text = caption_for(caption_kind, path, index,
                                   date_taken(path) if date_taken and caption_kind == "date" else None)
                cap = (cx, cy + row_h - caption_h - CELL_PAD_Y / 2, cell_w, caption_h) \
                    if caption_h else None
                box = PhotoBox(path, index, page, len(block.rows), c, (cx, cy, cell_w, row_h),
                               (px, py, w, h), text, cap, crop)
                plan.photos.append(box)
                row_boxes.append(box)
            block.rows.append(row_boxes)
            y += row_h

    plan.pages = page + 1
    return plan
