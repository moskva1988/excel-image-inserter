"""Builds the Word document from a page plan (see doc_layout).

Every page break is put explicitly and every table row has an exact height,
so Word has nothing to reflow: the file matches the preview.
"""

from __future__ import annotations

import os
import threading
from collections import OrderedDict
from io import BytesIO
from pathlib import Path

from PyQt5.QtCore import QThread, pyqtSignal

from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_LINE_SPACING, WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor

from app.core import imaging
from app.core.doc_convert import check_docx
from app.core.doc_layout import (
    CELL_PAD_X, CELL_PAD_Y, SPACER_H, DocPlan, TextLine, _fit, block_caption, block_fills, block_frame,
    caption_for, margins, page_size, plan_document,
)


def read_page_setup(path) -> dict:
    """Page size and margins of the document's last section, in points — the
    page new photos are added to. Raises doc_convert.NotADocx for a file that
    is not really a .docx document."""
    check_docx(path)
    section = Document(str(path)).sections[-1]
    return {
        "page_w": section.page_width.pt, "page_h": section.page_height.pt,
        "margins": (section.left_margin.pt, section.top_margin.pt,
                    section.right_margin.pt, section.bottom_margin.pt),
    }


def _exact(paragraph, height: float, page_break: bool = False, before: float = 0.0):
    fmt = paragraph.paragraph_format
    fmt.space_before, fmt.space_after = Pt(max(0.0, before)), Pt(0)
    fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    fmt.line_spacing = Pt(height)
    fmt.page_break_before = page_break
    return paragraph


def _tiny_mark(paragraph):
    """Shrink the invisible end-of-paragraph mark, which otherwise adds the
    height of an 11 pt line under a picture."""
    ppr = paragraph._p.get_or_add_pPr()
    rpr = OxmlElement("w:rPr")
    for tag in ("w:sz", "w:szCs"):
        size = OxmlElement(tag)
        size.set(qn("w:val"), "2")
        rpr.append(size)
    ppr.append(rpr)


def _plain_table(doc, rows: int, cols: int, cell_w: float):
    table = doc.add_table(rows=rows, cols=cols)
    table.autofit = False                            # fixed layout: widths as given
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    props = table._tbl.tblPr
    cell_margins = OxmlElement("w:tblCellMar")       # no padding: the plan has its own
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), "0")
        el.set(qn("w:type"), "dxa")
        cell_margins.append(el)
    # the schema fixes the order of table properties; a strict reader rejects any other
    props.insert_element_before(cell_margins, "w:tblLook", "w:tblCaption", "w:tblDescription",
                                "w:tblPrChange")
    for column in table.columns:
        column.width = Pt(cell_w)
    return table


_photo_cache: "OrderedDict[tuple, bytes]" = OrderedDict()
_photo_lock = threading.Lock()
_PHOTO_CACHE_BYTES = 200 * 1024 * 1024


def photo_buffer(path, crop, max_px: int | None, rotate: int = 0) -> BytesIO:
    """The photo as it goes into the file: upright, turned ``rotate`` degrees
    clockwise (0, 90, 180 or 270), cropped if asked, not larger than
    ``max_px`` on its long side. Prepared once per file version — the preview
    rebuilds the document on every change."""
    try:
        stamp = os.path.getmtime(path)
    except OSError:
        stamp = 0.0
    rotate = int(rotate or 0) % 360
    key = (str(path), stamp, tuple(round(v, 3) for v in crop) if crop else None, max_px, rotate)
    with _photo_lock:
        data = _photo_cache.get(key)
        if data is not None:
            _photo_cache.move_to_end(key)
            return BytesIO(data)
    img, _info = imaging.open_image(path)
    if img.mode == "RGBA":
        from PIL import Image
        flat = Image.new("RGB", img.size, (255, 255, 255))
        flat.paste(img, mask=img.getchannel("A"))
        img = flat
    if rotate in (90, 180, 270):
        from PIL import Image
        img = img.transpose({90: Image.ROTATE_270, 180: Image.ROTATE_180, 270: Image.ROTATE_90}[rotate])
    img = imaging.crop_center(img, crop)
    if max_px:
        img = imaging.fit_within(img, max_px, max_px)
    buf = BytesIO()
    img.save(buf, format="JPEG", quality=90)
    data = buf.getvalue()
    with _photo_lock:
        _photo_cache[key] = data
        while sum(len(v) for v in _photo_cache.values()) > _PHOTO_CACHE_BYTES and len(_photo_cache) > 1:
            _photo_cache.popitem(last=False)
    return BytesIO(data)


def px_in_file(p: dict, path) -> int | None:
    """How large a photo is stored in the document: the longest side in
    pixels, or None for the photo as it is. ``p["photo_px"]`` may give a
    photo its own size ({path: pixels, 0 for as it is}); the others get
    ``p["max_px"]``."""
    own = (p.get("photo_px") or {}).get(path)
    return p.get("max_px") if own is None else (int(own) or None)


def turn_of(p: dict, path) -> int:
    """How far a photo is turned, degrees clockwise (``p["rotate"]``: {path: degrees})."""
    return int((p.get("rotate") or {}).get(path) or 0) % 360


def size_of(p: dict, path) -> tuple[int, int]:
    """Pixel size of a photo as it stands in the document: turned if asked."""
    w, h = imaging.image_size(path)
    return (h, w) if turn_of(p, path) in (90, 270) else (w, h)


ALIGN = {"left": WD_PARAGRAPH_ALIGNMENT.LEFT, "center": WD_PARAGRAPH_ALIGNMENT.CENTER,
         "right": WD_PARAGRAPH_ALIGNMENT.RIGHT}


def weight_in_file(path, px: int | None, crop=None) -> int:
    """Bytes the photo takes in the document when stored at ``px``."""
    return len(photo_buffer(path, crop, px).getvalue())


CELL_SIDE_MARGIN = 5.4          # Word's default left and right padding of a table cell, pt
SIZES = ("cell", "width", "custom")     # how a photo in a cell gets its size
MIN_IN_CELL = 12.0                      # a photo fitted to its cell is not made lower than this, pt
WRAPS = ("inline", "front")             # in line with the text, or floating in front of it


def _cell_margins(table, cell) -> tuple[float, float, float, float]:
    """Left, top, right, bottom padding of a cell, pt: its own, else the
    table's, else Word's defaults."""
    out = {"left": CELL_SIDE_MARGIN, "top": 0.0, "right": CELL_SIDE_MARGIN, "bottom": 0.0}
    for holder in (table._tbl.tblPr.find(qn("w:tblCellMar")),
                   cell._tc.tcPr.find(qn("w:tcMar")) if cell._tc.tcPr is not None else None):
        if holder is None:
            continue
        for side, names in (("left", ("w:left", "w:start")), ("top", ("w:top",)),
                            ("right", ("w:right", "w:end")), ("bottom", ("w:bottom",))):
            for name in names:
                el = holder.find(qn(name))
                if el is not None and (el.get(qn("w:type")) or "dxa") == "dxa":
                    try:
                        out[side] = float(el.get(qn("w:w")) or 0) / 20.0
                    except ValueError:
                        pass
    return out["left"], out["top"], out["right"], out["bottom"]


def _no_room(table, row: int, col: int, place: dict) -> bool:
    """A photo to "fit" a cell that has not even a low line left for it: under
    the text it would make the cell taller, so it has to lie over the cell."""
    if place.get("size") in ("width", "custom") or place.get("wrap") == "front" or not place.get("cell_h"):
        return False
    _left, top, _right, bottom = _cell_margins(table, table.cell(row, col))
    taken = float(place.get("used") or 0.0) or top
    return taken + bottom + MIN_IN_CELL + float(place.get("trim") or 0.0) > float(place["cell_h"]) + 0.5


def _size_in_cell(table, row: int, col: int, img_w: int, img_h: int, usable_w: float,
                  place: dict) -> tuple[float, float, bool, tuple | None]:
    """Size of a photo put into an existing table cell, whether its height was
    held to the cell's, and the shape it is cut to (None: all of the photo).

    ``place["size"]``:
      "cell"   — inside the cell as it stands, so the cell does not grow: as
                 wide as the cell and no taller than the room it has (when
                 there is none, the photo lies over the cell: see _no_room). The room
                 is the cell's height on the drawn page ("cell_h") less the
                 text already there ("used"); without a drawn page, the height
                 the file gives the row. In a low cell the photo comes out
                 small: the cell is kept, not the size of the photo.
      "width"  — as wide as the cell; the row grows as tall as the photo.
      "custom" — "width" points wide. With "ratio" False and a "height" the
                 photo gets exactly that width and height: it is cut at the
                 edges to that shape, never stretched.
    ``place["wrap"]`` "front": the photo floats in front of the text and takes
    no room, so the text in the cell does not count.
    "cell_w" is the cell's width on the drawn page: the file may ask for
    another width than the table ends up with, so the narrower one is taken.
    "trim" takes more off the height (see the preview: it measures the page).
    """
    cell = table.cell(row, col)
    width = cell.width.pt if cell.width else None
    if not width:
        column = table.columns[col].width
        width = column.pt if column else usable_w / max(1, len(table.columns))
    if place.get("cell_w"):
        width = min(width, float(place["cell_w"]))
    left, top, right, bottom = _cell_margins(table, cell)
    inner_w = max(20.0, width - left - right - 1.0)
    mode = place.get("size") if place.get("size") in SIZES else "cell"
    front = place.get("wrap") == "front"
    tr = table.rows[row]
    fixed = tr.height.pt if tr.height else None
    exact = fixed is not None and tr.height_rule == WD_ROW_HEIGHT_RULE.EXACTLY

    w, max_h, limited = inner_w, None, False
    if mode == "custom" and place.get("width"):
        w = max(12.0, float(place["width"]))
        if not front:
            w = min(w, inner_w)
    if mode == "cell":
        if place.get("cell_h") and front:           # it lies over the cell: the cell's own box, however small
            max_h = max(12.0, float(place["cell_h"]) - 4.0)
        elif place.get("cell_h"):
            # the room the cell has, however little: "fit" means the cell stays as it is.
            # A photo that comes out too small for one's liking is given a size by hand.
            max_h = max(MIN_IN_CELL, float(place["cell_h"]) - float(place.get("used") or 0.0)
                        - top - bottom - 4.0 - float(place.get("trim") or 0.0))
        elif fixed is not None:
            max_h = fixed - 5.0
            if max_h < 24.0:                        # the file says too little to go by
                max_h = None
        limited = max_h is not None
    if max_h is None and exact and not front:       # a row of exact height would cut the photo off
        max_h = max(20.0, fixed - 5.0)
    if mode == "custom" and place.get("height") and not place.get("ratio", True):
        h = max(12.0, float(place["height"]))
        if max_h is not None:
            h = min(h, max_h)
        return w, h, limited, (w, h)
    k = w / max(1, img_w)
    if max_h is not None:
        k = min(k, max_h / max(1, img_h))
    return img_w * k, img_h * k, limited, None


def _float_in_front(inline, x: float, y: float):
    """Turn a picture standing in the line into one floating in front of the
    text: it takes no room, so nothing around it moves. ``x`` is measured from
    the left of the column (in a table: of the cell), ``y`` from the top of
    its paragraph, in points."""
    anchor = parse_xml(
        f'<wp:anchor {nsdecls("wp")} distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="column"><wp:posOffset>{int(x * 12700)}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="paragraph"><wp:posOffset>{int(y * 12700)}</wp:posOffset></wp:positionV>'
        f'</wp:anchor>')
    wrap_after = "effectExtent" if inline.find(qn("wp:effectExtent")) is not None else "extent"
    for child in list(inline):
        anchor.append(child)
        if child.tag == qn(f"wp:{wrap_after}"):
            anchor.append(parse_xml(f'<wp:wrapNone {nsdecls("wp")}/>'))
    inline.getparent().replace(inline, anchor)


def place_in_cells(doc, placements, p: dict, usable_w: float, on_photo=None, tables=None) -> list:
    """Put photos into cells of tables the document already has.
    ``placements``: [{"table": n, "row": r, "col": c, "path": photo, ...}],
    where n counts the document's top-level tables; for the rest see
    _size_in_cell, and "align" ("left", "center", "right": where the photo
    stands across its cell). ``p`` are the document's settings (how large a
    photo is stored, how it is turned). Places that no longer exist are
    skipped. Returns what was
    placed: [{"key": (n, r, c), "w", "h", "wrap", "limited", "no_room"}], where
    "wrap" is how it went in: "front" also when there was no room for it in
    the line ("no_room")."""
    tables = doc.tables if tables is None else tables      # as counted before anything was taken away
    done = []
    for place in placements or ():
        t, r, c = place["table"], place["row"], place["col"]
        if not (0 <= t < len(tables)):
            continue
        table = tables[t]
        if table._tbl.getparent() is None:                  # that table went with its pictures
            continue
        if not (0 <= r < len(table.rows) and 0 <= c < len(table.columns)):
            continue
        try:
            img_w, img_h = size_of(p, place["path"])
        except Exception:
            continue
        crowded = _no_room(table, r, c, place)
        if crowded:
            place = dict(place, wrap="front")
        w, h, limited, crop = _size_in_cell(table, r, c, img_w, img_h, usable_w, place)
        stored = photo_buffer(place["path"], crop, px_in_file(p, place["path"]), turn_of(p, place["path"]))
        align = place.get("align") if place.get("align") in ALIGN else "center"
        cell = table.cell(r, c)
        first = cell.paragraphs[0]
        front = place.get("wrap") == "front"
        if front:
            # tied to the cell's first paragraph: a paragraph of its own would take room
            run = first.add_run()
            run.add_picture(stored, width=Pt(w), height=Pt(h))
            left, top, right, _bottom = _cell_margins(table, cell)
            inner_w = (float(place["cell_w"]) if place.get("cell_w") else w + left + right) - left - right
            room = float(place.get("cell_h") or 0.0)
            across = {"left": 0.0, "center": (inner_w - w) / 2, "right": inner_w - w}[align]
            _float_in_front(run._r.xpath(".//wp:inline")[0], across,
                            max(0.0, (room - h) / 2 - top) if room else 0.0)
        else:
            empty = not first.text.strip() and not first._p.xpath(".//w:drawing")
            paragraph = first if empty else cell.add_paragraph()
            paragraph.alignment = ALIGN[align]
            fmt = paragraph.paragraph_format
            fmt.space_before = fmt.space_after = Pt(0)
            fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
            _tiny_mark(paragraph)
            paragraph.add_run().add_picture(stored, width=Pt(w), height=Pt(h))
        done.append({"key": (t, r, c), "w": w, "h": h, "wrap": "front" if front else "inline",
                     "limited": limited, "no_room": crowded})
        if on_photo:
            on_photo(Path(place["path"]).name)
    return done


# ── The pictures a document already has ───────────────────────────────────────
def _text_of(element) -> str:
    return "".join(t.text or "" for t in element.iter(qn("w:t"))).strip()


def body_pictures(doc, body=None) -> list[dict]:
    """Every picture standing in the body of the document, in reading order.

    Each: {"k": its number, "w", "h": size on the page in points, "body": the
    top-level item it is in, "cell": (table, row, column) when that is a cell
    of a top-level table, "group": set for a picture of a table that holds
    photos and nothing else — the number of that table among the top-level
    items; such a table is handled as a whole —, "cols": photos in a row
    there, "captions": whether they have captions, "under": the paragraph
    above it (photos can be put under that one instead), plus the elements
    themselves under "_drawing" and "_cell"}. Numbers count the top-level
    items and tables of the document as it is given.
    """
    body = list(doc.element.body.iterchildren()) if body is None else body
    tbl, para, tc_tag, tr_tag = qn("w:tbl"), qn("w:p"), qn("w:tc"), qn("w:tr")
    tables = [item for item in body if item.tag == tbl]
    out = []
    for position, top in enumerate(body):
        if top.tag not in (tbl, para):
            continue
        above = next((i for i in range(position - 1, -1, -1) if body[i].tag == para), None)
        found = []
        for drawing in top.iter(qn("w:drawing")):
            extent = next(drawing.iter(qn("wp:extent")), None)
            if extent is None:
                continue
            info = {"w": int(extent.get("cx") or 0) / 12700, "h": int(extent.get("cy") or 0) / 12700,
                    "body": position, "cell": None, "group": None, "cols": 1, "captions": False,
                    "under": above if top.tag == tbl or not _text_of(top) else position,
                    "_drawing": drawing, "_cell": None}
            if top.tag == tbl:
                cell = drawing.getparent()
                while cell is not None and not (cell.tag == tc_tag and cell.getparent().getparent() is top):
                    cell = cell.getparent()
                if cell is not None:
                    row = cell.getparent()
                    before = row.find(f"{qn('w:trPr')}/{qn('w:gridBefore')}")
                    col = int(before.get(qn("w:val")) or 0) if before is not None else 0
                    for other in row.findall(tc_tag):
                        if other is cell:
                            break
                        span = other.find(f"{qn('w:tcPr')}/{qn('w:gridSpan')}")
                        col += int(span.get(qn("w:val")) or 1) if span is not None else 1
                    info["cell"] = (tables.index(top), top.findall(tr_tag).index(row), col)
                    info["_cell"] = cell
            found.append(info)
        if top.tag == tbl and found:
            # a table of photos: every cell is empty or holds one picture and at most a caption
            only_photos, captions = True, False
            for row in top.findall(tr_tag):
                for cell in row.findall(tc_tag):
                    paragraphs = cell.findall(para)
                    with_picture = [q for q in paragraphs if next(q.iter(qn("w:drawing")), None) is not None]
                    words = [q for q in paragraphs if q not in with_picture and _text_of(q)]
                    pictures_here = sum(1 for _ in cell.iter(qn("w:drawing")))
                    if pictures_here > 1 or any(_text_of(q) for q in with_picture) or len(words) > 1 \
                            or (pictures_here == 0 and words) or cell.find(tbl) is not None:
                        only_photos = False
                    captions = captions or bool(words and pictures_here)
            if only_photos:
                widest = max(len(row.findall(tc_tag)) for row in top.findall(tr_tag))
                for info in found:
                    info.update(group=position, cols=widest, captions=captions)
        out.extend(found)
    for k, info in enumerate(out):
        info["k"] = k
    return out


def _remove_pictures(doc, body, pictures, numbers) -> list[int]:
    """Take pictures out of the document (``numbers`` as body_pictures counts
    them). A picture of a table of photos goes with its caption, and the table
    goes when its last picture does. Returns the positions of the top-level
    items that went."""
    tbl, para = qn("w:tbl"), qn("w:p")
    touched = set()
    for k in sorted(set(numbers or ())):
        if not (0 <= k < len(pictures)):
            continue
        info = pictures[k]
        drawing = info["_drawing"]
        used = [blip.get(qn("r:embed")) for blip in drawing.iter(qn("a:blip")) if blip.get(qn("r:embed"))]
        run = drawing
        while run is not None and run.tag != qn("w:r"):
            run = run.getparent()
        gone = run if run is not None else drawing
        holder = gone.getparent()
        holder.remove(gone)
        for rid in used:                            # the photo itself leaves the file when nothing shows it
            try:
                doc.part.drop_rel(rid)
            except Exception:
                pass
        cell = info["_cell"]
        if cell is not None and info["group"] is not None:
            for extra in cell.findall(para)[1:]:    # its caption
                cell.remove(extra)
            touched.add(info["body"])
        elif cell is not None:
            line = holder
            while line is not None and line.tag != para:
                line = line.getparent()
            if line is not None and line.getparent() is cell and len(cell.findall(para)) > 1 \
                    and not _text_of(line) and next(line.iter(qn("w:drawing")), None) is None:
                cell.remove(line)                   # the line it stood on, so the cell gets its height back
    removed = []
    for position in sorted(touched):
        table = body[position]
        if table.tag == tbl and next(table.iter(qn("w:drawing")), None) is None and not _text_of(table):
            table.getparent().remove(table)
            removed.append(position)
    return removed


def take_out_pictures(doc_path, numbers, folder) -> dict:
    """Save pictures of a document as files in ``folder`` ({number: file}).
    The document is not changed."""
    check_docx(doc_path)
    doc = Document(str(doc_path))
    pictures = body_pictures(doc)
    os.makedirs(folder, exist_ok=True)
    out = {}
    for k in numbers:
        if not (0 <= k < len(pictures)):
            continue
        blip = next(pictures[k]["_drawing"].iter(qn("a:blip")), None)
        part = doc.part.related_parts.get(blip.get(qn("r:embed"))) if blip is not None else None
        if part is None:
            continue
        ending = os.path.splitext(str(part.partname))[1].lower() or ".jpg"
        target = os.path.join(folder, f"photo-{k + 1:02d}{ending}")
        n = 2
        while os.path.exists(target) and open(target, "rb").read() != part.blob:
            target = os.path.join(folder, f"photo-{k + 1:02d} ({n}){ending}")
            n += 1
        if not os.path.exists(target):
            with open(target, "wb") as fh:
                fh.write(part.blob)
        out[k] = target
    return out


def _bordered(table):
    """Thin black lines around every cell."""
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        for name, value in (("w:val", "single"), ("w:sz", "4"), ("w:space", "0"), ("w:color", "000000")):
            el.set(qn(name), value)
        borders.append(el)
    table._tbl.tblPr.insert_element_before(
        borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook", "w:tblCaption",
        "w:tblDescription", "w:tblPrChange")


def place_after_paragraphs(doc, blocks, p: dict, body: list, first_number: int = 1,
                           on_photo=None) -> dict:
    """Put photos under paragraphs of the document. There is no table there,
    so one is made for each paragraph, with a cell for each of its photos.

    ``blocks``: [{"para": n, "paths": [photo, ...], "cols", "width",
    "captions", "borders", "align", "own"}], where n counts the top-level
    items of the document as it was opened and ``body`` is the list of those
    items; the other keys are the block's own settings (see
    doc_layout.block_frame) and may be left out. "own" gives single photos
    what differs from the rest: {photo: {"width", "height", "ratio", "align"}}.
    Photos are numbered from ``first_number`` on, in document order. Returns
    {the table's element: n}.
    """
    caption_pt = float(p.get("caption_pt", 9))
    page_w, page_h = page_size(p)
    left, top, right, bottom = margins(p)
    made, number = {}, first_number
    for block in sorted(blocks or (), key=lambda b: b["para"]):
        n = block["para"]
        if not (0 <= n < len(body)) or body[n].tag != qn("w:p"):
            continue                                        # that place is gone
        photos = []
        for path in block["paths"]:
            try:
                photos.append((path, *size_of(p, path)))
            except Exception:
                continue
        if not photos:
            continue
        cols, cell_w, pic_w, pic_h, caption_h = block_frame(p, block, [(w, h) for _path, w, h in photos])
        kind = block_caption(p, block)
        fill = block_fills(p, block)
        borders = block.get("borders")
        borders = bool(p.get("table_borders")) if borders is None else bool(borders)
        in_row = min(cols, len(photos))
        widest = (page_w - left - right) / cols - 2 * CELL_PAD_X       # what a column can hold
        tallest = page_h - top - bottom - caption_h - 2 * CELL_PAD_Y - 40
        sized = []                                          # every photo: (path, w, h, crop, align)
        for path, img_w, img_h in photos:
            own = (block.get("own") or {}).get(path) or {}
            if own.get("width"):                            # a size of its own
                w = min(widest, max(24.0, float(own["width"])))
                if own.get("height") and not own.get("ratio", True):
                    h = min(tallest, max(12.0, float(own["height"])))
                    crop = (w, h)
                else:
                    (w, h), crop = _fit(w, tallest, img_w, img_h), None
            elif fill:
                (w, h), crop = (pic_w, pic_h), (pic_w, pic_h)
            else:
                (w, h), crop = _fit(pic_w, pic_h, img_w, img_h), None
            align = own.get("align") or block.get("align")
            sized.append((path, w, h, crop, align if align in ALIGN else "center"))
        # a photo larger than the others makes the columns as wide as it needs
        cell_w = min(widest + 2 * CELL_PAD_X, max(cell_w, max(w for _p, w, *_rest in sized) + 2 * CELL_PAD_X))
        table = _plain_table(doc, -(-len(photos) // in_row), in_row, cell_w)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        if borders:
            _bordered(table)
        for i, (path, w, h, crop, align) in enumerate(sized):
            row = table.rows[i // in_row]
            cell = row.cells[i % in_row]
            if i % in_row == 0:
                row._tr.get_or_add_trPr().insert(0, OxmlElement("w:cantSplit"))   # a photo stays whole
                for each in row.cells:
                    each.width = Pt(cell_w)
                    _tiny_mark(each.paragraphs[0])
            picture = cell.paragraphs[0]
            picture.alignment = ALIGN[align]
            fmt = picture.paragraph_format
            fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
            fmt.space_before, fmt.space_after = Pt(CELL_PAD_Y), Pt(0 if caption_h else CELL_PAD_Y)
            if align != "center":                           # not right against the line of the cell
                fmt.left_indent = fmt.right_indent = Pt(CELL_PAD_X)
            picture.add_run().add_picture(photo_buffer(path, crop, px_in_file(p, path), turn_of(p, path)),
                                          width=Pt(w), height=Pt(h))
            if caption_h:
                taken = imaging.date_taken(path) if kind == "date" else None
                caption = _exact(cell.add_paragraph(), caption_h)
                caption.alignment = ALIGN[align]
                if align != "center":
                    caption.paragraph_format.left_indent = caption.paragraph_format.right_indent = Pt(CELL_PAD_X)
                caption.add_run(caption_for(kind, path, number, taken,
                                            p.get("own_captions"))).font.size = Pt(caption_pt)
            number += 1
            if on_photo:
                on_photo(Path(path).name)
        body[n].addnext(table._tbl)
        following = table._tbl.getnext()
        if following is None or following.tag in (qn("w:tbl"), qn("w:sectPr")):
            # two tables in a row would grow together, and a table cannot end a document
            gap = _exact(doc.add_paragraph(), 1.0)
            _tiny_mark(gap)
            table._tbl.addnext(gap._p)
        made[table._tbl] = n
    return made


def build_document(p: dict, on_photo=None):
    """The document for the settings, in memory: (python-docx Document, plan
    of the grid pages). What the preview shows and what is saved are both made
    here, so they cannot differ.

    ``p["doc_path"]``: an existing document to add to (its own page is used).
    ``p["placements"]``: photos for cells of its tables (see place_in_cells).
    ``p["after"]``: photos to put under its paragraphs (see place_after_paragraphs).
    ``p["groups"]``: photos laid out as a grid on new pages at the end.
    ``p["remove_pictures"]``: pictures the document has that are to go (as
    body_pictures counts them). Cells and paragraphs keep the numbers they had
    in the document as it was opened.
    ``on_photo(done, total, name)`` reports progress.
    """
    existing = p.get("doc_path")
    if existing and os.path.exists(existing):
        check_docx(existing)
        doc = Document(existing)
        p = dict(p, **read_page_setup(existing))
        appended = len(doc.element.body) > 1          # more than the section properties
    else:
        doc = Document()
        section = doc.sections[0]
        section.page_width, section.page_height = (Pt(v) for v in page_size(p))
        left, top, right, bottom = margins(p)
        section.left_margin, section.top_margin = Pt(left), Pt(top)
        section.right_margin, section.bottom_margin = Pt(right), Pt(bottom)
        appended = False

    body = list(doc.element.body.iterchildren())      # the document as it was opened
    known = {id(item) for item in body}
    own_tables = doc.tables
    own_pictures = body_pictures(doc, body) if appended else []
    unwanted = set(p.get("remove_pictures") or ()) if appended else set()
    removed = _remove_pictures(doc, body, own_pictures, unwanted)
    after = (p.get("after") or []) if appended else []
    under = sum(len(block["paths"]) for block in after)
    p = dict(p, first_number=under + 1)               # the new pages go on counting
    plan = plan_document(p, lambda path: size_of(p, path), imaging.date_taken)
    placements = p.get("placements") or []
    total, done = len(plan.photos) + len(placements) + under, 0
    caption_pt = float(p.get("caption_pt", 9))
    left, _top, right, _bottom = margins(p)

    def step(name):
        nonlocal done
        done += 1
        if on_photo:
            on_photo(done, total, name)

    in_cells = place_in_cells(doc, placements, p, page_size(p)[0] - left - right, step, own_tables)
    tables_made = place_after_paragraphs(doc, [b for b in after if 0 <= b["para"] < len(body)
                                               and b["para"] not in removed], p, body, 1, step)
    # kept by the element itself: its id is good only while something holds on to it
    made = {id(tbl): n for tbl, n in tables_made.items()}

    last_page = None
    for item in plan.sequence:
        # a new page of the plan, or the first of ours after existing content
        break_before = (item.page != last_page and last_page is not None) or \
            (last_page is None and appended)
        last_page = item.page

        if isinstance(item, TextLine):
            paragraph = doc.add_paragraph()
            if item.kind == "heading":
                try:
                    paragraph.style = doc.styles["Heading 2"]     # shows in Word's navigation
                except KeyError:
                    pass
            _exact(paragraph, item.rect[3], break_before)
            paragraph.paragraph_format.keep_with_next = True
            run = paragraph.add_run(item.text)
            run.bold = True
            run.font.size = Pt(16 if item.kind == "title" else 13)
            run.font.color.rgb = RGBColor(0, 0, 0)
            continue

        if item.lead == "spacer":
            spacer = _exact(doc.add_paragraph(), SPACER_H, break_before)
            _tiny_mark(spacer)
        table = _plain_table(doc, len(item.rows), plan.cols, plan.cell_w)
        for r, boxes in enumerate(item.rows):
            row = table.rows[r]
            row.height = Pt(plan.row_h)
            row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
            for c, cell in enumerate(row.cells):
                cell.width = Pt(plan.cell_w)
                first = cell.paragraphs[0]
                _tiny_mark(first)
                first.paragraph_format.space_after = Pt(0)
                if c >= len(boxes):
                    continue
                box = boxes[c]
                x, y, w, h = box.rect
                first.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                first.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
                first.paragraph_format.space_before = Pt(max(0.0, y - box.cell[1]))
                first.add_run().add_picture(photo_buffer(box.path, box.crop, px_in_file(p, box.path),
                                                         turn_of(p, box.path)),
                                            width=Pt(w), height=Pt(h))
                if box.caption_rect is not None:
                    gap = box.caption_rect[1] - (y + h) - CELL_PAD_Y / 2
                    caption = _exact(cell.add_paragraph(), box.caption_rect[3], before=gap)
                    caption.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                    caption.add_run(box.caption).font.size = Pt(caption_pt)
                step(Path(box.path).name)

    if plan.sequence:
        _tiny_mark(_exact(doc.add_paragraph(), 1.0))  # Word wants a paragraph after a table
    finished = list(doc.element.body.iterchildren())
    plan.inserted = [i for i, item in enumerate(finished) if id(item) not in known]
    plan.anchored = {i: made[id(item)] for i, item in enumerate(finished) if id(item) in made}
    plan.in_cells = in_cells
    plan.removed = removed
    plan.removed_tables = [n for n, table in enumerate(own_tables) if table._tbl.getparent() is None]
    plan.pictures = [{name: value for name, value in info.items() if not name.startswith("_")}
                     for info in own_pictures if info["k"] not in unwanted]
    return doc, plan


def document_bytes(p: dict) -> tuple[bytes, DocPlan]:
    """The document as the bytes of a .docx file (for the preview)."""
    doc, plan = build_document(p)
    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue(), plan


def write_document(p: dict, on_photo=None) -> DocPlan:
    """Create the document (or add to ``p["doc_path"]``) and save it to
    ``p["save_path"]``. The file is written beside its final place and put
    there only when complete, so a failure never leaves half a document where
    a good one was."""
    doc, plan = build_document(p, on_photo)
    target = Path(p["save_path"])
    partial = target.with_name(f".{target.name}.saving")
    try:
        doc.save(str(partial))
        os.replace(partial, target)
    finally:
        if partial.exists():
            partial.unlink()
    return plan


class WordWorker(QThread):
    progress = pyqtSignal(int)
    status = pyqtSignal(str)
    finished = pyqtSignal(str)          # "" on success, else the error

    def __init__(self, params: dict):
        super().__init__()
        self.p = params

    def run(self):
        try:
            write_document(self.p, self._on_photo)
            self.finished.emit("")
        except Exception as e:
            self.finished.emit(str(e) or type(e).__name__)

    def _on_photo(self, done, total, name):
        self.status.emit(f"Adding {done}/{total}: {name}")
        self.progress.emit(int(done / total * 100))
