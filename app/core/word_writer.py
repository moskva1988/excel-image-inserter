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
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from app.core import imaging
from app.core.doc_convert import check_docx
from app.core.doc_layout import (
    CELL_PAD_Y, SPACER_H, DocPlan, TextLine, _fit, caption_for, margins, page_size,
    photo_frame, plan_document,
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


def photo_buffer(path, crop, max_px: int | None) -> BytesIO:
    """The photo as it goes into the file: upright, cropped if asked, not
    larger than ``max_px`` on its long side. Prepared once per file version —
    the preview rebuilds the document on every change."""
    try:
        stamp = os.path.getmtime(path)
    except OSError:
        stamp = 0.0
    key = (str(path), stamp, tuple(round(v, 3) for v in crop) if crop else None, max_px)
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


CELL_SIDE_MARGIN = 5.4          # Word's default left and right padding of a table cell, pt


def _fit_in_cell(table, row: int, col: int, img_w: int, img_h: int, usable_w: float,
                 drawn_w: float | None = None):
    """Size of a photo put into an existing table cell: as wide as the cell,
    and no taller than the row when the row has a height of its own — so a
    form's rows keep their size.

    ``drawn_w`` is the width the cell has on the drawn page. The file may ask
    for another width than the table ends up with, so the narrower of the two
    is taken and the photo fits either way."""
    cell = table.cell(row, col)
    width = cell.width.pt if cell.width else None
    if not width:
        column = table.columns[col].width
        width = column.pt if column else usable_w / max(1, len(table.columns))
    if drawn_w:
        width = min(width, drawn_w)
    max_w = max(20.0, width - 2 * CELL_SIDE_MARGIN - 1.0)
    row_h = table.rows[row].height
    max_h = max(20.0, row_h.pt - 5.0) if row_h else None
    k = max_w / max(1, img_w)
    if max_h is not None:
        k = min(k, max_h / max(1, img_h))
    return img_w * k, img_h * k


def place_in_cells(doc, placements, max_px, usable_w: float, on_photo=None) -> int:
    """Put photos into cells of tables the document already has.
    ``placements``: [{"table": n, "row": r, "col": c, "path": photo}], where n
    counts the document's top-level tables; "cell_w" may give the cell's width
    on the drawn page. Places that no longer exist are skipped. Returns how
    many photos were placed."""
    tables = doc.tables
    done = 0
    for place in placements or ():
        t, r, c = place["table"], place["row"], place["col"]
        if not (0 <= t < len(tables)):
            continue
        table = tables[t]
        if not (0 <= r < len(table.rows) and 0 <= c < len(table.columns)):
            continue
        try:
            img_w, img_h = imaging.image_size(place["path"])
        except Exception:
            continue
        w, h = _fit_in_cell(table, r, c, img_w, img_h, usable_w, place.get("cell_w"))
        cell = table.cell(r, c)
        first = cell.paragraphs[0]
        empty = not first.text.strip() and not first._p.xpath(".//w:drawing")
        paragraph = first if empty else cell.add_paragraph()
        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        fmt = paragraph.paragraph_format
        fmt.space_before = fmt.space_after = Pt(0)
        fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
        _tiny_mark(paragraph)
        paragraph.add_run().add_picture(photo_buffer(place["path"], None, max_px),
                                        width=Pt(w), height=Pt(h))
        done += 1
        if on_photo:
            on_photo(Path(place["path"]).name)
    return done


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
    so one is made for each paragraph: as many cells as it has photos, Columns
    of them in a row.

    ``blocks``: [{"para": n, "paths": [photo, ...]}], where n counts the
    top-level items of the document as it was opened, and ``body`` is the list
    of those items. Photos are numbered from ``first_number`` on, in document
    order. Returns {the table's element: n}.
    """
    cols, cell_w, pic_w, pic_h, caption_h = photo_frame(p)
    kind, caption_pt = p.get("caption", "none"), float(p.get("caption_pt", 9))
    fill, max_px, borders = bool(p.get("fill")), p.get("max_px"), bool(p.get("table_borders"))
    made, number = {}, first_number
    for block in sorted(blocks or (), key=lambda b: b["para"]):
        n = block["para"]
        if not (0 <= n < len(body)) or body[n].tag != qn("w:p"):
            continue                                        # that place is gone
        photos = []
        for path in block["paths"]:
            try:
                photos.append((path, *imaging.image_size(path)))
            except Exception:
                continue
        if not photos:
            continue
        in_row = min(cols, len(photos))
        table = _plain_table(doc, -(-len(photos) // in_row), in_row, cell_w)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        if borders:
            _bordered(table)
        for i, (path, img_w, img_h) in enumerate(photos):
            row = table.rows[i // in_row]
            cell = row.cells[i % in_row]
            if i % in_row == 0:
                row._tr.get_or_add_trPr().insert(0, OxmlElement("w:cantSplit"))   # a photo stays whole
                for each in row.cells:
                    each.width = Pt(cell_w)
                    _tiny_mark(each.paragraphs[0])
            if fill:
                (w, h), crop = (pic_w, pic_h), (pic_w, pic_h)
            else:
                (w, h), crop = _fit(pic_w, pic_h, img_w, img_h), None
            picture = cell.paragraphs[0]
            picture.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            fmt = picture.paragraph_format
            fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
            fmt.space_before, fmt.space_after = Pt(CELL_PAD_Y), Pt(0 if caption_h else CELL_PAD_Y)
            picture.add_run().add_picture(photo_buffer(path, crop, max_px), width=Pt(w), height=Pt(h))
            if caption_h:
                taken = imaging.date_taken(path) if kind == "date" else None
                caption = _exact(cell.add_paragraph(), caption_h)
                caption.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                caption.add_run(caption_for(kind, path, number, taken)).font.size = Pt(caption_pt)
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
    after = (p.get("after") or []) if appended else []
    under = sum(len(block["paths"]) for block in after)
    p = dict(p, first_number=under + 1)               # the new pages go on counting
    plan = plan_document(p, imaging.image_size, imaging.date_taken)
    placements = p.get("placements") or []
    total, done = len(plan.photos) + len(placements) + under, 0
    caption_pt = float(p.get("caption_pt", 9))
    max_px = p.get("max_px")
    left, _top, right, _bottom = margins(p)

    def step(name):
        nonlocal done
        done += 1
        if on_photo:
            on_photo(done, total, name)

    place_in_cells(doc, placements, max_px, page_size(p)[0] - left - right, step)
    made = {id(tbl): n for tbl, n in place_after_paragraphs(doc, after, p, body, 1, step).items()}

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
                first.add_run().add_picture(photo_buffer(box.path, box.crop, max_px),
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
