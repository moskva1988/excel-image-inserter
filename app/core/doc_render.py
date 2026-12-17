"""Draws the pages of a Word document and tells where its table cells are.

The drawing is done by rdocx, a layout engine of its own: it needs neither
Word nor LibreOffice, so the preview works on any computer. It is close to
Word but is not Word — a line may break differently in a document with a lot
of text.

Positions are points from the top-left corner of a page.
"""

from __future__ import annotations

import html
import io
import re
from bisect import bisect_left
import zipfile
from dataclasses import dataclass

try:
    import rdocx
except Exception:           # the preview then falls back to a drawn plan
    rdocx = None

_LINE = re.compile(r'<line x1="([-\d.]+)" y1="([-\d.]+)" x2="([-\d.]+)" y2="([-\d.]+)"')
_TEXT = re.compile(r'<text [^>]*?\by="([-\d.]+)"[^>]*?\bx="([-\d. ]+)"[^>]*>([^<]*)</text>')
_IMAGE = re.compile(r'<image x="([-\d.]+)" y="([-\d.]+)" width="([-\d.]+)" height="([-\d.]+)"')
_FONTS = {"system_fonts": True}
# A drawn page carries its fonts and pictures inside it: megabytes that are of
# no use for finding lines and text, and slow every search down.
_PAYLOAD = re.compile(r'href="data:[^"]*"')
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _body_items(data: bytes) -> list:
    """The top-level items of the document's body, as XML elements."""
    try:
        from lxml import etree
        with zipfile.ZipFile(io.BytesIO(data)) as src:
            root = etree.fromstring(src.read("word/document.xml"))
        body = root.find(f"{_W}body")
        return list(body) if body is not None else []
    except Exception:
        return []


def available() -> bool:
    return rdocx is not None


_DEFAULTS = re.compile(rb"<w:pPrDefault>.*?</w:pPrDefault>", re.S)
_FRAME = re.compile(rb"<w:framePr\b[^>]*/>")


def _is_empty_frame(tag: bytes) -> bool:
    return b'w:w="0"' in tag and b'w:h="0"' in tag


def for_drawing(data: bytes) -> bytes:
    """The document as the layout engine should get it.

    Pages writes a text frame of zero width and height into the paragraph
    defaults of every file it exports. Word takes no notice of it, but rdocx
    obeys: paragraphs become frames with no width, so a footer ends up as a
    column of single words at the top of the page. Only the copy that is
    drawn is changed — the file that gets saved keeps what it had.
    """
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as src:
            styles = src.read("word/styles.xml")
            defaults = _DEFAULTS.search(styles)
            if not defaults:
                return data
            cleaned = _FRAME.sub(lambda m: b"" if _is_empty_frame(m.group(0)) else m.group(0),
                                 defaults.group(0))
            if cleaned == defaults.group(0):
                return data
            styles = styles[:defaults.start()] + cleaned + styles[defaults.end():]
            out = io.BytesIO()
            with zipfile.ZipFile(out, "w", zipfile.ZIP_STORED) as dst:
                for info in src.infolist():
                    dst.writestr(info.filename,
                                 styles if info.filename == "word/styles.xml" else src.read(info))
            return out.getvalue()
    except (KeyError, zipfile.BadZipFile):
        return data


@dataclass
class CellBox:
    page: int               # 0-based
    rect: tuple             # (x, y, w, h)
    table: int              # number of the top-level table in the document
    row: int
    col: int
    used: float = 0.0       # how far down from its top the text in it reaches

    @property
    def key(self) -> tuple:
        return self.table, self.row, self.col


@dataclass
class ParaBox:
    """A top-level paragraph: photos can be put under it."""
    page: int               # 0-based: the page its last line is on
    rect: tuple             # (x, y, w, h) of the part on that page
    index: int              # position among the top-level items of the original document


@dataclass
class PlacedPhoto:
    """A photo standing in a table that was made under a paragraph."""
    page: int
    rect: tuple
    para: int               # the paragraph (as ParaBox.index)
    order: int              # which of that paragraph's photos, from 0


def _cluster(values, tolerance: float = 0.8) -> list[float]:
    out: list[float] = []
    for v in sorted(values):
        if not out or v - out[-1] > tolerance:
            out.append(v)
    return out


def _column_edges(xs: list, widths: list) -> list | None:
    """Where the table's grid columns begin and end on the page: the file's
    column widths fitted between the outermost lines drawn, each edge moved
    onto a drawn line when one is near. A page may draw only some of the
    column lines — where all its rows have merged cells — so the lines alone
    are not enough. None when the file's widths do not fit what is drawn."""
    total = sum(widths)
    if total <= 0 or len(xs) < 2:
        return None
    k = (xs[-1] - xs[0]) / total
    if not 0.04 <= k <= 0.065:                  # widths are in twentieths of a point
        return None
    edges, x = [xs[0]], xs[0]
    for width in widths:
        x += width * k
        near = min(xs, key=lambda line: abs(line - x))
        edges.append(near if abs(near - x) < 3.0 else x)
    return edges


def _alike(a: float, b: float) -> bool:
    return abs(a - b) <= max(2, 0.06 * max(a, b))


def _match_rows(parts, rows, guesses: int) -> list:
    """For every drawn row of a table, in order: the file row it shows, or
    None for a heading row repeated at the top of a later page.

    ``parts``: the table's pieces page by page, each (page, xs, ys, amount of
    text per drawn row); ``rows``: the file's rows as (cells, amount of text,
    is a heading) or None when the file could not be read — the drawn rows
    are then simply counted. A row carried over a page break is known by its
    text being shared between the two pages; ``guesses`` more page breaks may
    be taken for such a row when the rest of it is empty.
    """
    headings = 0
    for _spans, _amount, heading in rows or ():
        if not heading:
            break
        headings += 1
    out, nxt, last = [], 0, None                # last: (file row, text of it drawn) at a page end
    for part_no, (_page, _xs, _ys, amounts) in enumerate(parts):
        first = 0                               # the first row here that is not a repeated heading
        if rows is not None and part_no and nxt >= headings:
            while first < min(headings, len(amounts)) and \
                    (rows[first][1] == 0 or _alike(amounts[first], rows[first][1])):
                first += 1
        shown = 0                               # text of the last row here, earlier pages included
        for r, amount in enumerate(amounts):
            if r < first:
                out.append(None)
                continue
            shown = amount
            if r == first and rows is not None and last is not None and last[0] < len(rows):
                whole, so_far = rows[last[0]][1], last[1] + amount
                unfinished = not _alike(last[1], whole)
                shared = unfinished and _alike(so_far, whole)
                # a row longer than a page: a page in the middle shows nothing else
                middle = unfinished and not shared and so_far < whole \
                    and len(amounts) - first == 1 and part_no < len(parts) - 1
                guessed = guesses > 0 and amount == 0 and not unfinished
                if shared or middle or guessed:
                    guesses -= 1 if guessed else 0
                    out.append(last[0])
                    shown = so_far
                    continue
            out.append(nxt)
            nxt += 1
        last = (out[-1], shown) if amounts and out[-1] is not None else None
    return out


class RenderedDoc:
    """One laid-out document: page sizes, page pictures, and where its cells
    and paragraphs are.

    ``inserted``, ``anchored`` and ``in_cells`` come from the writer (see
    DocPlan): what it added to a document that existed before. Tables and
    paragraphs are then numbered as in the original document, and the added
    ones are not offered as places to put photos.

    ``removed``, ``removed_tables``: what the writer took away with its
    pictures; the numbers given here stay those of the document as it was
    opened. ``pictures``: the pictures the document had and still has.

    ``cell_photos``: {(table, row, col): (page, rect)} of the photos put into
    the document's own cells. ``block_frames``: {paragraph: [(page, rect)]} of
    the tables made under paragraphs. ``existing``: {picture number: (page,
    rect)} of the pictures the document had before."""

    @classmethod
    def of(cls, data: bytes, plan) -> "RenderedDoc":
        """The drawn document with all the writer knows about it (a DocPlan)."""
        return cls(data, plan.inserted, plan.anchored, plan.in_cells, plan.removed,
                   plan.removed_tables, plan.pictures)

    def __init__(self, data: bytes, inserted=(), anchored=None, in_cells=(), removed=(),
                 removed_tables=(), pictures=()):
        self._inserted = sorted(inserted)
        self._added = set(self._inserted)
        self._removed = sorted(removed)
        self._removed_tables = sorted(removed_tables)
        self._doc = rdocx.Document.from_bytes(for_drawing(data))
        self.page_count = self._doc.page_count(**_FONTS)
        self.pages: list[tuple[float, float]] = []
        for i in range(self.page_count):
            page = self._doc.layout_page(i, **_FONTS)
            self.pages.append((page.width, page.height))
        self._svg: dict[int, str] = {}
        self._fragments = sorted(self._doc.layout(**_FONTS),
                                 key=lambda f: (f.physical_page, f.bounds.y))
        # which top-level items are tables and which paragraphs: read from the file
        # itself (asking the engine for its story takes about a second on a long document)
        self._body = _body_items(data)
        kinds = {f"{_W}tbl": "table", f"{_W}p": "paragraph"}
        self._items = [(kinds[item.tag], index) for index, item in enumerate(self._body) if item.tag in kinds]
        self._text_cache: dict[int, list] = {}
        self._body_cache: dict[int, list] = {}
        self._furniture: set | None = None
        self._picture_furniture: set | None = None
        self.cells: list[CellBox] = self._find_cells(data)
        self.paragraphs: list[ParaBox] = self._find_paragraphs()
        self.placed: list[PlacedPhoto] = self._find_placed(anchored or {})
        self.block_frames: dict[int, list] = {}
        for frag in self._fragments:
            if frag.body_index in (anchored or {}):
                b = frag.bounds
                self.block_frames.setdefault(anchored[frag.body_index], []).append(
                    (frag.physical_page - 1, (b.x, b.y, b.width, b.height)))
        self.cell_photos: dict[tuple, tuple] = self._find_cell_photos(in_cells)
        self.existing: dict[int, tuple] = self._find_existing(pictures)

    @staticmethod
    def _as_opened(n: int, gone: list) -> int:
        """A number counted among what is left → the number it had before
        the items in ``gone`` were taken away."""
        for g in gone:
            if g <= n:
                n += 1
        return n

    def _original(self, body: int) -> int:
        """Position of a top-level item of the drawn document → its position
        in the document as it was opened."""
        return self._as_opened(body - bisect_left(self._inserted, body), self._removed)

    def _find_existing(self, pictures) -> dict:
        """Where the pictures the document had are drawn. A drawn picture is
        one of them when it stands in a top-level item the writer did not add
        and is not a photo the writer put into a cell; within one item they
        come in the order of the file, and the size has to agree."""
        if not pictures:
            return {}
        ours = {(page, tuple(round(v, 1) for v in rect)) for page, rect in self.cell_photos.values()}
        by_item: dict[int, list] = {}
        for page in range(self.page_count):
            for rect in self.pictures(page):
                if (page, tuple(round(v, 1) for v in rect)) in ours:
                    continue
                x, y = rect[0] + rect[2] / 2, rect[1] + rect[3] / 2
                holder = None
                for frag in self._fragments:
                    b = frag.bounds
                    if frag.physical_page - 1 == page and b.x - 2 <= x <= b.x + b.width + 2 \
                            and b.y - 2 <= y <= b.y + b.height + 2:
                        holder = frag.body_index       # the last one: the innermost in reading order
                if holder is None or holder in self._added:
                    continue                            # a header, a watermark, or one of the writer's
                by_item.setdefault(self._original(holder), []).append((page, rect))
        out = {}
        for info in pictures:
            drawn = by_item.get(info["body"], [])
            match = next((i for i, (_page, rect) in enumerate(drawn)
                          if abs(rect[2] - info["w"]) < 1.5 and abs(rect[3] - info["h"]) < 1.5), None)
            if match is not None:
                out[info["k"]] = drawn.pop(match)
        return out

    def page_png(self, index: int, dpi: float = 110.0) -> bytes:
        return bytes(self._doc.render_page_to_png(index, float(dpi), **_FONTS))

    def _page_svg(self, index: int) -> str:
        if index not in self._svg:
            svg = self._doc.render_page_to_svg(index, **_FONTS).svg
            start = svg.find("<style")              # the fonts: megabytes, cut out by hand —
            end = svg.find("</style>", start)       # a pattern is slow on a text this long
            if 0 <= start < end:
                svg = svg[:start] + svg[end + 8:]
            self._svg[index] = _PAYLOAD.sub('href=""', svg)
        return self._svg[index]

    def pictures(self, index: int) -> list[tuple]:
        """(x, y, w, h) of every picture drawn on a page, in drawing order."""
        return [tuple(float(v) for v in m) for m in _IMAGE.findall(self._page_svg(index))]

    def _file_tables(self, data: bytes) -> dict:
        """What the file itself says about every top-level table, by its
        position in the body: (rows, widths of the grid columns). A row is
        (its cells as (first grid column, columns spanned), how much text it
        holds, whether it is a heading row repeated on every page)."""
        def qn(name):                               # "w:tbl" → the full name
            return _W + name.split(":", 1)[1]

        body = self._body
        out = {}
        for position, item in enumerate(body):
            if item.tag != qn("w:tbl"):
                continue
            rows = []
            for tr in item.findall(qn("w:tr")):
                before = tr.find(f"{qn('w:trPr')}/{qn('w:gridBefore')}")
                col = int(before.get(qn("w:val")) or 0) if before is not None else 0
                spans = []
                for tc in tr.findall(qn("w:tc")):
                    span = tc.find(f"{qn('w:tcPr')}/{qn('w:gridSpan')}")
                    width = int(span.get(qn("w:val")) or 1) if span is not None else 1
                    spans.append((col, width))
                    col += width
                text = "".join("".join(t.itertext()) for t in tr.iter(qn("w:t")))
                heading = tr.find(f"{qn('w:trPr')}/{qn('w:tblHeader')}") is not None
                rows.append((spans, len("".join(text.split())), heading))
            grid = item.find(qn("w:tblGrid"))
            widths = [float(col.get(qn("w:w")) or 0) for col in grid.findall(qn("w:gridCol"))] \
                if grid is not None else []
            out[position] = (rows, widths)
        return out

    def _texts(self, page: int) -> list[tuple]:
        """(x, baseline y, number of characters) of every piece of text on a page."""
        if page not in self._text_cache:
            self._text_cache[page] = [
                (float(xs.split()[0]), float(y), len("".join(html.unescape(text).split())))
                for y, xs, text in _TEXT.findall(self._page_svg(page)) if xs.strip()]
        return self._text_cache[page]

    def _body_texts(self, page: int) -> list[tuple]:
        """The same without what every page carries in the same place — the
        header, the footer, a watermark across the page."""
        if self._furniture is None:
            other = 1 if page == 0 else 0
            self._furniture = set()
            if self.page_count > 1:
                here = {(round(x), round(y), n) for x, y, n in self._texts(page)}
                there = {(round(x), round(y), n) for x, y, n in self._texts(other)}
                self._furniture = here & there
        if page not in self._body_cache:            # asked for once per table row: kept
            self._body_cache[page] = [t for t in self._texts(page)
                                      if (round(t[0]), round(t[1]), t[2]) not in self._furniture]
        return self._body_cache[page]

    def _body_pictures(self, page: int) -> list[tuple]:
        """Pictures of a page without those every page has in the same place (a watermark)."""
        if self._picture_furniture is None:
            self._picture_furniture = set()
            if self.page_count > 1:
                self._picture_furniture = {tuple(round(v) for v in r) for r in self.pictures(0)} & \
                    {tuple(round(v) for v in r) for r in self.pictures(1)}
        return [r for r in self.pictures(page) if tuple(round(v) for v in r) not in self._picture_furniture]

    def _find_cells(self, data: bytes) -> list[CellBox]:
        """Cells of bordered tables, from the border lines the page draws.

        Rows are numbered as in the file. A page may show more rows than the
        table has — a tall row carried over to the next page appears on both,
        and a heading row may be repeated — so the drawn rows are matched to
        the file's by the amount of text in them. Cells merged across columns
        are taken from the file as well: the page draws no line inside them.
        """
        file_tables = self._file_tables(data)
        tables = [body for kind, body in self._items if kind == "table" and body not in self._added]
        number = {body: self._as_opened(n, self._removed_tables) for n, body in enumerate(tables)}
        drawn: dict[int, list] = {}             # table body index -> [(page, xs, ys, text per row)]
        for frag in self._fragments:
            if frag.body_index not in number:
                continue
            page = frag.physical_page - 1
            b = frag.bounds
            left, top, right, bottom = b.x - 1.5, b.y - 1.5, b.x + b.width + 1.5, b.y + b.height + 1.5
            xs, across = [], []
            for x1, y1, x2, y2 in ((float(a), float(c), float(d), float(e))
                                   for a, c, d, e in _LINE.findall(self._page_svg(page))):
                if not (left <= min(x1, x2) and max(x1, x2) <= right
                        and top <= min(y1, y2) and max(y1, y2) <= bottom):
                    continue
                if abs(x1 - x2) < 0.05 and abs(y1 - y2) > 1:
                    xs.append(x1)
                elif abs(y1 - y2) < 0.05 and abs(x1 - x2) > 1:
                    across.append((min(x1, x2), max(x1, x2), y1))
            xs = _cluster(xs)
            # a border runs from one column line to another; underlined text is drawn
            # with lines too, but those begin and end where the words do
            ys = _cluster([y for x1, x2, y in across
                           if any(abs(x1 - x) < 1.5 for x in xs) and any(abs(x2 - x) < 1.5 for x in xs)])
            # a tall row broken between two pages has no line where it breaks:
            # the piece of the table ends there all the same
            for edge in (b.y, b.y + b.height):
                if all(abs(edge - y) > 2.5 for y in ys):
                    ys = sorted(ys + [edge])
            if len(xs) < 2 or len(ys) < 2:
                continue
            amounts = [sum(n for x, y, n in self._body_texts(page)
                           if xs[0] - 1 <= x <= xs[-1] + 1 and ys[r] < y <= ys[r + 1] + 0.5)
                       for r in range(len(ys) - 1)]
            drawn.setdefault(frag.body_index, []).append((page, xs, ys, amounts))

        cells: list[CellBox] = []
        for body, parts in drawn.items():
            rows, widths = file_tables.get(body, (None, []))
            assigned = _match_rows(parts, rows, 0)
            if rows is not None:
                over = max((a for a in assigned if a is not None), default=-1) + 1 - len(rows)
                if over > 0:                    # still more rows drawn than the table has
                    assigned = _match_rows(parts, rows, over)
            grid = max((col + width for spans, _n, _h in rows or () for col, width in spans), default=0)
            flat = iter(assigned)
            for page, xs, ys, _amounts in parts:
                pictures = self._body_pictures(page)
                edges = _column_edges(xs, widths) if grid and grid == len(widths) else None
                for r in range(len(ys) - 1):
                    row = next(flat)
                    if row is None:
                        continue                # a repeated heading row: the real one is on an earlier page
                    if rows is not None and row < len(rows) and edges is not None:
                        spans, at = rows[row][0], edges
                    else:
                        spans, at = [(c, 1) for c in range(len(xs) - 1)], xs
                    for col, width in spans:
                        if col + width < len(at):
                            left, right = at[col], at[col + width]
                            lowest = max((y + 3.0 for x, y, _n in self._body_texts(page)
                                          if left - 0.5 <= x < right and ys[r] < y <= ys[r + 1] + 0.5),
                                         default=None)
                            # a picture already in the cell takes room as its text does
                            lowest = max([y + h + 2.0 for x, y, w, h in pictures
                                          if left - 1 <= x and x + w <= right + 1
                                          and ys[r] - 1 <= y and y + h <= ys[r + 1] + 1]
                                         + ([lowest] if lowest is not None else []), default=None)
                            cells.append(CellBox(page, (left, ys[r], right - left, ys[r + 1] - ys[r]),
                                                 number[body], row, col,
                                                 0.0 if lowest is None else lowest - ys[r]))
        return cells

    def _find_cell_photos(self, in_cells) -> dict:
        """Where the photos put into the document's cells are drawn: the
        picture of the size the writer gave, in or nearest to that cell."""
        out = {}
        for item in in_cells or ():
            key, best = tuple(item["key"]), None
            for cell in self.cells:
                if cell.key != key:
                    continue
                cx, cy, cw, ch = cell.rect
                for rect in self.pictures(cell.page):
                    if abs(rect[2] - item["w"]) > 1.5 or abs(rect[3] - item["h"]) > 1.5:
                        continue
                    px, py = rect[0] + rect[2] / 2, rect[1] + rect[3] / 2
                    away = max(cx - px, px - (cx + cw), 0.0) + max(cy - py, py - (cy + ch), 0.0)
                    if best is None or away < best[0]:
                        best = (away, cell.page, rect)
            # a photo in front of the text may hang far out of a small cell
            if best is not None and (best[0] < 60.0 or item.get("wrap") == "front"):
                out[key] = (best[1], best[2])
        return out

    def cell_heights(self) -> dict:
        """{(table, row, col): height}; the parts of a cell that runs over to
        another page are added up."""
        out: dict[tuple, float] = {}
        for cell in self.cells:
            out[cell.key] = out.get(cell.key, 0.0) + cell.rect[3]
        return out

    def _find_paragraphs(self) -> list[ParaBox]:
        own = {body for kind, body in self._items if kind == "paragraph" and body not in self._added}
        last = {}
        for frag in self._fragments:                # in reading order: the last part wins
            if frag.body_index in own:
                last[frag.body_index] = frag
        out = []
        for body, frag in sorted(last.items()):
            b = frag.bounds
            out.append(ParaBox(frag.physical_page - 1, (b.x, b.y, b.width, b.height), self._original(body)))
        return out

    def _find_placed(self, anchored: dict) -> list[PlacedPhoto]:
        """The photos of every table made under a paragraph, in reading order
        — which is the order they were given in."""
        out = []
        for body, para in sorted(anchored.items()):
            order = 0
            for frag in self._fragments:
                if frag.body_index != body:
                    continue
                page, b = frag.physical_page - 1, frag.bounds
                inside = [r for r in self.pictures(page)
                          if b.x - 2 <= r[0] + r[2] / 2 <= b.x + b.width + 2
                          and b.y - 2 <= r[1] + r[3] / 2 <= b.y + b.height + 2]
                tops = _cluster([r[1] for r in inside], tolerance=3.0)    # a row's photos share their top
                inside.sort(key=lambda r: (min(range(len(tops)), key=lambda i: abs(tops[i] - r[1])), r[0]))
                for rect in inside:
                    out.append(PlacedPhoto(page, rect, para, order))
                    order += 1
        return out

    def cell_at(self, page: int, x: float, y: float) -> CellBox | None:
        for cell in self.cells:
            cx, cy, cw, ch = cell.rect
            if cell.page == page and cx <= x < cx + cw and cy <= y < cy + ch:
                return cell
        return None
