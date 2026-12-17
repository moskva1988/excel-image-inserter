"""A placed photo as a thing of its own: its size in a cell, in line with the
text or in front of it, and the settings of a block of photos under a line."""

import pytest
from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml.ns import qn
from docx.shared import Cm
from PIL import Image

from app.core import doc_render
from app.core.word_writer import build_document, document_bytes
from app.ui.word_tab import build_and_draw

needs_engine = pytest.mark.skipif(not doc_render.available(), reason="rdocx is not installed")


@pytest.fixture
def photos(tmp_path):
    out = []
    for i, size in enumerate([(1600, 1200), (1200, 1600), (1920, 1080), (1000, 1000), (800, 600)]):
        path = tmp_path / f"p{i + 1}.jpg"
        Image.new("RGB", size, (200, 40 + i * 30, 60)).save(path, quality=80)
        out.append(str(path))
    return out


@pytest.fixture
def form(tmp_path):
    """Text, then a bordered table: three rows 4.2 cm tall and one row with no
    height of its own."""
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(section, side, Cm(2))
    doc.add_heading("Weekly condition report", level=1)
    doc.add_paragraph("Findings and photographs are listed below.")
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    for i, text in enumerate(("Zone", "Finding", "Photo")):
        table.rows[0].cells[i].text = text
    for zone in ("Forecastle deck", "Main deck port", "Poop deck"):
        row = table.add_row()
        row.cells[0].text, row.cells[1].text = zone, "Good."
        row.height, row.height_rule = Cm(4.2), WD_ROW_HEIGHT_RULE.AT_LEAST
    table.add_row().cells[0].text = "Notes"
    doc.add_paragraph("Signed: ________")
    path = tmp_path / "form.docx"
    doc.save(path)
    return str(path)


def base(form, **over):
    p = {"doc_path": form, "cols": 2, "rows": 3, "caption": "none", "caption_pt": 9, "title": "",
         "use_groups": False, "groups": [{"title": "All", "images": []}], "max_px": 800,
         "placements": [], "after": []}
    p.update(over)
    return p


def empty_page(form):
    """The document before anything is put into it: its cells by key."""
    shown = doc_render.RenderedDoc(document_bytes(base(form))[0])
    return {cell.key: cell for cell in shown.cells}, shown.cell_heights()


def place(cells, key, path, **more):
    """A placement as the Word tab gives it: with what the drawn page says about the cell."""
    cell = cells[key]
    return dict({"table": key[0], "row": key[1], "col": key[2], "path": path,
                 "cell_w": cell.rect[2], "cell_h": cell.rect[3], "used": cell.used}, **more)


# ── In a cell ─────────────────────────────────────────────────────────────────
@needs_engine
def test_photo_fitted_to_its_cell_leaves_the_cell_as_it_was(form, photos):
    cells, before = empty_page(form)
    places = [place(cells, (0, 1, 2), photos[1], size="cell"),      # an upright photo in an empty cell
              place(cells, (0, 2, 1), photos[0], size="cell"),      # under the text of its cell
              place(cells, (0, 3, 2), photos[2], size="cell")]
    _params, shown, plan = build_and_draw(base(form, placements=places))
    after = shown.cell_heights()
    for key in before:
        assert after[key] == pytest.approx(before[key], abs=0.8), key
    assert len(shown.cell_photos) == 3
    for item in plan.in_cells:
        page, (x, y, w, h) = shown.cell_photos[tuple(item["key"])]
        cx, cy, cw, ch = cells[tuple(item["key"])].rect
        assert cx <= x and x + w <= cx + cw and cy <= y and y + h <= cy + ch     # all of it inside
        assert h > 0.6 * (ch - cells[tuple(item["key"])].used) or w > 0.9 * (cw - 12)  # and as large as fits


@needs_engine
def test_photo_as_wide_as_the_cell_makes_the_row_taller(form, photos):
    cells, before = empty_page(form)
    _params, shown, _plan = build_and_draw(base(form, placements=[
        place(cells, (0, 1, 2), photos[1], size="width")]))            # 3:4 upright, a cell some 5.6 cm wide
    assert shown.cell_heights()[(0, 1, 2)] > before[(0, 1, 2)] + 40
    _page, (_x, _y, w, _h) = shown.cell_photos[(0, 1, 2)]
    assert w == pytest.approx(cells[(0, 1, 2)].rect[2] - 11.8, abs=1.0)


@needs_engine
def test_photo_of_a_chosen_width(form, photos):
    cells, before = empty_page(form)
    _params, shown, _plan = build_and_draw(base(form, placements=[
        place(cells, (0, 2, 2), photos[0], size="custom", width=72.0)]))
    _page, (_x, _y, w, h) = shown.cell_photos[(0, 2, 2)]
    assert (w, h) == (pytest.approx(72.0, abs=0.5), pytest.approx(54.0, abs=0.5))
    assert shown.cell_heights()[(0, 2, 2)] == pytest.approx(before[(0, 2, 2)], abs=0.8)


@needs_engine
def test_a_low_cell_is_kept_too_and_the_photo_comes_out_small(form, photos):
    """One line tall, or nearly full of text: "Fit cell" still means the cell
    stays as it is. The photo is small then; a size is given to it by hand."""
    cells, before = empty_page(form)
    assert cells[(0, 4, 2)].rect[3] < 30                               # an empty row, one line tall
    _params, shown, plan = build_and_draw(base(form, placements=[
        place(cells, (0, 4, 2), photos[0], size="cell"),
        place(cells, (0, 0, 1), photos[2], size="cell")]))             # the heading row, under its text
    assert all(item["limited"] for item in plan.in_cells)
    after = shown.cell_heights()
    assert after[(0, 4, 2)] == pytest.approx(before[(0, 4, 2)], abs=1.0)
    assert after[(0, 0, 1)] == pytest.approx(before[(0, 0, 1)], abs=1.0)
    # under the text there is no line to give: that photo lies over the cell, and says so
    how = {tuple(item["key"]): (item["wrap"], item["no_room"]) for item in plan.in_cells}
    assert how == {(0, 4, 2): ("inline", False), (0, 0, 1): ("front", True)}
    _page, (_x, y, _w, h) = shown.cell_photos[(0, 0, 1)]
    cx, cy, cw, ch = cells[(0, 0, 1)].rect
    assert cy - 1 <= y and y + h <= cy + ch + 1
    _page, (_x, _y, w, h) = shown.cell_photos[(0, 4, 2)]
    assert 10 <= h <= cells[(0, 4, 2)].rect[3] and w < 40


@needs_engine
def test_photo_in_front_of_the_text_moves_nothing(form, photos):
    cells, before = empty_page(form)
    places = [place(cells, (0, 1, 1), photos[0], size="cell", wrap="front"),     # over the text "Good."
              place(cells, (0, 4, 2), photos[1], size="custom", width=90.0, wrap="front")]
    doc, _plan = build_document(base(form, placements=places))
    assert len(doc.element.body.xpath(".//wp:anchor")) == 2 and not doc.element.body.xpath(".//wp:inline")
    assert [len(cell.paragraphs) for cell in doc.tables[0].rows[1].cells] == [1, 1, 1]   # no line added

    _params, shown, _plan = build_and_draw(base(form, placements=places))
    after = {cell.key: cell.rect for cell in shown.cells}
    for key, cell in cells.items():
        assert after[key] == pytest.approx(cell.rect, abs=0.3), key      # not one cell moved or grew
    _page, (x, y, w, h) = shown.cell_photos[(0, 1, 1)]
    cx, cy, cw, ch = cells[(0, 1, 1)].rect
    assert x + w / 2 == pytest.approx(cx + cw / 2, abs=2.0)             # in the middle of its cell
    assert y + h / 2 == pytest.approx(cy + ch / 2, abs=3.0)
    assert h == pytest.approx(ch - 4, abs=1.0) or w == pytest.approx(cw - 11.8, abs=1.0)


# ── A block of photos under a line ────────────────────────────────────────────
def made_table(form, photos, **block):
    doc, _plan = build_document(base(form, after=[dict({"para": 1, "paths": photos}, **block)]))
    return doc, doc.tables[0]


def widths(table):
    return [int(e.get("cx")) / 12700 for e in table._tbl.xpath(".//wp:extent")]


def test_columns_of_a_block_are_its_own(form, photos):
    _doc, table = made_table(form, photos[:3], cols=1)                 # one under another
    assert (len(table.rows), len(table.columns)) == (3, 1)
    _doc, table = made_table(form, photos[:3], cols=3)
    assert (len(table.rows), len(table.columns)) == (1, 3)
    _doc, table = made_table(form, photos[:5], cols=4)
    assert (len(table.rows), len(table.columns)) == (2, 4)


def test_photos_of_a_block_take_the_width_given(form, photos):
    _doc, table = made_table(form, [photos[0], photos[2]], cols=2, width=120.0)
    assert widths(table) == [pytest.approx(120.0, abs=0.2)] * 2
    assert table.columns[0].width.pt == pytest.approx(128.0, abs=0.2)  # the table closes in on them
    usable = Cm(21).pt - 2 * Cm(2).pt
    _doc, table = made_table(form, [photos[0], photos[2]], cols=2, width=5000.0)
    assert max(widths(table)) == pytest.approx(usable / 2 - 8, abs=0.2)  # never wider than its column


def test_upright_photos_get_an_upright_frame(form, photos):
    _doc, table = made_table(form, [photos[1]], cols=2)                # 1200×1600
    extent = table._tbl.xpath(".//wp:extent")[0]
    w, h = int(extent.get("cx")) / 12700, int(extent.get("cy")) / 12700
    assert h == pytest.approx(w * 4 / 3, abs=0.5)


def test_captions_and_lines_of_a_block_are_its_own(form, photos):
    doc, table = made_table(form, photos[:2], captions=True, borders=False)
    assert [c.paragraphs[-1].text for c in table.rows[0].cells] == ["Photo 1", "Photo 2"]
    assert table._tbl.tblPr.find(qn("w:tblBorders")) is None
    doc, table = made_table(form, photos[:2], captions=False, borders=True)
    assert [len(c.paragraphs) for c in table.rows[0].cells] == [1, 1]
    assert table._tbl.tblPr.find(qn("w:tblBorders")) is not None


@needs_engine
def test_preview_knows_the_frame_of_every_block(form, photos):
    data, plan = document_bytes(base(form, after=[{"para": 1, "paths": photos[:3], "cols": 3},
                                                  {"para": 3, "paths": photos[3:4], "cols": 1}]))
    shown = doc_render.RenderedDoc(data, plan.inserted, plan.anchored, plan.in_cells)
    assert sorted(shown.block_frames) == [1, 3]
    for photo in shown.placed:
        page, (fx, fy, fw, fh) = shown.block_frames[photo.para][0]
        x, y, w, h = photo.rect
        assert page == photo.page and fx <= x and x + w <= fx + fw and fy <= y and y + h <= fy + fh


# ── On the page, with the mouse ───────────────────────────────────────────────
import time                                                         # noqa: E402

from PyQt5.QtCore import QEvent, QPoint, QPointF, QSettings, Qt     # noqa: E402
from PyQt5.QtGui import QMouseEvent                                 # noqa: E402
from PyQt5.QtTest import QTest                                      # noqa: E402
from PyQt5.QtWidgets import QApplication                            # noqa: E402

import app.ui.main_window as mw                                     # noqa: E402

ORG = "ImageManagerTests"


class Page:
    """The Word tab with a drawn document, and a hand on the mouse."""

    def __init__(self, win):
        self.win, self.tab = win, win.word_tab
        self.view = self.tab.page_preview
        self.port = self.view.viewport()
        self.drawn = 0
        self.tab._renderer.drawn.connect(lambda token, _result: setattr(self, "drawn", token))
        self.tab._renderer.failed.connect(lambda token, message: pytest.fail(message))

    def settle(self, limit=30.0):
        """Wait until the page shows the latest state."""
        end = time.time() + limit
        QTest.qWait(250)                                            # the redraw is asked for after a moment
        while time.time() < end and self.drawn < self.tab._token:
            QTest.qWait(20)
        QTest.qWait(50)
        assert self.drawn >= self.tab._token, "the page was not drawn in time"

    def at(self, page, rect, fx=0.5, fy=0.5) -> QPoint:
        r = self.view._on_page(page, rect)
        return QPoint(int(r.left() + r.width() * fx), int(r.top() + r.height() * fy))

    def move(self, pos, held=Qt.LeftButton):
        QApplication.sendEvent(self.port, QMouseEvent(QEvent.MouseMove, QPointF(pos), Qt.NoButton, held,
                                                      Qt.NoModifier))

    def drag(self, start, end):
        QTest.mousePress(self.port, Qt.LeftButton, Qt.NoModifier, start)
        for i in range(1, 6):
            self.move(QPoint(start.x() + (end.x() - start.x()) * i // 5, start.y() + (end.y() - start.y()) * i // 5))
        QTest.mouseRelease(self.port, Qt.LeftButton, Qt.NoModifier, end)

    def click(self, pos):
        QTest.mouseClick(self.port, Qt.LeftButton, Qt.NoModifier, pos)

    def photos_under(self, para):
        return self.view._blocks[para]["photos"]


@pytest.fixture
def page(qt_application, monkeypatch, form, photos):
    if not doc_render.available():
        pytest.skip("rdocx is not installed")
    monkeypatch.setattr(mw, "SETTINGS_ORG", ORG)          # never the person's own settings
    monkeypatch.delenv("IMAGE_MANAGER_SHOW_OFFER", raising=False)
    QSettings(ORG, ORG).clear()
    win = mw.MainWindow()
    win.setAttribute(Qt.WA_DontShowOnScreen, True)
    win.resize(1300, 1000)
    win.show()
    win.tab_stack.setCurrentIndex(2)
    win.library.add(photos)
    word = win.word_tab
    word.cb_grid.setChecked(False)
    word.rb_open.setChecked(True)
    word.le_file.setText(form)
    word._on_file_mode_changed()
    hand = Page(win)
    hand.settle()
    yield hand
    win.close()
    QSettings(ORG, ORG).clear()


def test_photos_of_a_block_are_handled_on_the_page(page, photos):
    view, tab = page.view, page.tab
    line = next(p for p in view._paragraphs if p.index == 1)
    target = view._target(page.at(line.page, line.rect))
    assert target[0] == "under" and target[1].index == 1
    view._land(photos[:3], target)                                  # what a drop from the list does
    assert [kind for kind, *_rest in view._pending].count("photo") == 3     # sketched at once
    page.settle()
    assert tab._blocks[1]["paths"] == photos[:3] and view._pending == []
    assert view.selected() == {"kind": "block", "para": 1, "path": photos[0]} and view.bar.isVisible()

    first, second, third = page.photos_under(1)                     # two in a row, the third below
    page.click(page.at(second[0], second[1]))                       # a click selects the photo
    assert view.selected()["path"] == photos[1] and view._selected_item()["path"] == photos[1]

    # dragged in front of the first one: a line marks the spot, and it lands there
    start, end = page.at(third[0], third[1]), page.at(first[0], first[1], fx=0.2)
    QTest.mousePress(page.port, Qt.LeftButton, Qt.NoModifier, start)
    page.move(end - QPoint(30, 0))
    page.move(end)
    assert view._drop[0] == "spot" and view._drop[1:3] == (1, 0) and view._drop[3] is not None
    QTest.mouseRelease(page.port, Qt.LeftButton, Qt.NoModifier, end)
    page.settle()
    assert tab._blocks[1]["paths"] == [photos[2], photos[0], photos[1]]

    # by mistake under another line — and back into its row, between the two
    tab._on_block_drop([photos[2]], 3, -1)
    page.settle()
    stray = page.photos_under(3)[0]
    left, right = page.photos_under(1)
    page.drag(page.at(stray[0], stray[1]), page.at(right[0], right[1], fx=0.1))
    page.settle()
    assert tab._blocks == {1: dict(tab._blocks[1], paths=[photos[0], photos[2], photos[1]])}

    # a corner pulled inwards: that photo gets the width, the others keep theirs
    item, other = page.photos_under(1)[0], page.photos_under(1)[1]
    page.click(page.at(item[0], item[1]))
    assert not view.bar.btn_all.isHidden() and not view.bar.for_all()
    corner = dict(view._handles(view._selected_item()))["br"].center()
    corner = QPoint(int(corner.x()), int(corner.y()))
    shown = view._on_page(item[0], item[1])
    page.drag(corner, corner - QPoint(int(shown.width() * 0.4), 0))
    page.settle()
    assert tab._blocks[1]["width"] is None
    assert tab._blocks[1]["own"][photos[0]]["width"] == pytest.approx(item[1][2] * 0.6, rel=0.06)
    assert page.photos_under(1)[0][1][2] == pytest.approx(item[1][2] * 0.6, rel=0.06)
    assert page.photos_under(1)[1][1][2] == pytest.approx(other[1][2], abs=0.6)

    # with "All photos" on, every photo of the block gets it
    view.bar.btn_all.click()
    view.bar.spin_w.setValue(4.0)
    page.settle()
    assert tab._blocks[1]["width"] == pytest.approx(4.0 / 2.54 * 72, abs=0.6) and tab._blocks[1]["own"] == {photos[0]: {}}
    wide = sorted(round(rect[2] / 72 * 2.54, 1) for _pg, rect, _path in page.photos_under(1))
    assert wide[1:] == [4.0, 4.0] and wide[0] < 4.0           # the upright one fits the same frame by its height
    view.bar.btn_all.click()

    # the bar: one column, no captions
    view.select_block(1)
    view.bar.button("cols", 1).click()
    page.settle()
    assert len({round(rect[1]) for _pg, rect, _path in page.photos_under(1)}) == 3      # one under another
    assert tab._blocks[1]["width"] is None
    assert view.bar.button("captions", True).isChecked()
    view.bar.button("captions", True).click()
    page.settle()
    assert tab._blocks[1]["captions"] is False and not view.bar.button("captions", True).isChecked()

    # the cross in a photo's corner takes it out
    item = page.photos_under(1)[1]
    page.move(page.at(item[0], item[1]), held=Qt.NoButton)
    cross = view._cross(view._hover).center()
    page.click(QPoint(int(cross.x()), int(cross.y())))
    page.settle()
    assert tab._blocks[1]["paths"] == [photos[0], photos[1]]

    view.select_block(1)                                            # and "Remove" takes the whole block
    view._on_bar_removed()
    page.settle()
    assert tab._blocks == {} and view._blocks == {} and not view.bar.isVisible()


def test_a_photo_in_a_cell_is_handled_on_the_page(page, photos):
    view, tab = page.view, page.tab
    cell = next(c for c in view._cells if c.key == (0, 1, 2))
    before = tab._cell_h[(0, 1, 2)]
    view._land([photos[1]], view._target(page.at(cell.page, cell.rect)))
    page.settle()
    shown = view._cell_photos[(0, 1, 2)]
    assert shown["size"] == "cell" and shown["rect"] is not None
    assert sum(c.rect[3] for c in view._cells if c.key == (0, 1, 2)) == pytest.approx(before, abs=0.8)
    assert view.selected() == {"kind": "cell", "key": (0, 1, 2)} and view.bar.isVisible()
    assert view.bar.button("size", "cell").isChecked() and view.bar.button("wrap", "inline").isChecked()

    view.bar.button("size", "width").click()                        # as wide as the cell: the row grows
    page.settle()
    assert sum(c.rect[3] for c in view._cells if c.key == (0, 1, 2)) > before + 40
    view.bar.button("wrap", "front").click()                        # in front of the text: it is itself again
    page.settle()
    assert sum(c.rect[3] for c in view._cells if c.key == (0, 1, 2)) == pytest.approx(before, abs=0.8)
    assert view._cell_photos[(0, 1, 2)]["rect"] is not None

    # a corner pulled: a size of its own
    view.bar.button("wrap", "inline").click()
    view.bar.button("size", "cell").click()
    page.settle()
    item = view._selected_item()
    corner = dict(view._handles(item))["br"].center()
    corner = QPoint(int(corner.x()), int(corner.y()))
    page.drag(corner, corner - QPoint(int(view._on_page(item["page"], item["rect"]).width() * 0.5), 0))
    page.settle()
    assert tab._placements[(0, 1, 2)]["size"] == "custom"
    assert view._cell_photos[(0, 1, 2)]["rect"][2] == pytest.approx(item["rect"][2] * 0.5, rel=0.08)

    # dragged to the cell below, then taken out with the Delete key
    other = next(c for c in view._cells if c.key == (0, 2, 2))
    item = view._selected_item()
    page.drag(page.at(item["page"], item["rect"]), page.at(other.page, other.rect, fy=0.8))
    page.settle()
    assert list(tab._placements) == [(0, 2, 2)] and view.selected() == {"kind": "cell", "key": (0, 2, 2)}
    QTest.keyClick(view, Qt.Key_Delete)
    page.settle()
    assert tab._placements == {} and view._cell_photos == {}


def test_the_last_save_can_be_undone(page, photos, form):
    tab = page.tab
    original = open(form, "rb").read()
    tab._on_block_drop(photos[:2], 1, -1)
    page.settle()
    assert tab.btn_undo.isHidden()
    tab._do_create()
    tab.worker.wait(20000)
    QTest.qWait(100)
    page.settle()
    assert len(Document(form).inline_shapes) == 2 and not tab.btn_undo.isHidden()
    tab._undo_last_save()
    page.settle()
    assert open(form, "rb").read() == original and tab.btn_undo.isHidden()
    assert tab._blocks == {} and len(page.view._paragraphs) == 3     # the document as it was, drawn again


# ── Size on the page in numbers, and weight in the file ───────────────────────
def stored_sides(doc):
    """Longest side, in pixels, of every picture kept in the document."""
    import io
    out = []
    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            out.append(max(Image.open(io.BytesIO(rel.target_part.blob)).size))
    return sorted(out)


def test_a_photo_can_be_stored_at_a_size_of_its_own(form, photos):
    doc, _plan = build_document(base(form, max_px=800, photo_px={photos[0]: 400, photos[2]: 0},
                                     after=[{"para": 1, "paths": photos[:3]}]))
    assert stored_sides(doc) == [400, 800, 1920]          # its own, the one for all, and as it is


def test_bar_tells_the_size_and_the_weight_and_both_can_be_changed(page, photos):
    view, tab, bar = page.view, page.tab, page.view.bar
    cell = next(c for c in view._cells if c.key == (0, 1, 2))
    view._land([photos[0]], view._target(page.at(cell.page, cell.rect)))
    page.settle()
    _page, (_x, _y, w, h) = view._cell_photos[(0, 1, 2)]["page"], view._cell_photos[(0, 1, 2)]["rect"]
    assert bar.spin_w.value() == pytest.approx(w / 72 * 2.54, abs=0.06)      # centimetres on the page
    assert bar.spin_h.value() == pytest.approx(h / 72 * 2.54, abs=0.06)

    end = time.time() + 10                                # the weight comes a moment later
    while time.time() < end and "..." in bar.lbl_weight.text():
        QTest.qWait(30)
    assert bar.lbl_weight.text().endswith("KB") and bar.combo_px.currentData() == 1600
    heavy = tab._weights[(photos[0], 1600)]
    assert "Photos in the file: ≈" in tab.lbl_weight.text() and "(1 photo)" in tab.lbl_weight.text()

    bar.combo_px.setCurrentIndex(bar.combo_px.findData(800))                 # stored smaller
    bar.combo_px.activated.emit(bar.combo_px.currentIndex())
    assert tab.params()["photo_px"] == {photos[0]: 800}
    end = time.time() + 10
    while time.time() < end and (photos[0], 800) not in tab._weights:
        QTest.qWait(30)
    assert tab._weights[(photos[0], 800)] < heavy and bar.combo_px.currentData() == 800
    assert view._cell_photos[(0, 1, 2)]["rect"][2] == pytest.approx(w, abs=0.5)   # the page is as it was

    bar.spin_w.setValue(3.0)                              # 3 cm wide, typed in
    page.settle()
    shown = view._cell_photos[(0, 1, 2)]["rect"]
    assert tab._placements[(0, 1, 2)]["size"] == "custom"
    assert shown[2] == pytest.approx(3.0 / 2.54 * 72, abs=0.6) and bar.spin_h.value() == pytest.approx(2.2, abs=0.11)
    bar.spin_h.setValue(1.5)                              # or the height: the width follows
    page.settle()
    shown = view._cell_photos[(0, 1, 2)]["rect"]
    assert shown[3] == pytest.approx(1.5 / 2.54 * 72, abs=0.8) and bar.spin_w.value() == pytest.approx(2.0, abs=0.11)

    # a block: the size of its photos, and what they weigh together
    line = next(p for p in view._paragraphs if p.index == 1)
    view._land(photos[1:3], view._target(page.at(line.page, line.rect)))
    page.settle()
    view.select_block(1)
    bar.spin_w.setValue(4.0)
    page.settle()
    assert tab._blocks[1]["width"] == pytest.approx(4.0 / 2.54 * 72, abs=0.6)
    assert max(rect[2] for _pg, rect, _path in page.photos_under(1)) == pytest.approx(4.0 / 2.54 * 72, abs=0.8)
    bar.combo_px.setCurrentIndex(bar.combo_px.findData(1200))
    bar.combo_px.activated.emit(bar.combo_px.currentIndex())
    assert tab.params()["photo_px"] == {photos[0]: 800, photos[1]: 1200, photos[2]: 1200}


# ── Sides set apart ("Fix ratio" off), and captions written by hand ───────────
def extents(element):
    return [(int(e.get("cx")) / 12700, int(e.get("cy")) / 12700) for e in element.xpath(".//wp:extent")]


def stored_shapes(doc):
    import io
    return sorted(round(w / h, 2) for w, h in (Image.open(io.BytesIO(rel.target_part.blob)).size
                                               for rel in doc.part.rels.values() if "image" in rel.reltype))


def test_sides_set_apart_cut_the_photo_and_never_stretch_it(form, photos):
    place_ = {"table": 0, "row": 1, "col": 2, "path": photos[0], "size": "custom",
              "width": 100.0, "height": 100.0, "ratio": False}                      # a 4:3 photo made square
    doc, _plan = build_document(base(form, placements=[place_]))
    assert extents(doc.element.body) == [(pytest.approx(100.0, abs=0.1), pytest.approx(100.0, abs=0.1))]
    assert stored_shapes(doc) == [1.0]                                              # cut to a square, not squeezed

    doc, _plan = build_document(base(form, placements=[dict(place_, ratio=True)]))  # the ratio kept: its own shape
    assert extents(doc.element.body) == [(pytest.approx(100.0, abs=0.1), pytest.approx(75.0, abs=0.1))]
    assert stored_shapes(doc) == [1.33]

    doc, table = made_table(form, photos[:3], cols=3, width=90.0, height=45.0, ratio=False)
    assert extents(table._tbl) == [(pytest.approx(90.0, abs=0.1), pytest.approx(45.0, abs=0.1))] * 3
    assert stored_shapes(doc) == [2.0, 2.0, 2.0]


def test_a_caption_written_by_hand_stands_in_place_of_the_automatic_one(form, photos):
    own = {photos[1]: "Crack in the weld, frame 42"}
    doc, _plan = build_document(base(form, caption="number", own_captions=own,
                                     after=[{"para": 1, "paths": photos[:3], "cols": 3}]))
    assert [c.paragraphs[-1].text for c in doc.tables[0].rows[0].cells] == \
        ["Photo 1", "Crack in the weld, frame 42", "Photo 3"]                       # the numbers go on
    doc, plan = build_document(base(form, caption="number", own_captions=own,       # and on the new pages
                                    groups=[{"title": "All", "images": photos[:3]}]))
    assert [box.caption for box in plan.photos] == ["Photo 1", "Crack in the weld, frame 42", "Photo 3"]


def test_fix_ratio_and_caption_on_the_page(page, photos):
    view, tab, bar = page.view, page.tab, page.view.bar
    cell = next(c for c in view._cells if c.key == (0, 1, 2))
    view._land([photos[0]], view._target(page.at(cell.page, cell.rect)))            # 4:3
    page.settle()
    assert bar.cb_ratio.isChecked() and bar.caption_row.isHidden()                   # no caption in a cell
    bar.spin_w.setValue(4.0)
    page.settle()
    assert bar.spin_h.value() == pytest.approx(3.0, abs=0.11)                        # the other side follows

    bar.cb_ratio.click()                                                             # the sides are set apart
    page.settle()
    assert tab._placements[(0, 1, 2)]["ratio"] is False and not bar.cb_ratio.isChecked()
    bar.spin_h.setValue(2.0)
    page.settle()
    _x, _y, w, h = view._cell_photos[(0, 1, 2)]["rect"]
    assert (w, h) == (pytest.approx(4.0 / 2.54 * 72, abs=0.8), pytest.approx(2.0 / 2.54 * 72, abs=0.8))
    assert bar.spin_w.value() == pytest.approx(4.0, abs=0.06)                        # the width stayed

    item = view._selected_item()                                                     # a corner pulled: each side by itself
    corner = dict(view._handles(item))["br"].center()
    corner = QPoint(int(corner.x()), int(corner.y()))
    shown = view._on_page(item["page"], item["rect"])
    page.drag(corner, corner + QPoint(-int(shown.width() * 0.25), int(shown.height() * 0.5)))
    page.settle()
    _x, _y, w2, h2 = view._cell_photos[(0, 1, 2)]["rect"]
    assert w2 == pytest.approx(w * 0.75, rel=0.06) and h2 == pytest.approx(h * 1.5, rel=0.06)

    bar.cb_ratio.click()                                                             # kept again: its own shape
    page.settle()
    _x, _y, w3, h3 = view._cell_photos[(0, 1, 2)]["rect"]
    assert tab._placements[(0, 1, 2)]["ratio"] is True and w3 / h3 == pytest.approx(4 / 3, rel=0.02)

    # a block: the caption of one photo, written by hand
    line = next(p for p in view._paragraphs if p.index == 1)
    view._land(photos[1:3], view._target(page.at(line.page, line.rect)))
    page.settle()
    assert not bar.caption_row.isHidden() and bar.edit_caption.text() == ""          # the first photo is selected
    bar.edit_caption.setText("Rust on the hatch coaming")
    bar.edit_caption.editingFinished.emit()
    page.settle()
    assert tab.params()["own_captions"] == {photos[1]: "Rust on the hatch coaming"}
    second = page.photos_under(1)[1]
    page.click(page.at(second[0], second[1]))
    assert bar.edit_caption.text() == ""                                             # the other photo: automatic
    first = page.photos_under(1)[0]
    page.click(page.at(first[0], first[1]))
    assert bar.edit_caption.text() == "Rust on the hatch coaming"
    view.select_block(1)
    assert bar.caption_row.isHidden()                                                # the block as a whole has none
    bar.cb_ratio.click()                                                             # its frame: a shape of its own
    page.settle()
    bar.spin_h.setValue(2.0)
    page.settle()
    assert tab._blocks[1]["ratio"] is False
    assert {round(rect[3] / 72 * 2.54, 1) for _pg, rect, _path in page.photos_under(1)} == {2.0}
    page.click(page.at(*page.photos_under(1)[0][:2]))
    bar.edit_caption.setText("")                                                     # emptied: automatic again
    bar.edit_caption.editingFinished.emit()
    assert tab.params()["own_captions"] == {}


# ── Each photo by itself: turned, aligned, of its own size ────────────────────
def test_a_turned_photo_stands_upright_in_the_file(form, photos):
    doc, _plan = build_document(base(form, rotate={photos[0]: 90}, max_px=800,
                                     placements=[{"table": 0, "row": 1, "col": 2, "path": photos[0],
                                                  "size": "custom", "width": 60.0}]))
    assert extents(doc.element.body) == [(pytest.approx(60.0, abs=0.1), pytest.approx(80.0, abs=0.1))]
    assert stored_shapes(doc) == [0.75]                      # a 4:3 photo, now 3:4

    doc, table = made_table(form, [photos[0], photos[2]], cols=2, width=90.0)
    plain = extents(table._tbl)
    doc, _plan = build_document(base(form, rotate={photos[2]: 270},
                                     after=[{"para": 1, "paths": [photos[0], photos[2]], "cols": 2, "width": 90.0}]))
    turned = extents(doc.tables[0]._tbl)
    assert turned[0] == plain[0] and turned[1][1] > turned[1][0]         # only the one that was turned


def test_photos_are_aligned_in_their_cells(form, photos):
    from docx.enum.text import WD_PARAGRAPH_ALIGNMENT as A
    doc, _plan = build_document(base(
        form,
        placements=[{"table": 0, "row": 1, "col": 2, "path": photos[0], "size": "custom", "width": 50.0,
                     "align": "right"},
                    {"table": 0, "row": 2, "col": 2, "path": photos[0], "size": "custom", "width": 50.0,
                     "align": "left", "wrap": "front", "cell_w": 160.0}],
        after=[{"para": 1, "paths": photos[:3], "cols": 3, "width": 60.0, "align": "left",
                "own": {photos[1]: {"align": "right"}}}]))
    block, own_table = doc.tables[0], doc.tables[1]
    assert [c.paragraphs[0].alignment for c in block.rows[0].cells] == [A.LEFT, A.RIGHT, A.LEFT]
    assert own_table.cell(1, 2).paragraphs[0].alignment == A.RIGHT
    offset = own_table.cell(2, 2)._tc.xpath(".//wp:positionH/wp:posOffset")[0].text
    assert int(offset) == 0                                   # in front of the text, at the left of the cell


def test_one_photo_of_a_block_can_have_a_size_of_its_own(form, photos):
    doc, table = made_table(form, photos[:3], cols=3, width=60.0,
                            own={photos[1]: {"width": 120.0},
                                 photos[2]: {"width": 80.0, "height": 40.0, "ratio": False}})
    assert extents(table._tbl) == [(pytest.approx(60.0, abs=0.1), pytest.approx(45.0, abs=0.1)),
                                   (pytest.approx(120.0, abs=0.1), pytest.approx(160.0, abs=0.1)),
                                   (pytest.approx(80.0, abs=0.1), pytest.approx(40.0, abs=0.1))]
    assert table.columns[0].width.pt == pytest.approx(128.0, abs=0.2)    # the columns hold the largest


def test_each_photo_is_turned_aligned_and_sized_by_itself(page, photos):
    view, tab, bar = page.view, page.tab, page.view.bar
    line = next(p for p in view._paragraphs if p.index == 1)
    view._land([photos[0], photos[2], photos[4]], view._target(page.at(line.page, line.rect)))
    page.settle()
    view.bar.button("cols", 3).click()
    page.settle()
    first, second, third = page.photos_under(1)
    page.click(page.at(second[0], second[1]))                 # the second photo, by itself
    assert bar.cb_ratio.isChecked() and bar._align["center"].isChecked() and not bar.for_all()

    bar.spin_w.setValue(3.0)                                  # smaller
    page.settle()
    now = page.photos_under(1)
    assert now[1][1][2] == pytest.approx(3.0 / 2.54 * 72, abs=0.8)
    assert now[0][1][2] == pytest.approx(first[1][2], abs=0.8) and now[2][1][2] == pytest.approx(third[1][2], abs=0.8)

    bar.btn_turn_right.click()                                # turned: it stands upright now
    page.settle()
    turned = page.photos_under(1)[1][1]
    assert tab.params()["rotate"] == {photos[2]: 90} and turned[3] > turned[2]
    assert page.photos_under(1)[0][1][2] > page.photos_under(1)[0][1][3]         # the others lie as they did
    bar.btn_turn_left.click()
    bar.btn_turn_left.click()                                 # and round the other way
    page.settle()
    assert tab.params()["rotate"] == {photos[2]: 270}

    bar._align["right"].click()                               # to the right of its cell
    page.settle()
    assert tab._blocks[1]["own"][photos[2]]["align"] == "right" and tab._blocks[1]["align"] == "center"
    assert bar._align["right"].isChecked()
    page.click(page.at(*page.photos_under(1)[0][:2]))
    assert bar._align["center"].isChecked()                   # the first photo was not touched

    bar.btn_all.click()                                       # now for all of them
    bar._align["left"].click()
    bar.btn_turn_right.click()
    page.settle()
    assert tab._blocks[1]["align"] == "left" and "align" not in tab._blocks[1]["own"][photos[2]]
    assert tab.params()["rotate"] == {photos[0]: 90, photos[4]: 90}              # 270 + 90: upright again
    bar.btn_all.click()

    cell = next(c for c in view._cells if c.key == (0, 1, 2))                   # a photo in a cell of the form
    view._land([photos[3]], view._target(page.at(cell.page, cell.rect)))
    page.settle()
    assert bar.btn_all.isHidden()
    bar.spin_w.setValue(2.0)
    bar._align["left"].click()
    page.settle()
    x, _y, w, _h = view._cell_photos[(0, 1, 2)]["rect"]
    assert tab._placements[(0, 1, 2)]["align"] == "left" and x - cell.rect[0] < 8
    bar._align["right"].click()
    page.settle()
    x, _y, w, _h = view._cell_photos[(0, 1, 2)]["rect"]
    assert cell.rect[0] + cell.rect[2] - (x + w) < 8


def test_a_cell_with_no_room_is_said_so_on_the_bar(page, photos):
    view, tab, bar = page.view, page.tab, page.view.bar
    key = (0, 0, 1)                                                     # the heading row: one line, full of text
    cell = next(c for c in view._cells if c.key == key)
    before = tab._cell_h[key]

    def height():
        return sum(c.rect[3] for c in view._cells if c.key == key)

    view._land([photos[0]], view._target(page.at(cell.page, cell.rect)))
    page.settle()
    assert height() == pytest.approx(before, abs=1.0)
    assert bar.button("wrap", "front").isChecked() and not bar.lbl_note.isHidden()
    assert bar.button("size", "cell").isChecked() and tab._placements[key]["wrap"] == "inline"

    bar.spin_w.setValue(1.0)                                            # resized: it stays over the cell
    page.settle()
    assert tab._placements[key]["wrap"] == "front" and height() == pytest.approx(before, abs=1.0)
    assert tab._cell_defaults["wrap"] == "inline"                       # not what was chosen for the next ones

    bar.button("wrap", "inline").click()                                # asked for a line of its own
    page.settle()
    assert height() > before + 10 and bar.lbl_note.isHidden()

    bar.button("size", "cell").click()
    bar.button("size", "width").click()
    page.settle()
    assert height() > before + 10 and bar.lbl_note.isHidden()
