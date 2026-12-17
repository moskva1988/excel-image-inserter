"""The page preview used the way a person uses it: clicks on the bar, the
wheel, things done while the page is still being drawn."""

import pytest
from docx import Document
from docx.shared import Cm, Pt
from PyQt5.QtCore import QPoint, QPointF, QRectF, Qt
from PyQt5.QtGui import QWheelEvent
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication

from test_word_objects import form, page, photos    # noqa: F401 — the same document and hand

__all__ = ["form", "page", "photos"]


def cell_of(view, key):
    return next(c for c in view._cells if c.key == key)


def drop_in_cell(page, key, paths):
    cell = cell_of(page.view, key)
    page.view._land(paths, page.view._target(page.at(cell.page, cell.rect)))


def drop_under(page, para, paths):
    line = next(p for p in page.view._paragraphs if p.index == para)
    page.view._land(paths, page.view._target(page.at(line.page, line.rect)))


def open_document(page, path):
    page.tab.le_file.setText(str(path))
    page.tab._on_file_mode_changed()
    page.settle()


def wheel(view, angle, modifiers=Qt.ControlModifier):
    port = view.viewport()
    pos = QPointF(port.rect().center())
    QApplication.sendEvent(port, QWheelEvent(pos, QPointF(port.mapToGlobal(pos.toPoint())), QPoint(0, 0),
                                             QPoint(0, angle), Qt.NoButton, modifiers, Qt.NoScrollPhase, False))


def test_a_click_on_the_bar_itself_keeps_the_photo_selected(page, photos):
    view, bar = page.view, page.view.bar
    drop_in_cell(page, (0, 1, 2), [photos[0]])
    page.settle()
    chosen = view.selected()
    for spot in (bar.lbl_size, bar.lbl_weight, bar.facts_row):       # words and gaps, not buttons
        QTest.mouseClick(spot, Qt.LeftButton, Qt.NoModifier, QPoint(2, 2))
        assert view.selected() == chosen and bar.isVisible(), spot.objectName()
    QTest.mouseDClick(bar.lbl_size, Qt.LeftButton, Qt.NoModifier, QPoint(2, 2))
    assert view.selected() == chosen


def test_a_change_that_changes_nothing_does_not_leave_the_page_waiting(page, photos):
    view, tab = page.view, page.tab
    drop_in_cell(page, (0, 1, 2), [photos[0]])
    page.settle()
    view.bar.button("size", "cell").click()                          # what is chosen already
    page.settle()
    assert not view._busy and not view._pending
    tab.combo_size.setCurrentIndex(1)                                # how large photos are stored: not drawn
    page.settle()
    assert not view._busy and not view._pending


def test_an_older_drawing_does_not_take_back_what_was_just_done(page, photos):
    view, tab = page.view, page.tab
    results = []
    tab._renderer.drawn.connect(lambda _token, result: results.append(result))
    drop_under(page, 1, photos[:2])
    page.settle()
    view.select_block(1)
    view.bar.button("cols", 1).click()
    tab._on_drawn(tab._token, results[-1])                 # the drawing before arrives just after the click
    assert view._busy and view._blocks[1]["cols"] == 1
    assert view.bar.button("cols", 1).isChecked()
    page.settle()


def test_a_picture_the_document_had_can_be_selected_while_things_change(page, photos, form, tmp_path):
    doc = Document(form)
    doc.add_picture(photos[0], width=Pt(120))
    path = tmp_path / "with picture.docx"
    doc.save(path)
    open_document(page, path)
    view = page.view
    (k, picture), = view._existing.items()
    page.click(page.at(picture["page"], picture["rect"]))
    assert view.selected() == {"kind": "own", "k": k}
    page.tab.le_title.setText("Photos")
    page.tab._ask_weights()                                # the timer's job: must not fail
    page.settle()


def test_fit_cell_keeps_a_cell_that_already_holds_a_picture(page, photos, form, tmp_path):
    doc = Document(form)
    doc.tables[0].cell(1, 2).paragraphs[0].add_run().add_picture(photos[0], width=Pt(130))
    path = tmp_path / "cell picture.docx"
    doc.save(path)
    open_document(page, path)
    view, tab = page.view, page.tab
    before = tab._cell_h[(0, 1, 2)]
    drop_in_cell(page, (0, 1, 2), [photos[2]])
    page.settle()
    assert sum(c.rect[3] for c in view._cells if c.key == (0, 1, 2)) == pytest.approx(before, abs=1.0)


def test_the_room_of_a_cell_is_measured_again_when_its_picture_is_deleted(page, photos, form, tmp_path):
    doc = Document(form)
    doc.tables[0].cell(4, 2).paragraphs[0].add_run().add_picture(photos[0], width=Pt(130))
    path = tmp_path / "cell picture.docx"
    doc.save(path)
    open_document(page, path)
    view, tab = page.view, page.tab
    tall = tab._cell_h[(0, 4, 2)]
    (k,) = view._existing
    view._on_bar_asked("delete") if view.selected() else tab._on_existing_removed([k])
    page.settle()
    assert tab._cell_h[(0, 4, 2)] < tall - 50


def test_several_photos_each_get_a_cell_when_a_row_runs_over_a_page(page, photos, tmp_path):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    table = doc.add_table(rows=4, cols=2)
    table.style = "Table Grid"
    table.cell(0, 0).text = "Zone"
    table.cell(1, 0).text = "\n".join(f"Finding number {i} of this long row." for i in range(70))
    path = tmp_path / "long row.docx"
    doc.save(path)
    open_document(page, path)
    view, tab = page.view, page.tab
    assert len([c for c in view._cells if c.key == (0, 1, 1)]) == 2            # the row is on two pages
    drop_in_cell(page, (0, 1, 1), photos[:3])
    page.settle()
    assert {key: photo["path"] for key, photo in tab._placements.items()} == {
        (0, 1, 1): photos[0], (0, 2, 1): photos[1], (0, 3, 1): photos[2]}
    tab._placements.clear()
    tab._last_cell = None
    drop_in_cell(page, (0, 0, 1), [photos[0]])
    page.settle()
    tab._fill_down()
    page.settle()
    assert {key: photo["path"] for key, photo in tab._placements.items()} == {
        (0, 0, 1): photos[0], (0, 1, 1): photos[1], (0, 2, 1): photos[2], (0, 3, 1): photos[3]}


def test_ctrl_and_the_wheel_zoom_the_page(page):
    view = page.view
    wheel(view, -120)
    assert view.zoom() == 0.6
    wheel(view, 120)
    wheel(view, 120)
    assert view.zoom() == 1.5


def test_zooming_keeps_the_place_one_was_looking_at(page, tmp_path):
    doc = Document()
    for i in range(160):
        doc.add_paragraph(f"Line {i} of a long report.")
    path = tmp_path / "long.docx"
    doc.save(path)
    open_document(page, path)
    view = page.view
    view.step_zoom(1)
    page.settle()

    def middle_page():
        return view._page_at(view.viewport().rect().center())

    last = len(view._sizes) - 1
    w, h = view._sizes[last]
    view.verticalScrollBar().setValue(int(view._on_page(last, (0, h / 2, 1, 1)).top()
                                          + view.verticalScrollBar().value() - view.viewport().height() / 2))
    assert last >= 2 and middle_page() == last
    def in_sight():
        return view._on_page(last, (0, 0, w, h)).intersects(QRectF(view.viewport().rect()))

    for step in (1, -1, -1, 1):
        view.step_zoom(step)
        assert in_sight(), view.zoom()
    page.settle()


def test_the_bar_is_out_of_the_way_while_a_photo_is_dragged(page, photos):
    view = page.view
    drop_in_cell(page, (0, 2, 2), [photos[0]])
    page.settle()
    item = view._selected_item()
    start = page.at(item["page"], item["rect"])
    upper = cell_of(view, (0, 1, 2))
    end = page.at(upper.page, upper.rect)
    QTest.mousePress(page.port, Qt.LeftButton, Qt.NoModifier, start)
    page.move(start + QPoint(0, -20))
    page.move(end)
    assert not view.bar.isVisible()                       # it would hide the cells above
    QTest.mouseRelease(page.port, Qt.LeftButton, Qt.NoModifier, end)
    page.settle()
    assert view.selected() == {"kind": "cell", "key": (0, 1, 2)} and view.bar.isVisible()

    item = view._selected_item()                          # the same while a corner is pulled
    corner = dict(view._handles(item))["br"].center().toPoint()
    QTest.mousePress(page.port, Qt.LeftButton, Qt.NoModifier, corner)
    page.move(corner + QPoint(-15, -15))
    assert not view.bar.isVisible()
    QTest.mouseRelease(page.port, Qt.LeftButton, Qt.NoModifier, corner + QPoint(-15, -15))
    assert view.bar.isVisible()
    page.settle()


def test_what_was_just_done_is_known_before_the_page_is_drawn(page, photos):
    view, tab = page.view, page.tab
    drop_under(page, 1, photos[:3])
    page.settle()
    first, second, third = page.photos_under(1)
    page.click(page.at(second[0], second[1]))
    QTest.keyClick(view, Qt.Key_Delete)                   # one taken out ...
    assert [p for _pg, _r, p in view._blocks[1]["photos"]] == [photos[0], photos[2]]
    third = page.photos_under(1)[1]
    first = page.photos_under(1)[0]
    page.drag(page.at(third[0], third[1]), page.at(first[0], first[1], fx=0.2))    # ... and at once another moved
    page.settle()
    assert tab._blocks[1]["paths"] == [photos[2], photos[0]]

    drop_in_cell(page, (0, 1, 2), [photos[3]])
    page.settle()
    item = view._selected_item()
    lower = cell_of(view, (0, 2, 2))
    page.drag(page.at(item["page"], item["rect"]), page.at(lower.page, lower.rect))
    assert (0, 1, 2) not in view._cell_photos             # nothing left to grab where it was
    page.settle()


def test_all_photos_does_not_stay_on_for_another_block(page, photos):
    view, bar = page.view, page.view.bar
    drop_under(page, 1, photos[:2])
    page.settle()
    drop_under(page, 3, photos[2:4])
    page.settle()
    view.select_block(1, photos[0])
    bar.btn_all.click()
    view.select_block(1, photos[1])
    assert bar.for_all()                                  # the same block: still meant for all
    view.select_block(3, photos[2])
    assert not bar.for_all()


def test_custom_starts_from_the_size_the_photo_has_now(page, photos):
    view, tab, bar = page.view, page.tab, page.view.bar
    drop_in_cell(page, (0, 1, 2), [photos[0]])
    page.settle()
    bar.spin_w.setValue(2.0)
    page.settle()
    bar.button("size", "cell").click()
    page.settle()
    fitted = view._cell_photos[(0, 1, 2)]["rect"][2]
    bar.button("size", "custom").click()
    page.settle()
    assert view._cell_photos[(0, 1, 2)]["rect"][2] == pytest.approx(fitted, abs=0.8)
    assert tab._placements[(0, 1, 2)]["size"] == "custom"


def test_edit_here_takes_nothing_out_when_there_is_no_place_for_it(page, photos, tmp_path):
    doc = Document()
    table = doc.add_table(rows=1, cols=2)                  # a table of photos at the very top: no line above
    for cell, path in zip(table.rows[0].cells, photos):
        cell.paragraphs[0].add_run().add_picture(path, width=Pt(120))
    doc.add_paragraph("After the photos.")
    path = tmp_path / "top.docx"
    doc.save(path)
    open_document(page, path)
    view, tab = page.view, page.tab
    page.click(page.at(view._existing[0]["page"], view._existing[0]["rect"]))
    view.bar.button("ask", "edit").click()
    page.settle()
    assert len(view._existing) == 2 and not tab._taken and view._pending == []


def test_the_bar_of_a_block_over_two_pages_stands_by_the_selected_photo(page, photos, tmp_path):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    for i in range(30):
        doc.add_paragraph(f"Line {i}")
    path = tmp_path / "two pages.docx"
    doc.save(path)
    open_document(page, path)
    view = page.view
    drop_under(page, 29, photos[:3])
    page.settle()
    view.select_block(29)
    view.bar.button("cols", 1).click()
    page.settle()
    pages = [pg for pg, _r, _p in page.photos_under(29)]
    assert len(set(pages)) == 2
    on_next = page.photos_under(29)[-1]
    page.click(page.at(on_next[0], on_next[1]))
    w, h = view._sizes[on_next[0]]
    sheet = view._on_page(on_next[0], (0, 0, w, h))
    photo = view._on_page(on_next[0], on_next[1])
    # It starts on that page, at the photo — unless the bar is too wide for that
    # (fonts differ between systems): then it is pushed left to stay in view.
    pushed = view.bar.geometry().right() >= view.viewport().width() - 5
    assert sheet.left() - 1 <= view.bar.x() <= sheet.right() or pushed
    assert abs(view.bar.x() - photo.left()) <= 1 or pushed
    bar = view.bar.geometry()                                           # and just above or under it
    assert photo.top() - bar.height() - 50 <= bar.top() <= photo.bottom() + 12
