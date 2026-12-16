"""The pictures a sheet already has: shown, deleted, taken out as files."""

import os
import time

import openpyxl
import pytest
from openpyxl.drawing.image import Image as SheetImage
from PIL import Image
from PyQt5.QtCore import QEvent, QPoint, QPointF, QSettings, Qt
from PyQt5.QtGui import QMouseEvent
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication, QFileDialog

import app.ui.main_window as mw
from app.core.excel_writer import InsertWorker
from app.core.sheet_view import load_snapshot, take_out_pictures

ORG = "ImageManagerTests"


@pytest.fixture
def book(tmp_path):
    """A workbook whose sheet "Deck" has text and three pictures."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Deck"
    ws["A1"] = "Deck inspection"
    ws.column_dimensions["B"].width = 30
    for i, (cell, colour) in enumerate((("B3", (200, 60, 40)), ("G3", (40, 120, 200)), ("B20", (60, 160, 80)))):
        source = tmp_path / f"in{i}.jpg"
        Image.new("RGB", (640, 480), colour).save(source, quality=85)
        picture = SheetImage(str(source))
        picture.width, picture.height = 200, 150
        ws.add_image(picture, cell)
    path = str(tmp_path / "book.xlsx")
    wb.save(path)
    return path


def pictures_of(path):
    return [(image.anchor._from.col, image.anchor._from.row)
            for image in openpyxl.load_workbook(path)["Deck"]._images]


def test_pictures_of_a_sheet_are_numbered_as_in_the_file(book):
    snapshot = load_snapshot(book, "Deck")
    assert [(pic.index, pic.col, pic.row) for pic in snapshot.pictures] == [(0, 2, 3), (1, 7, 3), (2, 2, 20)]


def test_pictures_are_taken_out_as_files(book, tmp_path):
    before = open(book, "rb").read()
    files = take_out_pictures(book, "Deck", [1], str(tmp_path / "taken"))
    assert list(files) == [1] and open(book, "rb").read() == before          # the workbook is untouched
    assert Image.open(files[1]).size == (640, 480) and Image.open(files[1]).getpixel((5, 5))[2] > 150


def test_pictures_are_deleted_on_saving(book, tmp_path):
    worker = InsertWorker({"excel_path": book, "save_path": book, "sheet_new": False, "sheet_name": "Deck",
                           "only_remove": True, "remove_images": [1]})
    worker._do_insert()
    assert pictures_of(book) == [(1, 2), (1, 19)]                             # the middle one went
    sheet = openpyxl.load_workbook(book)["Deck"]
    assert sheet["A1"].value == "Deck inspection" and sheet.column_dimensions["B"].width == 30


# ── On the sheet preview ──────────────────────────────────────────────────────
@pytest.fixture
def tab(qt_application, monkeypatch, book):
    monkeypatch.setattr(mw, "SETTINGS_ORG", ORG)          # never the person's own settings
    monkeypatch.delenv("IMAGE_MANAGER_SHOW_OFFER", raising=False)
    QSettings(ORG, ORG).clear()
    win = mw.MainWindow()
    win.setAttribute(Qt.WA_DontShowOnScreen, True)
    win.resize(1300, 1000)
    win.show()
    win.tab_stack.setCurrentIndex(1)
    excel = win.excel_tab
    monkeypatch.setattr(QFileDialog, "getOpenFileName", staticmethod(lambda *a, **k: (book, "")))
    excel.rb_open.setChecked(True)
    excel.cb_new_sheet.setChecked(False)
    excel._browse_file()                                  # the way a person picks the workbook
    end = time.time() + 15
    while time.time() < end and excel._snapshot_state != "shown":
        QTest.qWait(30)
    assert excel._snapshot_state == "shown" and excel.combo_sheet.currentText() == "Deck"
    QTest.qWait(100)                                      # painted: it knows where the pictures are
    yield excel
    win.close()
    QSettings(ORG, ORG).clear()


def wait_saved(tab):
    tab.worker.wait(20000)
    end = time.time() + 15
    QTest.qWait(100)
    while time.time() < end and tab._snapshot_state != "shown":
        QTest.qWait(30)
    QTest.qWait(100)


def test_buttons_on_a_picture_delete_it_or_take_it_out(tab, book):
    view = tab.grid_preview
    port = view.viewport()
    assert [pic.index for pic, _rect in view._picture_rects] == [0, 1, 2]
    assert tab.btn_restore.isHidden() and tab.btn_apply.isHidden()

    _pic, rect = view._picture_rects[1]                   # pointing at it shows its two buttons
    centre = QPoint(int(rect.center().x()), int(rect.center().y()))
    QApplication.sendEvent(port, QMouseEvent(QEvent.MouseMove, QPointF(centre), Qt.NoButton, Qt.NoButton,
                                             Qt.NoModifier))
    assert view._hover_picture == 1
    cross, take = view._picture_buttons(rect)
    QTest.mouseClick(port, Qt.LeftButton, Qt.NoModifier, QPoint(int(cross.center().x()), int(cross.center().y())))
    QTest.qWait(60)
    assert tab._deleted == {1} and [pic.index for pic, _r in view._picture_rects] == [0, 2]
    assert not tab.btn_restore.isHidden() and not tab.btn_apply.isHidden()
    assert pictures_of(book) == [(1, 2), (6, 2), (1, 19)]                     # the file itself: not yet

    tab.btn_restore.click()                               # a slip: put it back
    QTest.qWait(60)
    assert tab._deleted == set() and len(view._picture_rects) == 3 and tab.btn_apply.isHidden()

    _pic, rect = view._picture_rects[0]                   # the other button takes it out to the list
    centre = QPoint(int(rect.center().x()), int(rect.center().y()))
    QApplication.sendEvent(port, QMouseEvent(QEvent.MouseMove, QPointF(centre), Qt.NoButton, Qt.NoButton,
                                             Qt.NoModifier))
    _cross, take = view._picture_buttons(rect)
    QTest.mouseClick(port, Qt.LeftButton, Qt.NoModifier, QPoint(int(take.center().x()), int(take.center().y())))
    QTest.qWait(60)
    files = tab.library.paths()
    assert tab._taken == {0} and len(files) == 1 and os.path.dirname(files[0]).endswith("book - photos")
    assert Image.open(files[0]).size == (640, 480)

    view.picture_removed.emit(2)                          # one more deleted, then saved without them
    tab.btn_apply.click()
    wait_saved(tab)
    assert pictures_of(book) == [(6, 2)]
    assert tab._deleted == set() and tab._taken == set() and len(view._picture_rects) == 1


def test_inserting_photos_also_carries_out_the_deletions(tab, book, tmp_path):
    new = tmp_path / "new.jpg"
    Image.new("RGB", (800, 600), (120, 120, 30)).save(new, quality=85)
    tab.library.add([str(new)])
    tab.grid_preview.picture_removed.emit(0)
    tab.grid_preview.picture_removed.emit(2)
    tab._do_insert()
    wait_saved(tab)
    left = pictures_of(book)
    assert len(left) == 2 and (6, 2) in left             # the one that stayed, and the new photo
