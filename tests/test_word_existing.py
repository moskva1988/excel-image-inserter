"""The pictures a document already has: found, deleted, taken out as files."""

import zipfile

import pytest
from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml.ns import qn
from docx.shared import Cm
from PIL import Image

from app.core import doc_render
from app.core.word_writer import (
    body_pictures, build_document, document_bytes, take_out_pictures, write_document,
)

needs_engine = pytest.mark.skipif(not doc_render.available(), reason="rdocx is not installed")


@pytest.fixture
def photos(tmp_path):
    out = []
    for i, size in enumerate([(1600, 1200), (1200, 900), (1920, 1080), (1000, 1000), (800, 600)]):
        path = tmp_path / f"p{i + 1}.jpg"
        Image.new("RGB", size, (200, 40 + i * 30, 60)).save(path, quality=80)
        out.append(str(path))
    return out


def settings(doc_path, **over):
    p = {"doc_path": doc_path, "cols": 2, "rows": 3, "caption": "number", "caption_pt": 9, "title": "",
         "use_groups": False, "groups": [{"title": "All", "images": []}], "max_px": 800,
         "placements": [], "after": []}
    p.update(over)
    return p


@pytest.fixture
def filled(tmp_path, photos):
    """A report that already has photos in it: three in a table of photos
    under its first line (put there by this program earlier), and one in a
    cell of its form. Top-level items: 0 heading, 1 line, 2 the table of
    photos, 3 a tiny gap, 4 the form, 5 "Signed"."""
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
    doc.add_paragraph("Signed: ________")
    path = str(tmp_path / "report.docx")
    doc.save(path)
    write_document(settings(
        path, save_path=path,
        after=[{"para": 1, "paths": photos[:3], "cols": 3, "captions": True, "borders": True}],
        placements=[{"table": 0, "row": 1, "col": 2, "path": photos[3], "size": "custom", "width": 70.0}]))
    return path


def kinds(doc):
    return [item.tag.rsplit("}", 1)[1] for item in doc.element.body.iterchildren()][:-1]


def test_pictures_of_a_document_are_listed_with_their_places(filled):
    found = body_pictures(Document(filled))
    assert [info["k"] for info in found] == [0, 1, 2, 3]
    block, in_form = found[:3], found[3]
    assert all(info["group"] == 2 and info["cols"] == 3 and info["captions"] and info["under"] == 1
               for info in block)                              # one table of photos, under the first line
    assert [info["cell"] for info in block] == [(0, 0, 0), (0, 0, 1), (0, 0, 2)]
    assert in_form["cell"] == (1, 1, 2) and in_form["group"] is None      # a form is not a table of photos
    assert in_form["w"] == pytest.approx(70.0, abs=0.1)


def test_a_picture_is_deleted_with_its_caption_and_nothing_else(filled):
    doc, plan = build_document(settings(filled, remove_pictures=[1]))
    assert kinds(doc) == ["p", "p", "tbl", "p", "tbl", "p"]                 # nothing else went
    cells = doc.tables[0].rows[0].cells
    assert [len(c._tc.xpath(".//w:drawing")) for c in cells] == [1, 0, 1]
    assert [c.text.strip() for c in cells] == ["Photo 1", "", "Photo 3"]    # its caption went with it
    assert [info["k"] for info in plan.pictures] == [0, 2, 3] and plan.removed == []
    assert len(doc.inline_shapes) == 3

    doc, _plan = build_document(settings(filled, remove_pictures=[3]))      # the one in the form
    form = doc.tables[1]
    assert not form.cell(1, 2)._tc.xpath(".//w:drawing") and form.cell(1, 0).text == "Forecastle deck"


def test_the_photo_leaves_the_file_too(filled, tmp_path):
    out = str(tmp_path / "lighter.docx")
    before = sorted(n for n in zipfile.ZipFile(filled).namelist() if "media" in n)
    write_document(settings(filled, save_path=out, remove_pictures=[0, 3]))
    after = sorted(n for n in zipfile.ZipFile(out).namelist() if "media" in n)
    assert len(before) == 4 and len(after) == 2
    assert len(Document(out).inline_shapes) == 2


def test_a_table_of_photos_goes_with_its_last_picture_and_numbers_stay(filled, photos):
    # the form is table 1 and "Signed" is item 5 in the document as it was opened:
    # they are still called that after the table of photos above them is gone
    doc, plan = build_document(settings(
        filled, remove_pictures=[0, 1, 2],
        placements=[{"table": 1, "row": 2, "col": 2, "path": photos[4], "size": "custom", "width": 50.0}],
        after=[{"para": 5, "paths": [photos[0]], "cols": 1}]))
    assert plan.removed == [2] and plan.removed_tables == [0]
    assert kinds(doc) == ["p", "p", "p", "tbl", "p", "tbl", "p"]
    form = doc.tables[0]
    assert form.cell(0, 0).text == "Zone" and len(form.cell(2, 2)._tc.xpath(".//w:drawing")) == 1
    body = list(doc.element.body.iterchildren())
    assert body[4].xpath("string(.)").startswith("Signed") and body[5].tag == qn("w:tbl")
    assert plan.anchored == {5: 5}                       # the new table: under what was item 5


@needs_engine
def test_preview_finds_the_documents_own_pictures(filled, photos):
    data, plan = document_bytes(settings(filled))
    shown = doc_render.RenderedDoc.of(data, plan)
    assert sorted(shown.existing) == [0, 1, 2, 3]
    xs = [shown.existing[k][1][0] for k in (0, 1, 2)]
    assert xs == sorted(xs) and len({round(shown.existing[k][1][1]) for k in (0, 1, 2)}) == 1   # a row, in order
    form_cell = next(c for c in shown.cells if c.key == (1, 1, 2))
    _page, (x, y, w, h) = shown.existing[3]
    assert form_cell.rect[0] <= x and x + w <= form_cell.rect[0] + form_cell.rect[2]

    # with photos of our own added, and one of its own deleted, they are still told apart
    data, plan = document_bytes(settings(
        filled, remove_pictures=[1],
        placements=[{"table": 1, "row": 2, "col": 2, "path": photos[4], "size": "custom", "width": 70.0}],
        after=[{"para": 5, "paths": photos[:2], "cols": 2}],
        groups=[{"title": "All", "images": photos[2:4]}]))
    shown = doc_render.RenderedDoc.of(data, plan)
    assert sorted(shown.existing) == [0, 2, 3]
    assert len(shown.cell_photos) == 1 and len(shown.placed) == 2
    assert {cell.table for cell in shown.cells} == {0, 1}            # the tables keep their numbers
    assert [p.index for p in shown.paragraphs] == [0, 1, 3, 5]       # and so do the lines

    data, plan = document_bytes(settings(filled, remove_pictures=[0, 1, 2]))   # the table of photos gone
    shown = doc_render.RenderedDoc.of(data, plan)
    assert sorted(shown.existing) == [3] and {cell.table for cell in shown.cells} == {1}
    assert [p.index for p in shown.paragraphs] == [0, 1, 3, 5]


def test_pictures_are_taken_out_as_files(filled, tmp_path):
    folder = tmp_path / "taken"
    before = open(filled, "rb").read()
    files = take_out_pictures(filled, [0, 3], str(folder))
    assert sorted(files) == [0, 3] and open(filled, "rb").read() == before   # the document is untouched
    assert Image.open(files[0]).size == (800, 600) and Image.open(files[3]).size == (800, 800)
    again = take_out_pictures(filled, [0], str(folder))
    assert again[0] == files[0] and len(list(folder.iterdir())) == 2          # not saved twice


# ── On the page ───────────────────────────────────────────────────────────────
import os                                                           # noqa: E402

from PyQt5.QtCore import QPoint, QSettings, Qt                      # noqa: E402

import app.ui.main_window as mw                                     # noqa: E402
from test_word_objects import ORG, Page                             # noqa: E402


@pytest.fixture
def page(qt_application, monkeypatch, filled, photos):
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
    word = win.word_tab
    word.rb_open.setChecked(True)
    word.le_file.setText(filled)
    word._on_file_mode_changed()
    hand = Page(win)
    hand.settle()
    yield hand
    win.close()
    QSettings(ORG, ORG).clear()


def test_pictures_of_the_document_are_deleted_and_put_back_on_the_page(page, filled):
    view, tab = page.view, page.tab
    assert sorted(view._existing) == [0, 1, 2, 3] and tab.btn_restore.isHidden()
    second = view._existing[1]
    page.move(page.at(second["page"], second["rect"]), held=Qt.NoButton)      # the cross shows on it
    cross = view._cross(view._hover).center()
    page.click(QPoint(int(cross.x()), int(cross.y())))
    page.settle()
    assert tab._deleted == {1} and sorted(view._existing) == [0, 2, 3]
    assert not tab.btn_restore.isHidden() and "1 deleted" in tab.lbl_preview_info.text()
    assert len(Document(filled).inline_shapes) == 4                           # the file itself: not yet

    tab.btn_restore.click()                                                   # a slip: put it back
    page.settle()
    assert tab._deleted == set() and sorted(view._existing) == [0, 1, 2, 3]

    third = view._existing[2]
    page.click(page.at(third["page"], third["rect"]))                         # selected: the bar offers what can be done
    assert view.selected() == {"kind": "own", "k": 2} and view.bar.isVisible()
    assert view.bar.facts_row.isHidden()
    view.bar.asked.emit("delete")
    page.settle()
    tab._do_create()                                                          # deleting alone can be saved
    tab.worker.wait(20000)
    page.settle()
    saved = Document(filled)
    assert len(saved.inline_shapes) == 3
    assert [c.text.strip() for c in saved.tables[0].rows[0].cells] == ["Photo 1", "Photo 2", ""]
    assert not tab.btn_undo.isHidden()
    tab._undo_last_save()
    page.settle()
    assert len(Document(filled).inline_shapes) == 4 and sorted(view._existing) == [0, 1, 2, 3]


def test_a_picture_is_taken_out_to_the_list(page, filled):
    view, tab = page.view, page.tab
    view.select_existing(3)                                                   # the one in the form
    view.bar.asked.emit("take")
    page.settle()
    assert tab._taken == {3} and sorted(view._existing) == [0, 1, 2]
    files = tab.library.paths()
    assert len(files) == 1 and os.path.dirname(files[0]).endswith("report - photos")
    assert Image.open(files[0]).size == (800, 800)
    assert tab.params()["placements"] == [] and tab.params()["after"] == []   # on the list, placed nowhere yet


def test_pictures_of_the_document_become_photos_one_can_change(page, filled):
    view, tab = page.view, page.tab
    view.select_existing(3)                                                   # in a cell of the form
    view.bar.asked.emit("edit")
    page.settle()
    assert tab._taken == {3} and list(tab._placements) == [(1, 1, 2)]
    photo = tab._placements[(1, 1, 2)]
    assert (photo["size"], photo["width"]) == ("custom", pytest.approx(70.0, abs=0.1))
    assert view.selected() == {"kind": "cell", "key": (1, 1, 2)} and not view.bar.facts_row.isHidden()
    assert view._cell_photos[(1, 1, 2)]["rect"][2] == pytest.approx(70.0, abs=0.6)   # where it stood, as it was

    view.select_existing(1)                                                   # one photo of the table of photos:
    view.bar.asked.emit("edit")                                               # the whole table comes along
    page.settle()
    assert tab._taken == {0, 1, 2, 3} and view._existing == {}
    block = tab._blocks[1]
    assert len(block["paths"]) == 3 and (block["cols"], block["captions"]) == (3, True)
    assert [os.path.basename(p) for p in block["paths"]] == ["photo-01.jpg", "photo-02.jpg", "photo-03.jpg"]
    assert len(page.photos_under(1)) == 3

    view.bar.spin_w.setValue(3.0)                                             # and now it can be changed
    page.settle()
    assert page.photos_under(1)[0][1][2] == pytest.approx(3.0 / 2.54 * 72, abs=0.8)

    tab._do_create()
    tab.worker.wait(20000)
    page.settle()
    saved = Document(filled)
    assert len(saved.inline_shapes) == 4 and len(saved.tables) == 2           # the same photos, once each
    assert [c.paragraphs[-1].text for c in saved.tables[0].rows[0].cells] == ["Photo 1", "Photo 2", "Photo 3"]
