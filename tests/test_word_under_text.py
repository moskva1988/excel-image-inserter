"""Photos put under a paragraph of an existing document (a table is made for
them), and how the drawn pages are matched to the tables of the file."""

import io

import pytest
from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml.ns import qn
from docx.shared import Cm
from docx.text.paragraph import Paragraph
from PIL import Image
from PyQt5.QtCore import QSettings

import app.ui.main_window as mw
from app.core import doc_render
from app.core.doc_render import _column_edges, _match_rows
from app.core.word_writer import build_document, document_bytes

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
    """Body: 0 heading, 1 a line that waits for photos, 2 a table, 3 a last line."""
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(section, side, Cm(2))
    doc.add_heading("Vessel inspection report", level=1)
    doc.add_paragraph("Remarks & Photographs for Decks")
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    for i, text in enumerate(("Zone", "Finding", "Photo")):
        table.rows[0].cells[i].text = text
    for zone in ("Forecastle deck", "Main deck port"):
        row = table.add_row()
        row.cells[0].text, row.cells[1].text = zone, "Good."
        row.height, row.height_rule = Cm(4.2), WD_ROW_HEIGHT_RULE.AT_LEAST
    doc.add_paragraph("Signed: ________")
    path = tmp_path / "form.docx"
    doc.save(path)
    return str(path)


def base(form, **over):
    p = {"doc_path": form, "cols": 2, "rows": 3, "caption": "number", "caption_pt": 9, "title": "",
         "use_groups": False, "groups": [{"title": "All", "images": []}], "max_px": 800,
         "placements": [], "after": [], "table_borders": True}
    p.update(over)
    return p


def items(doc):
    return list(doc.element.body.iterchildren())


def kind(item):
    return item.tag.split("}")[1]


# ── The writer ────────────────────────────────────────────────────────────────
def test_photos_under_a_line_get_a_table_with_a_cell_each(form, photos):
    doc, plan = build_document(base(form, after=[{"para": 1, "paths": photos[:3]}]))
    body = items(doc)
    assert Paragraph(body[1], doc).text == "Remarks & Photographs for Decks"
    made = doc.tables[0]
    assert body[2] is made._tbl and (len(made.rows), len(made.columns)) == (2, 2)     # 3 photos, 2 in a row
    assert len(body[2].xpath(".//w:drawing")) == 3
    assert [c.text.strip() for row in made.rows for c in row.cells] == ["Photo 1", "Photo 2", "Photo 3", ""]
    assert body[2].xpath("./w:tblPr/w:tblBorders") and body[2].xpath(".//w:trPr/w:cantSplit")
    assert kind(body[3]) == "p" and kind(body[4]) == "tbl"          # a line keeps the two tables apart
    assert doc.tables[1].cell(1, 0).text == "Forecastle deck"       # the form's own table is as it was
    assert plan.inserted == [2, 3] and plan.anchored == {2: 1}
    cell_w = (Cm(21).pt - 2 * Cm(2).pt) / 2
    for extent in body[2].xpath(".//wp:extent"):
        assert int(extent.get("cx")) / 12700 <= cell_w - 4            # every photo inside its cell
    assert len(Document(form).tables) == 1                            # the source file is not touched


def test_one_photo_makes_one_cell_and_the_end_of_the_document_is_kept_valid(form, photos):
    doc, plan = build_document(base(form, after=[{"para": 3, "paths": [photos[0]]}], table_borders=False))
    body = items(doc)
    made = doc.tables[1]
    assert (len(made.rows), len(made.columns)) == (1, 1) and made._tbl is body[4]
    assert not body[4].xpath("./w:tblPr/w:tblBorders")
    assert kind(body[5]) == "p" and kind(body[6]) == "sectPr"         # a table cannot end a document
    assert plan.anchored == {4: 3}


def test_places_that_are_gone_or_are_not_text_are_skipped(form, photos):
    doc, plan = build_document(base(form, after=[{"para": 2, "paths": photos[:2]},      # a table
                                                 {"para": 40, "paths": photos[:2]},     # no such item
                                                 {"para": 1, "paths": []}]))
    assert len(doc.tables) == 1 and len(doc.inline_shapes) == 0 and plan.inserted == []


def test_numbers_run_through_the_document(form, photos):
    p = base(form, after=[{"para": 3, "paths": [photos[2]]}, {"para": 1, "paths": photos[:2]}],
             groups=[{"title": "All", "images": photos[3:]}])
    doc, plan = build_document(p)
    assert [c.text.strip() for c in doc.tables[0].rows[0].cells] == ["Photo 1", "Photo 2"]   # document order
    assert doc.tables[2].cell(0, 0).text.strip() == "Photo 3"
    assert [box.index for box in plan.photos] == [4, 5]               # the new pages go on counting
    assert len(doc.inline_shapes) == 5


def test_cropping_to_fill_applies_under_text_too(form, photos):
    doc, _plan = build_document(base(form, fill=True, after=[{"para": 1, "paths": photos[:2]}]))
    sizes = {(e.get("cx"), e.get("cy")) for e in doc.tables[0]._tbl.xpath(".//wp:extent")}
    assert len(sizes) == 1                                            # a landscape and a portrait photo, one frame


# ── The drawn pages ───────────────────────────────────────────────────────────
@needs_engine
def test_preview_offers_the_documents_own_lines_and_knows_the_photos_under_them(form, photos):
    p = base(form, after=[{"para": 1, "paths": photos[:3]}],
             placements=[{"table": 0, "row": 1, "col": 2, "path": photos[3]}])
    data, plan = document_bytes(p)
    shown = doc_render.RenderedDoc(data, plan.inserted, plan.anchored)
    assert [para.index for para in shown.paragraphs] == [0, 1, 3]     # numbered as in the original; ours left out
    assert {cell.table for cell in shown.cells} == {0}                # the made table is not a place to drop on
    assert (0, 1, 2) in {cell.key for cell in shown.cells}
    assert [(photo.para, photo.order) for photo in shown.placed] == [(1, 0), (1, 1), (1, 2)]
    first, second, third = (photo.rect for photo in shown.placed)
    assert second[0] > first[0] + first[2] - 1 and abs(second[1] - first[1]) < 2      # side by side
    assert third[1] > first[1] + 50                                                    # the third on the next row
    line = next(para for para in shown.paragraphs if para.index == 1)
    assert line.rect[1] < first[1]                                    # the photos stand under their line
    cell = next(c for c in shown.cells if c.key == (0, 1, 2))
    assert any(cell.rect[0] <= r[0] and r[0] + r[2] <= cell.rect[0] + cell.rect[2] + 1
               and cell.rect[1] <= r[1] <= cell.rect[1] + cell.rect[3] for r in shown.pictures(cell.page))


@needs_engine
def test_rows_and_merged_cells_are_those_of_the_file(tmp_path):
    """Underlined text is drawn with lines, a merged cell has no line inside,
    a tall row breaks between two pages: the cells still come out as in the file."""
    doc = Document()
    table = doc.add_table(rows=34, cols=3)
    table.style = "Table Grid"
    for i, row in enumerate(table.rows):
        row.cells[0].text = f"row {i}"
    table.cell(3, 1).paragraphs[0].add_run("underlined words in a cell").underline = True
    table.cell(5, 0).merge(table.cell(5, 2)).text = "one cell across the whole table"
    table.cell(6, 1).merge(table.cell(6, 2))
    table.cell(33, 1).text = " ".join(f"line {n} of a long remark." for n in range(160))     # runs over the page
    buf = io.BytesIO()
    doc.save(buf)
    shown = doc_render.RenderedDoc(buf.getvalue())
    assert shown.page_count >= 2
    rows = {}
    for cell in shown.cells:
        rows.setdefault(cell.row, []).append(cell)
    assert sorted(rows) == list(range(34))                            # no row twice, none missing
    assert len(rows[3]) == 3                                          # the underline did not split it
    assert [c.col for c in rows[5]] == [0] and rows[5][0].rect[2] > 400
    assert sorted(c.col for c in rows[6]) == [0, 1] and max(c.rect[2] for c in rows[6]) > 250
    assert len({c.page for c in rows[33]}) >= 2                       # the long row is on two pages, one row still


def test_drawn_rows_are_matched_to_the_file_by_their_text():
    def rows(*amounts, headings=0):
        return [([(0, 1)], amount, i < headings) for i, amount in enumerate(amounts)]

    def parts(*pages):
        return [(i, [0, 100], list(range(len(amounts) + 1)), list(amounts)) for i, amounts in enumerate(pages)]

    assert _match_rows(parts([5, 7, 9]), rows(5, 7, 9), 0) == [0, 1, 2]
    assert _match_rows(parts([5, 60], [40, 9]), rows(5, 100, 9), 0) == [0, 1, 1, 2]           # carried over
    assert _match_rows(parts([10, 5, 6], [10, 7]), rows(10, 5, 6, 7, headings=1), 0) == [0, 1, 2, None, 3]
    assert _match_rows(parts([5, 50], [0, 9]), rows(5, 50, 9), 0) == [0, 1, 2, 3]             # cannot tell...
    assert _match_rows(parts([5, 50], [0, 9]), rows(5, 50, 9), 1) == [0, 1, 1, 2]             # ...unless a row is over
    assert _match_rows(parts([5, 12], [30, 9]), rows(5, 20, 9, 4), 0) == [0, 1, 2, 3]         # odd text: no guessing
    assert _match_rows(parts([1, 2], [3]), None, 0) == [0, 1, 2]                              # file unreadable: counted
    assert _match_rows(parts([5, 30], [40], [28, 9]), rows(5, 100, 9), 0) == [0, 1, 1, 1, 2]   # a row over three pages


def test_column_edges_come_from_the_file_when_a_page_draws_only_some_lines():
    assert _column_edges([0.0, 100.0, 300.0], [2000, 2000, 2000]) == [0.0, 100.0, 200.0, 300.0]
    assert _column_edges([0.0, 99.2, 300.0], [2000, 2000, 2000])[1] == 99.2       # a drawn line wins when near
    assert _column_edges([0.0, 300.0], [100, 100]) is None                         # widths of another table
    assert _column_edges([0.0, 300.0], []) is None


# ── The Word tab ──────────────────────────────────────────────────────────────
ORG = "ImageManagerTests"


@pytest.fixture
def tab(qt_application, monkeypatch, form, photos):
    monkeypatch.setattr(mw, "SETTINGS_ORG", ORG)          # never the person's own settings
    monkeypatch.delenv("IMAGE_MANAGER_SHOW_OFFER", raising=False)
    QSettings(ORG, ORG).clear()
    win = mw.MainWindow()
    win.library.add(photos)
    word = win.word_tab
    word._live = False                                    # no drawing thread needed for these
    word.rb_open.setChecked(True)
    word.le_file.setText(form)
    word._on_file_mode_changed()
    yield word
    win.close()
    QSettings(ORG, ORG).clear()


def paths_under(tab):
    return {para: block["paths"] for para, block in tab._blocks.items()}


def in_cells(tab):
    return {key: photo["path"] for key, photo in tab._placements.items()}


def test_nothing_goes_into_a_document_of_ones_own_until_it_is_dragged_there(tab, photos):
    assert tab.params()["groups"][0]["images"] == [] and not tab.cb_grid.isChecked()
    assert not tab.cb_grid.isHidden()
    tab.cb_grid.setChecked(True)                                      # asked for: the rest on new pages
    assert tab.params()["groups"][0]["images"] == photos
    tab.rb_new.setChecked(True)                                       # a new document is those pages
    tab._on_file_mode_changed()
    assert tab.cb_grid.isHidden() and tab.params()["groups"][0]["images"] == photos


def test_a_photo_has_one_place_only(tab, photos):
    tab.cb_grid.setChecked(True)
    tab._on_block_drop(photos[:3], 1, -1)
    after = tab.params()["after"]
    assert [(b["para"], b["paths"]) for b in after] == [(1, photos[:3])]
    assert tab.params()["groups"][0]["images"] == photos[3:]          # the rest go to the new pages
    assert tab.params()["first_number"] == 4

    tab._on_photos_dropped([photos[1]], (0, 1, 2))                    # from under the line into a cell
    assert paths_under(tab) == {1: [photos[0], photos[2]]} and in_cells(tab) == {(0, 1, 2): photos[1]}
    tab._on_block_drop([photos[1]], 3, -1)                            # and under another line
    assert in_cells(tab) == {} and paths_under(tab) == {1: [photos[0], photos[2]], 3: [photos[1]]}

    tab._on_block_photo_removed(photos[0])
    assert paths_under(tab) == {1: [photos[2]], 3: [photos[1]]}
    tab._on_block_removed(3)
    assert paths_under(tab) == {1: [photos[2]]}
    assert "1 under text" in tab.lbl_preview_info.text()

    tab.library.remove([photos[2]])                                   # taken off the list: gone from the document
    assert paths_under(tab) == {}                                     # an emptied place is forgotten
    tab._on_block_drop([photos[0]], 1, -1)
    tab.rb_new.setChecked(True)
    tab._on_file_mode_changed()
    assert tab._blocks == {} and tab.params()["after"] == []          # a new document has no lines to stand under


def test_a_photo_goes_to_the_spot_it_is_dropped_on(tab, photos):
    """Photos of a block are put in order by where they are dropped — also
    back into the row they were taken from."""
    tab._on_block_drop(photos[:3], 1, -1)
    tab._on_block_drop([photos[3]], 1, 1)                             # from the list, between the first two
    assert paths_under(tab) == {1: [photos[0], photos[3], photos[1], photos[2]]}
    tab._on_block_drop([photos[0]], 1, 4)                             # the first one to the end
    assert paths_under(tab) == {1: [photos[3], photos[1], photos[2], photos[0]]}
    tab._on_block_drop([photos[2]], 1, 0)                             # the third to the front
    assert paths_under(tab) == {1: [photos[2], photos[3], photos[1], photos[0]]}
    tab._on_block_drop([photos[3]], 3, -1)                            # by mistake under another line...
    assert paths_under(tab) == {1: [photos[2], photos[1], photos[0]], 3: [photos[3]]}
    tab._on_block_drop([photos[3]], 1, 1)                             # ...and back where it was
    assert paths_under(tab) == {1: [photos[2], photos[3], photos[1], photos[0]]}


def test_a_block_keeps_its_own_settings_and_the_next_one_starts_from_them(tab, photos):
    tab._on_block_drop(photos[:2], 1, -1)
    tab._on_block_changed(1, {"width": 150.0})
    tab._on_block_changed(1, {"cols": 3})
    tab._on_block_changed(1, {"captions": False})
    tab._on_block_changed(1, {"borders": False})
    block = tab.params()["after"][0]
    assert (block["cols"], block["captions"], block["borders"]) == (3, False, False)
    assert block["width"] is None                                     # other columns: the photos fill them again
    tab._on_block_drop([photos[2]], 3, -1)
    second = tab.params()["after"][1]
    assert (second["cols"], second["captions"], second["borders"]) == (3, False, False)


def test_a_photo_in_a_cell_keeps_its_own_size_and_wrapping(tab, photos):
    tab._on_photos_dropped([photos[0]], (0, 1, 2))
    place = tab.params()["placements"][0]
    assert (place["size"], place["wrap"]) == ("cell", "inline")       # it starts fitted to its cell
    tab._on_cell_photo_changed((0, 1, 2), {"wrap": "front"})
    tab._on_cell_photo_changed((0, 1, 2), {"size": "custom", "width": 96.0})
    place = tab.params()["placements"][0]
    assert (place["size"], place["wrap"], place["width"]) == ("custom", "front", 96.0)
    tab._on_cell_photo_moved((0, 1, 2), (0, 2, 2))                    # it takes its settings along
    place = tab.params()["placements"][0]
    assert (place["row"], place["size"], place["wrap"], place["width"]) == (2, "custom", "front", 96.0)
    tab._on_photos_dropped([photos[1]], (0, 3, 2))                    # the next photo: the wrapping chosen last
    assert tab._placements[(0, 3, 2)]["wrap"] == "front" and tab._placements[(0, 3, 2)]["size"] == "cell"
    tab._on_cell_photo_removed((0, 2, 2))
    assert in_cells(tab) == {(0, 3, 2): photos[1]}


def test_saving_puts_the_photos_under_the_line(tab, photos, form):
    tab._on_block_drop(photos[:2], 1, -1)
    tab.cb_grid.setChecked(False)
    tab._do_create()
    tab.worker.wait(20000)
    saved = Document(form)
    body = list(saved.element.body.iterchildren())
    assert body[2].tag == qn("w:tbl") and len(body[2].xpath(".//w:drawing")) == 2
    assert len(saved.inline_shapes) == 2 and len(saved.tables) == 2
