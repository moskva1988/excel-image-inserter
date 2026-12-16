"""Photos in the cells of a document's own tables, and the drawn preview."""

import io

import pytest
from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.shared import Cm
from PIL import Image

from app.core import doc_render
from app.core.word_writer import build_document, document_bytes, write_document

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
    """A report form: text, then a bordered table whose last column waits for photos."""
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
    path = tmp_path / "form.docx"
    doc.save(path)
    return str(path)


def base(form, **over):
    p = {"doc_path": form, "cols": 2, "rows": 3, "caption": "none", "caption_pt": 9, "title": "",
         "use_groups": False, "groups": [{"title": "All", "images": []}], "max_px": 800,
         "placements": []}
    p.update(over)
    return p


def test_photo_goes_into_the_chosen_cell_and_fits_it(form, photos):
    places = [{"table": 0, "row": 1, "col": 2, "path": photos[0]},
              {"table": 0, "row": 3, "col": 2, "path": photos[1]}]        # a portrait photo
    doc, plan = build_document(base(form, placements=places))
    table = doc.tables[0]
    assert len(doc.inline_shapes) == 2 and plan.photos == []
    cell_w = table.columns[2].width.pt
    for row, (w, h) in ((1, (1600, 1200)), (3, (1200, 1600))):
        cell = table.cell(row, 2)
        drawing = cell._tc.xpath(".//wp:extent")[0]
        shown_w, shown_h = int(drawing.get("cx")) / 12700, int(drawing.get("cy")) / 12700
        assert shown_w <= cell_w - 10 and shown_h <= Cm(4.2).pt - 4      # inside the cell and the row
        assert shown_w / shown_h == pytest.approx(w / h, rel=0.01)         # not stretched
    assert table.cell(2, 2).text == "" and not table.cell(2, 2)._tc.xpath(".//w:drawing")
    assert [c.text for c in table.rows[1].cells[:2]] == ["Forecastle deck", "Good."]   # the form's text stays
    assert Document(form).inline_shapes.__len__() == 0                     # the source file is not touched


def test_places_that_do_not_exist_are_skipped(form, photos):
    places = [{"table": 5, "row": 0, "col": 0, "path": photos[0]},
              {"table": 0, "row": 99, "col": 2, "path": photos[0]},
              {"table": 0, "row": 1, "col": 2, "path": "/no/such/photo.jpg"}]
    doc, _plan = build_document(base(form, placements=places))
    assert len(doc.inline_shapes) == 0


def test_cell_photos_and_grid_pages_together(form, photos, tmp_path):
    out = tmp_path / "out.docx"
    seen = []
    plan = write_document(
        base(form, placements=[{"table": 0, "row": 1, "col": 2, "path": photos[0]}],
             groups=[{"title": "All", "images": photos[1:]}], save_path=str(out)),
        lambda done, total, name: seen.append((done, total)))
    assert seen[-1] == (5, 5) and len(plan.photos) == 4
    doc = Document(str(out))
    assert len(doc.inline_shapes) == 5 and len(doc.tables) == 1 + len(plan.blocks)


@needs_engine
def test_preview_finds_the_cells_of_the_form(form):
    data, _plan = document_bytes(base(form))
    shown = doc_render.RenderedDoc(data)
    assert shown.page_count == 1 and shown.pages[0] == pytest.approx((595.3, 841.9), abs=0.2)
    keys = sorted(c.key for c in shown.cells)
    assert keys == [(0, r, c) for r in range(4) for c in range(3)]         # 4 rows × 3 columns
    photo_cell = next(c for c in shown.cells if c.key == (0, 1, 2))
    x, y, w, h = photo_cell.rect
    assert h == pytest.approx(Cm(4.2).pt, abs=3) and w > 120               # the tall row, the last column
    assert shown.cell_at(0, x + w / 2, y + h / 2).key == (0, 1, 2)
    assert shown.cell_at(0, 20, 20) is None                                # the page margin
    png = shown.page_png(0, 72)
    assert Image.open(io.BytesIO(png)).size == (595, 842) or abs(Image.open(io.BytesIO(png)).size[0] - 595) <= 2


@needs_engine
def test_preview_shows_the_photo_inside_its_cell(form, photos):
    data, _plan = document_bytes(base(form, placements=[{"table": 0, "row": 2, "col": 2, "path": photos[0]}]))
    shown = doc_render.RenderedDoc(data)
    cell = next(c for c in shown.cells if c.key == (0, 2, 2))
    pictures = shown.pictures(0)
    assert len(pictures) == 1
    px, py, pw, ph = pictures[0]
    cx, cy, cw, ch = cell.rect
    assert cx - 1 <= px and px + pw <= cx + cw + 1 and cy - 1 <= py and py + ph <= cy + ch + 1
    # and the picture is really drawn: red pixels where it lies
    img = Image.open(io.BytesIO(shown.page_png(0, 72))).convert("RGB")
    r, g, b = img.getpixel((int(px + pw / 2), int(py + ph / 2)))
    assert r > 150 and g < 90 and b < 110
    assert shown.page_count == 1                                           # the row did not grow onto a new page


@needs_engine
def test_preview_counts_pages_like_the_plan(form, photos):
    data, plan = document_bytes(base(form, groups=[{"title": "All", "images": photos * 3}]))
    shown = doc_render.RenderedDoc(data)
    assert shown.page_count == 1 + plan.pages                              # the form's page, then ours


@needs_engine
def test_wide_photo_stays_inside_the_drawn_cell(form, photos):
    """The file may ask for a wider cell than the table ends up with; the
    photo is sized for the cell as drawn."""
    empty = doc_render.RenderedDoc(document_bytes(base(form))[0])
    drawn = next(c for c in empty.cells if c.key == (0, 2, 2)).rect[2]
    place = {"table": 0, "row": 2, "col": 2, "path": photos[2], "cell_w": drawn}   # a 16:9 photo
    shown = doc_render.RenderedDoc(document_bytes(base(form, placements=[place]))[0])
    cell = next(c for c in shown.cells if c.key == (0, 2, 2))
    px, _py, pw, _ph = shown.pictures(0)[0]
    assert cell.rect[0] <= px and px + pw <= cell.rect[0] + cell.rect[2]
    doc, _plan = build_document(base(form, placements=[dict(place, cell_w=60.0)]))
    assert int(doc.tables[0].cell(2, 2)._tc.xpath(".//wp:extent")[0].get("cx")) / 12700 <= 60


@needs_engine
def test_empty_frame_in_defaults_does_not_spoil_the_drawing(tmp_path):
    """Pages exports carry a zero-size frame in the paragraph defaults. Word
    ignores it; the drawn copy must too, and the saved file must keep it."""
    import io
    import zipfile
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from app.core import doc_render

    doc = Document()
    doc.add_paragraph("Body text of the report")
    doc.sections[0].footer.paragraphs[0].text = "Figure 03a, Revision 14, dated Dec 2022"
    defaults = doc.styles.element.find(qn("w:docDefaults"))
    ppr_default = defaults.find(qn("w:pPrDefault"))
    if ppr_default is None:
        ppr_default = OxmlElement("w:pPrDefault")
        defaults.append(ppr_default)
    ppr = ppr_default.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        ppr_default.append(ppr)
    frame = OxmlElement("w:framePr")
    for name, value in (("w:w", "0"), ("w:h", "0"), ("w:hRule", "exact"), ("w:vAnchor", "margin")):
        frame.set(qn(name), value)
    ppr.insert(0, frame)
    buf = io.BytesIO()
    doc.save(buf)
    data = buf.getvalue()

    cleaned = doc_render.for_drawing(data)
    styles = zipfile.ZipFile(io.BytesIO(cleaned)).read("word/styles.xml")
    assert b"<w:framePr" not in styles and b"<w:framePr" in zipfile.ZipFile(io.BytesIO(data)).read("word/styles.xml")
    assert Document(io.BytesIO(cleaned)).paragraphs[0].text == "Body text of the report"

    plain = io.BytesIO()
    Document().save(plain)
    assert doc_render.for_drawing(plain.getvalue()) is plain.getvalue() or \
        doc_render.for_drawing(plain.getvalue()) == plain.getvalue()          # nothing to change
    assert doc_render.for_drawing(b"not a zip") == b"not a zip"

    shown = doc_render.RenderedDoc(data)
    page_h = shown.pages[0][1]
    svg = shown._page_svg(0)
    import re
    ys = [float(y) for y in re.findall(r'<text[^>]* y="([-\d.]+)"', svg)]
    assert ys and max(ys) > page_h * 0.85            # the footer is drawn at the bottom of the page
