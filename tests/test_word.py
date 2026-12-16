import subprocess
import sys
from datetime import datetime

import pytest
from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.shared import Pt
from PIL import Image

from app.core.doc_layout import HEADING_H, PAGE_SIZES, TAIL_H, plan_document
from app.core.word_writer import read_page_setup, write_document


@pytest.fixture
def photos(tmp_path):
    out = []
    for i, size in enumerate([(1600, 1200), (1200, 1600), (1920, 1080), (1000, 1000),
                              (800, 600), (1500, 2000), (640, 480)]):
        path = tmp_path / f"p{i + 1}.jpg"
        Image.new("RGB", size, (40 + i * 25, 90, 140)).save(path, quality=80)
        out.append(str(path))
    return out


SIZES = {}


def size_of(path):
    if path not in SIZES:
        with Image.open(path) as img:
            SIZES[path] = img.size
    return SIZES[path]


def params(photos, **over):
    p = {"page": "A4", "landscape": False, "margin_cm": 2.0, "cols": 2, "rows": 3,
         "fill": False, "caption": "none", "caption_pt": 9, "title": "", "use_groups": False,
         "groups": [{"title": "All", "images": list(photos)}]}
    p.update(over)
    return p


def inside(inner, outer, slack=0.01):
    return inner[0] >= outer[0] - slack and inner[1] >= outer[1] - slack and \
        inner[0] + inner[2] <= outer[0] + outer[2] + slack and \
        inner[1] + inner[3] <= outer[1] + outer[3] + slack


def check_fits(plan):
    left, top, right, bottom = plan.margins
    area = (left, top, plan.page_w - left - right, plan.page_h - top - bottom - TAIL_H)
    for box in plan.photos:
        assert inside(box.cell, area), box
        assert inside(box.rect, box.cell), box
        if box.caption_rect:
            assert inside(box.caption_rect, box.cell)
            assert box.caption_rect[1] >= box.rect[1] + box.rect[3] - 0.01     # under the photo
    for line in plan.texts:
        assert inside(line.rect, area), line
    cells = [(b.page, b.cell) for b in plan.photos]
    for i, (pa, a) in enumerate(cells):
        for pb, b in cells[i + 1:]:
            apart = pa != pb or a[0] + a[2] <= b[0] + 0.01 or b[0] + b[2] <= a[0] + 0.01 or \
                a[1] + a[3] <= b[1] + 0.01 or b[1] + b[3] <= a[1] + 0.01
            assert apart


def test_grid_fills_pages_in_order(photos):
    plan = plan_document(params(photos), size_of)
    assert plan.pages == 2 and [b.page for b in plan.photos] == [0] * 6 + [1]
    assert [(b.row, b.col) for b in plan.photos[:6]] == [(0, 0), (0, 1), (1, 0), (1, 1), (2, 0), (2, 1)]
    assert [b.index for b in plan.photos] == list(range(1, 8))
    check_fits(plan)
    # photos keep their proportions
    for box in plan.photos:
        w, h = size_of(box.path)
        assert box.rect[2] / box.rect[3] == pytest.approx(w / h, rel=1e-6) and box.crop is None


@pytest.mark.parametrize("over", [
    {"cols": 1, "rows": 1}, {"cols": 3, "rows": 4, "caption": "number_name"},
    {"landscape": True, "cols": 3, "rows": 2, "caption": "name"},
    {"page": "Letter", "margin_cm": 1.0, "cols": 2, "rows": 2, "title": "Inspection photos"},
    {"use_groups": True, "caption": "number"}, {"fill": True, "caption": "date"},
])
def test_everything_stays_on_the_page(photos, over):
    p = params(photos, **over)
    if p["use_groups"]:
        p["groups"] = [{"title": "Main deck", "images": photos[:4]},
                       {"title": "Engine room", "images": photos[4:]}]
    plan = plan_document(p, size_of, lambda _path: datetime(2026, 12, 1))
    check_fits(plan)
    assert len(plan.photos) == 7 and sum(len(r) for b in plan.blocks for r in b.rows) == 7


def test_landscape_and_letter_pages(photos):
    assert plan_document(params(photos, landscape=True), size_of).page_w == pytest.approx(841.9)
    plan = plan_document(params(photos, page="Letter"), size_of)
    assert (plan.page_w, plan.page_h) == PAGE_SIZES["Letter"]


def test_fill_crops_to_the_frame(photos):
    plan = plan_document(params(photos, fill=True), size_of)
    sizes = {(round(b.rect[2], 3), round(b.rect[3], 3)) for b in plan.photos}
    assert len(sizes) == 1                                       # every photo the same frame
    box = plan.photos[1]                                         # a portrait photo
    assert box.crop[0] / box.crop[1] == pytest.approx(box.rect[2] / box.rect[3])


def test_captions(photos):
    taken = lambda _path: datetime(2026, 11, 30, 9, 15)          # noqa: E731
    text = lambda kind: plan_document(params(photos, caption=kind), size_of, taken).photos[2].caption   # noqa: E731
    assert text("none") == "" and text("number") == "Photo 3" and text("name") == "p3"
    assert text("number_name") == "3. p3" and text("date") == "30.11.2026"
    assert plan_document(params(photos), size_of).photos[0].caption_rect is None


def test_groups_get_headings_and_a_heading_never_ends_a_page(photos):
    groups = [{"title": "Main deck", "images": photos[:4]}, {"title": "Engine room", "images": photos[4:]}]
    plan = plan_document(params(photos, use_groups=True, groups=groups), size_of)
    assert [t.text for t in plan.texts] == ["Main deck", "Engine room"]
    kinds = [type(i).__name__ for i in plan.sequence]
    # heading, its rows, the next heading on the same page, its rows — and the
    # rows that did not fit continue on the next page as one more table
    assert kinds[:4] == ["TextLine", "TableBlock", "TextLine", "TableBlock"]
    assert set(kinds[4:]) <= {"TableBlock"}
    assert [t.page for t in plan.texts] == [0, 0]
    for line in plan.texts:
        below = [b for b in plan.photos if b.page == line.page and b.cell[1] >= line.rect[1] + HEADING_H - 0.01]
        assert below, f"heading {line.text!r} is alone at the bottom of page {line.page}"
    check_fits(plan)
    # many small groups: headings are pushed to the next page rather than left hanging
    many = [{"title": f"Zone {i}", "images": [photos[i % 7]]} for i in range(9)]
    plan = plan_document(params(photos, use_groups=True, groups=many, rows=3), size_of)
    assert plan.pages >= 3
    for line in plan.texts:
        assert any(b.page == line.page and b.cell[1] > line.rect[1] for b in plan.photos)
    check_fits(plan)


def body_kinds(doc):
    return [child.tag.rsplit("}", 1)[1] for child in doc.element.body]


def test_document_is_built_as_planned(photos, tmp_path):
    out = tmp_path / "report.docx"
    seen = []
    p = params(photos, caption="number_name", title="Inspection photos", save_path=str(out), max_px=800)
    plan = write_document(p, lambda done, total, name: seen.append((done, total)))
    assert seen[-1] == (7, 7)
    doc = Document(str(out))
    section = doc.sections[0]
    assert section.page_width.pt == pytest.approx(595.3, abs=0.1)
    assert section.left_margin.pt == pytest.approx(2 / 2.54 * 72, abs=0.1)
    assert len(doc.tables) == len(plan.blocks) == 2
    assert len(doc.inline_shapes) == 7
    for table, block in zip(doc.tables, plan.blocks):
        assert len(table.rows) == len(block.rows)
        for row in table.rows:
            assert row.height_rule == WD_ROW_HEIGHT_RULE.EXACTLY
            assert row.height.pt == pytest.approx(plan.row_h, abs=0.06)
    for shape, box in zip(doc.inline_shapes, plan.photos):       # the size on the page
        assert shape.width.pt == pytest.approx(box.rect[2], abs=0.06)
        assert shape.height.pt == pytest.approx(box.rect[3], abs=0.06)
    breaks = [par for par in doc.paragraphs if par.paragraph_format.page_break_before]
    assert len(breaks) == plan.pages - 1 == 1
    assert doc.paragraphs[0].text == "Inspection photos"
    captions = [par.text for t in doc.tables for row in t.rows for cell in row.cells
                for par in cell.paragraphs if par.text]
    assert captions == [f"{i}. p{i}" for i in range(1, 8)]
    assert body_kinds(doc)[-2:] == ["p", "sectPr"]               # never ends on a table
    # the photos inside are the reduced copies, not the originals
    blobs = [part.blob for part in doc.part.package.iter_parts() if part.partname.endswith(".jpg")]
    assert len(blobs) == 7 and max(Image.open(__import__("io").BytesIO(b)).size[0] for b in blobs) <= 800


def test_groups_in_the_document(photos, tmp_path):
    out = tmp_path / "groups.docx"
    groups = [{"title": "Main deck", "images": photos[:4]}, {"title": "Engine room", "images": photos[4:]}]
    write_document(params(photos, use_groups=True, groups=groups, save_path=str(out)))
    doc = Document(str(out))
    headings = [par for par in doc.paragraphs if par.text in ("Main deck", "Engine room")]
    assert [h.text for h in headings] == ["Main deck", "Engine room"]
    assert all(h.style.name == "Heading 2" for h in headings)
    assert all(h.paragraph_format.line_spacing == Pt(HEADING_H) for h in headings)


def test_photos_are_added_to_the_end_of_an_existing_document(photos, tmp_path):
    src = tmp_path / "existing.docx"
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Pt(792), Pt(612)          # Letter, landscape
    section.left_margin = section.right_margin = Pt(54)
    section.top_margin = section.bottom_margin = Pt(36)
    doc.add_paragraph("Vessel condition report")
    doc.add_paragraph("Findings are listed below.")
    doc.save(src)

    setup = read_page_setup(src)
    assert (setup["page_w"], setup["page_h"]) == (792, 612) and setup["margins"] == (54, 36, 54, 36)

    out = tmp_path / "with_photos.docx"
    plan = write_document(params(photos, doc_path=str(src), save_path=str(out), cols=3, rows=2))
    assert (plan.page_w, plan.page_h) == (792, 612)              # laid out for the document's own page
    result = Document(str(out))
    assert [par.text for par in result.paragraphs[:2]] == ["Vessel condition report", "Findings are listed below."]
    assert len(result.inline_shapes) == 7
    first_of_ours = result.paragraphs[2]
    assert first_of_ours.paragraph_format.page_break_before      # the photos start on a new page
    assert Document(str(src)).inline_shapes.__len__() == 0       # the original file is untouched


def test_page_count_does_not_depend_on_rounding(photos):
    """A document's own page comes back from the file a hair off (595.3 -> 595.28...);
    a full page must still hold all its rows."""
    groups = [{"title": "Main deck", "images": photos}, {"title": "Engine room", "images": photos}]
    base = params(photos, use_groups=True, groups=groups)
    exact = plan_document(base, size_of)
    for nudge in (-0.04, -0.01, 0.01, 0.04):
        w, h = PAGE_SIZES["A4"]
        m = 2 / 2.54 * 72 + nudge / 2
        other = plan_document(dict(base, page_w=w + nudge, page_h=h + nudge, margins=(m, m, m, m)), size_of)
        assert other.pages == exact.pages
        assert [b.page for b in other.photos] == [b.page for b in exact.photos]
    full = [b for b in exact.blocks if len(b.rows) == 3]
    assert full, "no page holds its three rows"


def test_title_and_headings_do_not_cost_a_row(photos):
    """The first page (title + heading) and a page where a second group begins
    hold as many rows as any other."""
    twelve = photos + photos[:5]

    def plan_for(first, second):
        groups = [{"title": "Main deck", "images": twelve[:first]},
                  {"title": "Engine room", "images": twelve[first:first + second]}]
        return plan_document(params(photos, title="Inspection photos", use_groups=True,
                                    groups=groups), size_of)

    plan = plan_for(6, 6)                                        # two groups of three rows
    assert [len([b for b in plan.photos if b.page == n]) for n in range(plan.pages)] == [6, 6]
    check_fits(plan)

    plan = plan_for(4, 4)                                        # the second group begins mid-page
    engine = next(t for t in plan.texts if t.text == "Engine room")
    assert engine.page == 0 and engine.rect[1] > plan.margins[1] + 200
    assert [len([b for b in plan.photos if b.page == n]) for n in range(plan.pages)] == [6, 2]
    assert len(plan.blocks) == 3                                 # rows 1-2, row 3, and the row on page 2
    check_fits(plan)


def test_file_is_valid_for_strict_readers(photos, tmp_path):
    """Table properties appear once each and in the order the format requires;
    a strict reader refused the file when they did not."""
    out = tmp_path / "strict.docx"
    groups = [{"title": "Main deck", "images": photos[:4]}, {"title": "Engine room", "images": photos[4:]}]
    write_document(params(photos, use_groups=True, groups=groups, caption="number",
                          title="Inspection photos", save_path=str(out)))
    order = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
             "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders",
             "shd", "tblLayout", "tblCellMar", "tblLook"]
    for table in Document(str(out)).tables:
        tags = [child.tag.rsplit("}", 1)[1] for child in table._tbl.tblPr]
        assert len(tags) == len(set(tags)), tags
        assert tags == sorted(tags, key=order.index), tags
        assert "tblLayout" in tags and "tblCellMar" in tags
    pytest.importorskip("dxpdf")                                 # an independent strict parser
    # In a process of its own: on Windows this parser has crashed outright,
    # and took the whole test run down with it.
    code = "import sys, dxpdf; sys.exit(dxpdf.convert(open(sys.argv[1], 'rb').read())[:5] != b'%PDF-')"
    done = subprocess.run([sys.executable, "-c", code, str(out)], capture_output=True, text=True)
    if done.returncode not in (0, 1):
        pytest.skip(f"the independent parser itself crashed here (exit code {done.returncode})")
    assert done.returncode == 0, done.stderr
