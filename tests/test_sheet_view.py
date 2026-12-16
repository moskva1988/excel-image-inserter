import io
from datetime import datetime

import openpyxl
import pytest
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from PIL import Image

from app.core.library import ImageLibrary
from app.core.sheet_layout import Axis, DEFAULT_COL_PX, DEFAULT_ROW_PX, plan_sheet
from app.core.sheet_view import load_snapshot


@pytest.fixture
def workbook(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Report"
    ws["A1"] = "Vessel condition report"
    ws["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", start_color="1F4E79")
    ws.merge_cells("A1:D1")
    ws["A3"], ws["B3"], ws["C3"] = "Zone", "Rating", "Checked"
    thin = Side(style="thin")
    for c in ("A3", "B3", "C3"):
        ws[c].font = Font(bold=True)
        ws[c].border = Border(left=thin, right=thin, top=thin, bottom=thin)
        ws[c].alignment = Alignment(horizontal="center")
    ws["A4"], ws["B4"], ws["C4"] = "Main deck", 0.85, datetime(2026, 12, 1)
    ws["B4"].number_format = "0%"
    ws["A5"], ws["B5"] = "Engine room", 42
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["F"].hidden = True
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[7].hidden = True
    buf = io.BytesIO()
    Image.new("RGB", (200, 100), (200, 60, 40)).save(buf, "PNG")
    buf.seek(0)
    picture = XLImage(buf)
    picture.width, picture.height = 160, 80
    ws.add_image(picture, "B10")
    wb.create_sheet("Empty")
    path = tmp_path / "report.xlsx"
    wb.save(path)
    return path


def test_snapshot_reads_what_is_on_the_sheet(workbook):
    snap = load_snapshot(workbook, "Report")
    cells = {(c.row, c.col): c for c in snap.cells}
    title = cells[(1, 1)]
    assert title.text == "Vessel condition report" and title.bold and title.size == 14
    assert title.fill == (0x1F, 0x4E, 0x79) and title.color == (255, 255, 255)
    assert snap.merges == [(1, 1, 1, 4)]
    assert cells[(3, 2)].align == "center" and cells[(3, 2)].borders == (True, True, True, True)
    assert cells[(4, 2)].text == "85%" and cells[(4, 2)].align == "right"
    assert cells[(4, 3)].text == "01.12.2026"
    assert cells[(5, 2)].text == "42" and cells[(5, 1)].align == "left"
    assert snap.col_px(1) == pytest.approx(30 * 7 + 5) and snap.col_px(2) == DEFAULT_COL_PX
    assert snap.col_px(6) == 0                                  # hidden column
    assert snap.row_px(1) == pytest.approx(40) and snap.row_px(7) == 0 and snap.row_px(2) == DEFAULT_ROW_PX


def test_snapshot_reads_pictures(workbook):
    snap = load_snapshot(workbook, "Report")
    assert len(snap.pictures) == 1
    pic = snap.pictures[0]
    assert (pic.col, pic.row) == (2, 10) and (pic.x_off, pic.y_off) == (0, 0)
    assert pic.w == pytest.approx(160, abs=1) and pic.h == pytest.approx(80, abs=1)
    assert pic.image is not None and pic.image.getpixel((5, 5))[:3] == (200, 60, 40)


def test_empty_sheet_and_missing_sheet(workbook):
    snap = load_snapshot(workbook, "Empty")
    assert snap.cells == [] and snap.pictures == [] and snap.merges == []
    with pytest.raises(KeyError):
        load_snapshot(workbook, "No such sheet")


def test_axis_positions():
    axis = Axis(20.0, {3: 50.0, 7: 0.0})
    assert [axis.offset(i) for i in (1, 2, 3, 4, 7, 8, 9)] == [0, 20, 40, 90, 150, 150, 170]
    assert [axis.index_at(x) for x in (0, 19.9, 20, 45, 89.9, 90, 149, 150, 169, 170)] == \
        [1, 1, 2, 3, 3, 4, 6, 8, 8, 9]
    big = Axis(20.0)
    assert big.offset(1_000_000) == 19_999_980 and big.index_at(19_999_985) == 1_000_000


def test_plan_geometry_follows_the_existing_sheet(workbook):
    snap = load_snapshot(workbook, "Report")
    params = {
        "groups": [{"title": "All", "images": ["a", "b", "c"]}], "use_groups": False,
        "display_w_cm": 6.0, "display_h_cm": 4.5, "display_mode": 2, "grid_cols": 2,
        "start_col": "B", "start_row": 12, "placement": "over", "gap_h_cm": 0.5, "gap_v_cm": 0.5,
    }
    plan = plan_sheet(params, lambda _p: (400, 300), snap.row_px_as_set)
    cols, rows = plan.axes(snap)
    assert cols.offset(2) == pytest.approx(30 * 7 + 5)          # after the wide column A
    assert rows.offset(12) == pytest.approx(40 + 9 * DEFAULT_ROW_PX)    # tall row 1, hidden row 7
    assert rows.size(7) == 0 and cols.size(6) == 0


def test_library_swap(tmp_path):
    paths = []
    for name in ("a.jpg", "b.jpg", "c.jpg"):
        Image.new("RGB", (8, 8)).save(tmp_path / name)
        paths.append(str(tmp_path / name))
    a, b, c = paths
    lib = ImageLibrary()
    lib.add([a, b])
    lib.add([c], lib.add_group("Engine room"))
    assert lib.swap(a, c)
    assert [g["images"] for g in lib.groups] == [[c, b], [a]]
    assert not lib.swap(a, a) and not lib.swap(a, "missing")
