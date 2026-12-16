import json
from pathlib import Path

import pytest
from app.core import imaging
from app.core.excel_writer import InsertWorker
from app.core.sheet_layout import plan_sheet
from excel_cases import CASES, dump_sheet, make_photos, params_for

GOLDEN = json.loads((Path(__file__).parent / "golden_excel_layout.json").read_text())


@pytest.fixture(scope="module")
def qt_app(qt_application):
    yield qt_application


@pytest.fixture(scope="module")
def photos(tmp_path_factory):
    return make_photos(tmp_path_factory.mktemp("photos"))


def inserted_size(params):
    """Pixel size of a photo as the writer inserts it, without decoding it."""
    def size(path):
        w, h = imaging.image_size(path)
        l, t, r, b = imaging.crop_box(w, h, params["crop_ratio"])
        return r - l, b - t
    return size


@pytest.mark.parametrize("name", sorted(CASES))
def test_workbook_layout_is_unchanged(name, photos, tmp_path, qt_app):
    out = tmp_path / f"{name}.xlsx"
    InsertWorker(params_for(name, photos, out))._do_insert()
    assert json.loads(json.dumps(dump_sheet(out))) == GOLDEN[name]


@pytest.mark.parametrize("name", sorted(CASES))
def test_preview_plan_matches_the_written_file(name, photos, tmp_path, qt_app):
    """The plan drawn on screen (no decoding) puts photos where the file has them."""
    params = params_for(name, photos, tmp_path / f"{name}.xlsx")
    InsertWorker(params)._do_insert()
    written = dump_sheet(params["save_path"])["images"]
    plan = plan_sheet(params, inserted_size(params))
    assert len(plan.images) == len(written)
    emu = 9525
    for place, (col, row, col_off, row_off, cx, cy) in zip(plan.images, written):
        assert (place.col - 1, place.row - 1) == (col, row)
        if not place.in_cell:
            assert place.x_off * emu == pytest.approx(col_off, abs=emu)
            assert place.y_off * emu == pytest.approx(row_off, abs=emu)
        # a pixel or two of rounding from the crop is fine
        assert place.w * emu == pytest.approx(cx, rel=0.01)
        assert place.h * emu == pytest.approx(cy, rel=0.01)


@pytest.mark.parametrize("name", sorted(CASES))
def test_photos_never_overlap(name, photos, tmp_path):
    params = params_for(name, photos, tmp_path / "x.xlsx")
    plan = plan_sheet(params, inserted_size(params))
    rects = [plan.image_rect(p) for p in plan.images]
    for i, (x1, y1, w1, h1) in enumerate(rects):
        for x2, y2, w2, h2 in rects[i + 1:]:
            apart = x1 + w1 <= x2 + 0.5 or x2 + w2 <= x1 + 0.5 or \
                y1 + h1 <= y2 + 0.5 or y2 + h2 <= y1 + 0.5
            assert apart, (name, (x1, y1, w1, h1), (x2, y2, w2, h2))


def test_layout_starts_at_the_start_cell(photos, tmp_path):
    params = params_for("over_manual_groups_toc_a31", photos, tmp_path / "x.xlsx")
    plan = plan_sheet(params, inserted_size(params))
    assert (plan.start_col, plan.start_row) == (1, 31)
    assert min(t.row for t in plan.texts) == 31
    assert plan.row_top(31) == 0 and plan.col_left(1) == 0
    assert all(plan.image_rect(p)[1] > 0 for p in plan.images)     # below the contents block
    assert plan.end_row > 31


def test_empty_group_does_not_break_the_plan(photos, tmp_path):
    params = params_for("over_fixed_flat", photos, tmp_path / "x.xlsx")
    params.update(use_groups=True, groups=[{"title": "Empty", "images": []},
                                           {"title": "Deck", "images": photos[:2]}])
    plan = plan_sheet(params, inserted_size(params))
    assert [t.text for t in plan.texts] == ["Empty", "Deck"] and len(plan.images) == 2
