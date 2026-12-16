import numpy as np
import pytest
from PIL import Image

from app.core import stamp_eraser as se
from stamp_cases import ORANGE, psnr, stamped, surface, with_rows_of_bolts, with_text_all_over


@pytest.fixture(scope="module")
def photo():
    return stamped(surface())


def erase(img, hit):
    out = np.asarray(img).copy()
    l, t, r, b = hit.region
    out[t:b, l:r] = se.fill(np.asarray(img), hit)
    return Image.fromarray(out)


def test_click_on_a_digit_finds_the_whole_date(photo):
    with_date, _clean, box, point = photo
    hit = se.detect_at(np.asarray(with_date), *point)
    assert hit is not None
    l, t, r, b = hit.ink_box
    assert abs(l - box[0]) <= 4 and abs(r - box[2]) <= 4        # both the date and the time
    assert abs(t - box[1]) <= 4 and abs(b - box[3]) <= 4
    assert max(abs(c - e) for c, e in zip(hit.color, ORANGE)) < 40


def test_near_miss_still_finds_it(photo):
    with_date, _clean, box, (x, y) = photo
    rgb = np.asarray(with_date)
    for dx, dy in ((3, 0), (-3, 2), (0, -4), (5, 5), (-6, 0)):
        hit = se.detect_at(rgb, x + dx, y + dy)
        assert hit is not None, (dx, dy)
        assert abs(hit.ink_box[0] - box[0]) <= 4 and abs(hit.ink_box[2] - box[2]) <= 4, (dx, dy)


def test_click_on_the_background_finds_nothing(photo):
    with_date, _clean, _box, _point = photo
    assert se.detect_at(np.asarray(with_date), 300, 300) is None


def test_erased_date_leaves_no_trace_of_its_colour(photo):
    with_date, clean, box, point = photo
    rgb = np.asarray(with_date)
    hit = se.detect_at(rgb, *point)
    result = erase(with_date, hit)
    l, t, r, b = hit.region
    left = se._similar(np.asarray(result)[t:b, l:r], hit.color, 40)
    assert int((left > 0).sum()) == 0
    # outside the erased strokes nothing changed at all
    untouched = hit.mask == 0
    assert np.array_equal(np.asarray(result)[t:b, l:r][untouched], rgb[t:b, l:r][untouched])
    # and the repair is far closer to the real photo than the stamped one
    assert psnr(result, clean, box) > psnr(with_date, clean, box) + 10


def test_only_the_strokes_are_erased(photo):
    with_date, _clean, _box, point = photo
    hit = se.detect_at(np.asarray(with_date), *point)
    l, t, r, b = hit.box
    ml, mt = l - hit.region[0], t - hit.region[1]
    inside = hit.mask[mt:mt + (b - t), ml:ml + (r - l)]
    assert 0.25 < (inside > 0).mean() < 0.8      # a rectangle would be 1.0


def test_other_photos_of_the_camera_are_found_by_the_reference(photo):
    with_date, _clean, _box, point = photo
    rgb = np.asarray(with_date)
    ref = se.make_ref(se.detect_at(rgb, *point), rgb.shape[1], rgb.shape[0])
    assert ref["anchor"] == "br"

    other, _c, box2, _p = stamped(surface(seed=11), text="2025/01/13 08:05")
    hit = se.detect_like(np.asarray(other), ref)
    assert hit is not None
    assert abs(hit.ink_box[0] - box2[0]) <= 4 and abs(hit.ink_box[2] - box2[2]) <= 4

    # the same camera at a smaller resolution
    small, _c, box3, _p = stamped(surface(800, 600, seed=5), text="2025/01/14 09:30", margin=(20, 18))
    hit = se.detect_like(np.asarray(small), ref)
    assert hit is not None
    assert abs(hit.ink_box[0] - box3[0]) <= 4 and abs(hit.ink_box[2] - box3[2]) <= 4


def test_photo_without_a_date_is_left_alone(photo):
    with_date, clean, _box, point = photo
    rgb = np.asarray(with_date)
    ref = se.make_ref(se.detect_at(rgb, *point), rgb.shape[1], rgb.shape[0])
    assert se.detect_like(np.asarray(clean), ref) is None


def test_white_date_on_a_dark_surface():
    base = Image.fromarray((np.asarray(surface(seed=8)) * 0.45).astype(np.uint8))
    with_date, clean, box, point = stamped(base, color=(250, 250, 250))
    hit = se.detect_at(np.asarray(with_date), *point)
    assert hit is not None
    assert abs(hit.ink_box[0] - box[0]) <= 4 and abs(hit.ink_box[2] - box[2]) <= 4
    assert psnr(erase(with_date, hit), clean, box) > psnr(with_date, clean, box) + 10


def near(box_a, box_b, slack=4):
    return all(abs(a - b) <= slack for a, b in zip(box_a, box_b))


def test_date_is_found_without_any_hint(photo):
    with_date, _clean, box, _point = photo
    hits = se.detect_auto(np.asarray(with_date))
    assert len(hits) == 1 and near(hits[0].ink_box, box)


def test_clean_photo_has_nothing_to_erase(photo):
    _with_date, clean, _box, _point = photo
    assert se.detect_auto(np.asarray(clean)) == []


@pytest.mark.parametrize("colour", [(255, 150, 20), (255, 230, 0), (230, 40, 30), (250, 250, 250)])
def test_auto_search_handles_the_usual_stamp_colours(colour):
    base = Image.fromarray((np.asarray(surface(seed=21)) * 0.7).astype(np.uint8))
    with_date, _clean, box, _point = stamped(base, text="13.01.2025", color=colour)
    hits = se.detect_auto(np.asarray(with_date))
    assert len(hits) == 1 and near(hits[0].ink_box, box)


def test_auto_search_on_a_large_photo_and_small_stamp():
    with_date, _clean, box, _point = stamped(surface(4000, 3000, seed=4), size_pct=2.0, margin=(90, 80))
    hits = se.detect_auto(np.asarray(with_date))
    assert len(hits) == 1 and near(hits[0].ink_box, box, slack=6)


# A photo of a notice or of a row of bolts is full of "lines of glyphs". Each
# was once taken for a date: the wrong things were erased, and repairing a
# dozen wide areas kept the program busy for minutes.
def test_text_in_the_scene_is_not_taken_for_dates():
    light = Image.fromarray((np.asarray(surface(2400, 1800, seed=8)) * 0.5 + 110).astype(np.uint8))
    for size_pct in (1.5, 2.5):
        assert se.detect_auto(np.asarray(with_text_all_over(light, size_pct))) == []


def test_rows_of_alike_things_are_not_taken_for_dates():
    light = Image.fromarray((np.asarray(surface(2400, 1800, seed=9)) * 0.5 + 110).astype(np.uint8))
    for step_pct in (2.3, 3.8):
        assert se.detect_auto(np.asarray(with_rows_of_bolts(light, step_pct))) == []


def test_date_is_still_found_on_a_photo_full_of_text():
    light = Image.fromarray((np.asarray(surface(2400, 1800, seed=8)) * 0.5 + 110).astype(np.uint8))
    with_date, _clean, box, _point = stamped(with_text_all_over(light), text="2024/10/06 10:51")
    hits = se.detect_auto(np.asarray(with_date))
    assert len(hits) == 1 and near(hits[0].ink_box, box, slack=6)


def test_no_more_than_a_few_dates_are_offered():
    base = surface(2400, 1800, seed=11)
    img = base
    for i, (text, margin) in enumerate([("2024/10/06", (60, 50)), ("11.02.2019", (1500, 50)),
                                        ("07-03-2021", (60, 1620)), ("15:42:07", (1500, 1620))]):
        colour = [(255, 150, 20), (250, 250, 250), (230, 40, 30), (255, 230, 0)][i]
        img = stamped(img, text=text, color=colour, size_pct=2.4, margin=margin)[0]
    hits = se.detect_auto(np.asarray(img))
    assert 1 <= len(hits) <= se._MAX_AUTO


def test_large_area_is_repaired_on_a_smaller_copy(monkeypatch):
    """The time of the repair grows with the area, so the area is bounded."""
    with_date, _clean, _box, point = stamped(surface(4000, 3000, seed=4), size_pct=5.5, margin=(90, 80))
    rgb = np.asarray(with_date)
    hit = se.detect_at(rgb, *point)
    assert np.count_nonzero(hit.mask) > 1.5 * se._FILL_PIXELS
    seen = []
    real = se._inpaint
    monkeypatch.setattr(se, "_inpaint", lambda bgr, mask, radius: seen.append(np.count_nonzero(mask))
                        or real(bgr, mask, radius))
    patch = se.fill(rgb, hit)
    assert seen and seen[0] <= 1.25 * se._FILL_PIXELS
    assert patch.shape[:2] == hit.mask.shape
    l, t, r, b = hit.region
    left = se._similar(patch, hit.color, se.DEFAULT_TOLERANCE)
    assert left.mean() / 255 < 0.002                      # the date is gone
    untouched = hit.mask == 0
    assert (patch[untouched] == rgb[t:b, l:r][untouched]).all()


def test_marked_rectangle_around_a_date_erases_only_the_glyphs(photo):
    with_date, clean, box, _point = photo
    rgb = np.asarray(with_date)
    l, t, r, b = box
    hit = se.detect_in_rect(rgb, (l - 25, t - 15, r + 20, b + 18))
    assert hit is not None and hit.strokes and near(hit.ink_box, box)
    assert psnr(erase(with_date, hit), clean, box) > psnr(with_date, clean, box) + 10


def test_marked_rectangle_without_text_is_erased_whole(photo):
    _with_date, clean, _box, _point = photo
    hit = se.detect_in_rect(np.asarray(clean), (200, 300, 420, 380))
    assert hit is not None and not hit.strokes and hit.box == (200, 300, 420, 380)
    assert (hit.mask > 0).sum() == 220 * 80


def test_find_and_fill_lists_auto_and_marked_areas(tmp_path, photo):
    with_date, _clean, box, _point = photo
    path = tmp_path / "a.jpg"
    with_date.save(path, quality=95)
    loads = []

    def load():
        loads.append(1)
        return np.asarray(Image.open(path).convert("RGB"))

    se.clear_cache()
    W, H = with_date.size
    settings = {"auto": True, "tolerance": 40}
    hits = se.find_and_fill(path, settings, load)
    assert [h.kind for h in hits] == ["auto"] and hits[0].patch is not None
    assert se.find_and_fill(path, settings, load) is hits and len(loads) == 1     # cached

    # the user drops the found area ...
    cx, cy = (box[0] + box[2]) // 2, (box[1] + box[3]) // 2
    dropped = dict(settings, excluded={str(path): [(cx, cy)]})
    assert se.find_and_fill(path, dropped, load) == []
    # ... and marks one of their own, and one for every photo
    own = se.rect_ref((100, 100, 300, 160), W, H)
    everywhere = se.rect_ref((W - 300, 40, W - 60, 110), W, H)
    marked = dict(dropped, rects={str(path): [own]}, shared_rects=[everywhere])
    hits = se.find_and_fill(path, marked, load)
    assert [(h.kind, h.index, h.box) for h in hits] == [
        ("manual", 0, (100, 100, 300, 160)), ("shared", 0, (W - 300, 40, W - 60, 110))]
    assert se.find_and_fill(path, None, load) == []
    assert se.find_and_fill(path, {"auto": False}, load) == []


def test_shared_area_follows_its_corner_on_another_size():
    ref = se.rect_ref((1300, 1100, 1560, 1170), 1600, 1200)
    assert ref["anchor"] == "br"
    assert se.expected_box(ref, 800, 600) == (650, 550, 780, 585)
    assert se.expected_box(ref, 1600, 1200) == (1300, 1100, 1560, 1170)


# ── through the whole pipeline ────────────────────────────────────────────────
from datetime import datetime  # noqa: E402

from app.core import imaging  # noqa: E402
from stamp_cases import ORANGE as _ORANGE  # noqa: E402,F401


def _orange_box(img, color=ORANGE, tolerance=45):
    """Box of the pixels that have the stamp colour."""
    mask = se._similar(np.asarray(img.convert("RGB")), color, tolerance)
    ys, xs = np.nonzero(mask)
    return None if xs.size == 0 else (int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1)


def test_processing_erases_the_date(tmp_path, photo):
    with_date, clean, box, _point = photo
    src, dst = tmp_path / "a.jpg", tmp_path / "out" / "a.jpg"
    with_date.save(src, quality=95)
    se.clear_cache()
    info = imaging.process_file(src, dst, {"erase": {"auto": True}})
    assert info == {"erase_wanted": True, "erased": 1}
    out = Image.open(dst)
    assert out.size == with_date.size and _orange_box(out) is None
    assert psnr(out, clean, box) > psnr(with_date, clean, box) + 10


def test_photo_without_a_date_is_reported(tmp_path, photo):
    _with_date, clean, _box, _point = photo
    src = tmp_path / "clean.jpg"
    clean.save(src, quality=95)
    info = imaging.process_file(src, tmp_path / "out.jpg", {"erase": {"auto": True}})
    assert info == {"erase_wanted": True, "erased": 0}


def test_new_date_takes_the_place_of_the_old_one(tmp_path, photo):
    with_date, _clean, box, _point = photo
    src, dst = tmp_path / "a.jpg", tmp_path / "out.png"
    with_date.save(src, quality=95)
    se.clear_cache()
    imaging.process_file(src, dst, {
        "erase": {"auto": True}, "out_format": "png",
        "watermark_mode": "date", "wm_match_erased": True,
        "wm_date_dt": datetime(2025, 1, 13, 8, 5), "wm_date_format_index": 0,     # 2025/01/13
        "wm_color": (255, 255, 255), "wm_position": "Top-left",                   # ignored when matching
    })
    new = _orange_box(Image.open(dst), tolerance=30)
    assert new is not None                                  # the old stamp's colour, not white
    assert abs((new[3] - new[1]) - (box[3] - box[1])) <= 3  # same height
    assert abs(new[2] - box[2]) <= 3 and abs(new[3] - box[3]) <= 3      # same corner
    assert new[0] > box[0]                                  # shorter text: date without the time


def test_new_date_follows_the_old_spot_through_resize(tmp_path, photo):
    with_date, _clean, box, _point = photo
    src, dst = tmp_path / "a.jpg", tmp_path / "out.png"
    with_date.save(src, quality=95)
    se.clear_cache()
    cfg = {"erase": {"auto": True}, "out_format": "png", "resize_mode": "percent",
           "resize_percent": 50, "watermark_mode": "date", "wm_match_erased": True,
           "wm_date_dt": datetime(2025, 1, 13), "wm_date_format_index": 0}
    imaging.process_file(src, dst, cfg)
    new = _orange_box(Image.open(dst), tolerance=30)
    assert abs(new[2] - box[2] / 2) <= 3 and abs(new[3] - box[3] / 2) <= 3
    assert abs((new[3] - new[1]) - (box[3] - box[1]) / 2) <= 3
    # the preview shows the same thing at its own scale, and reports the area
    preview, out_size, meta = imaging.render_preview(src, imaging.with_defaults(cfg), max_side=400)
    assert out_size == (800, 600) and preview.size == (400, 300)
    assert [a["kind"] for a in meta["areas"]] == ["auto"] and meta["view_box"] == (0, 0, 1600, 1200)
    small = _orange_box(preview, tolerance=45)
    assert small is not None and abs(small[2] - box[2] / 4) <= 3 and abs(small[3] - box[3] / 4) <= 3


def test_loupe_shows_before_and_after(tmp_path, photo):
    with_date, _clean, box, _point = photo
    src = tmp_path / "a.jpg"
    with_date.save(src, quality=95)
    se.clear_cache()
    cfg = imaging.with_defaults({"erase": {"auto": True}})
    sheet, _size, _meta = imaging.render_preview(src, cfg, mode="loupe")
    half = (sheet.height - 6) // 2
    before, after = sheet.crop((0, 0, sheet.width, half)), sheet.crop((0, half + 6, sheet.width, sheet.height))
    assert _orange_box(before) is not None and _orange_box(after) is None
    assert sheet.width < with_date.width                    # a close-up, not the whole photo
    # nothing to zoom to: the normal preview comes back
    plain, _s, meta = imaging.render_preview(src, imaging.with_defaults({}), mode="loupe")
    assert plain.size == (1400, 1050) and meta["areas"] == []


def test_marked_date_crossed_by_a_scratch_still_erases_only_glyphs():
    """Digits joined by a line running through them must not break the row."""
    import cv2
    base = np.asarray(surface(seed=3)).copy()
    cv2.line(base, (1380, 1100), (1470, 1180), (235, 235, 235), 2, cv2.LINE_AA)     # across the date
    with_date, _clean, box, _point = stamped(Image.fromarray(base))
    l, t, r, b = box
    hit = se.detect_in_rect(np.asarray(with_date), (l - 30, t - 20, r + 25, b + 20))
    assert hit is not None and hit.strokes and near(hit.ink_box, box, slack=6)
    assert [near(h.ink_box, box, slack=6) for h in se.detect_auto(np.asarray(with_date))] == [True]
