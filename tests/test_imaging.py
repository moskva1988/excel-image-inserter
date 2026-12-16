import os
from datetime import datetime

import piexif
import pytest
from PIL import Image

from app.core import imaging


def make_photo(path, size=(1600, 1200), orientation=None, color=(90, 120, 150)):
    zeroth = {piexif.ImageIFD.Make: b"TestCam"}
    if orientation:
        zeroth[piexif.ImageIFD.Orientation] = orientation
    exif = piexif.dump({
        "0th": zeroth,
        "Exif": {piexif.ExifIFD.DateTimeOriginal: b"2024:10:06 10:51:00"},
        "GPS": {}, "1st": {}, "thumbnail": None,
    })
    Image.new("RGB", size, color).save(path, exif=exif, quality=90)
    return path


def exif_of(path):
    return piexif.load(str(path))


def test_portrait_phone_photo_stays_portrait(tmp_path):
    src = make_photo(tmp_path / "phone.jpg", orientation=6)   # stored landscape, shown portrait
    dst = tmp_path / "out" / "phone.jpg"
    imaging.process_file(src, dst, {"resize_mode": "long_side", "resize_long_side": 800})
    with Image.open(dst) as out:
        assert out.size == (600, 800)
        # the flag is cleared: a viewer must not rotate the already-upright pixels again
        assert out.getexif().get(0x0112) in (None, 1)


def test_camera_data_survives_processing(tmp_path):
    src = make_photo(tmp_path / "a.jpg", orientation=6)
    dst = tmp_path / "out" / "a.jpg"
    imaging.process_file(src, dst, {"resize_mode": "percent", "resize_percent": 50})
    data = exif_of(dst)
    assert data["0th"][piexif.ImageIFD.Make] == b"TestCam"
    assert data["Exif"][piexif.ExifIFD.DateTimeOriginal] == b"2024:10:06 10:51:00"


def test_image_size_reads_upright_size(tmp_path):
    assert imaging.image_size(make_photo(tmp_path / "a.jpg", orientation=6)) == (1200, 1600)
    assert imaging.image_size(make_photo(tmp_path / "b.jpg")) == (1600, 1200)


@pytest.mark.parametrize("cfg, expected", [
    ({}, (1600, 1200)),
    ({"resize_mode": "long_side", "resize_long_side": 800}, (800, 600)),
    ({"resize_mode": "percent", "resize_percent": 25}, (400, 300)),
    ({"resize_mode": "exact", "resize_w": 1000, "resize_h": 1000}, (1000, 750)),
    ({"resize_mode": "exact", "resize_w": 1000, "resize_h": 1000,
      "resize_keep_aspect": False}, (1000, 1000)),
    ({"crop_ratio": (1, 1)}, (1200, 1200)),
    ({"crop_ratio": (16, 9)}, (1600, 900)),
    ({"crop_ratio": (1, 1), "resize_mode": "long_side", "resize_long_side": 600}, (600, 600)),
])
def test_saved_size_matches_final_size(tmp_path, cfg, expected):
    src = make_photo(tmp_path / "a.jpg")
    dst = tmp_path / "out.jpg"
    imaging.process_file(src, dst, cfg)
    with Image.open(dst) as out:
        assert out.size == expected
    assert imaging.final_size(1600, 1200, imaging.with_defaults(cfg)) == expected


def test_date_stamp_lands_in_the_chosen_corner(tmp_path):
    src = make_photo(tmp_path / "a.jpg", color=(0, 0, 0))
    dst = tmp_path / "out.png"
    imaging.process_file(src, dst, {
        "out_format": "png", "watermark_mode": "date",
        "wm_date_dt": datetime(2025, 1, 13), "wm_date_format_index": 5,
        "wm_color": (255, 255, 255), "wm_font_size_pct": 5, "wm_margin": 20,
        "wm_position": "Bottom-right",
    })
    with Image.open(dst) as out:
        box = out.convert("L").point(lambda v: 255 if v > 8 else 0).getbbox()
    assert box is not None
    left, top, right, bottom = box
    assert right == 1600 - 20 and bottom == 1200 - 20       # exactly the margin
    assert left > 800 and top > 1000                        # nothing drawn elsewhere


def test_preview_matches_final_proportions(tmp_path):
    src = make_photo(tmp_path / "a.jpg", size=(4000, 3000), color=(0, 0, 0))
    cfg = imaging.with_defaults({
        "watermark_mode": "date", "wm_date_dt": datetime(2025, 1, 13),
        "wm_margin": 100, "wm_font_size_pct": 5,
    })
    preview, out_size, _meta = imaging.render_preview(src, cfg, max_side=1000)
    assert out_size == (4000, 3000) and preview.size == (1000, 750)
    box = preview.convert("L").point(lambda v: 255 if v > 8 else 0).getbbox()
    assert box[2] == 1000 - 25 and box[3] == 750 - 25       # 100 px margin at 1/4 scale


def test_preview_never_exceeds_result(tmp_path):
    src = make_photo(tmp_path / "a.jpg")
    cfg = imaging.with_defaults({"resize_mode": "long_side", "resize_long_side": 400})
    preview, out_size, _meta = imaging.render_preview(src, cfg, max_side=1400)
    assert out_size == (400, 300) and preview.size == (400, 300)


def test_dates_are_kept_by_default(tmp_path):
    src = make_photo(tmp_path / "a.jpg")
    old = datetime(2021, 3, 4, 5, 6, 7).timestamp()
    os.utime(src, (old, old))
    dst = tmp_path / "out" / "a.jpg"
    imaging.process_file(src, dst, {"resize_mode": "percent", "resize_percent": 50})
    assert os.stat(dst).st_mtime == pytest.approx(old, abs=1)


def test_dates_are_kept_when_overwriting(tmp_path):
    src = make_photo(tmp_path / "a.jpg")
    old = datetime(2021, 3, 4, 5, 6, 7).timestamp()
    os.utime(src, (old, old))
    imaging.process_file(src, src, {"resize_mode": "percent", "resize_percent": 50})
    assert os.stat(src).st_mtime == pytest.approx(old, abs=1)
    with Image.open(src) as out:
        assert out.size == (800, 600)


def test_dates_can_be_set(tmp_path):
    src = make_photo(tmp_path / "a.jpg")
    when = datetime(2025, 1, 13, 10, 51, 0)
    dst = tmp_path / "out.jpg"
    imaging.process_file(src, dst, {
        "date_mode": "set", "created_dt": when, "modified_dt": when, "write_exif": True,
    })
    assert os.stat(dst).st_mtime == pytest.approx(when.timestamp(), abs=1)
    data = exif_of(dst)
    assert data["Exif"][piexif.ExifIFD.DateTimeOriginal] == b"2025:01:13 10:51:00"
    assert data["0th"][piexif.ImageIFD.Make] == b"TestCam"   # the rest is untouched


def test_transparent_png_to_jpeg_gets_white_background(tmp_path):
    src = tmp_path / "logo.png"
    Image.new("RGBA", (40, 40), (255, 0, 0, 0)).save(src)
    cfg = imaging.with_defaults({"out_format": "jpeg"})
    dst = imaging.output_path(src, tmp_path / "out", cfg)
    assert dst.name == "logo.jpg"
    imaging.process_file(src, dst, cfg)
    with Image.open(dst) as out:
        assert out.mode == "RGB" and out.getpixel((20, 20))[0] > 250 and out.getpixel((20, 20))[1] > 250


def test_fit_within_never_enlarges():
    img = Image.new("RGB", (800, 600))
    assert imaging.fit_within(img, 1200, None).size == (800, 600)
    assert imaging.fit_within(img, 400, None).size == (400, 300)
    assert imaging.fit_within(img, 400, 150).size == (200, 150)
    assert imaging.fit_within(img, None, None) is img


def test_format_date():
    dt = datetime(2025, 1, 13, 10, 51)
    assert imaging.format_date(dt, 5) == "13/JAN/2025"
    assert imaging.format_date(dt, 3) == "2025-01-13"
    assert imaging.format_date(dt, 99) == "2025/01/13"


def test_stamp_can_use_each_photos_own_date(tmp_path):
    src = make_photo(tmp_path / "a.jpg")                     # EXIF says 2024-10-06 10:51
    info = imaging.open_image(src)[1]
    taken = imaging.date_taken(src, info.exif)
    assert taken == datetime(2024, 10, 6, 10, 51, 0)
    fixed = datetime(2025, 1, 13)
    cfg = imaging.with_defaults({"wm_date_dt": fixed})
    assert imaging.stamp_datetime(cfg, taken) == fixed
    assert imaging.stamp_datetime({**cfg, "wm_date_source": "taken"}, taken) == taken
    assert imaging.stamp_datetime({**cfg, "wm_date_source": "file"}, taken) == taken
    chosen = datetime(2023, 5, 6)
    assert imaging.stamp_datetime(
        {**cfg, "wm_date_source": "file", "date_mode": "set", "created_dt": chosen}, taken) == chosen


def test_date_taken_falls_back_to_file_date(tmp_path):
    src = tmp_path / "plain.png"
    Image.new("RGB", (10, 10)).save(src)
    old = datetime(2021, 3, 4, 5, 6, 7)
    os.utime(src, (old.timestamp(), old.timestamp()))
    assert imaging.date_taken(src) == old
