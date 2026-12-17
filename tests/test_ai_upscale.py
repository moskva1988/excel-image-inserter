"""Enlarging with the AI model: on this computer, on a part of the photo or
all of it, and a model fetched only when asked for."""

import hashlib
import time

import numpy as np
import pytest
from PIL import Image
from PyQt5.QtCore import QSettings, Qt
from PyQt5.QtTest import QTest

from app.core import ai_upscale, imaging


@pytest.fixture(autouse=True)
def no_downloaded_models(tmp_path, monkeypatch):
    """Never the person's own folder of models: an empty one."""
    monkeypatch.setenv("IMAGE_MANAGER_MODELS", str(tmp_path / "models"))


def photo(size=(96, 72)):
    """Something with edges and texture."""
    rng = np.random.default_rng(1)
    arr = np.zeros((size[1], size[0], 3), np.uint8)
    arr[:, size[0] // 2:] = (200, 190, 60)
    arr[size[1] // 3: size[1] // 2] = (30, 60, 160)
    arr = np.clip(arr.astype(int) + rng.integers(-20, 20, arr.shape), 0, 255).astype(np.uint8)
    return Image.fromarray(arr, "RGB")


def test_the_small_model_comes_with_the_program():
    assert ai_upscale.available("small")
    path = ai_upscale.model_path("small")
    assert hashlib.sha256(path.read_bytes()).hexdigest() == ai_upscale.MODELS["small"]["sha256"]
    assert not ai_upscale.available("large")                 # that one only when downloaded


def test_the_model_makes_the_photo_four_times_larger_tile_by_tile(monkeypatch):
    monkeypatch.setitem(ai_upscale.MODELS["small"], "tile", 40)       # several tiles on a small photo
    steps = []
    img = photo((96, 72)).convert("RGBA")
    big = ai_upscale.enlarge4(img, "small", on_step=lambda done, total: steps.append((done, total)))
    assert big.size == (384, 288) and big.mode == "RGBA"
    assert steps[-1] == (6, 6)
    whole = ai_upscale.enlarge4(photo((96, 72)), "small")             # tiles leave no seams
    monkeypatch.setitem(ai_upscale.MODELS["small"], "tile", 384)
    one = ai_upscale.enlarge4(photo((96, 72)), "small")
    diff = np.abs(np.asarray(whole, int) - np.asarray(one, int))
    assert diff.mean() < 1.5


def test_the_ai_works_only_on_the_area_given():
    img = photo((120, 90))
    area = (30, 20, 70, 60)
    plain = np.asarray(imaging.upscale(img, 2), int)
    out = np.asarray(imaging.enlarge(img, {"ai_model": "small"}, 2, area=area), int)
    assert out.shape == plain.shape
    m = imaging.AI_FEATHER * 2
    far = [(slice(0, 40 - m), slice(None)), (slice(120 + m, None), slice(None)),
           (slice(None), slice(0, 60 - m)), (slice(None), slice(140 + m, None))]
    for rows, cols in far:
        assert np.array_equal(out[rows, cols], plain[rows, cols])     # the rest as it was enlarged plainly
    assert np.abs(out[40:120, 60:140] - plain[40:120, 60:140]).mean() > 1.0


def test_the_ai_can_redraw_without_enlarging():
    out = imaging.enlarge(photo(), {"ai_model": "small"}, 1)
    assert out.size == (96, 72)


def test_a_missing_model_is_said_so_never_done_plainly_in_its_place():
    with pytest.raises(FileNotFoundError):
        imaging.enlarge(photo(), {"ai_model": "large"}, 2)


def test_the_work_can_be_stopped():
    with pytest.raises(ai_upscale.Cancelled):
        ai_upscale.enlarge4(photo(), "small", cancelled=lambda: True)


def test_a_photo_is_saved_with_the_ai(tmp_path):
    src = tmp_path / "small.jpg"
    photo((160, 120)).save(src, quality=95)
    cfg = {"upscale": 3, "ai_model": "small", "ai_areas": {str(src): (10, 10, 80, 60)}}
    imaging.process_file(str(src), str(tmp_path / "out.jpg"), cfg)
    assert Image.open(tmp_path / "out.jpg").size == (480, 360)
    preview, size, meta = imaging.render_preview(str(src), imaging.with_defaults(cfg), max_side=400, ai=True)
    assert size == (480, 360) and max(preview.size) == 400 and meta["ai"]


# ── Getting the large model ───────────────────────────────────────────────────
def fake_model(tmp_path, monkeypatch, data):
    source = tmp_path / "published.onnx"
    source.write_bytes(data)
    good = b"the very model" * 1000
    monkeypatch.setitem(ai_upscale.MODELS, "large", dict(
        ai_upscale.MODELS["large"], url=source.as_uri(), size=len(good),
        sha256=hashlib.sha256(good).hexdigest()))
    return good


def test_the_large_model_is_downloaded_checked_and_kept(tmp_path, monkeypatch):
    good = fake_model(tmp_path, monkeypatch, b"the very model" * 1000)
    seen = []
    path = ai_upscale.download("large", progress=lambda done, total: seen.append(done))
    assert path.read_bytes() == good and ai_upscale.available("large")
    assert seen[-1] == len(good)
    assert path.parent == ai_upscale.models_dir() and list(path.parent.iterdir()) == [path]


def test_a_wrong_file_is_never_kept(tmp_path, monkeypatch):
    fake_model(tmp_path, monkeypatch, b"something else" * 1000)
    with pytest.raises(ValueError):
        ai_upscale.download("large")
    assert not ai_upscale.available("large") and not list(ai_upscale.models_dir().iterdir())


def test_a_download_can_be_stopped(tmp_path, monkeypatch):
    fake_model(tmp_path, monkeypatch, b"the very model" * 1000)
    with pytest.raises(ai_upscale.Cancelled):
        ai_upscale.download("large", cancelled=lambda: True)
    assert not list(ai_upscale.models_dir().iterdir())


# ── In the Photos tab ─────────────────────────────────────────────────────────
ORG = "ImageManagerTests"


@pytest.fixture
def tab(qt_application, monkeypatch, tmp_path):
    import app.ui.main_window as mw
    monkeypatch.setattr(mw, "SETTINGS_ORG", ORG)          # never the person's own settings
    monkeypatch.delenv("IMAGE_MANAGER_SHOW_OFFER", raising=False)
    QSettings(ORG, ORG).clear()
    src = tmp_path / "small.jpg"
    photo((160, 120)).save(src, quality=95)
    win = mw.MainWindow()
    win.setAttribute(Qt.WA_DontShowOnScreen, True)
    win.resize(1300, 900)
    win.show()
    win.library.add([str(src)])
    photos = win.photos_tab
    photos.grid.select_path(str(src))
    QTest.qWait(300)
    yield photos, str(src)
    win.close()
    QSettings(ORG, ORG).clear()


def wait_for(condition, limit=20.0):
    end = time.time() + limit
    while time.time() < end and not condition():
        QTest.qWait(30)
    assert condition()


def test_the_ai_on_an_area_of_a_photo_in_the_photos_tab(tab):
    photos, src = tab
    assert photos.up_box.isHidden() and photos.build_config()["upscale"] == 1     # closed until chosen
    photos.rb_up_plain.setChecked(True)
    assert photos.up_box.isVisible() and photos.ai_box.isHidden()
    assert (photos.build_config()["upscale"], photos.build_config()["ai_model"]) == (2, None)
    photos.rb_up_ai.setChecked(True)
    photos.combo_ai.setCurrentIndex(0)                                            # small
    assert photos.ai_box.isVisible() and photos.download_row.isHidden()
    assert (photos.build_config()["upscale"], photos.build_config()["ai_model"]) == (2, "small")
    wait_for(lambda: "drawn by the AI" in photos.lbl_preview_info.text())

    photos.btn_ai_area.setChecked(True)
    assert photos._preview_mode() == "original" and not photos.btn_select_area.isChecked()
    photos._on_rect_drawn(20, 20, 90, 70)
    assert photos._ai_areas == {src: (20, 20, 90, 70)} and not photos.btn_ai_area.isChecked()
    assert photos.build_config()["ai_areas"] == {src: (20, 20, 90, 70)}
    assert "70×50" in photos.lbl_ai.text()
    photos._ai_whole_photo()
    assert photos._ai_areas == {} and "whole photo" in photos.lbl_ai.text()
    photos.rb_up_none.setChecked(True)                                            # closed again
    assert photos.up_box.isHidden() and photos.build_config()["ai_model"] is None


def test_the_large_model_is_offered_for_download_and_not_used_before(tab, monkeypatch):
    photos, _src = tab
    warned = []
    monkeypatch.setattr("app.ui.photos_tab.QMessageBox.warning",
                        staticmethod(lambda *a, **k: warned.append(a[2])))
    photos.rb_up_ai.setChecked(True)
    photos.combo_ai.setCurrentIndex(1)                                            # large: not here yet
    assert not photos.download_row.isHidden() and not photos.btn_ai_area.isEnabled()
    assert photos.build_config()["ai_model"] is None
    photos.cb_overwrite.setChecked(True)
    photos._start_processing() if hasattr(photos, "_start_processing") else photos.btn_process.click()
    assert warned and "not downloaded" in warned[0] and photos._worker is None
