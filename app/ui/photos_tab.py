"""Photos tab — the shared photo list, its tools and a live preview.

Everything here works on the files themselves: resize, crop, stamp, dates,
format. The other tabs take the list as this tab leaves it.
"""

from __future__ import annotations

import os
from pathlib import Path

from PyQt5.QtCore import Qt, QThread, QTimer, pyqtSignal
from PyQt5.QtGui import QColor, QPixmap
from PyQt5.QtWidgets import (
    QButtonGroup, QColorDialog, QFileDialog, QGridLayout, QHBoxLayout,
    QMessageBox, QSplitter, QStackedWidget, QVBoxLayout, QWidget,
)

from qfluentwidgets import (
    BodyLabel, CaptionLabel, CheckBox, ComboBox, FluentIcon, InfoBar,
    InfoBarPosition, LineEdit, PrimaryPushButton, ProgressBar, PushButton,
    RadioButton, Slider, SpinBox, StrongBodyLabel, ToggleButton, isDarkTheme,
)

from app.core import ai_upscale, stamp_eraser
from app.core.batch_processor import BatchWorker, EraseCheckWorker, plan_outputs
from app.core.imaging import (
    DATE_FORMATS, FONTS, POSITIONS, final_size, with_defaults,
)
from app.core.models import CROP_PRESETS
from app.core.thumbs import PreviewRenderer
from app.ui.widgets import (
    PreviewView, ThumbGrid, make_card, settings_column, themed_datetime_edit,
    to_py_datetime,
)

AI_CHOICES = [("Real-ESRGAN small (fast, comes with the program)", "small"),
              ("Real-ESRGAN large (best, slow, downloaded once)", "large")]


class ModelDownload(QThread):
    """Fetches an AI model once, off the UI thread (see ai_upscale.download)."""

    progress = pyqtSignal(int, int)     # bytes done, bytes in all
    done = pyqtSignal(str)              # "" when it worked, else what went wrong

    def __init__(self, name: str, parent=None):
        super().__init__(parent)
        self.name = name
        self._cancel = False

    def cancel(self):
        self._cancel = True

    def run(self):
        try:
            ai_upscale.download(self.name, self.progress.emit, lambda: self._cancel)
            self.done.emit("")
        except ai_upscale.Cancelled:
            self.done.emit("cancelled")
        except Exception as e:
            self.done.emit(str(e) or type(e).__name__)


COLOR_PRESETS = {
    "White":      (255, 255, 255),
    "Black":      (0,   0,   0),
    "Orange":     (255, 140, 0),
    "Yellow":     (255, 220, 0),
    "Red":        (220, 30,  30),
    "Cyan":       (0,   200, 220),
    "Lime green": (120, 220, 80),
}
RESIZE_MODES = [
    ("Don't resize", "none"),
    ("By long side (px)", "long_side"),
    ("By percentage", "percent"),
    ("By exact dimensions (W×H)", "exact"),
]
DATE_SOURCES = [
    ("Fixed date", "fixed"),
    ("Date taken (each photo's own)", "taken"),
    ("Same as file dates", "file"),
]
OUT_FORMATS = [("Same as original", "same"), ("JPEG", "jpeg"), ("PNG", "png"), ("WebP", "webp")]
IMAGE_FILTER = "Images (*.jpg *.jpeg *.png *.bmp *.webp *.tif *.tiff);;All Files (*)"


class PhotosTab(QWidget):
    photos_done = pyqtSignal(int)       # so many photos were processed just now

    def __init__(self, library, thumbs, settings, parent=None):
        super().__init__(parent)
        self.library = library
        self.thumbs = thumbs
        self.settings = settings
        self._worker: BatchWorker | None = None
        self._wm_color = COLOR_PRESETS["White"]
        self._preview_token = 0
        self._preview_path: str | None = None
        self._preview_meta: dict = {}
        # what the user changed about the areas to erase (see stamp_eraser.find_and_fill)
        self._erase_excluded: dict[str, list] = {}
        self._erase_rects: dict[str, list] = {}
        self._erase_shared: list = []
        self._check_worker: EraseCheckWorker | None = None
        self._ai_areas: dict[str, tuple] = {}       # photo -> (l, t, r, b): the AI works only there
        self._download: ModelDownload | None = None

        self._renderer = PreviewRenderer(self)
        self._renderer.rendered.connect(self._on_preview_rendered)
        self._renderer.failed.connect(self._on_preview_failed)
        self._renderer.ai_step.connect(self._on_ai_step)
        self._renderer.start()
        self._preview_timer = QTimer(self)
        self._preview_timer.setSingleShot(True)
        self._preview_timer.setInterval(120)
        self._preview_timer.timeout.connect(self._render_preview)

        self._build_ui()
        self.library.changed.connect(self._on_library_changed)
        self._on_library_changed()

    # ── UI ────────────────────────────────────────────────────────────────
    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setSpacing(6)
        root.setContentsMargins(0, 0, 0, 0)

        body = QHBoxLayout()
        body.setSpacing(8)
        left = QSplitter(Qt.Vertical)
        left.setChildrenCollapsible(False)
        left.setHandleWidth(8)
        left.setStyleSheet("QSplitter::handle { background: transparent; }")
        self._build_images_card(left)
        self._build_preview_card(left)
        left.setStretchFactor(0, 2)
        left.setStretchFactor(1, 3)
        left.setSizes([330, 450])
        body.addWidget(left, 1)

        scroll, col = settings_column()
        self._build_resize_card(col)
        self._build_upscale_card(col)
        self._build_erase_card(col)
        self._build_watermark_card(col)
        self._build_metadata_card(col)
        self._build_output_card(col)
        col.addStretch(1)
        body.addWidget(scroll)
        root.addLayout(body, 1)

        self._build_action_row(root)

        self._sync_resize_visibility()
        self._sync_crop_custom_visibility()
        self._sync_watermark_mode_visibility()
        self._sync_date_mode()
        self._sync_wm_date_source()
        self._sync_erase()
        self._on_overwrite_toggled(False)
        self._sync_format()

    def _build_images_card(self, parent):
        card, lay = make_card("Images")

        row = QHBoxLayout()
        self.btn_add = PushButton(FluentIcon.PHOTO, "Add images...")
        self.btn_add.clicked.connect(self._add_images)
        self.btn_add_folder = PushButton(FluentIcon.FOLDER_ADD, "Add folder...")
        self.btn_add_folder.clicked.connect(self._add_folder)
        self.btn_remove = PushButton(FluentIcon.DELETE, "Remove")
        self.btn_remove.clicked.connect(self._remove_selected)
        self.btn_clear = PushButton(FluentIcon.BROOM, "Clear all")
        self.btn_clear.clicked.connect(self._clear)
        for b in (self.btn_add, self.btn_add_folder, self.btn_remove, self.btn_clear):
            row.addWidget(b)
        row.addStretch()
        lay.addLayout(row)

        self.grid = ThumbGrid(self.thumbs)
        self.grid.setMinimumHeight(170)
        self.grid.files_dropped.connect(self._add_paths)
        self.grid.itemSelectionChanged.connect(self._on_selection_changed)
        self.grid.currentItemChanged.connect(lambda *_: self._schedule_preview())
        lay.addWidget(self.grid, 1)

        stats = QHBoxLayout()
        self.lbl_count = BodyLabel("0 images")
        self.lbl_hint = CaptionLabel("Drop photos or folders here")
        stats.addWidget(self.lbl_count)
        stats.addStretch()
        stats.addWidget(self.lbl_hint)
        lay.addLayout(stats)
        parent.addWidget(card)

    def _build_preview_card(self, parent):
        card, lay = make_card()
        head = QHBoxLayout()
        head.addWidget(StrongBodyLabel("Preview"))
        self.lbl_preview_info = CaptionLabel("")
        head.addWidget(self.lbl_preview_info, 1)
        self.btn_loupe = ToggleButton("Zoom to date")
        self.btn_loupe.setToolTip("The erased date up close: before above, after below")
        self.btn_loupe.toggled.connect(self._on_loupe_toggled)
        head.addWidget(self.btn_loupe)
        self.btn_original = ToggleButton("Original")
        self.btn_original.setToolTip("Show the photo before changes")
        self.btn_original.toggled.connect(self._on_original_toggled)
        head.addWidget(self.btn_original)
        lay.addLayout(head)
        self.preview = PreviewView()
        self.preview.area_removed.connect(self._on_area_removed)
        self.preview.rect_drawn.connect(self._on_rect_drawn)
        lay.addWidget(self.preview, 1)
        parent.addWidget(card)

    # ── Resize + crop ─────────────────────────────────────────────────────
    def _build_resize_card(self, parent):
        card, lay = make_card("Resize")

        self.combo_resize = ComboBox()
        for label, key in RESIZE_MODES:
            self.combo_resize.addItem(label, userData=key)
        self.combo_resize.currentIndexChanged.connect(self._sync_resize_visibility)
        lay.addWidget(self.combo_resize)

        self.resize_stack = QStackedWidget()
        self.resize_stack.addWidget(QWidget())                      # none

        page = QWidget(); row = QHBoxLayout(page); row.setContentsMargins(0, 0, 0, 0)
        self.spin_long_side = SpinBox()
        self.spin_long_side.setRange(100, 10000)
        self.spin_long_side.setValue(1920)
        row.addWidget(BodyLabel("Long side:")); row.addWidget(self.spin_long_side)
        row.addWidget(BodyLabel("px")); row.addStretch()
        self.resize_stack.addWidget(page)

        page = QWidget(); row = QHBoxLayout(page); row.setContentsMargins(0, 0, 0, 0)
        self.spin_resize_pct = SpinBox()
        self.spin_resize_pct.setRange(1, 500)
        self.spin_resize_pct.setValue(50)
        row.addWidget(BodyLabel("Scale:")); row.addWidget(self.spin_resize_pct)
        row.addWidget(BodyLabel("%")); row.addStretch()
        self.resize_stack.addWidget(page)

        page = QWidget(); grid = QGridLayout(page); grid.setContentsMargins(0, 0, 0, 0)
        self.spin_resize_w = SpinBox()
        self.spin_resize_w.setRange(1, 20000)
        self.spin_resize_w.setValue(1920)
        self.spin_resize_h = SpinBox()
        self.spin_resize_h.setRange(1, 20000)
        self.spin_resize_h.setValue(1080)
        self.cb_keep_aspect = CheckBox("Keep aspect ratio")
        self.cb_keep_aspect.setChecked(True)
        grid.addWidget(BodyLabel("W:"), 0, 0); grid.addWidget(self.spin_resize_w, 0, 1)
        grid.addWidget(BodyLabel("H:"), 0, 2); grid.addWidget(self.spin_resize_h, 0, 3)
        grid.addWidget(self.cb_keep_aspect, 1, 0, 1, 4)
        grid.setColumnStretch(4, 1)
        self.resize_stack.addWidget(page)
        lay.addWidget(self.resize_stack)


        crop_row = QHBoxLayout()
        crop_row.addWidget(BodyLabel("Crop:"))
        self.combo_crop = ComboBox()
        self.combo_crop.addItems(list(CROP_PRESETS.keys()) + ["Custom W:H"])
        self.combo_crop.currentTextChanged.connect(self._sync_crop_custom_visibility)
        crop_row.addWidget(self.combo_crop)
        self.crop_custom_row = QWidget()
        cc = QHBoxLayout(self.crop_custom_row)
        cc.setContentsMargins(0, 0, 0, 0)
        self.spin_crop_w = SpinBox(); self.spin_crop_w.setRange(1, 100); self.spin_crop_w.setValue(5)
        self.spin_crop_h = SpinBox(); self.spin_crop_h.setRange(1, 100); self.spin_crop_h.setValue(7)
        cc.addWidget(self.spin_crop_w); cc.addWidget(BodyLabel(":")); cc.addWidget(self.spin_crop_h)
        crop_row.addWidget(self.crop_custom_row)
        crop_row.addStretch()
        lay.addLayout(crop_row)

        for w in (self.spin_long_side, self.spin_resize_pct, self.spin_resize_w,
                  self.spin_resize_h, self.spin_crop_w, self.spin_crop_h):
            w.valueChanged.connect(self._schedule_preview)
        self.cb_keep_aspect.toggled.connect(self._schedule_preview)
        parent.addWidget(card)

    def _build_upscale_card(self, parent):
        """Making photos larger: not at all, plainly, or with an AI model. Closed until chosen."""
        card, lay = make_card("Upscale")
        group = QButtonGroup(self)
        self.rb_up_none, self.rb_up_plain, self.rb_up_ai = RadioButton("None"), RadioButton("Plain"), RadioButton("AI")
        self.rb_up_none.setChecked(True)
        self.rb_up_plain.setToolTip("Smooth enlargement with mild sharpening: instant, adds no detail")
        self.rb_up_ai.setToolTip("Real-ESRGAN draws in detail while enlarging: sharp edges, clean texture.\n"
                                 "Everything runs on this computer.")
        row = QHBoxLayout()
        for rb in (self.rb_up_none, self.rb_up_plain, self.rb_up_ai):
            group.addButton(rb)
            rb.toggled.connect(self._sync_ai)
            row.addWidget(rb)
        row.addStretch()
        lay.addLayout(row)

        self.up_box = QWidget()
        up = QVBoxLayout(self.up_box)
        up.setContentsMargins(0, 0, 0, 0)
        up.setSpacing(6)
        times = QHBoxLayout()
        times.addWidget(BodyLabel("Times:"))
        self.combo_upscale = ComboBox()
        for label, k in (("2×", 2), ("3×", 3), ("4×", 4)):
            self.combo_upscale.addItem(label, userData=k)
        self.combo_upscale.setToolTip("How many times larger the photo becomes, before crop, resize and stamp")
        self.combo_upscale.currentIndexChanged.connect(self._schedule_preview)
        times.addWidget(self.combo_upscale)
        times.addStretch()
        up.addLayout(times)
        lay.addWidget(self.up_box)
        self._build_ai_rows(up)
        self.up_box.hide()
        parent.addWidget(card)

    def _upscale_times(self) -> int:
        if not hasattr(self, "rb_up_none") or self.rb_up_none.isChecked():
            return 1
        return int(self.combo_upscale.currentData() or 2)

    def _build_ai_rows(self, lay):
        """Enlarging with an AI model: which one, getting the large one, and where it works."""
        self.ai_box = QWidget()
        box = QVBoxLayout(self.ai_box)
        box.setContentsMargins(0, 0, 0, 0)
        box.setSpacing(6)
        row = QHBoxLayout()
        row.addWidget(BodyLabel("Model:"))
        self.combo_ai = ComboBox()
        for label, name in AI_CHOICES:
            self.combo_ai.addItem(label, userData=name)
        self.combo_ai.setToolTip(
            "Real-ESRGAN draws in detail while enlarging: sharp edges, clean texture.\n"
            "Small comes with the program; large is better and slower, and is downloaded once.\n"
            "Everything runs on this computer.")
        self.combo_ai.currentIndexChanged.connect(self._sync_ai)
        row.addWidget(self.combo_ai, 1)
        box.addLayout(row)
        self.download_row = QWidget()
        down = QHBoxLayout(self.download_row)
        down.setContentsMargins(0, 0, 0, 0)
        size_mb = round(ai_upscale.MODELS["large"]["size"] / 1024 / 1024)
        self.btn_ai_download = PushButton(FluentIcon.DOWNLOAD, f"Download the large model ({size_mb} MB)")
        self.btn_ai_download.setToolTip("Downloaded once from Hugging Face and checked; after that it works "
                                        "without the internet. Nothing else is sent or fetched.")
        self.btn_ai_download.clicked.connect(self._download_model)
        self.bar_ai_download = ProgressBar()
        self.bar_ai_download.hide()
        down.addWidget(self.btn_ai_download)
        down.addWidget(self.bar_ai_download, 1)
        box.addWidget(self.download_row)

        area = QHBoxLayout()
        self.btn_ai_area = ToggleButton(FluentIcon.EDIT, "AI area")
        self.btn_ai_area.setToolTip("Drag a rectangle on this photo: only there the AI draws, the rest is "
                                    "enlarged plainly. Faster, and the rest stays as it was.")
        self.btn_ai_area.toggled.connect(self._on_ai_area_toggled)
        self.btn_ai_whole = PushButton(FluentIcon.FIT_PAGE if hasattr(FluentIcon, "FIT_PAGE") else FluentIcon.ZOOM,
                                       "Whole photo")
        self.btn_ai_whole.setToolTip("Let the AI work on all of this photo again")
        self.btn_ai_whole.clicked.connect(self._ai_whole_photo)
        area.addWidget(self.btn_ai_area)
        area.addWidget(self.btn_ai_whole)
        area.addStretch()
        box.addLayout(area)
        self.lbl_ai = CaptionLabel("")
        self.lbl_ai.setWordWrap(True)
        box.addWidget(self.lbl_ai)
        warn = CaptionLabel("The AI invents detail that was not in the photo, and may smooth real detail "
                            "away. Check the result before using it as evidence.")
        warn.setWordWrap(True)
        box.addWidget(warn)
        lay.addWidget(self.ai_box)
        self.ai_box.hide()

    def _ai_choice(self):
        if not hasattr(self, "rb_up_ai") or not self.rb_up_ai.isChecked():
            return None
        return self.combo_ai.currentData()

    def _sync_ai(self, *_):
        name = self._ai_choice()
        self.up_box.setVisible(not self.rb_up_none.isChecked())
        self.ai_box.setVisible(name is not None)
        missing = name is not None and not ai_upscale.available(name)
        self.download_row.setVisible(missing or (self._download is not None))
        self.btn_ai_area.setEnabled(not missing)
        self.btn_ai_whole.setEnabled(not missing)
        if not name and self.btn_ai_area.isChecked():
            self.btn_ai_area.setChecked(False)
        self._show_ai_area()
        self._schedule_preview()

    def _show_ai_area(self):
        path = self._preview_path
        if not hasattr(self, "lbl_ai"):
            return
        if self._ai_choice() and not ai_upscale.available(self._ai_choice()):
            self.lbl_ai.setText("The large model is not on this computer yet: download it first.")
        elif path in self._ai_areas:
            l, t, r, b = self._ai_areas[path]
            self.lbl_ai.setText(f"On this photo the AI works on an area of {r - l}×{b - t} px.")
        else:
            self.lbl_ai.setText("On this photo the AI works on the whole photo.")

    def _download_model(self):
        if self._download is not None:
            self._download.cancel()
            return
        self._download = ModelDownload("large", self)
        self._download.progress.connect(self._on_download_progress)
        self._download.done.connect(self._on_download_done)
        self.btn_ai_download.setText("Cancel download")
        self.bar_ai_download.setValue(0)
        self.bar_ai_download.show()
        self._download.start()

    def _on_download_progress(self, done, total):
        self.bar_ai_download.setValue(int(done / max(1, total) * 100))

    def _on_download_done(self, error):
        self._download = None
        self.bar_ai_download.hide()
        size_mb = round(ai_upscale.MODELS["large"]["size"] / 1024 / 1024)
        self.btn_ai_download.setText(f"Download the large model ({size_mb} MB)")
        if error and error != "cancelled":
            QMessageBox.warning(self, "Not downloaded", f"The model could not be downloaded: {error}")
        elif not error:
            InfoBar.success("Downloaded", "The large AI model is ready; it works without the internet now.",
                            duration=4000, position=InfoBarPosition.BOTTOM, parent=self.window())
        self._sync_ai()

    def _on_ai_area_toggled(self, on):
        if on:
            for other in (self.btn_select_area, self.btn_loupe, self.btn_original):
                if other.isChecked():
                    other.blockSignals(True)
                    other.setChecked(False)
                    other.blockSignals(False)
        self.preview.set_select_mode(on or self.btn_select_area.isChecked())
        self._schedule_preview()

    def _ai_whole_photo(self):
        if self._preview_path is not None and self._ai_areas.pop(self._preview_path, None) is not None:
            self._show_ai_area()
            self._schedule_preview()

    def _on_ai_step(self, token, done, total):
        if token == self._preview_token and self._preview_path is not None:
            self.lbl_preview_info.setText(f"{Path(self._preview_path).name} · AI is drawing... {done}/{total}")

    def _resize_mode(self) -> str:
        return self.combo_resize.currentData() or "none"

    def _sync_resize_visibility(self, *_):
        index = max(0, self.combo_resize.currentIndex())
        self.resize_stack.setCurrentIndex(index)
        # a hidden page must not keep the card tall
        self.resize_stack.setFixedHeight(self.resize_stack.currentWidget().sizeHint().height()
                                         if index else 0)
        self._schedule_preview()

    def _sync_crop_custom_visibility(self, *_):
        self.crop_custom_row.setVisible(self.combo_crop.currentText() == "Custom W:H")
        self._schedule_preview()

    def _crop_ratio(self):
        text = self.combo_crop.currentText()
        if text == "Custom W:H":
            return (self.spin_crop_w.value(), self.spin_crop_h.value())
        return CROP_PRESETS.get(text)

    # ── Erase date ────────────────────────────────────────────────────────
    def _build_erase_card(self, parent):
        card, lay = make_card("Erase date")
        self.cb_erase = CheckBox("Find and erase dates printed on the photos")
        self.cb_erase.toggled.connect(self._sync_erase)
        lay.addWidget(self.cb_erase)

        self.erase_box = QWidget()
        box = QVBoxLayout(self.erase_box)
        box.setContentsMargins(0, 0, 0, 0)
        box.setSpacing(6)

        self.lbl_erase_status = CaptionLabel("")
        self.lbl_erase_status.setWordWrap(True)
        box.addWidget(self.lbl_erase_status)

        row = QHBoxLayout()
        self.btn_select_area = ToggleButton(FluentIcon.EDIT, "Select area")
        self.btn_select_area.setToolTip("Drag a rectangle on the photo around what to erase")
        self.btn_select_area.toggled.connect(self._on_select_toggled)
        self.btn_reset_areas = PushButton(FluentIcon.SYNC, "Reset")
        self.btn_reset_areas.setToolTip("Bring back the areas found on this photo and drop the ones you marked on it")
        self.btn_reset_areas.clicked.connect(self._reset_areas)
        row.addWidget(self.btn_select_area)
        row.addWidget(self.btn_reset_areas)
        row.addStretch()
        box.addLayout(row)

        self.cb_erase_shared = CheckBox("Use the areas I select on every photo")
        self.cb_erase_shared.setToolTip(
            "A selected area is tied to its corner of the photo and erased on all of them")
        box.addWidget(self.cb_erase_shared)

        sens = QHBoxLayout()
        sens.addWidget(BodyLabel("Sensitivity:"))
        self.slider_erase_tol = Slider(Qt.Horizontal)
        self.slider_erase_tol.setRange(15, 80)
        self.slider_erase_tol.setValue(stamp_eraser.DEFAULT_TOLERANCE)
        self.slider_erase_tol.setToolTip("Higher erases more around the digits; lower leaves more of the photo")
        self.slider_erase_tol.valueChanged.connect(self._schedule_preview)
        sens.addWidget(self.slider_erase_tol, 1)
        box.addLayout(sens)

        check = QHBoxLayout()
        self.btn_check_all = PushButton(FluentIcon.SEARCH, "Check all photos")
        self.btn_check_all.setToolTip("Look for dates on every photo and mark the ones where none is found")
        self.btn_check_all.clicked.connect(self._check_all)
        self.lbl_check = CaptionLabel("")
        self.lbl_check.setWordWrap(True)
        check.addWidget(self.btn_check_all)
        check.addWidget(self.lbl_check, 1)
        box.addLayout(check)

        lay.addWidget(self.erase_box)
        parent.addWidget(card)

    def _erase_settings(self) -> dict | None:
        if not self.cb_erase.isChecked():
            return None
        return {
            "auto": True,
            "tolerance": self.slider_erase_tol.value(),
            "excluded": {k: list(v) for k, v in self._erase_excluded.items() if v},
            "rects": {k: list(v) for k, v in self._erase_rects.items() if v},
            "shared_rects": list(self._erase_shared),
        }

    def _sync_erase(self, *_):
        on = self.cb_erase.isChecked()
        self.erase_box.setVisible(on)
        self.btn_loupe.setVisible(on)
        if hasattr(self, "cb_wm_match"):
            self.cb_wm_match.setVisible(on)
        if not on:
            if self.btn_select_area.isChecked():
                self.btn_select_area.setChecked(False)
            if self.btn_loupe.isChecked():
                self.btn_loupe.setChecked(False)
            self.grid.set_flagged(())
            self.lbl_check.setText("")
        if self.rb_wm_date.isChecked():
            self._sync_watermark_mode_visibility()
        self._schedule_preview()

    def _on_select_toggled(self, on):
        if on:
            for other in (self.btn_loupe, self.btn_original, self.btn_ai_area):
                if other.isChecked():
                    other.blockSignals(True)
                    other.setChecked(False)
                    other.blockSignals(False)
        self.preview.set_select_mode(on)
        self._schedule_preview()

    def _on_loupe_toggled(self, on):
        if on:
            for other in (self.btn_select_area, self.btn_original, self.btn_ai_area):
                if other.isChecked():
                    other.blockSignals(True)
                    other.setChecked(False)
                    other.blockSignals(False)
            self.preview.set_select_mode(False)
        self._schedule_preview()

    def _on_original_toggled(self, on):
        if on and self.btn_loupe.isChecked():
            self.btn_loupe.blockSignals(True)
            self.btn_loupe.setChecked(False)
            self.btn_loupe.blockSignals(False)
        self._schedule_preview()

    def _on_area_removed(self, area: dict):
        path = self._preview_path
        if path is None:
            return
        if area["kind"] == "auto":      # remember a point inside it: found again, dropped again
            l, t, r, b = area["box"]
            self._erase_excluded.setdefault(path, []).append(((l + r) // 2, (t + b) // 2))
        elif area["kind"] == "manual":
            rects = self._erase_rects.get(path, [])
            if 0 <= area["index"] < len(rects):
                rects.pop(area["index"])
        elif area["kind"] == "shared":
            if 0 <= area["index"] < len(self._erase_shared):
                self._erase_shared.pop(area["index"])
        elif area["kind"] == "ai":
            self._ai_areas.pop(path, None)
            self._show_ai_area()
        self._schedule_preview()

    def _on_rect_drawn(self, l, t, r, b):
        path = self._preview_path
        size = self._preview_meta.get("src_size")
        if path is None or not size:
            return
        if self.btn_ai_area.isChecked():
            self._ai_areas[path] = (l, t, r, b)
            self._show_ai_area()
            self.btn_ai_area.setChecked(False)      # one area per press; also refreshes
            return
        ref = stamp_eraser.rect_ref((l, t, r, b), *size)
        if self.cb_erase_shared.isChecked():
            self._erase_shared.append(ref)
        else:
            self._erase_rects.setdefault(path, []).append(ref)
        self.btn_select_area.setChecked(False)      # one area per press; also refreshes

    def _reset_areas(self):
        path = self._preview_path
        if path is not None:
            self._erase_excluded.pop(path, None)
            self._erase_rects.pop(path, None)
            self._schedule_preview()

    def _check_all(self):
        if self._check_worker is not None or not self.library.count():
            return
        self.btn_check_all.setEnabled(False)
        self.lbl_check.setText("Checking...")
        self._check_worker = EraseCheckWorker(self.library.paths(), self.build_config())
        self._check_worker.progress.connect(
            lambda i, n: self.lbl_check.setText(f"Checking {i}/{n}..."))
        self._check_worker.done.connect(self._on_check_done)
        self._check_worker.start()

    def _on_check_done(self, found: dict):
        self._check_worker = None
        self.btn_check_all.setEnabled(True)
        missing = [p for p, n in found.items() if n == 0]
        self.grid.set_flagged(missing)
        total = len(found)
        if not missing:
            self.lbl_check.setText(f"A date is found on all {total} photos.")
        else:
            self.lbl_check.setText(
                f"Found on {total - len(missing)} of {total}. The other {len(missing)} "
                "are marked ⚠ and selected: open each and select the area, if it has a date.")
            self.grid.select_paths(missing)

    # ── Watermark ─────────────────────────────────────────────────────────
    def _build_watermark_card(self, parent):
        card, lay = make_card("Watermark")
        group = QButtonGroup(self)
        self.rb_wm_none = RadioButton("None")
        self.rb_wm_date = RadioButton("Date")
        self.rb_wm_image = RadioButton("Image")
        self.rb_wm_none.setChecked(True)
        row = QHBoxLayout()
        for rb in (self.rb_wm_none, self.rb_wm_date, self.rb_wm_image):
            group.addButton(rb)
            rb.toggled.connect(self._sync_watermark_mode_visibility)
            row.addWidget(rb)
        row.addStretch()
        lay.addLayout(row)

        self.wm_stack = QStackedWidget()
        self.wm_stack.addWidget(QWidget())
        self.wm_stack.addWidget(self._build_date_wm_page())
        self.wm_stack.addWidget(self._build_image_wm_page())
        lay.addWidget(self.wm_stack)
        parent.addWidget(card)

    def _sync_watermark_mode_visibility(self, *_):
        index = 1 if self.rb_wm_date.isChecked() else 2 if self.rb_wm_image.isChecked() else 0
        self.wm_stack.setCurrentIndex(index)
        self.wm_stack.setFixedHeight(self.wm_stack.currentWidget().sizeHint().height()
                                     if index else 0)
        self._schedule_preview()

    def _slider_cell(self, lo, hi, value):
        cell = QWidget()
        row = QHBoxLayout(cell)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(6)
        slider = Slider(Qt.Horizontal)
        slider.setRange(lo, hi)
        slider.setValue(value)
        slider.setMinimumWidth(90)
        label = CaptionLabel(f"{value}%")
        label.setMinimumWidth(34)
        slider.valueChanged.connect(lambda v: label.setText(f"{v}%"))
        slider.valueChanged.connect(self._schedule_preview)
        row.addWidget(slider, 1)
        row.addWidget(label)
        return cell, slider

    def _build_date_wm_page(self) -> QWidget:
        page = QWidget()
        grid = QGridLayout(page)
        grid.setContentsMargins(0, 6, 0, 0)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(6)

        grid.addWidget(BodyLabel("Format:"), 0, 0)
        self.combo_date_format = ComboBox()
        self.combo_date_format.addItems([f[0] for f in DATE_FORMATS])
        self.combo_date_format.currentIndexChanged.connect(self._schedule_preview)
        grid.addWidget(self.combo_date_format, 0, 1, 1, 3)

        grid.addWidget(BodyLabel("Date:"), 1, 0)
        self.combo_date_source = ComboBox()
        for label, key in DATE_SOURCES:
            self.combo_date_source.addItem(label, userData=key)
        self.combo_date_source.currentIndexChanged.connect(self._sync_wm_date_source)
        grid.addWidget(self.combo_date_source, 1, 1, 1, 3)

        self.dt_watermark = themed_datetime_edit()
        self.dt_watermark.dateTimeChanged.connect(self._schedule_preview)
        grid.addWidget(self.dt_watermark, 2, 1, 1, 3)

        grid.addWidget(BodyLabel("Color:"), 3, 0)
        color_cell = QWidget()
        cl = QHBoxLayout(color_cell)
        cl.setContentsMargins(0, 0, 0, 0)
        cl.setSpacing(6)
        self.combo_color = ComboBox()
        self.combo_color.addItems(list(COLOR_PRESETS.keys()) + ["Custom..."])
        self.combo_color.currentTextChanged.connect(self._on_color_changed)
        self.lbl_color_swatch = BodyLabel("")
        self.lbl_color_swatch.setFixedSize(24, 18)
        cl.addWidget(self.combo_color, 1)
        cl.addWidget(self.lbl_color_swatch)
        grid.addWidget(color_cell, 3, 1)
        grid.addWidget(BodyLabel("Font:"), 3, 2)
        self.combo_font = ComboBox()
        self.combo_font.addItems(list(FONTS.keys()))
        self.combo_font.currentIndexChanged.connect(self._schedule_preview)
        grid.addWidget(self.combo_font, 3, 3)

        grid.addWidget(BodyLabel("Position:"), 4, 0)
        self.combo_position = ComboBox()
        self.combo_position.addItems(POSITIONS)
        self.combo_position.currentIndexChanged.connect(self._schedule_preview)
        grid.addWidget(self.combo_position, 4, 1)
        grid.addWidget(BodyLabel("Margin:"), 4, 2)
        self.spin_margin = SpinBox()
        self.spin_margin.setRange(0, 500)
        self.spin_margin.setValue(20)
        self.spin_margin.setSuffix(" px")
        self.spin_margin.valueChanged.connect(self._schedule_preview)
        grid.addWidget(self.spin_margin, 4, 3)

        grid.addWidget(BodyLabel("Size:"), 5, 0)
        cell, self.slider_font_size = self._slider_cell(1, 20, 5)
        grid.addWidget(cell, 5, 1)
        grid.addWidget(BodyLabel("Opacity:"), 5, 2)
        cell, self.slider_opacity = self._slider_cell(0, 100, 100)
        grid.addWidget(cell, 5, 3)

        self.cb_shadow = CheckBox("Add shadow/outline")
        self.cb_shadow.toggled.connect(self._schedule_preview)
        grid.addWidget(self.cb_shadow, 6, 0, 1, 4)

        self.cb_wm_match = CheckBox("Put it where the erased date was (same size and colour)")
        self.cb_wm_match.setToolTip(
            "Position, size and colour then come from the erased date; "
            "photos where no date was erased use the settings above")
        self.cb_wm_match.toggled.connect(self._schedule_preview)
        grid.addWidget(self.cb_wm_match, 7, 0, 1, 4)

        grid.setColumnStretch(1, 1)
        grid.setColumnStretch(3, 1)
        self._update_color_swatch()
        return page

    def _build_image_wm_page(self) -> QWidget:
        page = QWidget()
        grid = QGridLayout(page)
        grid.setContentsMargins(0, 6, 0, 0)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(6)

        grid.addWidget(BodyLabel("File:"), 0, 0)
        path_cell = QWidget()
        pl = QHBoxLayout(path_cell)
        pl.setContentsMargins(0, 0, 0, 0)
        self.le_wm_image = LineEdit()
        self.le_wm_image.setPlaceholderText("PNG with transparency works best")
        self.le_wm_image.textChanged.connect(self._schedule_preview)
        btn = PushButton(FluentIcon.PHOTO, "Browse...")
        btn.clicked.connect(self._browse_wm_image)
        pl.addWidget(self.le_wm_image, 1)
        pl.addWidget(btn)
        grid.addWidget(path_cell, 0, 1, 1, 3)

        grid.addWidget(BodyLabel("Position:"), 1, 0)
        self.combo_wm_image_position = ComboBox()
        self.combo_wm_image_position.addItems(POSITIONS)
        self.combo_wm_image_position.currentIndexChanged.connect(self._schedule_preview)
        grid.addWidget(self.combo_wm_image_position, 1, 1)
        grid.addWidget(BodyLabel("Margin:"), 1, 2)
        self.spin_wm_image_margin = SpinBox()
        self.spin_wm_image_margin.setRange(0, 500)
        self.spin_wm_image_margin.setValue(20)
        self.spin_wm_image_margin.setSuffix(" px")
        self.spin_wm_image_margin.valueChanged.connect(self._schedule_preview)
        grid.addWidget(self.spin_wm_image_margin, 1, 3)

        grid.addWidget(BodyLabel("Size:"), 2, 0)
        cell, self.slider_wm_image_size = self._slider_cell(1, 50, 15)
        grid.addWidget(cell, 2, 1)
        grid.addWidget(BodyLabel("Opacity:"), 2, 2)
        cell, self.slider_wm_image_opacity = self._slider_cell(0, 100, 100)
        grid.addWidget(cell, 2, 3)

        grid.setColumnStretch(1, 1)
        grid.setColumnStretch(3, 1)
        return page

    def _browse_wm_image(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Select watermark image", "",
            "PNG / images (*.png *.jpg *.jpeg *.bmp *.webp)")
        if path:
            self.le_wm_image.setText(path)

    def _sync_wm_date_source(self, *_):
        self.dt_watermark.setVisible(self.combo_date_source.currentData() == "fixed")
        if self.rb_wm_date.isChecked():
            self._sync_watermark_mode_visibility()
        self._schedule_preview()

    def _on_color_changed(self, text):
        if text == "Custom...":
            picked = QColorDialog.getColor(QColor(*self._wm_color), self, "Pick watermark color")
            if picked.isValid():
                self._wm_color = (picked.red(), picked.green(), picked.blue())
        elif text in COLOR_PRESETS:
            self._wm_color = COLOR_PRESETS[text]
        self._update_color_swatch()
        self._schedule_preview()

    def _update_color_swatch(self):
        r, g, b = self._wm_color
        self.lbl_color_swatch.setStyleSheet(
            f"background-color: rgb({r},{g},{b}); border: 1px solid #888; border-radius: 3px;")

    # ── File dates ────────────────────────────────────────────────────────
    def _build_metadata_card(self, parent):
        card, lay = make_card("Metadata")
        group = QButtonGroup(self)
        self.rb_dates_keep = RadioButton("Keep the original file dates")
        self.rb_dates_set = RadioButton("Set dates")
        self.rb_dates_keep.setChecked(True)
        row = QHBoxLayout()
        for rb in (self.rb_dates_keep, self.rb_dates_set):
            group.addButton(rb)
            rb.toggled.connect(self._sync_date_mode)
            row.addWidget(rb)
        row.addStretch()
        lay.addLayout(row)

        self.dates_box = QWidget()
        grid = QGridLayout(self.dates_box)
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(6)
        grid.addWidget(BodyLabel("Created date:"), 0, 0)
        self.dt_created = themed_datetime_edit()
        grid.addWidget(self.dt_created, 0, 1)
        grid.addWidget(BodyLabel("Modified date:"), 1, 0)
        self.dt_modified = themed_datetime_edit()
        grid.addWidget(self.dt_modified, 1, 1)
        self.cb_same_date = CheckBox("Same date for both")
        self.cb_same_date.toggled.connect(self._on_same_date_toggled)
        grid.addWidget(self.cb_same_date, 2, 0, 1, 2)
        self.cb_write_exif = CheckBox("Also write to EXIF DateTimeOriginal (for photos)")
        grid.addWidget(self.cb_write_exif, 3, 0, 1, 2)
        note = CaptionLabel("Note: Created date can only be modified on Windows. "
                            "On macOS, only Modified date is changed.")
        font = note.font()          # italic via the font keeps the theme's text color
        font.setItalic(True)
        note.setFont(font)
        note.setWordWrap(True)
        grid.addWidget(note, 4, 0, 1, 2)
        grid.setColumnStretch(1, 1)
        lay.addWidget(self.dates_box)

        self.dt_created.dateTimeChanged.connect(self._on_created_changed)
        parent.addWidget(card)

    def _sync_date_mode(self, *_):
        self.dates_box.setVisible(self.rb_dates_set.isChecked())
        self._schedule_preview()

    def _on_same_date_toggled(self, checked):
        self.dt_modified.setEnabled(not checked)
        if checked:
            self.dt_modified.setDateTime(self.dt_created.dateTime())

    def _on_created_changed(self, qdt):
        if self.cb_same_date.isChecked():
            self.dt_modified.setDateTime(qdt)
        self._schedule_preview()

    # ── Output ────────────────────────────────────────────────────────────
    def _build_output_card(self, parent):
        card, lay = make_card("Output")

        row = QHBoxLayout()
        row.addWidget(BodyLabel("Folder:"))
        self.le_output = LineEdit()
        self.le_output.setReadOnly(True)
        self.le_output.setPlaceholderText("Where processed images are written")
        self.le_output.setText(self.settings.value("photos/output_dir", "") or "")
        self.btn_browse_output = PushButton(FluentIcon.FOLDER, "Browse...")
        self.btn_browse_output.clicked.connect(self._browse_output)
        row.addWidget(self.le_output, 1)
        row.addWidget(self.btn_browse_output)
        lay.addLayout(row)

        self.cb_overwrite = CheckBox("Overwrite originals (in-place)")
        self.cb_overwrite.toggled.connect(self._on_overwrite_toggled)
        lay.addWidget(self.cb_overwrite)
        self.lbl_overwrite_warn = CaptionLabel(
            "⚠ This permanently modifies the source files. There is no undo.")
        lay.addWidget(self.lbl_overwrite_warn)

        fmt_row = QHBoxLayout()
        fmt_row.addWidget(BodyLabel("Format:"))
        self.combo_format = ComboBox()
        for label, key in OUT_FORMATS:
            self.combo_format.addItem(label, userData=key)
        self.combo_format.currentIndexChanged.connect(self._sync_format)
        fmt_row.addWidget(self.combo_format, 1)
        self.lbl_quality = BodyLabel("Quality:")
        self.spin_quality = SpinBox()
        self.spin_quality.setRange(30, 100)
        self.spin_quality.setValue(92)
        fmt_row.addWidget(self.lbl_quality)
        fmt_row.addWidget(self.spin_quality)
        lay.addLayout(fmt_row)

        self.cb_use_results = CheckBox("Continue with the processed photos (Excel uses them)")
        self.cb_use_results.setChecked(True)
        lay.addWidget(self.cb_use_results)
        parent.addWidget(card)
        self.refresh_theme()

    def _browse_output(self):
        path = QFileDialog.getExistingDirectory(self, "Select output folder", self.le_output.text())
        if path:
            self.le_output.setText(path)
            self.settings.setValue("photos/output_dir", path)

    def _on_overwrite_toggled(self, checked):
        self.le_output.setEnabled(not checked)
        self.btn_browse_output.setEnabled(not checked)
        self.lbl_overwrite_warn.setVisible(checked)

    def _sync_format(self, *_):
        lossy = self.combo_format.currentData() in ("same", "jpeg", "webp")
        self.lbl_quality.setVisible(lossy)
        self.spin_quality.setVisible(lossy)

    # ── Action row ────────────────────────────────────────────────────────
    def _build_action_row(self, root):
        self.progress = ProgressBar()
        self.progress.setValue(0)
        self.progress.setMaximumHeight(8)
        root.addWidget(self.progress)

        row = QHBoxLayout()
        self.lbl_status = BodyLabel("Ready")
        row.addWidget(self.lbl_status, 1)
        row.addWidget(BodyLabel("Apply to:"))
        self.combo_scope = ComboBox()
        self.combo_scope.addItems(["All images", "Selected images"])
        self.combo_scope.setMinimumWidth(170)
        self.combo_scope.currentIndexChanged.connect(self._update_counts)
        row.addWidget(self.combo_scope)
        self.btn_cancel = PushButton("Cancel")
        self.btn_cancel.hide()
        self.btn_cancel.clicked.connect(self._cancel_processing)
        row.addWidget(self.btn_cancel)
        self.btn_process = PrimaryPushButton(FluentIcon.ACCEPT, "Process Images")
        self.btn_process.setMinimumHeight(36)
        self.btn_process.clicked.connect(self._start_processing)
        row.addWidget(self.btn_process)
        root.addLayout(row)

    # ── The list ──────────────────────────────────────────────────────────
    def _start_dir(self) -> str:
        return self.settings.value("photos/last_dir", "") or ""

    def _add_images(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "Select Images", self._start_dir(), IMAGE_FILTER)
        if paths:
            self.settings.setValue("photos/last_dir", str(Path(paths[0]).parent))
            self._add_paths(paths)

    def _add_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "Select folder with images", self._start_dir())
        if folder:
            self.settings.setValue("photos/last_dir", folder)
            if self.library.add_folder(folder) == 0:
                self.lbl_status.setText("No new images found in that folder.")

    def _add_paths(self, paths):
        added = self.library.add(paths)
        self.lbl_status.setText(f"Added {added} image{'s' if added != 1 else ''}."
                                if added else "Nothing new to add.")

    def _remove_selected(self):
        selected = self.grid.selected_paths()
        if selected:
            self.library.remove(selected)

    def _clear(self):
        total = self.library.count()
        if total and QMessageBox.question(
                self, "Clear", f"Remove all {total} images from the list?\n"
                "The files themselves are not deleted.",
                QMessageBox.Yes | QMessageBox.No) == QMessageBox.Yes:
            self.library.clear()

    def _on_library_changed(self):
        paths = self.library.paths()
        self.grid.set_paths(paths)
        if paths and self.grid.current_path() is None:
            self.grid.select_path(paths[0])
        self._update_counts()
        self._schedule_preview()

    def _on_selection_changed(self):
        self._update_counts()

    def _target_paths(self) -> list[str]:
        if self.combo_scope.currentIndex() == 1:
            return self.grid.selected_paths()
        return self.library.paths()

    def _update_counts(self, *_):
        total = self.library.count()
        selected = len(self.grid.selected_paths())
        text = f"{total} image{'s' if total != 1 else ''}"
        if selected:
            text += f" · {selected} selected"
        self.lbl_count.setText(text)
        self.lbl_hint.setVisible(total == 0)
        n = len(self._target_paths())
        self.btn_process.setText(f"Process {n} Image{'s' if n != 1 else ''}" if n else "Process Images")

    # ── Settings → config ─────────────────────────────────────────────────
    def build_config(self) -> dict:
        created = to_py_datetime(self.dt_created.dateTime())
        modified = created if self.cb_same_date.isChecked() \
            else to_py_datetime(self.dt_modified.dateTime())
        cfg = {
            "crop_ratio": self._crop_ratio(),
            "upscale": self._upscale_times(),
            # a model not yet downloaded is not asked for: Process says so before it starts
            "ai_model": self._ai_choice() if self._ai_choice() and ai_upscale.available(self._ai_choice()) else None,
            "ai_areas": {path: tuple(box) for path, box in self._ai_areas.items()},
            "resize_mode": self._resize_mode(),
            "resize_long_side": self.spin_long_side.value(),
            "resize_percent": self.spin_resize_pct.value(),
            "resize_w": self.spin_resize_w.value(),
            "resize_h": self.spin_resize_h.value(),
            "resize_keep_aspect": self.cb_keep_aspect.isChecked(),
            "date_mode": "set" if self.rb_dates_set.isChecked() else "keep",
            "created_dt": created,
            "modified_dt": modified,
            "write_exif": self.cb_write_exif.isChecked(),
            "out_format": self.combo_format.currentData() or "same",
            "jpeg_quality": self.spin_quality.value(),
            "watermark_mode": "none",
            "erase": self._erase_settings(),
        }
        if self.rb_wm_date.isChecked():
            cfg.update(
                watermark_mode="date",
                wm_date_source=self.combo_date_source.currentData() or "fixed",
                wm_date_dt=to_py_datetime(self.dt_watermark.dateTime()),
                wm_date_format_index=self.combo_date_format.currentIndex(),
                wm_color=self._wm_color,
                wm_font=self.combo_font.currentText(),
                wm_font_size_pct=self.slider_font_size.value(),
                wm_position=self.combo_position.currentText(),
                wm_shadow=self.cb_shadow.isChecked(),
                wm_opacity=self.slider_opacity.value(),
                wm_margin=self.spin_margin.value(),
                wm_match_erased=self.cb_erase.isChecked() and self.cb_wm_match.isChecked(),
            )
        elif self.rb_wm_image.isChecked():
            cfg.update(
                watermark_mode="image",
                wm_image_path=self.le_wm_image.text().strip(),
                wm_image_size_pct=self.slider_wm_image_size.value(),
                wm_opacity=self.slider_wm_image_opacity.value(),
                wm_position=self.combo_wm_image_position.currentText(),
                wm_margin=self.spin_wm_image_margin.value(),
            )
        return with_defaults(cfg)

    # ── Preview ───────────────────────────────────────────────────────────
    def _schedule_preview(self, *_):
        if hasattr(self, "preview"):
            self._preview_timer.start()

    def _preview_mode(self) -> str:
        if self.btn_select_area.isChecked() or self.btn_original.isChecked() or self.btn_ai_area.isChecked():
            return "original"       # areas are marked on the untouched, uncropped photo
        if self.btn_loupe.isChecked():
            return "loupe"
        return "result"

    def _render_preview(self):
        path = self.grid.current_path()
        if path is None or not os.path.exists(path):
            self._preview_path = None
            self._preview_meta = {}
            self._preview_token += 1
            self.preview.set_pixmap(None)
            self.lbl_preview_info.setText("")
            self._update_erase_status()
            return
        self._preview_path = path
        self._preview_token += 1
        self._show_ai_area()
        ratio = self.preview.devicePixelRatioF()
        side = int(max(self.preview.width(), self.preview.height(), 400) * ratio)
        if self.cb_erase.isChecked():
            self.lbl_erase_status.setText("Looking for dates on this photo...")
        self._renderer.request(self._preview_token, path, self.build_config(),
                               max_side=min(side, 2400), mode=self._preview_mode())

    def _on_preview_rendered(self, token, image, out_w, out_h, meta):
        if token != self._preview_token or self._preview_path is None:
            return
        self._preview_meta = meta
        mode = meta.get("mode", "result")
        loupe = mode == "loupe" and meta.get("view_box") is None
        areas = list(meta.get("areas", ()))
        if self._preview_path in self._ai_areas and self._ai_choice() and mode in ("original", "result"):
            areas.append({"box": self._ai_areas[self._preview_path], "kind": "ai", "index": 0})
        self.preview.set_pixmap(QPixmap.fromImage(image), view_box=meta.get("view_box"),
                                areas=areas, upscale=3.0 if loupe else 1.0)
        name = Path(self._preview_path).name
        src_w, src_h = meta.get("src_size", (0, 0))
        final_w, final_h = final_size(src_w, src_h, self.build_config())
        if mode == "original" or (src_w, src_h) == (final_w, final_h):
            self.lbl_preview_info.setText(f"{name} · {src_w}×{src_h}")
        else:
            self.lbl_preview_info.setText(f"{name} · {src_w}×{src_h} → {final_w}×{final_h}")
        if meta.get("ai_pending"):
            self.lbl_preview_info.setText(self.lbl_preview_info.text() + " · AI is drawing...")
        elif meta.get("ai"):
            self.lbl_preview_info.setText(self.lbl_preview_info.text() + " · drawn by the AI")
        self._update_erase_status()

    def _update_erase_status(self):
        if not self.cb_erase.isChecked():
            return
        if self._preview_path is None:
            self.lbl_erase_status.setText("Add photos: dates are looked for automatically.")
            return
        areas = self._preview_meta.get("areas", [])
        if self.btn_select_area.isChecked():
            self.lbl_erase_status.setText("Drag a rectangle on the photo around what to erase.")
        elif not areas:
            self.lbl_erase_status.setText(
                "No date found on this photo. If it has one, press Select area and mark it.")
        else:
            n = len(areas)
            self.lbl_erase_status.setText(
                f"{n} area{'s' if n != 1 else ''} on this photo will be erased. "
                "The × on a frame keeps that area as it is.")

    def _on_preview_failed(self, token, message):
        if token == self._preview_token:
            self.preview.set_pixmap(None)
            self.preview.set_message(f"Can't open this file: {message}")

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._schedule_preview()

    # ── Processing ────────────────────────────────────────────────────────
    def _start_processing(self):
        paths = self._target_paths()
        if not paths:
            QMessageBox.warning(self, "Cannot start",
                                "Select some images first." if self.library.count()
                                else "Add some images first.")
            return
        cfg = self.build_config()
        overwrite = self.cb_overwrite.isChecked()
        out_dir = None if overwrite else self.le_output.text().strip()
        if not overwrite:
            if not out_dir:
                QMessageBox.warning(self, "Cannot start",
                                    "Pick an output folder, or enable 'Overwrite originals'.")
                return
            clash = [s for s, d in plan_outputs(paths, out_dir, cfg)
                     if os.path.normcase(os.path.abspath(s)) == os.path.normcase(os.path.abspath(d))]
            if clash:
                QMessageBox.warning(
                    self, "Cannot start",
                    f"{len(clash)} of the photos are in the output folder and would be "
                    "overwritten. Pick another folder, or enable 'Overwrite originals' "
                    "if that's intended.")
                return
        if cfg["watermark_mode"] == "image" and not Path(cfg["wm_image_path"]).is_file():
            QMessageBox.warning(self, "Cannot start", "Pick a watermark image file.")
            return
        if self._ai_choice() and not cfg["ai_model"]:
            QMessageBox.warning(self, "Cannot start", "The large AI model is not downloaded yet. "
                                "Download it in the Resize card, or choose the small one.")
            return
        if overwrite and QMessageBox.question(
                self, "Overwrite originals?",
                f"{len(paths)} source file(s) will be permanently modified. Continue?",
                QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return

        self.btn_process.setEnabled(False)
        self.btn_cancel.show()
        self.progress.setValue(0)
        self.lbl_status.setText("Starting...")
        self._worker = BatchWorker(paths, out_dir, cfg)
        self._worker.progress.connect(self._on_progress)
        self._worker.done.connect(self._on_done)
        self._worker.start()

    def _cancel_processing(self):
        if self._worker is not None:
            self._worker.cancel()
            self.lbl_status.setText("Cancelling...")

    def _on_progress(self, current, total, name):
        self.progress.setValue(int((current - 1) / total * 100) if total else 0)
        self.lbl_status.setText(f"Processing {current}/{total}: {name}")

    def _on_done(self, written, errors, no_date):
        self._worker = None
        self.btn_process.setEnabled(True)
        self.btn_cancel.hide()
        self.progress.setValue(100 if written else 0)
        self.thumbs.forget([d for _s, d in written])
        if written and self.cb_use_results.isChecked():
            self.library.replace(dict(written))
        else:
            self._on_library_changed()
        n = len(written)
        self.photos_done.emit(n)
        self.grid.set_flagged(())
        self.lbl_check.setText("")
        if not errors and no_date:
            self.lbl_status.setText(
                f"Done. Processed {n}; no date was found on {len(no_date)} of them.")
            shown = "\n".join(f"• {name}" for name in no_date[:15])
            more = f"\n…and {len(no_date) - 15} more" if len(no_date) > 15 else ""
            QMessageBox.information(
                self, "No date found on some photos",
                f"Processed {n} image(s). On {len(no_date)} of them no date was found, "
                f"so nothing was erased there:\n\n{shown}{more}")
        elif not errors:
            self.lbl_status.setText(f"Done. Processed {n} image{'s' if n != 1 else ''}.")
            InfoBar.success("Done", f"Processed {n} image{'s' if n != 1 else ''}.",
                            duration=4000, position=InfoBarPosition.BOTTOM,
                            parent=self.window())
        else:
            self.lbl_status.setText(f"Done with {len(errors)} error(s). Processed {n}.")
            shown = "\n".join(f"• {name}: {msg}" for name, msg in errors[:10])
            more = f"\n…and {len(errors) - 10} more" if len(errors) > 10 else ""
            QMessageBox.warning(self, "Finished with errors",
                                f"Processed {n} image(s), {len(errors)} failed.\n\n{shown}{more}")

    # ── Theme / shutdown ──────────────────────────────────────────────────
    def refresh_theme(self):
        color = "#ff6b6b" if isDarkTheme() else "#e74c3c"
        self.lbl_overwrite_warn.setStyleSheet(f"color: {color};")
        self.grid.apply_theme()
        self.preview.update()

    def shutdown(self):
        if self._worker is not None:
            self._worker.cancel()
            self._worker.wait(5000)
        if self._check_worker is not None:
            self._check_worker.cancel()
            self._check_worker.wait(5000)
        self._renderer.stop()
