"""Excel tab — lays the shared photo list out on a worksheet."""

from __future__ import annotations

import os
from pathlib import Path

import openpyxl
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtWidgets import (
    QButtonGroup, QFileDialog, QGridLayout, QHBoxLayout, QMessageBox, QSplitter,
    QVBoxLayout, QWidget,
)

from qfluentwidgets import (
    BodyLabel, CaptionLabel, CheckBox, ComboBox, DoubleSpinBox,
    EditableComboBox, FluentIcon, InfoBar, InfoBarPosition, LineEdit,
    PrimaryPushButton, ProgressBar, PushButton, RadioButton, SpinBox,
    StrongBodyLabel, TransparentToolButton, isDarkTheme,
)

from app.core.excel_writer import InsertWorker
from app.core import imaging
from app.core.imaging import estimate_size
from app.core.models import CROP_PRESETS
from app.core.sheet_layout import plan_sheet
from app.core.sheet_view import load_snapshot, take_out_pictures
from app.ui.grid_preview import GridPreview
from app.ui.groups_panel import GroupsPanel
from app.ui.widgets import make_card, settings_column


class SnapshotLoader(QThread):
    """Reads what a sheet already contains, off the UI thread."""

    loaded = pyqtSignal(str, str, object)       # path, sheet, snapshot (None if unreadable)

    def __init__(self, path: str, sheet: str):
        super().__init__()
        self.path, self.sheet = path, sheet

    def run(self):
        try:
            snapshot = load_snapshot(self.path, self.sheet)
        except Exception:
            snapshot = None
        self.loaded.emit(self.path, self.sheet, snapshot)


class ExcelTab(QWidget):
    photos_done = pyqtSignal(int)       # so many photos were inserted just now

    GROUP_ROLE = Qt.UserRole + 1
    PATH_ROLE = Qt.UserRole + 2
    TYPE_ROLE = Qt.UserRole + 3

    def __init__(self, library, thumbs, settings, parent=None):
        super().__init__(parent)
        self.library = library
        self.thumbs = thumbs
        self.settings = settings
        self._display_aspect = 6.0 / 4.5
        self._cm_updating = False
        self._size_cache: dict[str, tuple[float, int, int]] = {}
        self._snapshot = None               # the chosen sheet as it is in the file
        self._snapshot_of: tuple | None = None
        self._snapshot_state = ""           # "", "loading", "shown", "failed"
        # pictures the sheet had before (PictureView.index):
        self._deleted: set[int] = set()     # to go from the sheet
        self._taken: set[int] = set()       # saved as files and put on the list instead
        self._loaders: list[SnapshotLoader] = []
        self.worker = None
        self._build_ui()
        self.panel.changed.connect(self._on_panel_changed)
        self._on_panel_changed()

    @property
    def groups(self):
        return self.library.groups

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
        self.panel = GroupsPanel(self.library, self.thumbs, self.settings,
                                 estimate=self._estimate,
                                 groups_label="Use groups (headers + TOC)")
        left.addWidget(self.panel)
        self._build_preview_card(left)
        left.setStretchFactor(0, 1)
        left.setStretchFactor(1, 1)
        left.setSizes([380, 400])
        body.addWidget(left, 1)

        scroll, col = settings_column()
        self._build_file_card(col)
        self._build_size_cards(col)
        self._build_grid_cards(col)
        col.addStretch(1)
        body.addWidget(scroll)
        root.addLayout(body, 1)

        self.progress = ProgressBar()
        self.progress.setValue(0)
        self.progress.setMaximumHeight(8)
        root.addWidget(self.progress)

        action_row = QHBoxLayout()
        self.lbl_status = BodyLabel("Ready")
        action_row.addWidget(self.lbl_status, 1)
        self.btn_insert = PrimaryPushButton(FluentIcon.ACCEPT, "Insert Images")
        self.btn_insert.setMinimumHeight(36)
        self.btn_insert.clicked.connect(self._do_insert)
        action_row.addWidget(self.btn_insert)
        root.addLayout(action_row)

        self._on_display_mode_changed(self.combo_display_mode.currentIndex())

    def _build_file_card(self, parent):
        card, lay = make_card("Excel File")

        self.lbl_format = CaptionLabel(
            "⚠ Only .xlsx (Excel 2007+) is supported. Old .xls files must be "
            "re-saved as .xlsx first.")
        self.lbl_format.setWordWrap(True)
        lay.addWidget(self.lbl_format)

        row1 = QHBoxLayout()
        self.rb_new = RadioButton("Create new")
        self.rb_open = RadioButton("Open existing")
        self.rb_open.setChecked(True)
        bg = QButtonGroup(self)
        bg.addButton(self.rb_new)
        bg.addButton(self.rb_open)
        row1.addWidget(self.rb_open)
        row1.addWidget(self.rb_new)
        row1.addStretch()
        lay.addLayout(row1)

        row2 = QHBoxLayout()
        self.le_file = LineEdit()
        self.le_file.setPlaceholderText("Path to .xlsx file")
        self.btn_browse_file = PushButton(FluentIcon.FOLDER, "Browse...")
        self.btn_browse_file.clicked.connect(self._browse_file)
        row2.addWidget(self.le_file, 1)
        row2.addWidget(self.btn_browse_file)
        lay.addLayout(row2)

        row3 = QHBoxLayout()
        row3.addWidget(BodyLabel("Sheet:"))
        self.combo_sheet = ComboBox()
        self.combo_sheet.setMinimumWidth(110)
        row3.addWidget(self.combo_sheet, 1)
        self.cb_new_sheet = CheckBox("New:")
        self.le_new_sheet = LineEdit()
        self.le_new_sheet.setPlaceholderText("Sheet name")
        self.le_new_sheet.setEnabled(False)
        self.cb_new_sheet.toggled.connect(self.le_new_sheet.setEnabled)
        self.cb_new_sheet.toggled.connect(lambda v: self.combo_sheet.setEnabled(not v))
        self.cb_new_sheet.toggled.connect(self._on_new_sheet_toggled)
        row3.addWidget(self.cb_new_sheet)
        row3.addWidget(self.le_new_sheet, 1)
        lay.addLayout(row3)

        row_insert = QHBoxLayout()
        self.lbl_insert_after = BodyLabel("Insert after:")
        self.combo_insert_after = ComboBox()
        self.combo_insert_after.addItem("(at the end)")
        row_insert.addWidget(self.lbl_insert_after)
        row_insert.addWidget(self.combo_insert_after, 1)
        self.lbl_insert_after.hide()
        self.combo_insert_after.hide()
        lay.addLayout(row_insert)

        self.cb_toc = CheckBox("Create / update Contents sheet with links")
        self.cb_toc.setChecked(True)
        self.cb_toc.hide()
        lay.addWidget(self.cb_toc)

        self.rb_new.toggled.connect(self._on_file_mode_changed)
        self.combo_sheet.currentIndexChanged.connect(self._reload_snapshot)
        self.cb_new_sheet.toggled.connect(self._reload_snapshot)
        self.rb_new.toggled.connect(self._reload_snapshot)
        parent.addWidget(card)
        self.refresh_theme_labels()

    def _build_preview_card(self, parent):
        card, lay = make_card()
        head = QHBoxLayout()
        head.addWidget(StrongBodyLabel("Sheet preview"))
        self.lbl_preview_info = CaptionLabel("")
        head.addWidget(self.lbl_preview_info, 1)
        self.btn_zoom_out = TransparentToolButton(FluentIcon.ZOOM_OUT)
        self.btn_zoom_in = TransparentToolButton(FluentIcon.ZOOM_IN)
        self.lbl_zoom = CaptionLabel("70%")
        self.lbl_zoom.setMinimumWidth(38)
        self.lbl_zoom.setAlignment(Qt.AlignCenter)
        for b in (self.btn_zoom_out, self.btn_zoom_in):
            b.setFixedSize(28, 28)
        self.btn_zoom_out.setToolTip("Zoom out (Ctrl + wheel)")
        self.btn_zoom_in.setToolTip("Zoom in (Ctrl + wheel)")
        self.btn_restore = PushButton(getattr(FluentIcon, "RETURN", FluentIcon.CANCEL), "Put back")
        self.btn_restore.setToolTip("Put the pictures you deleted from the sheet back")
        self.btn_restore.clicked.connect(self._restore_deleted)
        self.btn_restore.hide()
        head.addWidget(self.btn_restore)
        self.btn_apply = PushButton(FluentIcon.SAVE, "Save without them")
        self.btn_apply.setToolTip("Save the workbook without the pictures you deleted or took out;\n"
                                  "no photos are inserted")
        self.btn_apply.clicked.connect(self._save_without_them)
        self.btn_apply.hide()
        head.addWidget(self.btn_apply)
        head.addWidget(self.btn_zoom_out)
        head.addWidget(self.lbl_zoom)
        head.addWidget(self.btn_zoom_in)
        lay.addLayout(head)

        self.grid_preview = GridPreview(self.thumbs)
        self.grid_preview.setToolTip(
            "Drag the new photos to move the whole block to another cell.\n"
            "Drop a photo on another one to swap them.\n"
            "Point at a picture the sheet already has: the buttons in its corner\n"
            "delete it or take it out to the list.")
        self.grid_preview.picture_removed.connect(self._on_picture_removed)
        self.grid_preview.picture_taken.connect(self._on_picture_taken)
        self.grid_preview.start_cell_dragged.connect(self._on_start_cell_dragged)
        self.grid_preview.photos_swapped.connect(self.library.swap)
        self.btn_zoom_out.clicked.connect(lambda: self.grid_preview.step_zoom(-1))
        self.btn_zoom_in.clicked.connect(lambda: self.grid_preview.step_zoom(1))
        self.grid_preview.zoom_changed.connect(
            lambda z: self.lbl_zoom.setText(f"{round(z * 100)}%"))
        lay.addWidget(self.grid_preview, 1)
        parent.addWidget(card)

    def _build_size_cards(self, parent):
        row = QHBoxLayout()
        row.setSpacing(6)

        card, lay = make_card("Resize (px)")
        g = QGridLayout()
        g.setContentsMargins(0, 0, 0, 0)
        g.setSpacing(4)
        presets = ["Auto", "64", "128", "256", "320", "480", "640", "800",
                   "1024", "1200", "1600", "1920", "2048", "3840"]
        g.addWidget(BodyLabel("W:"), 0, 0)
        self.combo_px_w = EditableComboBox()
        self.combo_px_w.addItems(presets)
        self.combo_px_w.setCurrentText("1200")
        self.combo_px_w.currentTextChanged.connect(self._on_resize_changed)
        g.addWidget(self.combo_px_w, 0, 1)
        g.addWidget(BodyLabel("H:"), 1, 0)
        self.combo_px_h = EditableComboBox()
        self.combo_px_h.addItems(presets)
        self.combo_px_h.setCurrentText("Auto")
        self.combo_px_h.currentTextChanged.connect(self._on_resize_changed)
        g.addWidget(self.combo_px_h, 1, 1)
        g.setColumnStretch(1, 1)
        lay.addLayout(g)
        lay.addStretch()
        row.addWidget(card, 3)

        card, lay = make_card("Crop")
        self.combo_crop = ComboBox()
        self.combo_crop.addItems(CROP_PRESETS.keys())
        self.combo_crop.currentTextChanged.connect(self._on_settings_changed)
        lay.addWidget(self.combo_crop)
        lay.addStretch()
        row.addWidget(card, 2)
        parent.addLayout(row)

        card, lay = make_card("Display (cm)")
        g = QGridLayout()
        g.setContentsMargins(0, 0, 0, 0)
        g.setHorizontalSpacing(8)
        g.setVerticalSpacing(4)
        g.addWidget(BodyLabel("Mode:"), 0, 0)
        self.combo_display_mode = ComboBox()
        self.combo_display_mode.addItems(["Per image", "Fixed ratio", "Manual"])
        self.combo_display_mode.setCurrentIndex(1)
        self.combo_display_mode.currentIndexChanged.connect(self._on_display_mode_changed)
        g.addWidget(self.combo_display_mode, 0, 1, 1, 3)

        g.addWidget(BodyLabel("W:"), 1, 0)
        self.spin_cm_w = DoubleSpinBox()
        self.spin_cm_w.setRange(0.5, 50)
        self.spin_cm_w.setValue(6.0)
        self.spin_cm_w.setSingleStep(0.5)
        self.spin_cm_w.setSuffix(" cm")
        self.spin_cm_w.valueChanged.connect(self._on_cm_w_changed)
        g.addWidget(self.spin_cm_w, 1, 1)
        g.addWidget(BodyLabel("H:"), 1, 2)
        self.spin_cm_h = DoubleSpinBox()
        self.spin_cm_h.setRange(0.5, 50)
        self.spin_cm_h.setValue(4.5)
        self.spin_cm_h.setSingleStep(0.5)
        self.spin_cm_h.setSuffix(" cm")
        self.spin_cm_h.valueChanged.connect(self._on_cm_h_changed)
        g.addWidget(self.spin_cm_h, 1, 3)

        self.lbl_anchor_axis = BodyLabel("Anchor:")
        g.addWidget(self.lbl_anchor_axis, 2, 0)
        anchor_row = QHBoxLayout()
        anchor_row.setContentsMargins(0, 0, 0, 0)
        self.rb_anchor_w = RadioButton("W")
        self.rb_anchor_h = RadioButton("H")
        self.rb_anchor_w.setChecked(True)
        self._anchor_axis_group = QButtonGroup(self)
        self._anchor_axis_group.addButton(self.rb_anchor_w)
        self._anchor_axis_group.addButton(self.rb_anchor_h)
        self.rb_anchor_w.toggled.connect(self._on_anchor_axis_changed)
        anchor_row.addWidget(self.rb_anchor_w)
        anchor_row.addWidget(self.rb_anchor_h)
        anchor_row.addStretch()
        g.addLayout(anchor_row, 2, 1)

        self.lbl_fixed_aspect = BodyLabel("Ratio:")
        g.addWidget(self.lbl_fixed_aspect, 2, 2)
        aspect_row = QHBoxLayout()
        aspect_row.setContentsMargins(0, 0, 0, 0)
        aspect_row.setSpacing(4)
        self.combo_fixed_aspect = ComboBox()
        self.combo_fixed_aspect.addItems(
            ["1:1", "4:3", "3:2", "16:9", "3:4", "2:3", "9:16", "Custom..."])
        self.combo_fixed_aspect.setCurrentText("4:3")
        self.combo_fixed_aspect.currentTextChanged.connect(self._on_aspect_changed)
        aspect_row.addWidget(self.combo_fixed_aspect, 1)
        g.addLayout(aspect_row, 2, 3)

        self.custom_aspect_row = QWidget()
        car = QHBoxLayout(self.custom_aspect_row)
        car.setContentsMargins(0, 0, 0, 0)
        car.setSpacing(4)
        self.spin_aspect_w = SpinBox()
        self.spin_aspect_w.setRange(1, 100)
        self.spin_aspect_w.setValue(4)
        self.spin_aspect_w.valueChanged.connect(self._on_aspect_changed)
        self.spin_aspect_h = SpinBox()
        self.spin_aspect_h.setRange(1, 100)
        self.spin_aspect_h.setValue(3)
        self.spin_aspect_h.valueChanged.connect(self._on_aspect_changed)
        car.addStretch()
        car.addWidget(self.spin_aspect_w)
        car.addWidget(BodyLabel(":"))
        car.addWidget(self.spin_aspect_h)
        self.custom_aspect_row.hide()
        g.addWidget(self.custom_aspect_row, 3, 0, 1, 4)
        g.setColumnStretch(1, 1)
        g.setColumnStretch(3, 1)
        lay.addLayout(g)
        parent.addWidget(card)

    def _build_grid_cards(self, parent):
        row = QHBoxLayout()
        row.setSpacing(6)

        card, lay = make_card("Grid")
        g = QGridLayout()
        g.setContentsMargins(0, 0, 0, 0)
        g.setSpacing(4)
        g.addWidget(BodyLabel("Cols:"), 0, 0)
        self.spin_cols = SpinBox()
        self.spin_cols.setRange(1, 20)
        self.spin_cols.setValue(2)
        self.spin_cols.valueChanged.connect(self._on_settings_changed)
        g.addWidget(self.spin_cols, 0, 1)
        g.addWidget(BodyLabel("H gap:"), 1, 0)
        self.spin_gap_h = DoubleSpinBox()
        self.spin_gap_h.setRange(0, 50)
        self.spin_gap_h.setValue(0.5)
        self.spin_gap_h.setSingleStep(0.05)
        self.spin_gap_h.setSuffix(" cm")
        self.spin_gap_h.setDecimals(2)
        g.addWidget(self.spin_gap_h, 1, 1)
        g.addWidget(BodyLabel("V gap:"), 2, 0)
        self.spin_gap_v = DoubleSpinBox()
        self.spin_gap_v.setRange(0, 50)
        self.spin_gap_v.setValue(0.5)
        self.spin_gap_v.setSingleStep(0.05)
        self.spin_gap_v.setSuffix(" cm")
        self.spin_gap_v.setDecimals(2)
        g.addWidget(self.spin_gap_v, 2, 1)
        g.setColumnStretch(1, 1)
        lay.addLayout(g)
        lay.addStretch()
        row.addWidget(card, 1)

        card, lay = make_card("Position")
        g = QGridLayout()
        g.setContentsMargins(0, 0, 0, 0)
        g.setSpacing(4)
        g.addWidget(BodyLabel("Cell:"), 0, 0)
        pos_row = QHBoxLayout()
        self.le_start_col = LineEdit()
        self.le_start_col.setText("A")
        self.le_start_col.setMaximumWidth(48)
        self.spin_start_row = SpinBox()
        self.spin_start_row.setRange(1, 1048576)
        self.spin_start_row.setValue(1)
        pos_row.addWidget(self.le_start_col)
        pos_row.addWidget(self.spin_start_row, 1)
        g.addLayout(pos_row, 0, 1)
        g.addWidget(BodyLabel("Mode:"), 1, 0)
        self.combo_placement = ComboBox()
        self.combo_placement.addItems(["Over cells", "In cell"])
        self.combo_placement.currentIndexChanged.connect(self._on_settings_changed)
        self.le_start_col.textChanged.connect(self._on_settings_changed)
        self.spin_start_row.valueChanged.connect(self._on_settings_changed)
        g.addWidget(self.combo_placement, 1, 1)
        g.setColumnStretch(1, 1)
        lay.addLayout(g)
        lay.addStretch()
        row.addWidget(card, 1)
        parent.addLayout(row)

        # everything that moves photos on the sheet refreshes the preview
        for spin in (self.spin_gap_h, self.spin_gap_v, self.spin_cm_w, self.spin_cm_h,
                     self.spin_aspect_w, self.spin_aspect_h):
            spin.valueChanged.connect(self._on_settings_changed)
        for combo in (self.combo_display_mode, self.combo_fixed_aspect):
            combo.currentIndexChanged.connect(self._on_settings_changed)
        self.rb_anchor_w.toggled.connect(self._on_settings_changed)
        self.cb_toc.toggled.connect(self._on_settings_changed)

    # ── File/sheet management ─────────────────────────────────────────────
    def _on_file_mode_changed(self):
        is_open = self.rb_open.isChecked()
        self.btn_browse_file.setText("Browse..." if is_open else "Save as...")
        if not is_open:
            self.combo_sheet.clear()
            self.cb_new_sheet.setChecked(True)

    def _on_new_sheet_toggled(self, checked):
        show = checked and self.combo_sheet.count() > 0
        self.lbl_insert_after.setVisible(show)
        self.combo_insert_after.setVisible(show)
        if checked:
            self.combo_insert_after.clear()
            self.combo_insert_after.addItem("(at the end)")
            for i in range(self.combo_sheet.count()):
                self.combo_insert_after.addItem(self.combo_sheet.itemText(i))

    def _browse_file(self):
        start = self.settings.value("excel/last_dir", "") or ""
        if self.rb_open.isChecked():
            path, _ = QFileDialog.getOpenFileName(self, "Open Excel", start, "Excel Files (*.xlsx)")
        else:
            path, _ = QFileDialog.getSaveFileName(
                self, "Save Excel As", os.path.join(start, "images.xlsx"), "Excel Files (*.xlsx)")
        if not path:
            return
        self.settings.setValue("excel/last_dir", str(Path(path).parent))
        self.le_file.setText(path)
        if self.rb_open.isChecked() and os.path.exists(path):
            try:
                wb = openpyxl.load_workbook(path, read_only=True)
                self.combo_sheet.blockSignals(True)
                self.combo_sheet.clear()
                self.combo_sheet.addItems(wb.sheetnames)
                self.combo_sheet.blockSignals(False)
                wb.close()
            except Exception as e:
                QMessageBox.warning(self, "Error", str(e))
            self._snapshot_of = None        # a file picked again is read again
            self._reload_snapshot()

    # ── What the sheet already contains ───────────────────────────────────
    def _wanted_snapshot(self) -> tuple | None:
        """(path, sheet) whose content the preview should show, if any."""
        path = self.le_file.text().strip()
        sheet = self.combo_sheet.currentText()
        if self.rb_open.isChecked() and not self.cb_new_sheet.isChecked() \
                and sheet and path and os.path.exists(path):
            return path, sheet
        return None

    def _reload_snapshot(self, *_):
        wanted = self._wanted_snapshot()
        if wanted == self._snapshot_of:
            return
        self._snapshot_of = wanted
        self._snapshot = None
        self._deleted, self._taken = set(), set()
        self.grid_preview.set_snapshot(None)
        self._show_gone()
        if wanted is None:
            self._snapshot_state = ""
        else:
            self._snapshot_state = "loading"
            loader = SnapshotLoader(*wanted)
            loader.loaded.connect(self._on_snapshot_loaded)
            loader.finished.connect(lambda l=loader: self._loaders.remove(l) if l in self._loaders else None)
            self._loaders.append(loader)
            loader.start()
        self._on_settings_changed()

    def _on_snapshot_loaded(self, path, sheet, snapshot):
        if (path, sheet) != self._snapshot_of:
            return                          # the user has moved on to another sheet
        self._snapshot = snapshot
        self._snapshot_state = "shown" if snapshot is not None else "failed"
        self.grid_preview.set_snapshot(snapshot)
        self._on_settings_changed()

    # ── The pictures the sheet had before ─────────────────────────────────
    def _show_gone(self):
        gone = self._deleted | self._taken
        self.grid_preview.set_gone(gone)
        self.btn_restore.setVisible(bool(self._deleted))
        self.btn_restore.setText(f"Put back {len(self._deleted)} deleted")
        self.btn_apply.setVisible(bool(gone))

    def _on_picture_removed(self, index: int):
        self._deleted.add(index)
        self._show_gone()

    def _restore_deleted(self):
        self._deleted.clear()
        self._show_gone()

    def _on_picture_taken(self, index: int):
        """Save a picture of the sheet as a file beside the workbook and put it on the list."""
        if self._snapshot_of is None:
            return
        path, sheet = self._snapshot_of
        folder = Path(path).with_name(f"{Path(path).stem} - photos")
        try:
            files = take_out_pictures(path, sheet, [index], str(folder))
        except Exception as e:
            QMessageBox.warning(self, "Not taken out", f"The picture could not be saved as a file: {e}")
            return
        if not files:
            return
        self._taken.add(index)
        self.library.add(list(files.values()))
        self._show_gone()
        self.lbl_status.setText(f"Saved to the folder “{folder.name}” and put on the list.")

    def _save_without_them(self):
        """Save the workbook with the deleted pictures gone and nothing put in."""
        if self._snapshot_of is None or self.worker is not None and self.worker.isRunning():
            return
        path, sheet = self._snapshot_of
        self._only_removing = True
        self.btn_insert.setEnabled(False)
        self.btn_apply.setEnabled(False)
        self.progress.setValue(0)
        self.worker = InsertWorker({"excel_path": path, "save_path": path, "sheet_new": False,
                                    "sheet_name": sheet, "only_remove": True,
                                    "remove_images": sorted(self._deleted | self._taken)})
        self.worker.status.connect(self.lbl_status.setText)
        self.worker.finished.connect(self._on_finished)
        self.worker.start()

    def _on_start_cell_dragged(self, col: int, row: int):
        """The block was dropped on another cell in the preview."""
        for w in (self.le_start_col, self.spin_start_row):
            w.blockSignals(True)
        self.le_start_col.setText(openpyxl.utils.get_column_letter(col))
        self.spin_start_row.setValue(row)
        for w in (self.le_start_col, self.spin_start_row):
            w.blockSignals(False)
        self._on_settings_changed()

    # ── Settings ──────────────────────────────────────────────────────────
    def _get_resize_px(self):
        def parse(combo):
            text = combo.currentText().strip()
            try:
                return int(text) if text and text.lower() != "auto" else None
            except ValueError:
                return None
        return parse(self.combo_px_w), parse(self.combo_px_h)

    def _estimate(self, path):
        """Size of a photo once inserted with the Resize settings (for the list)."""
        return estimate_size(path, *self._get_resize_px())

    def _on_panel_changed(self):
        self.cb_toc.setVisible(self.library.use_groups)
        self._on_settings_changed()

    def _on_resize_changed(self, *_):
        if self.library.count() and hasattr(self, "panel"):
            self.panel.refresh()

    def _layout_params(self) -> dict | None:
        """The insert settings that decide the layout; None while the start
        column is not a valid column."""
        start_col = self.le_start_col.text().strip().upper()
        if not start_col.isalpha() or len(start_col) > 3 or start_col > "XFD" and len(start_col) == 3:
            return None
        px_w, px_h = self._get_resize_px()
        use_groups = self.library.use_groups
        return {
            "groups": self.library.snapshot(),
            "resize_px_w": px_w,
            "resize_px_h": px_h,
            "display_w_cm": self.spin_cm_w.value(),
            "display_h_cm": self.spin_cm_h.value(),
            "display_mode": self.combo_display_mode.currentIndex(),
            "anchor_axis": "W" if self.rb_anchor_w.isChecked() else "H",
            "fixed_aspect": self._current_fixed_aspect(),
            "crop_ratio": CROP_PRESETS.get(self.combo_crop.currentText()),
            "grid_cols": self.spin_cols.value(),
            "start_col": start_col,
            "start_row": self.spin_start_row.value(),
            "placement": "in_cell" if self.combo_placement.currentIndex() == 1 else "over",
            "gap_h_cm": self.spin_gap_h.value(),
            "gap_v_cm": self.spin_gap_v.value(),
            "create_toc": self.cb_toc.isChecked() and use_groups,
            "use_groups": use_groups,
        }

    def _inserted_size(self, path, crop_ratio) -> tuple[int, int]:
        """Pixel size of a photo once cropped for the sheet (cached per file)."""
        try:
            stamp = os.path.getmtime(path)
            cached = self._size_cache.get(path)
            if cached is None or cached[0] != stamp:
                cached = (stamp, *imaging.image_size(path))
                self._size_cache[path] = cached
            _stamp, w, h = cached
        except Exception:
            return 4, 3
        l, t, r, b = imaging.crop_box(w, h, crop_ratio)
        return r - l, b - t

    def _on_settings_changed(self, *_):
        if not hasattr(self, "grid_preview") or not hasattr(self, "combo_placement"):
            return
        params = self._layout_params()
        if params is None:
            return
        crop = params["crop_ratio"]
        snapshot = self._snapshot
        plan = plan_sheet(params, lambda path: self._inserted_size(path, crop),
                          snapshot.row_px_as_set if snapshot is not None else None)
        self.grid_preview.set_plan(plan, crop)
        info = f"from {params['start_col']}{params['start_row']}"
        if plan.images:
            info += f" · rows {plan.start_row}–{plan.end_row - 1}"
        if self._snapshot_state == "shown":
            info += f" · on sheet “{snapshot.name}”"
            if snapshot.truncated:
                info += " (first part shown)"
        elif self._snapshot_state == "loading":
            info += " · reading the sheet…"
        elif self._snapshot_state == "failed":
            info += " · the sheet could not be read"
        self.lbl_preview_info.setText(info)

    def _on_display_mode_changed(self, index):
        # Per image (0): anchor only. Fixed ratio (1): anchor + ratio. Manual (2): neither.
        anchored = index in (0, 1)
        for w in (self.lbl_anchor_axis, self.rb_anchor_w, self.rb_anchor_h):
            w.setVisible(anchored)
        self.lbl_fixed_aspect.setVisible(index == 1)
        self.combo_fixed_aspect.setVisible(index == 1)
        self.custom_aspect_row.setVisible(
            index == 1 and self.combo_fixed_aspect.currentText() == "Custom...")
        if index == 2:
            self.spin_cm_w.setEnabled(True)
            self.spin_cm_h.setEnabled(True)
            return
        self._apply_anchor_axis_enable()
        if index == 1:
            aw, ah = self._current_fixed_aspect()
            if aw and ah:
                self._display_aspect = aw / ah
            self._sync_fixed_spinbox()

    def _current_fixed_aspect(self):
        text = self.combo_fixed_aspect.currentText()
        if text == "Custom...":
            return self.spin_aspect_w.value(), self.spin_aspect_h.value()
        try:
            w, h = text.split(":")
            return int(w), int(h)
        except (ValueError, AttributeError):
            return 4, 3

    def _apply_anchor_axis_enable(self):
        by_width = self.rb_anchor_w.isChecked()
        self.spin_cm_w.setEnabled(by_width)
        self.spin_cm_h.setEnabled(not by_width)

    def _on_anchor_axis_changed(self, _checked=False):
        mode = self.combo_display_mode.currentIndex()
        if mode == 2:
            return
        self._apply_anchor_axis_enable()
        if mode == 1:
            self._sync_fixed_spinbox()

    def _on_aspect_changed(self, *_):
        fixed = self.combo_display_mode.currentIndex() == 1
        self.custom_aspect_row.setVisible(
            fixed and self.combo_fixed_aspect.currentText() == "Custom...")
        aw, ah = self._current_fixed_aspect()
        if aw and ah:
            self._display_aspect = aw / ah
        if fixed:
            self._sync_fixed_spinbox()

    def _sync_fixed_spinbox(self):
        if self._cm_updating:
            return
        aspect = max(self._display_aspect, 0.01)
        self._cm_updating = True
        try:
            if self.rb_anchor_w.isChecked():
                self.spin_cm_h.setValue(self.spin_cm_w.value() / aspect)
            else:
                self.spin_cm_w.setValue(self.spin_cm_h.value() * aspect)
        finally:
            self._cm_updating = False

    def _on_cm_w_changed(self, val):
        if not self._cm_updating and self.combo_display_mode.currentIndex() == 1 \
                and self.rb_anchor_w.isChecked():
            self._cm_updating = True
            self.spin_cm_h.setValue(val / max(self._display_aspect, 0.01))
            self._cm_updating = False

    def _on_cm_h_changed(self, val):
        if not self._cm_updating and self.combo_display_mode.currentIndex() == 1 \
                and self.rb_anchor_h.isChecked():
            self._cm_updating = True
            self.spin_cm_w.setValue(val * self._display_aspect)
            self._cm_updating = False

    # ── Insert ────────────────────────────────────────────────────────────
    def _do_insert(self):
        file_path = self.le_file.text().strip()
        if self.rb_open.isChecked() and (not file_path or not os.path.exists(file_path)):
            QMessageBox.warning(self, "Error", "Please select an existing Excel file.")
            return
        if self.rb_new.isChecked() and not file_path:
            QMessageBox.warning(self, "Error", "Please specify a file path to save.")
            return
        if not self.library.count():
            QMessageBox.warning(self, "Error", "No images to insert. Add them on the Photos tab.")
            return
        missing = [p for p in self.library.paths() if not os.path.exists(p)]
        if missing:
            QMessageBox.warning(
                self, "Error", f"{len(missing)} file(s) from the list no longer exist, "
                f"for example:\n{missing[0]}\n\nRemove them from the list and try again.")
            return

        sheet_new = self.cb_new_sheet.isChecked()
        sheet_name = self.le_new_sheet.text().strip() if sheet_new else self.combo_sheet.currentText()
        if not sheet_name:
            QMessageBox.warning(self, "Error",
                                "Enter a sheet name." if sheet_new else "Select a sheet.")
            return
        start_col = self.le_start_col.text().strip().upper()
        if not start_col or not start_col.isalpha():
            QMessageBox.warning(self, "Error", "Column must be a letter (A, B, C...).")
            return

        insert_after_name = None
        if sheet_new and self.combo_insert_after.isVisible() \
                and self.combo_insert_after.currentIndex() > 0:
            insert_after_name = self.combo_insert_after.currentText()

        params = self._layout_params()
        if params is None:
            QMessageBox.warning(self, "Error", "Column must be between A and XFD.")
            return
        params.update(
            excel_path=file_path if self.rb_open.isChecked() else None,
            save_path=file_path,
            sheet_new=sheet_new,
            sheet_name=sheet_name,
            insert_after_name=insert_after_name,
            remove_images=sorted(self._deleted | self._taken) if not sheet_new else [],
        )
        self._only_removing = False

        self.btn_insert.setEnabled(False)
        self.progress.setValue(0)
        self.worker = InsertWorker(params)
        self.worker.progress.connect(self.progress.setValue)
        self.worker.status.connect(self.lbl_status.setText)
        self.worker.finished.connect(self._on_finished)
        self.worker.start()

    def _on_finished(self, error):
        self.btn_insert.setEnabled(True)
        self.btn_apply.setEnabled(True)
        only_removing = getattr(self, "_only_removing", False)
        if error:
            self.lbl_status.setText(f"Error: {error}")
            QMessageBox.critical(self, "Error", f"{error}\n\nIf the workbook is open in Excel, "
                                 "close it and try again." if only_removing else error)
        else:
            self.progress.setValue(100)
            self.lbl_status.setText("Done!")
            if not only_removing:
                self.photos_done.emit(self.library.count())
            self._snapshot_of = None        # the file has changed: show it as it is now
            self._reload_snapshot()
            InfoBar.success("Done", "The workbook is saved without those pictures." if only_removing
                            else "Images inserted into the workbook.", duration=4000,
                            position=InfoBarPosition.BOTTOM, parent=self.window())

    # ── Theme / shutdown ──────────────────────────────────────────────────
    def refresh_theme_labels(self):
        color = "#f39c12" if isDarkTheme() else "#e67e22"
        self.lbl_format.setStyleSheet(f"color: {color}; padding: 2px 0;")

    def refresh_theme(self):
        self.refresh_theme_labels()
        self.grid_preview.viewport().update()

    def shutdown(self):
        if self.worker is not None and self.worker.isRunning():
            self.worker.wait(10000)
        for loader in list(self._loaders):
            loader.wait(10000)
