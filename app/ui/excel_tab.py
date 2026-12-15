"""Excel tab — lays the shared photo list out on a worksheet."""

from __future__ import annotations

import os
from pathlib import Path

import openpyxl
from PyQt5.QtCore import Qt, QSize
from PyQt5.QtGui import QIcon
from PyQt5.QtWidgets import (
    QAbstractItemView, QButtonGroup, QFileDialog, QGridLayout, QHBoxLayout,
    QHeaderView, QInputDialog, QMenu, QMessageBox, QSizePolicy,
    QTreeWidgetItem, QVBoxLayout, QWidget,
)

from qfluentwidgets import (
    BodyLabel, CaptionLabel, CheckBox, ComboBox, DoubleSpinBox,
    EditableComboBox, FluentIcon, InfoBar, InfoBarPosition, LineEdit,
    PrimaryPushButton, ProgressBar, PushButton, RadioButton, SpinBox,
    TreeWidget, isDarkTheme,
)

from app.core.excel_writer import InsertWorker
from app.core.imaging import estimate_size
from app.core.models import CROP_PRESETS, GROUP_ICON, GROUP_ICON_COLLAPSED
from app.ui.grid_preview import GridPreview
from app.ui.widgets import make_card, placeholder_icon, settings_column

IMAGE_FILTER = "Images (*.jpg *.jpeg *.png *.bmp *.webp *.tif *.tiff);;All Files (*)"


class ExcelTab(QWidget):
    GROUP_ROLE = Qt.UserRole + 1
    PATH_ROLE = Qt.UserRole + 2
    TYPE_ROLE = Qt.UserRole + 3

    def __init__(self, library, thumbs, settings, parent=None):
        super().__init__(parent)
        self.library = library
        self.thumbs = thumbs
        self.settings = settings
        self._collapsed_groups: set[int] = set()
        self._items_by_path: dict[str, QTreeWidgetItem] = {}
        self._placeholder = placeholder_icon(48)
        self._display_aspect = 6.0 / 4.5
        self._cm_updating = False
        self.worker = None
        self._build_ui()
        self.library.changed.connect(self._rebuild_tree)
        self.thumbs.ready.connect(self._on_thumb_ready)
        self._rebuild_tree()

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
        left = QVBoxLayout()
        left.setSpacing(6)
        self._build_images_card(left)
        body.addLayout(left, 1)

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
        parent.addWidget(card)
        self.refresh_theme_labels()

    def _build_images_card(self, parent):
        card, lay = make_card("Images")

        mode_row = QHBoxLayout()
        self.cb_use_groups = CheckBox("Use groups (headers + TOC)")
        self.cb_use_groups.toggled.connect(self._on_group_mode_toggled)
        mode_row.addWidget(self.cb_use_groups)
        mode_row.addStretch()
        lay.addLayout(mode_row)

        btn_row = QHBoxLayout()
        self.btn_add_img = PushButton(FluentIcon.PHOTO, "Add images...")
        self.btn_add_img.clicked.connect(self._add_images)
        self.btn_add_group = PushButton(FluentIcon.ADD, "Group")
        self.btn_add_group.clicked.connect(self._add_group)
        self.btn_add_group.hide()
        self.btn_remove = PushButton(FluentIcon.DELETE, "Remove")
        self.btn_remove.clicked.connect(self._remove_selected)
        self.btn_move_up = PushButton("▲")
        self.btn_move_up.setMaximumWidth(40)
        self.btn_move_up.setToolTip("Move up")
        self.btn_move_up.clicked.connect(lambda: self._move_selected(-1))
        self.btn_move_down = PushButton("▼")
        self.btn_move_down.setMaximumWidth(40)
        self.btn_move_down.setToolTip("Move down")
        self.btn_move_down.clicked.connect(lambda: self._move_selected(1))
        for b in (self.btn_add_img, self.btn_add_group, self.btn_remove,
                  self.btn_move_up, self.btn_move_down):
            btn_row.addWidget(b)
        btn_row.addStretch()
        lay.addLayout(btn_row)

        group_sel_row = QHBoxLayout()
        self.lbl_active_group = BodyLabel("Add to group:")
        self.lbl_active_group.hide()
        self.combo_active_group = ComboBox()
        self.combo_active_group.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.combo_active_group.hide()
        group_sel_row.addWidget(self.lbl_active_group)
        group_sel_row.addWidget(self.combo_active_group)
        lay.addLayout(group_sel_row)

        self.tree = TreeWidget()
        self.tree.setHeaderLabels(["", "Name", "Dimensions", "Size", "After", ""])
        self.tree.setIconSize(QSize(48, 48))
        self.tree.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.tree.setRootIsDecorated(False)
        self.tree.setColumnWidth(0, 86)
        self.tree.setColumnWidth(2, 116)
        self.tree.setColumnWidth(3, 96)
        self.tree.setColumnWidth(4, 96)
        self.tree.setColumnWidth(5, 40)
        self.tree.header().setStretchLastSection(False)
        self.tree.header().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tree.setMinimumHeight(200)
        self.tree.setBorderVisible(True)
        self.tree.setBorderRadius(6)
        self.tree.itemClicked.connect(self._on_tree_click)
        self.tree.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tree.customContextMenuRequested.connect(self._on_tree_context_menu)
        lay.addWidget(self.tree, 1)

        stats_row = QHBoxLayout()
        self.lbl_img_count = BodyLabel("0 images")
        self.lbl_total_size = CaptionLabel("")
        stats_row.addWidget(self.lbl_img_count)
        stats_row.addStretch()
        stats_row.addWidget(self.lbl_total_size)
        lay.addLayout(stats_row)
        parent.addWidget(card, 1)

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

        self.grid_preview = GridPreview()
        self.grid_preview.setMinimumHeight(190)
        parent.addWidget(self.grid_preview)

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
                self.combo_sheet.clear()
                self.combo_sheet.addItems(wb.sheetnames)
                wb.close()
            except Exception as e:
                QMessageBox.warning(self, "Error", str(e))

    # ── Groups ────────────────────────────────────────────────────────────
    def _on_group_mode_toggled(self, enabled):
        self.btn_add_group.setVisible(enabled)
        self.cb_toc.setVisible(enabled)
        self.lbl_active_group.setVisible(enabled)
        self.combo_active_group.setVisible(enabled)
        if not enabled:
            self._collapsed_groups.clear()
            self.library.flatten()
        self._rebuild_tree()

    def _add_group(self):
        name, ok = QInputDialog.getText(self, "New Group", "Group title:")
        if ok and name.strip():
            index = self.library.add_group(name.strip())
            self.combo_active_group.setCurrentIndex(index)

    def _rename_group(self, gi):
        name, ok = QInputDialog.getText(self, "Rename Group", "New title:",
                                        text=self.groups[gi]["title"])
        if ok and name.strip():
            self.library.rename_group(gi, name.strip())

    def _delete_group(self, gi):
        if len(self.groups) <= 1:
            return
        g = self.groups[gi]
        if g["images"] and QMessageBox.question(
                self, "Delete Group", f"Delete '{g['title']}' with {len(g['images'])} images?",
                QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        self._collapsed_groups = {i - 1 if i > gi else i for i in self._collapsed_groups if i != gi}
        self.library.delete_group(gi)

    def _move_group(self, gi, direction):
        new_gi = gi + direction
        if not 0 <= new_gi < len(self.groups):
            return
        swap = {gi: new_gi, new_gi: gi}
        self._collapsed_groups = {swap.get(c, c) for c in self._collapsed_groups}
        self.library.move_group(gi, direction)
        self._select(group=new_gi)

    # ── Tree ──────────────────────────────────────────────────────────────
    def _rebuild_tree(self):
        max_w, max_h = self._get_resize_px()
        use_groups = self.cb_use_groups.isChecked()
        selected = {i.data(0, self.PATH_ROLE) for i in self.tree.selectedItems()}

        prev_idx = self.combo_active_group.currentIndex()
        self.combo_active_group.blockSignals(True)
        self.combo_active_group.clear()
        for gi, group in enumerate(self.groups):
            self.combo_active_group.addItem(group["title"], userData=gi)
        self.combo_active_group.setCurrentIndex(
            prev_idx if 0 <= prev_idx < len(self.groups) else len(self.groups) - 1)
        self.combo_active_group.blockSignals(False)

        self.tree.clear()
        self._items_by_path = {}
        total_orig = total_est = 0.0
        for gi, group in enumerate(self.groups):
            collapsed = gi in self._collapsed_groups
            if use_groups:
                item = QTreeWidgetItem([
                    GROUP_ICON_COLLAPSED if collapsed else GROUP_ICON,
                    f"{group['title']} ({len(group['images'])})", "", "", "", ""])
                item.setData(0, self.TYPE_ROLE, "group")
                item.setData(0, self.GROUP_ROLE, gi)
                font = item.font(1)
                font.setBold(True)
                item.setFont(1, font)
                item.setSizeHint(0, QSize(0, 32))
                self.tree.addTopLevelItem(item)
            for p in group["images"]:
                orig_mb, est_mb, w, h = estimate_size(p, max_w, max_h) \
                    if os.path.exists(p) else (0.0, 0.0, 0, 0)
                total_orig += orig_mb
                total_est += est_mb
                if use_groups and collapsed:
                    continue
                item = QTreeWidgetItem(["", Path(p).name, f"{w}×{h}" if w else "?",
                                        f"{orig_mb:.2f} MB", f"{est_mb:.2f} MB", "×"])
                item.setData(0, self.TYPE_ROLE, "image")
                item.setData(0, self.PATH_ROLE, p)
                item.setData(0, self.GROUP_ROLE, gi)
                item.setToolTip(1, p)
                item.setToolTip(5, "Remove from the list")
                item.setTextAlignment(5, Qt.AlignCenter)
                pm = self.thumbs.pixmap(p)
                item.setIcon(0, QIcon(pm) if pm is not None and not pm.isNull()
                             else self._placeholder)
                self.tree.addTopLevelItem(item)
                self._items_by_path[p] = item
                if p in selected:
                    item.setSelected(True)

        n = self.library.count()
        if use_groups:
            self.lbl_img_count.setText(f"{n} images in {len(self.groups)} groups")
        else:
            self.lbl_img_count.setText(f"{n} image{'s' if n != 1 else ''}")
        self.lbl_total_size.setText(
            f"Total: {total_orig:.2f} MB → {total_est:.2f} MB" if total_orig > 0 else "")
        self._on_settings_changed()

    def _on_thumb_ready(self, path):
        item = self._items_by_path.get(path)
        if item is not None:
            pm = self.thumbs.pixmap(path)
            if pm is not None and not pm.isNull():
                item.setIcon(0, QIcon(pm))

    def _select(self, path=None, group=None):
        self.tree.clearSelection()
        for i in range(self.tree.topLevelItemCount()):
            item = self.tree.topLevelItem(i)
            if (path is not None and item.data(0, self.PATH_ROLE) == path) or \
               (group is not None and item.data(0, self.TYPE_ROLE) == "group"
                    and item.data(0, self.GROUP_ROLE) == group):
                self.tree.setCurrentItem(item)
                return

    def _on_tree_click(self, item, col):
        tp = item.data(0, self.TYPE_ROLE)
        if tp == "group" and col <= 1:
            gi = item.data(0, self.GROUP_ROLE)
            self._collapsed_groups ^= {gi}
            self._rebuild_tree()
        elif tp == "image" and col == 5:
            self.library.remove([item.data(0, self.PATH_ROLE)])

    def _on_tree_context_menu(self, pos):
        item = self.tree.itemAt(pos)
        if not item:
            return
        tp = item.data(0, self.TYPE_ROLE)
        menu = QMenu(self)
        if tp == "group":
            gi = item.data(0, self.GROUP_ROLE)
            menu.addAction("Rename group", lambda: self._rename_group(gi))
            if len(self.groups) > 1:
                menu.addAction("Delete group", lambda: self._delete_group(gi))
            if gi > 0:
                menu.addAction("Move group up", lambda: self._move_group(gi, -1))
            if gi < len(self.groups) - 1:
                menu.addAction("Move group down", lambda: self._move_group(gi, 1))
        elif tp == "image":
            path = item.data(0, self.PATH_ROLE)
            gi = item.data(0, self.GROUP_ROLE)
            chosen = [i.data(0, self.PATH_ROLE) for i in self.tree.selectedItems()
                      if i.data(0, self.TYPE_ROLE) == "image"]
            if path not in chosen:
                chosen = [path]
            if self.cb_use_groups.isChecked() and len(self.groups) > 1:
                move_menu = menu.addMenu("Move to group...")
                for i, g in enumerate(self.groups):
                    if i != gi:
                        move_menu.addAction(
                            g["title"], lambda dst=i: self.library.move_to_group(chosen, dst))
            menu.addAction("Remove", lambda: self.library.remove(chosen))
        menu.exec_(self.tree.viewport().mapToGlobal(pos))

    # ── Images ────────────────────────────────────────────────────────────
    def _add_images(self):
        gi = self.combo_active_group.currentData() if self.cb_use_groups.isChecked() else 0
        start = self.settings.value("photos/last_dir", "") or ""
        paths, _ = QFileDialog.getOpenFileNames(self, "Select Images", start, IMAGE_FILTER)
        if not paths:
            return
        self.settings.setValue("photos/last_dir", str(Path(paths[0]).parent))
        gi = gi if gi is not None else 0
        self._collapsed_groups.discard(gi)
        self.library.add(paths, gi)

    def _remove_selected(self):
        images, groups = [], []
        for item in self.tree.selectedItems():
            tp = item.data(0, self.TYPE_ROLE)
            if tp == "image":
                images.append(item.data(0, self.PATH_ROLE))
            elif tp == "group" and self.cb_use_groups.isChecked():
                groups.append(item.data(0, self.GROUP_ROLE))
        if groups:
            desc = f"{len(groups)} group(s)" + (f" and {len(images)} image(s)" if images else "")
            if QMessageBox.question(self, "Remove", f"Remove {desc}?",
                                    QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
                return
        if images:
            self.library.remove(images)
        for gi in sorted(groups, reverse=True):
            self._delete_group_silently(gi)

    def _delete_group_silently(self, gi):
        if len(self.groups) > 1:
            self._collapsed_groups = {i - 1 if i > gi else i
                                      for i in self._collapsed_groups if i != gi}
            self.library.delete_group(gi)

    def _move_selected(self, direction):
        items = self.tree.selectedItems()
        if not items:
            return
        item = items[0]
        tp = item.data(0, self.TYPE_ROLE)
        if tp == "group" and self.cb_use_groups.isChecked():
            self._move_group(item.data(0, self.GROUP_ROLE), direction)
        elif tp == "image":
            path = item.data(0, self.PATH_ROLE)
            if self.library.move_image(path, direction):
                self._select(path=path)

    # ── Settings ──────────────────────────────────────────────────────────
    def _get_resize_px(self):
        def parse(combo):
            text = combo.currentText().strip()
            try:
                return int(text) if text and text.lower() != "auto" else None
            except ValueError:
                return None
        return parse(self.combo_px_w), parse(self.combo_px_h)

    def _on_resize_changed(self, *_):
        if self.library.count():
            self._rebuild_tree()

    def _on_settings_changed(self, *_):
        if not hasattr(self, "grid_preview"):
            return
        self.grid_preview.update_params(
            groups=self.groups,
            cols=self.spin_cols.value(),
            crop_ratio=CROP_PRESETS.get(self.combo_crop.currentText()),
            start_col=self.le_start_col.text().strip().upper() or "A",
            start_row=self.spin_start_row.value(),
            placement="in_cell" if self.combo_placement.currentIndex() == 1 else "over",
            use_groups=self.cb_use_groups.isChecked(),
        )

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

        px_w, px_h = self._get_resize_px()
        use_groups = self.cb_use_groups.isChecked()
        params = {
            "excel_path": file_path if self.rb_open.isChecked() else None,
            "save_path": file_path,
            "sheet_new": sheet_new,
            "sheet_name": sheet_name,
            "insert_after_name": insert_after_name,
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

        self.btn_insert.setEnabled(False)
        self.progress.setValue(0)
        self.worker = InsertWorker(params)
        self.worker.progress.connect(self.progress.setValue)
        self.worker.status.connect(self.lbl_status.setText)
        self.worker.finished.connect(self._on_finished)
        self.worker.start()

    def _on_finished(self, error):
        self.btn_insert.setEnabled(True)
        if error:
            self.lbl_status.setText(f"Error: {error}")
            QMessageBox.critical(self, "Error", error)
        else:
            self.progress.setValue(100)
            self.lbl_status.setText("Done!")
            InfoBar.success("Done", "Images inserted into the workbook.", duration=4000,
                            position=InfoBarPosition.BOTTOM, parent=self.window())

    # ── Theme / shutdown ──────────────────────────────────────────────────
    def refresh_theme_labels(self):
        color = "#f39c12" if isDarkTheme() else "#e67e22"
        self.lbl_format.setStyleSheet(f"color: {color}; padding: 2px 0;")

    def refresh_theme(self):
        self.refresh_theme_labels()
        self.grid_preview.update()

    def shutdown(self):
        if self.worker is not None and self.worker.isRunning():
            self.worker.wait(10000)
