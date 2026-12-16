"""The photos and their groups — one card shared by the document tabs.

Every tab that lays photos out (Excel, Word) shows this same card on the same
list, so groups made in one are there in the other.
"""

from __future__ import annotations

import os
from pathlib import Path

from PyQt5.QtCore import QByteArray, QMimeData, Qt, QSize, QUrl, pyqtSignal
from PyQt5.QtGui import QIcon
from PyQt5.QtWidgets import (
    QAbstractItemView, QFileDialog, QHBoxLayout, QHeaderView, QInputDialog, QMenu,
    QMessageBox, QSizePolicy, QTreeWidgetItem, QVBoxLayout, QWidget,
)

from qfluentwidgets import (
    BodyLabel, CaptionLabel, CheckBox, ComboBox, FluentIcon, PushButton, TreeWidget,
)

from app.core import imaging
from app.core.models import GROUP_ICON, GROUP_ICON_COLLAPSED
from app.ui.widgets import make_card, placeholder_icon

IMAGE_FILTER = "Images (*.jpg *.jpeg *.png *.bmp *.webp *.tif *.tiff);;All Files (*)"
PATHS_MIME = "application/x-image-manager-paths"     # the photos being dragged, one path per line


class PhotoTree(TreeWidget):
    """The list of photos; its rows can be dragged onto a document preview."""

    PATH_ROLE = Qt.UserRole + 2

    def mimeTypes(self):
        return [PATHS_MIME, "text/uri-list"]

    def mimeData(self, items):
        paths = [i.data(0, self.PATH_ROLE) for i in items if i.data(0, self.PATH_ROLE)]
        data = QMimeData()
        data.setData(PATHS_MIME, QByteArray("\n".join(paths).encode("utf-8")))
        data.setUrls([QUrl.fromLocalFile(p) for p in paths])
        return data


class GroupsPanel(QWidget):
    """``estimate(path)`` -> (file MB, MB once inserted, width, height) adds the
    "After" column; without it only the file size is shown."""

    changed = pyqtSignal()              # the list or the grouping was redrawn

    GROUP_ROLE = Qt.UserRole + 1
    PATH_ROLE = Qt.UserRole + 2
    TYPE_ROLE = Qt.UserRole + 3

    def __init__(self, library, thumbs, settings, estimate=None,
                 groups_label: str = "Use groups (headings)", parent=None):
        super().__init__(parent)
        self.library = library
        self.thumbs = thumbs
        self.settings = settings
        self._estimate = estimate
        self._collapsed_groups: set[int] = set()
        self._items_by_path: dict[str, QTreeWidgetItem] = {}
        self._placeholder = placeholder_icon(48)
        self._size_cache: dict[str, tuple] = {}
        self._build_ui(groups_label)
        self.library.changed.connect(self._rebuild_tree)
        self.thumbs.ready.connect(self._on_thumb_ready)
        self._rebuild_tree()

    @property
    def groups(self):
        return self.library.groups

    def refresh(self):
        """Redraw the list (the size estimates depend on the tab's settings)."""
        self._rebuild_tree()

    def _sizes(self, path) -> tuple:
        if not os.path.exists(path):
            return 0.0, 0.0, 0, 0
        if self._estimate is not None:
            return self._estimate(path)
        try:
            stamp = os.path.getmtime(path)
            cached = self._size_cache.get(path)
            if cached is None or cached[0] != stamp:
                cached = (stamp, os.path.getsize(path) / (1024 * 1024), *imaging.image_size(path))
                self._size_cache[path] = cached
            _stamp, mb, w, h = cached
            return mb, mb, w, h
        except Exception:
            return 0.0, 0.0, 0, 0

    def _build_ui(self, groups_label: str):
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        card, lay = make_card("Images")

        mode_row = QHBoxLayout()
        self.cb_use_groups = CheckBox(groups_label)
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

        self.tree = PhotoTree()
        self.tree.setDragEnabled(True)
        self.tree.setDragDropMode(QAbstractItemView.DragOnly)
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
        root.addWidget(card)
        self.tree.setColumnHidden(4, self._estimate is None)


    # ── Groups ────────────────────────────────────────────────────────────
    def _on_group_mode_toggled(self, enabled):
        if not enabled:
            self._collapsed_groups.clear()
        self.library.set_use_groups(enabled)        # comes back through library.changed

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
        use_groups = self.library.use_groups
        self.cb_use_groups.blockSignals(True)
        self.cb_use_groups.setChecked(use_groups)
        self.cb_use_groups.blockSignals(False)
        for w in (self.btn_add_group, self.lbl_active_group, self.combo_active_group):
            w.setVisible(use_groups)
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
                orig_mb, est_mb, w, h = self._sizes(p)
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
        if total_orig <= 0:
            self.lbl_total_size.setText("")
        elif self._estimate is None:
            self.lbl_total_size.setText(f"Total: {total_orig:.2f} MB")
        else:
            self.lbl_total_size.setText(f"Total: {total_orig:.2f} MB → {total_est:.2f} MB")
        self.changed.emit()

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
            if self.library.use_groups and len(self.groups) > 1:
                move_menu = menu.addMenu("Move to group...")
                for i, g in enumerate(self.groups):
                    if i != gi:
                        move_menu.addAction(
                            g["title"], lambda dst=i: self.library.move_to_group(chosen, dst))
            menu.addAction("Remove", lambda: self.library.remove(chosen))
        menu.exec_(self.tree.viewport().mapToGlobal(pos))

    # ── Images ────────────────────────────────────────────────────────────
    def _add_images(self):
        gi = self.combo_active_group.currentData() if self.library.use_groups else 0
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
            elif tp == "group" and self.library.use_groups:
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
        if tp == "group" and self.library.use_groups:
            self._move_group(item.data(0, self.GROUP_ROLE), direction)
        elif tp == "image":
            path = item.data(0, self.PATH_ROLE)
            if self.library.move_image(path, direction):
                self._select(path=path)
