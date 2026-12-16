"""Word tab — lays the shared photo list out on the pages of a document."""

from __future__ import annotations

import os
from pathlib import Path

import queue

from PyQt5.QtCore import Qt, QThread, QTimer, pyqtSignal
from PyQt5.QtGui import QImage, QPixmap
from PyQt5.QtWidgets import (
    QButtonGroup, QFileDialog, QGridLayout, QHBoxLayout, QMessageBox, QSplitter,
    QVBoxLayout, QWidget,
)

from qfluentwidgets import (
    BodyLabel, CaptionLabel, CheckBox, ComboBox, DoubleSpinBox, FluentIcon, InfoBar,
    InfoBarPosition, LineEdit, PrimaryPushButton, ProgressBar, PushButton,
    RadioButton, SpinBox, StrongBodyLabel, TransparentToolButton,
)

from app.core import doc_convert, doc_render, imaging
from app.core.doc_layout import CAPTIONS, plan_document
from app.core.word_writer import WordWorker, document_bytes, read_page_setup
from app.ui.groups_panel import GroupsPanel
from app.ui.page_preview import PagePreview
from app.ui.widgets import make_card, settings_column

SIZES_IN_FILE = [("Up to 1600 px", 1600), ("Up to 1200 px", 1200), ("Up to 2400 px", 2400),
                 ("Original size", None)]
PREVIEW_PX = 700            # photos inside the preview document: light, the layout is the same


class ConvertWorker(QThread):
    """Converts an old-format document to .docx without freezing the window."""

    done = pyqtSignal(str, str)         # new path, error ("" when it worked)

    def __init__(self, path: str):
        super().__init__()
        self.path = path

    def run(self):
        try:
            self.done.emit(doc_convert.convert_to_docx(self.path), "")
        except Exception as e:
            self.done.emit("", str(e) or type(e).__name__)


class DocRenderWorker(QThread):
    """Builds the document for the current settings and draws its pages, off
    the UI thread. Only the newest request matters."""

    drawn = pyqtSignal(int, object)     # token, {"sizes", "images", "cells", "plan", "plan_page"}
    failed = pyqtSignal(int, str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._jobs: queue.Queue = queue.Queue()
        self._last = None               # (params key, RenderedDoc, plan): redraw sharper without rebuilding

    def request(self, token: int, params: dict, dpi: float):
        self._jobs.put((token, params, dpi))

    def run(self):
        while True:
            job = self._jobs.get()
            while job is not None and not self._jobs.empty():       # skip stale requests
                job = self._jobs.get()
            if job is None:
                return
            token, params, dpi = job
            try:
                key = repr(sorted((k, repr(v)) for k, v in params.items()))
                if self._last is None or self._last[0] != key:
                    data, plan = document_bytes(dict(params, max_px=PREVIEW_PX))
                    self._last = (key, doc_render.RenderedDoc(data, plan.inserted, plan.anchored), plan)
                _key, shown, plan = self._last
                images = [QImage.fromData(shown.page_png(i, dpi)) for i in range(shown.page_count)]
                self.drawn.emit(token, {
                    "sizes": shown.pages, "images": images, "cells": shown.cells, "plan": plan,
                    "paragraphs": shown.paragraphs, "placed": shown.placed,
                    "plan_page": shown.page_count - plan.pages if plan.photos else shown.page_count,
                })
            except Exception as e:
                self.failed.emit(token, str(e) or type(e).__name__)

    def stop(self):
        self._jobs.put(None)
        self.wait(5000)


class WordTab(QWidget):
    photos_done = pyqtSignal(int)       # so many photos were put into a document just now

    def __init__(self, library, thumbs, settings, parent=None):
        super().__init__(parent)
        self.library = library
        self.thumbs = thumbs
        self.settings = settings
        self._doc_setup: dict | None = None     # page of the existing document, if one is chosen
        self._info_cache: dict[str, tuple] = {}
        self._placements: dict[tuple, str] = {}     # (table, row, col) of the document -> photo
        self._under: dict[int, list[str]] = {}      # a paragraph of the document -> photos under it
        self._paragraphs: list = []
        self._last_cell: tuple | None = None        # where a photo was put last (for Fill down)
        self._cells: list = []
        self._cell_w: dict[tuple, float] = {}       # width of each cell on the drawn page
        self._token = 0
        self.worker = None
        self._live = doc_render.available()
        self._renderer = DocRenderWorker(self) if self._live else None
        if self._renderer is not None:
            self._renderer.drawn.connect(self._on_drawn)
            self._renderer.failed.connect(self._on_draw_failed)
            self._renderer.start()
        self._draw_timer = QTimer(self)
        self._draw_timer.setSingleShot(True)
        self._draw_timer.setInterval(150)
        self._draw_timer.timeout.connect(self._request_draw)
        self._build_ui()
        self.panel.changed.connect(self._on_library_changed)
        self._on_file_mode_changed()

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
                                 groups_label="Use groups (a heading before each)")
        left.addWidget(self.panel)
        self._build_preview_card(left)
        left.setStretchFactor(0, 1)
        left.setStretchFactor(1, 2)
        left.setSizes([280, 500])
        body.addWidget(left, 1)

        scroll, col = settings_column()
        self._build_file_card(col)
        self._build_page_card(col)
        self._build_layout_card(col)
        self._build_text_card(col)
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
        self.btn_create = PrimaryPushButton(FluentIcon.ACCEPT, "Create Document")
        self.btn_create.setMinimumHeight(36)
        self.btn_create.clicked.connect(self._do_create)
        action_row.addWidget(self.btn_create)
        root.addLayout(action_row)

    def _build_preview_card(self, parent):
        card, lay = make_card()
        head = QHBoxLayout()
        head.addWidget(StrongBodyLabel("Page preview"))
        self.lbl_preview_info = CaptionLabel("")
        head.addWidget(self.lbl_preview_info, 1)
        self.btn_zoom_out = TransparentToolButton(FluentIcon.ZOOM_OUT)
        self.btn_zoom_in = TransparentToolButton(FluentIcon.ZOOM_IN)
        self.lbl_zoom = CaptionLabel("Fit")
        self.lbl_zoom.setMinimumWidth(38)
        self.lbl_zoom.setAlignment(Qt.AlignCenter)
        for b in (self.btn_zoom_out, self.btn_zoom_in):
            b.setFixedSize(28, 28)
        self.btn_zoom_out.setToolTip("Zoom out (Ctrl + wheel)")
        self.btn_zoom_in.setToolTip("Zoom in (Ctrl + wheel)")
        head.addWidget(self.btn_zoom_out)
        head.addWidget(self.lbl_zoom)
        head.addWidget(self.btn_zoom_in)
        lay.addLayout(head)

        self.btn_fill_down = PushButton(FluentIcon.DOWN, "Fill down")
        self.btn_fill_down.setToolTip(
            "Put the next photos of the list into the cells below the last one you filled")
        self.btn_fill_down.clicked.connect(self._fill_down)
        self.btn_fill_down.setEnabled(False)
        head.insertWidget(2, self.btn_fill_down)

        self.page_preview = PagePreview(self.thumbs)
        self.page_preview.setToolTip(
            "Drag photos from the list onto a table cell to put them there,\n"
            "or onto a line of text: a table for them is made under it.\n"
            "Drop a photo on another one to swap them.\n"
            "Right-click a photo you have placed to take it out.")
        self.page_preview.photos_swapped.connect(self.library.swap)
        self.page_preview.photos_dropped.connect(self._on_photos_dropped)
        self.page_preview.cell_photo_moved.connect(self._on_cell_photo_moved)
        self.page_preview.cell_photo_removed.connect(self._on_cell_photo_removed)
        self.page_preview.photos_dropped_under.connect(self._on_photos_dropped_under)
        self.page_preview.under_photo_removed.connect(self._on_under_photo_removed)
        self.page_preview.under_photos_swapped.connect(self._on_under_photos_swapped)
        self.page_preview.scale_changed.connect(self._draw_timer.start)
        self.btn_zoom_out.clicked.connect(lambda: self.page_preview.step_zoom(-1))
        self.btn_zoom_in.clicked.connect(lambda: self.page_preview.step_zoom(1))
        self.page_preview.zoom_changed.connect(
            lambda z: self.lbl_zoom.setText("Fit" if z == 1.0 else f"{round(z * 100)}%"))
        lay.addWidget(self.page_preview, 1)
        parent.addWidget(card)

    def _build_file_card(self, parent):
        card, lay = make_card("Word File")
        row = QHBoxLayout()
        self.rb_new = RadioButton("Create new")
        self.rb_open = RadioButton("Add to existing")
        self.rb_new.setChecked(True)
        group = QButtonGroup(self)
        for rb in (self.rb_new, self.rb_open):
            group.addButton(rb)
            row.addWidget(rb)
        row.addStretch()
        lay.addLayout(row)

        row = QHBoxLayout()
        self.le_file = LineEdit()
        self.le_file.setPlaceholderText("Path to .docx file")
        self.btn_browse = PushButton(FluentIcon.FOLDER, "Save as...")
        self.btn_browse.clicked.connect(self._browse_file)
        row.addWidget(self.le_file, 1)
        row.addWidget(self.btn_browse)
        lay.addLayout(row)

        self.lbl_file_note = CaptionLabel("")
        self.lbl_file_note.setWordWrap(True)
        lay.addWidget(self.lbl_file_note)
        self.btn_convert = PushButton(FluentIcon.SYNC, "Convert a copy to .docx")
        self.btn_convert.setToolTip("Makes a .docx copy next to the file; the original is not changed")
        self.btn_convert.clicked.connect(self._convert_old_document)
        self.btn_convert.hide()
        lay.addWidget(self.btn_convert)
        self.rb_new.toggled.connect(self._on_file_mode_changed)
        self.le_file.editingFinished.connect(self._on_file_mode_changed)
        parent.addWidget(card)

    def _build_page_card(self, parent):
        card, lay = make_card("Page")
        g = QGridLayout()
        g.setContentsMargins(0, 0, 0, 0)
        g.setHorizontalSpacing(8)
        g.setVerticalSpacing(4)
        g.addWidget(BodyLabel("Size:"), 0, 0)
        self.combo_page = ComboBox()
        self.combo_page.addItems(["A4", "Letter"])
        g.addWidget(self.combo_page, 0, 1)
        g.addWidget(BodyLabel("Turn:"), 0, 2)
        self.combo_orient = ComboBox()
        self.combo_orient.addItems(["Portrait", "Landscape"])
        g.addWidget(self.combo_orient, 0, 3)
        g.addWidget(BodyLabel("Margins:"), 1, 0)
        self.spin_margin = DoubleSpinBox()
        self.spin_margin.setRange(0.5, 5.0)
        self.spin_margin.setSingleStep(0.25)
        self.spin_margin.setDecimals(2)
        self.spin_margin.setValue(2.0)
        self.spin_margin.setSuffix(" cm")
        g.addWidget(self.spin_margin, 1, 1)
        g.setColumnStretch(1, 1)
        g.setColumnStretch(3, 1)
        lay.addLayout(g)
        self.page_controls = (self.combo_page, self.combo_orient, self.spin_margin)
        self.combo_page.currentIndexChanged.connect(self._on_settings_changed)
        self.combo_orient.currentIndexChanged.connect(self._on_settings_changed)
        self.spin_margin.valueChanged.connect(self._on_settings_changed)
        parent.addWidget(card)

    def _build_layout_card(self, parent):
        card, lay = make_card("Photos on a page")
        g = QGridLayout()
        g.setContentsMargins(0, 0, 0, 0)
        g.setHorizontalSpacing(8)
        g.setVerticalSpacing(4)
        g.addWidget(BodyLabel("Columns:"), 0, 0)
        self.spin_cols = SpinBox()
        self.spin_cols.setRange(1, 6)
        self.spin_cols.setValue(2)
        g.addWidget(self.spin_cols, 0, 1)
        g.addWidget(BodyLabel("Rows:"), 0, 2)
        self.spin_rows = SpinBox()
        self.spin_rows.setRange(1, 8)
        self.spin_rows.setValue(3)
        g.addWidget(self.spin_rows, 0, 3)
        g.addWidget(BodyLabel("Fit:"), 1, 0)
        self.combo_fit = ComboBox()
        self.combo_fit.addItems(["Keep the whole photo", "Crop to fill the frame"])
        g.addWidget(self.combo_fit, 1, 1, 1, 3)
        g.addWidget(BodyLabel("In file:"), 2, 0)
        self.combo_size = ComboBox()
        for label, px in SIZES_IN_FILE:
            self.combo_size.addItem(label, userData=px)
        self.combo_size.setToolTip("How large the photos are stored in the document; "
                                   "smaller keeps the file light")
        g.addWidget(self.combo_size, 2, 1, 1, 3)
        g.setColumnStretch(1, 1)
        g.setColumnStretch(3, 1)
        lay.addLayout(g)
        self.cb_grid = CheckBox("Lay out the photos not placed in the document on new pages")
        self.cb_grid.setChecked(True)
        self.cb_grid.toggled.connect(self._on_settings_changed)
        lay.addWidget(self.cb_grid)
        self.cb_borders = CheckBox("Lines around the cells of tables made for photos")
        self.cb_borders.setToolTip("When photos are dropped onto a line of text, a table is made "
                                   "under it: with this on, its cells are outlined")
        self.cb_borders.setChecked(True)
        self.cb_borders.toggled.connect(self._on_settings_changed)
        lay.addWidget(self.cb_borders)
        self.spin_cols.valueChanged.connect(self._on_settings_changed)
        self.spin_rows.valueChanged.connect(self._on_settings_changed)
        self.combo_fit.currentIndexChanged.connect(self._on_settings_changed)
        parent.addWidget(card)

    def _build_text_card(self, parent):
        card, lay = make_card("Text")
        g = QGridLayout()
        g.setContentsMargins(0, 0, 0, 0)
        g.setHorizontalSpacing(8)
        g.setVerticalSpacing(4)
        g.addWidget(BodyLabel("Title:"), 0, 0)
        self.le_title = LineEdit()
        self.le_title.setPlaceholderText("Optional, on the first page")
        g.addWidget(self.le_title, 0, 1, 1, 3)
        g.addWidget(BodyLabel("Captions:"), 1, 0)
        self.combo_caption = ComboBox()
        for label, key in CAPTIONS:
            self.combo_caption.addItem(label, userData=key)
        self.combo_caption.setCurrentIndex(1)
        g.addWidget(self.combo_caption, 1, 1)
        g.addWidget(BodyLabel("Size:"), 1, 2)
        self.spin_caption = SpinBox()
        self.spin_caption.setRange(6, 16)
        self.spin_caption.setValue(9)
        self.spin_caption.setSuffix(" pt")
        g.addWidget(self.spin_caption, 1, 3)
        g.setColumnStretch(1, 1)
        lay.addLayout(g)
        self.le_title.textChanged.connect(self._on_settings_changed)
        self.combo_caption.currentIndexChanged.connect(self._on_settings_changed)
        self.spin_caption.valueChanged.connect(self._on_settings_changed)
        parent.addWidget(card)

    # ── The file ──────────────────────────────────────────────────────────
    def _on_file_mode_changed(self, *_):
        existing = self.rb_open.isChecked()
        self.btn_browse.setText("Browse..." if existing else "Save as...")
        self.btn_create.setText("Add to Document" if existing else "Create Document")
        source = (existing, self.le_file.text().strip())
        if source != getattr(self, "_source", None):    # another document: its cells are others
            self._source = source
            self._placements.clear()
            self._under.clear()
            self._cell_w.clear()
            self._cells = []
            self._paragraphs = []
            self._last_cell = None
        self._doc_setup = None
        note = ""
        path = self.le_file.text().strip()
        can_convert = False
        if existing and path:
            try:
                self._doc_setup = read_page_setup(path)
                note = ("Drag photos from the list onto the cells of its tables or onto a line "
                        "of text. The rest go on new pages at the end. The file is saved back.")
            except doc_convert.NotADocx as e:
                note = str(e)
                if e.kind in ("doc", "rtf"):
                    how = doc_convert.converters()
                    can_convert = bool(how)
                    if how:
                        program = doc_convert.PROGRAM_NAMES[how[0]]
                        note += (f" Press the button below: {program} on this computer will make "
                                 "a .docx copy next to it. The original is not changed.")
                    else:
                        note += (" Open it in Word, Pages or LibreOffice, save it as "
                                 "“Word Document (.docx)”, then choose that file here.")
            except Exception as e:
                note = f"This document could not be read: {e}"
        elif existing:
            note = "Choose a .docx file: the photos are added on new pages at its end."
        self.btn_convert.setVisible(can_convert)
        self.lbl_file_note.setText(note)
        self.lbl_file_note.setVisible(bool(note))
        for control in self.page_controls:
            control.setEnabled(self._doc_setup is None)
        self._on_settings_changed()

    def _convert_old_document(self):
        path = self.le_file.text().strip()
        self.btn_convert.setEnabled(False)
        self.lbl_status.setText("Converting the document...")
        self._converter = ConvertWorker(path)
        self._converter.done.connect(self._on_converted)
        self._converter.start()

    def _on_converted(self, new_path, error):
        self.btn_convert.setEnabled(True)
        if error:
            self.lbl_status.setText("The document was not converted.")
            QMessageBox.warning(self, "Not converted", error)
            return
        self.lbl_status.setText(f"Converted: {Path(new_path).name}")
        self.le_file.setText(new_path)
        self._on_file_mode_changed()

    def _browse_file(self):
        start = self.settings.value("word/last_dir", "") or ""
        if self.rb_open.isChecked():
            path, _ = QFileDialog.getOpenFileName(self, "Open Word document", start,
                                                  "Word documents (*.docx)")
        else:
            path, _ = QFileDialog.getSaveFileName(
                self, "Save Word document as", os.path.join(start, "photos.docx"),
                "Word documents (*.docx)")
        if path:
            self.settings.setValue("word/last_dir", str(Path(path).parent))
            self.le_file.setText(path)
            self._on_file_mode_changed()

    # ── Settings → plan ───────────────────────────────────────────────────
    def _info(self, path) -> tuple:
        """(width, height, date taken) of a photo, read once per file version."""
        try:
            stamp = os.path.getmtime(path)
            cached = self._info_cache.get(path)
            if cached is None or cached[0] != stamp:
                cached = (stamp, *imaging.image_size(path), imaging.date_taken(path))
                self._info_cache[path] = cached
            return cached[1], cached[2], cached[3]
        except Exception:
            return 4, 3, None

    def _grid_groups(self) -> list[dict]:
        """The photos for the new pages: the list without those placed in the
        document itself."""
        if not self.cb_grid.isChecked():
            return [{"title": "", "images": []}]
        placed = self._placed_paths()
        return [{"title": g["title"], "images": [p for p in g["images"] if p not in placed]}
                for g in self.library.snapshot()]

    def _placed_paths(self) -> set:
        """Photos that have a place in the document: in a cell or under a paragraph."""
        return set(self._placements.values()) | {p for paths in self._under.values() for p in paths}

    def _take_out(self, path):
        """A photo is in one place only: clear it from wherever it is."""
        for key in [k for k, v in self._placements.items() if v == path]:
            del self._placements[key]
        for para in list(self._under):
            self._under[para] = [p for p in self._under[para] if p != path]
            if not self._under[para]:
                del self._under[para]

    def params(self) -> dict:
        existing = self.rb_open.isChecked() and self._doc_setup is not None
        p = {
            "page": self.combo_page.currentText(),
            "landscape": self.combo_orient.currentIndex() == 1,
            "margin_cm": self.spin_margin.value(),
            "cols": self.spin_cols.value(),
            "rows": self.spin_rows.value(),
            "fill": self.combo_fit.currentIndex() == 1,
            "caption": self.combo_caption.currentData() or "none",
            "caption_pt": self.spin_caption.value(),
            "title": self.le_title.text().strip(),
            "use_groups": self.library.use_groups,
            "groups": self._grid_groups(),
            "max_px": self.combo_size.currentData(),
            "doc_path": self.le_file.text().strip() if existing else None,
            "placements": [{"table": t, "row": r, "col": c, "path": path,
                            "cell_w": self._cell_w.get((t, r, c))}
                           for (t, r, c), path in sorted(self._placements.items())],
            "after": [{"para": para, "paths": list(paths)}
                      for para, paths in sorted(self._under.items()) if paths] if existing else [],
            "table_borders": self.cb_borders.isChecked(),
        }
        p["first_number"] = sum(len(block["paths"]) for block in p["after"]) + 1
        if self._doc_setup:
            p.update(self._doc_setup)
        return p

    def _on_library_changed(self):
        known = set(self.library.paths())       # photos taken off the list leave their places
        self._placements = {k: v for k, v in self._placements.items() if v in known}
        self._under = {para: kept for para, paths in self._under.items()
                       if (kept := [p for p in paths if p in known])}
        self._on_settings_changed()

    def _on_settings_changed(self, *_):
        if not hasattr(self, "page_preview") or not hasattr(self, "combo_caption"):
            return
        p = self.params()
        plan = plan_document(p, lambda path: self._info(path)[:2], lambda path: self._info(path)[2])
        self._plan = plan
        if self._live:
            self._draw_timer.start()            # the real pages follow in a moment
        else:
            self.page_preview.set_plan(plan, "New page" if p["doc_path"] else "Page")
        self._update_info(plan, None)

    def _update_info(self, plan, pages):
        n, in_cells = len(plan.photos), len(self._placements)
        under = sum(len(paths) for paths in self._under.values())
        if not n and not in_cells and not under:
            text = ("Drag photos from the list onto a table cell or a line of text"
                    if self._cells or self._paragraphs else "Add photos on the Photos tab")
        else:
            parts = []
            if in_cells:
                parts.append(f"{in_cells} in cells")
            if under:
                parts.append(f"{under} under text")
            if n:
                parts.append(f"{n} on {plan.pages} new page{'s' if plan.pages != 1 else ''}")
            if pages is not None:
                parts.append(f"{pages} page{'s' if pages != 1 else ''} in all")
            text = " · ".join(parts)
        if not self._live:
            text += " · the document itself is not shown (the drawing engine is missing)"
        self.lbl_preview_info.setText(text)
        self.btn_fill_down.setEnabled(bool(self._free_below()) and bool(self._next_photos()))

    # ── The drawn document ────────────────────────────────────────────────
    def _request_draw(self):
        if self._renderer is None:
            return
        self._token += 1
        self._renderer.request(self._token, self.params(), self.page_preview.wanted_dpi())

    def _on_drawn(self, token, result):
        if token != self._token:
            return
        self._cells = result["cells"]
        for cell in self._cells:
            self._cell_w.setdefault(cell.key, cell.rect[2])
        self._paragraphs = result["paragraphs"]
        images = [QPixmap.fromImage(image) for image in result["images"]]
        under = [(photo.page, photo.rect, self._under[photo.para][photo.order])
                 for photo in result["placed"]
                 if photo.order < len(self._under.get(photo.para, ()))]
        self.page_preview.set_document(result["sizes"], images, result["cells"], self._placements,
                                       result["plan"], result["plan_page"], self._paragraphs, under)
        self._update_info(result["plan"], len(images))

    def _on_draw_failed(self, token, message):
        if token != self._token:
            return
        self.page_preview.set_plan(getattr(self, "_plan", None), "Page")
        self.lbl_preview_info.setText(f"The document could not be drawn: {message}")

    # ── Photos in the cells of the document ───────────────────────────────
    def _cell_is_free(self, key) -> bool:
        return key not in self._placements

    def _on_photos_dropped(self, paths, key):
        """The first photo goes into the cell it was dropped on, the next ones
        into the free cells below it in the same column."""
        table, row, col = key
        column = sorted(c.key for c in self._cells if c.table == table and c.col == col and c.row >= row)
        for path in paths:
            self._take_out(path)
        targets = [key] + [k for k in column if k != key and self._cell_is_free(k)]
        for path, target in zip(paths, targets):
            self._placements[target] = path
            self._last_cell = target
        self._on_settings_changed()

    def _on_cell_photo_moved(self, source, target):
        if source not in self._placements:
            return
        moved = self._placements.pop(source)
        swapped = self._placements.get(target)
        self._placements[target] = moved
        if swapped is not None:
            self._placements[source] = swapped      # the two photos change places
        self._last_cell = target
        self._on_settings_changed()

    def _on_photos_dropped_under(self, paths, para):
        """Photos dropped onto a line of text: they join those already under it."""
        for path in paths:
            self._take_out(path)
        self._under.setdefault(para, []).extend(paths)
        self._on_settings_changed()

    def _on_under_photo_removed(self, path):
        self._take_out(path)
        self._on_settings_changed()

    def _on_under_photos_swapped(self, a, b):
        spots = {path: (para, i) for para, paths in self._under.items() for i, path in enumerate(paths)}
        if a in spots and b in spots:
            (pa, ia), (pb, ib) = spots[a], spots[b]
            self._under[pa][ia], self._under[pb][ib] = b, a
            self._on_settings_changed()

    def _on_cell_photo_removed(self, key):
        self._placements.pop(key, None)
        if self._last_cell == key:
            self._last_cell = None
        self._on_settings_changed()

    def _next_photos(self) -> list[str]:
        """Photos of the list not yet in a cell, starting after the last placed one."""
        paths = self.library.paths()
        placed = self._placed_paths()
        last = self._placements.get(self._last_cell) if self._last_cell else None
        start = paths.index(last) + 1 if last in paths else 0
        return [p for p in paths[start:] + paths[:start] if p not in placed]

    def _free_below(self) -> list[tuple]:
        """Free cells under the last filled one, in its column."""
        if self._last_cell is None:
            return []
        table, row, col = self._last_cell
        return sorted(c.key for c in self._cells
                      if c.table == table and c.col == col and c.row > row and self._cell_is_free(c.key))

    def _fill_down(self):
        for path, target in zip(self._next_photos(), self._free_below()):
            self._placements[target] = path
            self._last_cell = target
        self._on_settings_changed()

    # ── Create ────────────────────────────────────────────────────────────
    def _do_create(self):
        path = self.le_file.text().strip()
        existing = self.rb_open.isChecked()
        if not path:
            QMessageBox.warning(self, "Error", "Choose the Word file first.")
            return
        if not path.lower().endswith(".docx"):
            if existing:
                QMessageBox.warning(self, "Error", "Only .docx files are supported. "
                                    "Old .doc files must be re-saved as .docx first.")
                return
            path += ".docx"
            self.le_file.setText(path)
        if existing and self._doc_setup is None:
            QMessageBox.warning(self, "Error", "Choose an existing .docx document.")
            return
        if not self.library.count():
            QMessageBox.warning(self, "Error", "No images to insert. Add them on the Photos tab.")
            return
        if not self._placements and not self._under and not any(g["images"] for g in self._grid_groups()):
            QMessageBox.warning(self, "Error", "Nothing to add yet: drag photos onto the cells or the "
                                "text of the document, or turn the new pages on.")
            return
        missing = [p for p in self.library.paths() if not os.path.exists(p)]
        if missing:
            QMessageBox.warning(
                self, "Error", f"{len(missing)} file(s) from the list no longer exist, "
                f"for example:\n{missing[0]}\n\nRemove them from the list and try again.")
            return

        params = self.params()
        params.update(doc_path=path if existing else None, save_path=path)
        self._count = len(self._placements) + sum(len(g["images"]) for g in params["groups"]) \
            + sum(len(paths) for paths in self._under.values())
        self.btn_create.setEnabled(False)
        self.progress.setValue(0)
        self.worker = WordWorker(params)
        self.worker.progress.connect(self.progress.setValue)
        self.worker.status.connect(self.lbl_status.setText)
        self.worker.finished.connect(self._on_finished)
        self.worker.start()

    def _on_finished(self, error):
        self.btn_create.setEnabled(True)
        if error:
            self.lbl_status.setText(f"Error: {error}")
            QMessageBox.critical(
                self, "Error", f"{error}\n\nIf the document is open in Word, close it and try again.")
            return
        self.progress.setValue(100)
        self.lbl_status.setText("Done!")
        self.photos_done.emit(self._count)
        if self.rb_open.isChecked():        # the photos are in the file now: start from it afresh
            self._placements.clear()
            self._under.clear()
            self._last_cell = None
            self._on_file_mode_changed()
        InfoBar.success("Done", "The photos are in the document.", duration=4000,
                        position=InfoBarPosition.BOTTOM, parent=self.window())

    # ── Theme / shutdown ──────────────────────────────────────────────────
    def refresh_theme(self):
        self.page_preview.viewport().update()

    def shutdown(self):
        if self.worker is not None and self.worker.isRunning():
            self.worker.wait(10000)
        if self._renderer is not None:
            self._renderer.stop()
        converter = getattr(self, "_converter", None)
        if converter is not None and converter.isRunning():
            converter.wait(60000)
