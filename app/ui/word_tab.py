"""Word tab — lays the shared photo list out on the pages of a document."""

from __future__ import annotations

import os
import queue
import shutil
import tempfile
from pathlib import Path

from PyQt5.QtCore import Qt, QThread, QTimer, pyqtSignal
from PyQt5.QtGui import QImage, QPixmap
from PyQt5.QtWidgets import (
    QButtonGroup, QDialog, QFileDialog, QGridLayout, QHBoxLayout, QLabel, QMessageBox,
    QSplitter, QVBoxLayout, QWidget,
)

from qfluentwidgets import (
    BodyLabel, CaptionLabel, CheckBox, ComboBox, DoubleSpinBox, FluentIcon, InfoBar,
    InfoBarPosition, LineEdit, PrimaryPushButton, ProgressBar, PushButton,
    RadioButton, SpinBox, StrongBodyLabel, TransparentToolButton,
)

from app.core import doc_convert, doc_render, imaging
from app.core.doc_layout import BLOCK_COLS, CAPTIONS, plan_document
from app.core.word_writer import (
    MIN_IN_CELL, WordWorker, document_bytes, read_page_setup, take_out_pictures, weight_in_file,
)
from app.ui.groups_panel import GroupsPanel
from app.ui.page_preview import PagePreview, weight_text
from app.ui.widgets import make_card, settings_column

SIZES_IN_FILE = [("Up to 1600 px", 1600), ("Up to 1200 px", 1200), ("Up to 2400 px", 2400),
                 ("Original size", None)]
PREVIEW_PX = 700            # photos inside the preview document: light, the layout is the same
FAR_DPI = 40.0              # pages that are not on the screen are drawn this small


class PhotoDialog(QDialog):
    """One photo, large. A click or Esc closes it."""

    def __init__(self, path: str, parent=None):
        super().__init__(parent)
        self.setWindowTitle(Path(path).name)
        self.setModal(True)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(8, 8, 8, 8)
        label = QLabel()
        label.setAlignment(Qt.AlignCenter)
        room = parent.window().size() if parent is not None else None
        side = max(480, int(min(room.width(), room.height()) * 0.85)) if room is not None else 900
        try:
            img, _info = imaging.open_image(path, max_side=side)
            img = img.convert("RGB")
            image = QImage(img.tobytes(), img.width, img.height, img.width * 3, QImage.Format_RGB888)
            label.setPixmap(QPixmap.fromImage(image.copy()))
        except Exception as e:
            label.setText(f"This photo could not be opened: {e}")
        lay.addWidget(label)

    def mousePressEvent(self, _event):
        self.accept()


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


def build_and_draw(params: dict):
    """The document for ``params`` and its drawn pages: (final params,
    RenderedDoc, plan).

    A photo set to fit its cell must not make the cell taller. How tall the
    text and the padding in a cell are is known only roughly beforehand, so
    the page is measured: where a cell came out taller than it was, the photo
    in it is cut down by that much ("trim") and the document is built again;
    one already as small as it gets is trimmed out of the line altogether (it
    then lies over the cell). The trims are in the final params, so the saved
    file is the same."""
    for _attempt in range(4):
        data, plan = document_bytes(params)
        shown = doc_render.RenderedDoc.of(data, plan)
        heights = shown.cell_heights()
        wanted = {(pl["table"], pl["row"], pl["col"]): pl for pl in params.get("placements") or ()}
        grown = {}
        for item in plan.in_cells:
            place = wanted.get(tuple(item["key"]))
            if place is None or not item["limited"] or item["wrap"] != "inline" or not place.get("cell_h"):
                continue
            tall = heights.get(tuple(item["key"]), 0.0)
            over = tall - float(place["cell_h"])
            # the photo is what made it taller only if it reaches to the bottom of the cell
            if over > 0.75 and tall - item["h"] - float(place.get("used") or 0.0) < 14.0:
                grown[tuple(item["key"])] = over + 0.5 if item["h"] > MIN_IN_CELL + 0.5 \
                    else float(place["cell_h"])
        if not grown:
            break
        params = dict(params, placements=[
            dict(pl, trim=float(pl.get("trim") or 0.0) + grown.get((pl["table"], pl["row"], pl["col"]), 0.0))
            for pl in params["placements"]])
    return params, shown, plan


def _key(params: dict) -> str:
    """What a drawing was made from: the settings, and the document as it is
    on the disk now — saving into it, or undoing that, changes the file but
    not its name."""
    stamp = None
    if params.get("doc_path"):
        try:
            info = os.stat(params["doc_path"])
            stamp = (info.st_mtime_ns, info.st_size)
        except OSError:
            pass
    return repr((sorted((k, repr(v)) for k, v in params.items()), stamp))


class DocRenderWorker(QThread):
    """Builds the document for the current settings and draws its pages, off
    the UI thread. Only the newest request matters."""

    drawn = pyqtSignal(int, object)     # token, what PagePreview.set_document needs
    failed = pyqtSignal(int, str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._jobs: queue.Queue = queue.Queue()
        self._last = None               # (params keys, RenderedDoc, plan, trims): redraw sharper without rebuilding
        self._builds = 0                # how many documents were built: tells one drawing from another

    def request(self, token: int, params: dict, dpi: float, visible=None):
        """``visible``: the pages on the screen. They are drawn at ``dpi``, the
        others small — nobody looks at those until they are scrolled to, and
        drawing every page sharp took as long as laying the document out."""
        self._jobs.put((token, params, dpi, visible))

    def run(self):
        while True:
            job = self._jobs.get()
            while job is not None and not self._jobs.empty():       # skip stale requests
                job = self._jobs.get()
            if job is None:
                return
            token, params, dpi, visible = job
            try:
                # light photos for the drawing: how large they are stored changes nothing on the page
                params = dict(params, max_px=PREVIEW_PX, photo_px={})
                if self._last is None or _key(params) not in self._last[0]:
                    self._builds += 1
                    final, shown, plan = build_and_draw(params)
                    trims = {(pl["table"], pl["row"], pl["col"]): pl["trim"]
                             for pl in final.get("placements") or () if pl.get("trim")}
                    self._last = ({_key(params), _key(final)}, shown, plan, trims)
                _keys, shown, plan, trims = self._last
                sharp = set(range(shown.page_count)) if visible is None else set(visible)
                images = [QImage.fromData(shown.page_png(i, dpi if i in sharp else FAR_DPI))
                          for i in range(shown.page_count)]
                self.drawn.emit(token, {
                    "build": self._builds, "sharp": sharp, "dpi": dpi,
                    "sizes": shown.pages, "images": images, "cells": shown.cells, "plan": plan,
                    "paragraphs": shown.paragraphs, "placed": shown.placed,
                    "cell_photos": shown.cell_photos, "block_frames": shown.block_frames,
                    "existing": shown.existing, "pictures": plan.pictures,
                    "cell_heights": shown.cell_heights(), "trims": trims,
                    "plan_page": shown.page_count - plan.pages if plan.photos else shown.page_count,
                })
            except Exception as e:
                self.failed.emit(token, str(e) or type(e).__name__)

    def stop(self):
        self._jobs.put(None)
        self.wait(5000)


class WeightWorker(QThread):
    """Finds out what each photo will weigh in the file, off the UI thread:
    the photo has to be made as it goes into the document to know."""

    weighed = pyqtSignal(str, int, int)     # photo, stored size in px (0: as it is), bytes

    def __init__(self, parent=None):
        super().__init__(parent)
        self._jobs: queue.Queue = queue.Queue()

    def request(self, jobs):
        """``jobs``: [(photo, px)]; what was asked before and not begun is dropped."""
        self._jobs.put(list(jobs))

    def run(self):
        while True:
            jobs = self._jobs.get()
            if jobs is None:
                return
            for path, px in jobs:
                if not self._jobs.empty():          # asked anew: that list is the one that counts
                    break
                try:
                    self.weighed.emit(path, px, weight_in_file(path, px or None))
                except Exception:
                    self.weighed.emit(path, px, 0)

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
        # (table, row, col) of the document -> the photo in that cell:
        # {"path", "size", "wrap", "width", "trim"} (see word_writer._size_in_cell)
        self._placements: dict[tuple, dict] = {}
        # a paragraph of the document -> the block of photos under it:
        # {"paths", "cols", "width", "captions", "borders"} (see doc_layout.block_frame)
        self._blocks: dict[int, dict] = {}
        self._paragraphs: list = []
        self._last_cell: tuple | None = None        # where a photo was put last (for Fill down)
        self._cells: list = []
        # the cells as the document has them before anything is put in: width,
        # height and how much of the height its text takes, on the drawn page
        self._cell_w: dict[tuple, float] = {}
        self._cell_h: dict[tuple, float] = {}
        self._cell_used: dict[tuple, float] = {}
        self._crowded: set[tuple] = set()           # cells whose "fit" photo had to go over the text
        # what the next photo or block starts with: what was chosen last
        size = settings.value("word/cell_size", "cell")
        wrap = settings.value("word/cell_wrap", "inline")
        self._cell_defaults = {"size": size if size in ("cell", "width") else "cell",
                               "wrap": wrap if wrap in ("inline", "front") else "inline"}
        try:
            cols = max(1, min(BLOCK_COLS, int(settings.value("word/block_cols", 2))))
        except (TypeError, ValueError):
            cols = 2
        self._block_defaults = {"cols": cols,
                                "captions": settings.value("word/block_captions", "true") != "false",
                                "borders": settings.value("word/block_borders", "true") != "false"}
        self._photo_px: dict[str, int] = {}         # photos stored at a size of their own (0: as they are)
        self._captions: dict[str, str] = {}         # photos with a caption written by hand
        self._rotate: dict[str, int] = {}           # photos turned: degrees clockwise
        # pictures the document had before, by their number in it (see word_writer.body_pictures):
        self._pictures: dict[int, dict] = {}        # what is known about each
        self._deleted: set[int] = set()             # those to go from the document
        self._taken: set[int] = set()               # those saved as files and put on the list instead
        self._weights: dict[tuple, int] = {}        # (photo, stored size in px) -> bytes in the file
        self._weigher = WeightWorker(self)
        self._weigher.weighed.connect(self._on_weighed)
        self._weigher.start()
        self._weigh_timer = QTimer(self)
        self._weigh_timer.setSingleShot(True)
        self._weigh_timer.setInterval(350)
        self._weigh_timer.timeout.connect(self._ask_weights)
        self._undo: tuple | None = None             # (document, its copy from before the last save)
        self._kept: str | None = None               # the copy being made for a save in progress
        self._token = 0
        self._shown_build = -1                      # which of the renderer's documents the page shows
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
        self.btn_restore = PushButton(getattr(FluentIcon, "RETURN", FluentIcon.CANCEL), "Put back")
        self.btn_restore.setToolTip("Put the pictures you deleted from the document back")
        self.btn_restore.clicked.connect(self._restore_deleted)
        self.btn_restore.hide()
        head.insertWidget(2, self.btn_restore)

        self.page_preview = PagePreview(self.thumbs)
        self.page_preview.setToolTip(
            "Drag photos from the list onto a table cell, onto a line of text\n"
            "(a block of photos is made under it) or into a block.\n"
            "Click a placed photo: its settings appear beside it, the cross takes it out,\n"
            "the corners change its size. Double-click to look at it large.")
        self.page_preview.photos_swapped.connect(self.library.swap)
        self.page_preview.photos_dropped.connect(self._on_photos_dropped)
        self.page_preview.cell_photo_moved.connect(self._on_cell_photo_moved)
        self.page_preview.cell_photo_removed.connect(self._on_cell_photo_removed)
        self.page_preview.cell_photo_changed.connect(self._on_cell_photo_changed)
        self.page_preview.block_drop.connect(self._on_block_drop)
        self.page_preview.block_photo_removed.connect(self._on_block_photo_removed)
        self.page_preview.block_changed.connect(self._on_block_changed)
        self.page_preview.block_removed.connect(self._on_block_removed)
        self.page_preview.photo_opened.connect(self._open_photo)
        self.page_preview.photo_px_changed.connect(self._on_photo_px_changed)
        self.page_preview.caption_changed.connect(self._on_caption_changed)
        self.page_preview.block_photo_changed.connect(self._on_block_photo_changed)
        self.page_preview.photos_turned.connect(self._on_photos_turned)
        self.page_preview.existing_removed.connect(self._on_existing_removed)
        self.page_preview.existing_taken.connect(self._on_existing_taken)
        self.page_preview.existing_edit.connect(self._on_existing_edit)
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
        self.btn_undo = PushButton(getattr(FluentIcon, "RETURN", FluentIcon.CANCEL), "Undo the last save")
        self.btn_undo.setToolTip("Puts the document back as it was before the photos were added to it")
        self.btn_undo.clicked.connect(self._undo_last_save)
        self.btn_undo.hide()
        lay.addWidget(self.btn_undo)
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
        card, lay = make_card("New pages")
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
        self.combo_size.setToolTip("How large the photos are stored in the document; smaller keeps "
                                   "the file light.\nA photo selected on the page can have a size of its own.")
        g.addWidget(self.combo_size, 2, 1, 1, 3)
        self.combo_size.currentIndexChanged.connect(self._on_settings_changed)
        g.setColumnStretch(1, 1)
        g.setColumnStretch(3, 1)
        lay.addLayout(g)
        self.lbl_weight = CaptionLabel("")
        self.lbl_weight.setToolTip("What the photos add to the size of the document")
        lay.addWidget(self.lbl_weight)
        self.cb_grid = CheckBox("Also put the photos I have not placed on new pages at the end")
        self.cb_grid.setToolTip("Off: only the photos you drag onto the document go into it")
        self.cb_grid.setChecked(False)
        self.cb_grid.toggled.connect(self._on_settings_changed)
        lay.addWidget(self.cb_grid)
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
        # a document of one's own gets only what is dragged onto it; a new one
        # is made of the pages of photos and nothing else
        self.cb_grid.setVisible(existing)
        self.btn_browse.setText("Browse..." if existing else "Save as...")
        self.btn_create.setText("Add to Document" if existing else "Create Document")
        source = (existing, self.le_file.text().strip())
        if source != getattr(self, "_source", None):    # another document: its cells are others
            self._source = source
            self._placements.clear()
            self._blocks.clear()
            self._cell_w.clear()
            self._cell_h.clear()
            self._cell_used.clear()
            self._cells = []
            self._paragraphs = []
            self._last_cell = None
            self._pictures, self._deleted, self._taken = {}, set(), set()
            self._forget_undo()
        self._doc_setup = None
        note = ""
        path = self.le_file.text().strip()
        can_convert = False
        if existing and path:
            try:
                self._doc_setup = read_page_setup(path)
                note = ("Nothing goes into the document until you drag it there: drop photos "
                        "from the list onto a cell of its tables or onto a line of text, then "
                        "click a photo on the page to change it. The file is saved back.")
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
            note = "Choose a .docx file, then drag photos from the list onto its pages."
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

    # ── Undoing a save ────────────────────────────────────────────────────
    def _keep_copy(self, path) -> str | None:
        """A copy of the document as it is now, to go back to."""
        try:
            folder = tempfile.mkdtemp(prefix="image-manager-undo-")
            copy = os.path.join(folder, Path(path).name)
            shutil.copy2(path, copy)
            return copy
        except OSError:
            return None

    def _drop_copy(self, copy):
        if copy:
            shutil.rmtree(os.path.dirname(copy), ignore_errors=True)

    def _forget_undo(self):
        if self._undo is not None:
            self._drop_copy(self._undo[1])
        self._undo = None
        if hasattr(self, "btn_undo"):
            self.btn_undo.hide()

    def _undo_last_save(self):
        if self._undo is None:
            return
        path, copy = self._undo
        partial = f"{path}.restoring"
        try:
            shutil.copy2(copy, partial)
            os.replace(partial, path)
        except OSError as e:
            if os.path.exists(partial):
                os.remove(partial)
            QMessageBox.warning(self, "Not undone", f"The document could not be put back: {e}\n\n"
                                "If it is open in Word, close it and try again.")
            return
        self._forget_undo()
        self._source = None                         # read the document afresh
        self._on_file_mode_changed()
        self.lbl_status.setText("The document is as it was before the last save.")
        InfoBar.success("Undone", "The document is as it was before the photos were added.",
                        duration=4000, position=InfoBarPosition.BOTTOM, parent=self.window())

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
    def _size_of(self, path) -> tuple:
        """Pixel size of a photo as it stands in the document: turned if asked."""
        w, h = self._info(path)[:2]
        return (h, w) if self._rotate.get(path, 0) in (90, 270) else (w, h)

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
        if self.rb_open.isChecked() and not self.cb_grid.isChecked():
            return [{"title": "", "images": []}]
        placed = self._placed_paths()
        return [{"title": g["title"], "images": [p for p in g["images"] if p not in placed]}
                for g in self.library.snapshot()]

    def _placed_paths(self) -> set:
        """Photos that have a place in the document: in a cell or under a paragraph."""
        return {photo["path"] for photo in self._placements.values()} | \
            {path for block in self._blocks.values() for path in block["paths"]}

    def _take_out(self, path):
        """A photo is in one place only: clear it from wherever it is."""
        for key in [k for k, photo in self._placements.items() if photo["path"] == path]:
            del self._placements[key]
        for para in list(self._blocks):
            block = self._blocks[para]
            block["paths"] = [p for p in block["paths"] if p != path]
            (block.get("own") or {}).pop(path, None)        # what was its own stays with that place
            if not block["paths"]:
                del self._blocks[para]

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
            "photo_px": dict(self._photo_px),
            "own_captions": dict(self._captions),
            "rotate": dict(self._rotate),
            "remove_pictures": sorted(self._deleted | self._taken) if existing else [],
            "doc_path": self.le_file.text().strip() if existing else None,
            "placements": [{"table": key[0], "row": key[1], "col": key[2], "path": photo["path"],
                            "size": photo["size"], "wrap": photo["wrap"], "width": photo.get("width"),
                            "height": photo.get("height"), "ratio": photo.get("ratio", True),
                            "align": photo.get("align", "center"),
                            "trim": photo.get("trim", 0.0), "cell_w": self._cell_w.get(key),
                            "cell_h": self._cell_h.get(key), "used": self._cell_used.get(key, 0.0)}
                           for key, photo in sorted(self._placements.items())],
            "after": [{"para": para, "paths": list(block["paths"]), "cols": block["cols"],
                       "width": block.get("width"), "height": block.get("height"),
                       "ratio": block.get("ratio", True), "captions": block["captions"],
                       "borders": block["borders"], "align": block.get("align", "center"),
                       "own": {path: dict(own) for path, own in (block.get("own") or {}).items()
                               if own and path in block["paths"]}}
                      for para, block in sorted(self._blocks.items()) if block["paths"]] if existing else [],
        }
        p["first_number"] = sum(len(block["paths"]) for block in p["after"]) + 1
        if self._doc_setup:
            p.update(self._doc_setup)
        return p

    def _on_library_changed(self):
        known = set(self.library.paths())       # photos taken off the list leave their places
        self._photo_px = {path: px for path, px in self._photo_px.items() if path in known}
        self._captions = {path: text for path, text in self._captions.items() if path in known}
        self._rotate = {path: turn for path, turn in self._rotate.items() if path in known}
        self._placements = {k: photo for k, photo in self._placements.items() if photo["path"] in known}
        for para in list(self._blocks):
            self._blocks[para]["paths"] = [p for p in self._blocks[para]["paths"] if p in known]
            if not self._blocks[para]["paths"]:
                del self._blocks[para]
        self._on_settings_changed()

    def _on_settings_changed(self, *_):
        if not hasattr(self, "page_preview") or not hasattr(self, "combo_caption"):
            return
        p = self.params()
        plan = plan_document(p, self._size_of, lambda path: self._info(path)[2])
        self._plan = plan
        if self._live:
            self.page_preview.set_busy(True)
            self._draw_timer.start()            # the real pages follow in a moment
        else:
            self.page_preview.set_plan(plan, "New page" if p["doc_path"] else "Page")
        self._update_info(plan, None)
        self._show_weights()
        self._weigh_timer.start()

    # ── What the photos weigh in the file ─────────────────────────────────
    def _px_of(self, path) -> int:
        """How large a photo is stored: its own size, else the one chosen for all (0: as it is)."""
        own = self._photo_px.get(path)
        return int(self.combo_size.currentData() or 0) if own is None else int(own)

    def _photos_in_document(self) -> list[str]:
        plan = getattr(self, "_plan", None)
        return sorted(self._placed_paths()) + [box.path for box in (plan.photos if plan else ())]

    def _ask_weights(self):
        jobs = [(path, self._px_of(path)) for path in self._photos_in_document()]
        chosen = self.page_preview.selected()       # the one being looked at comes first
        first = chosen.get("path") if chosen and chosen["kind"] == "block" else \
            self._placements.get(chosen["key"], {}).get("path") if chosen and chosen["kind"] == "cell" else None
        jobs.sort(key=lambda job: job[0] != first)
        self._weigher.request([job for job in jobs if job not in self._weights])

    def _on_weighed(self, path, px, size):
        self._weights[(path, px)] = size
        self._show_weights()

    def _show_weights(self):
        photos = self._photos_in_document()
        sizes = [self._weights.get((path, self._px_of(path))) for path in photos]
        if not photos:
            self.lbl_weight.setText("")
        elif any(size is None for size in sizes):
            done = sum(size is not None for size in sizes)
            self.lbl_weight.setText(f"Photos in the file: counting... ({done} of {len(photos)})")
        else:
            self.lbl_weight.setText(f"Photos in the file: ≈ {weight_text(sum(sizes))} "
                                    f"({len(photos)} photo{'s' if len(photos) != 1 else ''})")
        self.page_preview.set_file_info({
            path: {"px": self._px_of(path), "weight": size, "caption": self._captions.get(path, "")}
            for path, size in zip(photos, sizes)})

    def _on_caption_changed(self, path, text):
        """Words written for one photo; none: the automatic caption again."""
        if text.strip():
            self._captions[path] = text.strip()
        else:
            self._captions.pop(path, None)
        self._on_settings_changed()

    def _on_photo_px_changed(self, paths, px):
        """A stored size of their own for some photos (see the bar beside a photo)."""
        for path in paths:
            self._photo_px[path] = int(px)
        self._show_weights()
        self._ask_weights()

    def _update_info(self, plan, pages):
        n, in_cells = len(plan.photos), len(self._placements)
        under = sum(len(block["paths"]) for block in self._blocks.values())
        gone = len(self._deleted)
        self.btn_restore.setVisible(bool(gone))
        self.btn_restore.setText(f"Put back {gone} deleted")
        if not n and not in_cells and not under and not gone:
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
            if gone:
                parts.append(f"{gone} deleted")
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
        self._renderer.request(self._token, self.params(), self.page_preview.wanted_dpi(),
                               self.page_preview.visible_pages())

    def _on_drawn(self, token, result):
        # a change made since this was asked for is about to be asked for itself:
        # shown now, this drawing would take that change off the page for a moment
        if token != self._token or self._draw_timer.isActive():
            return
        if result["build"] == self._shown_build:            # the same document: nothing on it changed
            images = [QPixmap.fromImage(image) for image in result["images"]]
            self.page_preview.set_images(images, result["sharp"], result["dpi"])
            self.page_preview.settled()
            return
        self._shown_build = result["build"]
        self._cells = result["cells"]
        for cell in self._cells:
            self._cell_w.setdefault(cell.key, cell.rect[2])
            self._cell_used.setdefault(cell.key, cell.used)
        for key, height in result["cell_heights"].items():
            self._cell_h.setdefault(key, height)
        for key, trim in result["trims"].items():           # what the page took off a photo to fit its cell
            if key in self._placements:
                self._placements[key]["trim"] = trim
        self._paragraphs = result["paragraphs"]
        self._crowded = {tuple(item["key"]) for item in result["plan"].in_cells if item.get("no_room")}
        images = [QPixmap.fromImage(image) for image in result["images"]]
        cell_photos = {}
        for key, photo in self._placements.items():
            page, rect = result["cell_photos"].get(key, (None, None))
            cell_photos[key] = {"path": photo["path"], "page": page, "rect": rect, "size": photo["size"],
                                "wrap": photo["wrap"], "ratio": photo.get("ratio", True),
                                "align": photo.get("align", "center"), "no_room": key in self._crowded}
        blocks = {}
        for para, block in self._blocks.items():
            photos = [(photo.page, photo.rect, block["paths"][photo.order])
                      for photo in result["placed"]
                      if photo.para == para and photo.order < len(block["paths"])]
            blocks[para] = dict(block, frames=result["block_frames"].get(para, []), photos=photos,
                                own={path: dict(own) for path, own in (block.get("own") or {}).items()})
        self._pictures = {info["k"]: info for info in result["pictures"]}
        existing = {k: dict(self._pictures[k], page=page, rect=rect)
                    for k, (page, rect) in result["existing"].items() if k in self._pictures}
        self.page_preview.set_document(result["sizes"], images, result["cells"], result["plan"],
                                       result["plan_page"], self._paragraphs, cell_photos, blocks, existing)
        self.page_preview.set_images(images, result["sharp"], result["dpi"])
        self._update_info(result["plan"], len(images))

    def _on_draw_failed(self, token, message):
        if token != self._token:
            return
        self.page_preview.set_plan(getattr(self, "_plan", None), "Page")
        self.lbl_preview_info.setText(f"The document could not be drawn: {message}")

    # ── The pictures the document had before ──────────────────────────────
    def _measure_again(self, numbers):
        """The cells those pictures stand in have another room once they go or
        come back: measured afresh on the next drawing."""
        for k in numbers:
            cell = (self._pictures.get(k) or {}).get("cell")
            if cell is not None and tuple(cell) not in self._placements:
                for known in (self._cell_w, self._cell_h, self._cell_used):
                    known.pop(tuple(cell), None)

    def _on_existing_removed(self, numbers):
        self._deleted.update(numbers)
        self._measure_again(numbers)
        self._on_settings_changed()

    def _restore_deleted(self):
        self._measure_again(self._deleted)
        self._deleted.clear()
        self._on_settings_changed()

    def _take_files(self, numbers) -> dict:
        """Save those pictures as files beside the document: {number: file}."""
        path = Path(self.le_file.text().strip())
        try:
            return take_out_pictures(str(path), numbers, str(path.with_name(f"{path.stem} - photos")))
        except Exception as e:
            QMessageBox.warning(self, "Not taken out", f"The pictures could not be saved as files: {e}")
            return {}

    def _on_existing_taken(self, numbers):
        """Out of the document and onto the list, to be placed anew."""
        files = self._take_files(numbers)
        if not files:
            return self._on_settings_changed()
        self._taken.update(files)
        self._measure_again(files)
        self.library.add(list(files.values()))
        self._on_settings_changed()
        self.lbl_status.setText(f"Saved to the folder “{Path(next(iter(files.values()))).parent.name}” "
                                "and put on the list.")

    def _on_existing_edit(self, numbers):
        """Make pictures of the document photos of ours where they stand: a
        table of photos becomes a block under the line above it, a picture in
        a cell a photo in that cell. They can then be changed like any."""
        infos = [self._pictures[k] for k in sorted(numbers) if k in self._pictures]
        first = infos[0] if infos else None
        if first is None or (first["under"] is None and not (
                first["group"] is None and first["cell"] is not None and self._cell_is_free(tuple(first["cell"])))):
            # taken out, they would only leave the document: there is no line above them to stand under
            self.lbl_status.setText("These pictures have no line of text above them, so they cannot be "
                                    "changed where they stand. “Take out” puts them on the list.")
            return self._on_settings_changed()
        files = self._take_files([info["k"] for info in infos])
        infos = [info for info in infos if info["k"] in files]
        if not infos:
            return self._on_settings_changed()
        self._taken.update(files)
        self._measure_again(files)
        self.library.add(list(files.values()))
        first = infos[0]
        if first["group"] is None and first["cell"] is not None and self._cell_is_free(tuple(first["cell"])):
            key = tuple(first["cell"])
            self._placements[key] = dict(self._new_photo(files[first["k"]]), size="custom", width=first["w"])
            self._last_cell = key
            self.page_preview.select_cell(key)
        elif first["under"] is not None:
            para = first["under"]
            self._on_block_drop([files[info["k"]] for info in infos], para, -1)
            block = self._blocks[para]
            if len(block["paths"]) == len(infos):               # a block made just now: as the table was
                block.update(cols=max(1, min(BLOCK_COLS, int(first["cols"]))), width=first["w"],
                             captions=bool(first["captions"]) if first["group"] is not None else block["captions"])
            self.page_preview.select_block(para, files[first["k"]])
        self._on_settings_changed()

    def _open_photo(self, path):
        PhotoDialog(path, self).exec_()

    # ── Photos in the cells of the document ───────────────────────────────
    def _cell_is_free(self, key) -> bool:
        return key not in self._placements

    def _new_photo(self, path) -> dict:
        return {"path": path, "size": self._cell_defaults["size"], "wrap": self._cell_defaults["wrap"],
                "width": None, "height": None, "ratio": True, "align": "center", "trim": 0.0}

    def _on_photos_dropped(self, paths, key):
        """The first photo goes into the cell it was dropped on, the next ones
        into the free cells below it in the same column."""
        table, row, col = key
        # a row that runs over a page break is drawn on both pages, but it is one cell
        column = sorted({c.key for c in self._cells if c.table == table and c.col == col and c.row >= row})
        for path in paths:
            self._take_out(path)
        targets = [key] + [k for k in column if k != key and self._cell_is_free(k)]
        for path, target in zip(paths, targets):
            self._placements[target] = self._new_photo(path)
            self._last_cell = target
        self._on_settings_changed()

    def _on_cell_photo_moved(self, source, target):
        if source not in self._placements:
            return
        moved = dict(self._placements.pop(source), trim=0.0)
        swapped = self._placements.get(target)
        self._placements[target] = moved
        if swapped is not None:
            self._placements[source] = dict(swapped, trim=0.0)      # the two photos change places
        self._last_cell = target
        self._on_settings_changed()

    def _on_cell_photo_changed(self, key, change):
        """Size or wrapping of a photo in a cell, from the bar or a pulled corner."""
        photo = self._placements.get(key)
        if photo is None:
            return
        chosen = "wrap" in change
        if key in self._crowded and change.get("width") and not chosen:
            change = dict(change, wrap="front")     # resized where it lies, over the cell: it stays there
        if change.get("size") == "custom" and not change.get("width"):
            # from the size it has now, not one it had some time before
            located = self.page_preview._cell_photos.get(key, {}).get("rect")
            change = dict(change, width=located[2] if located else (photo.get("width") or 120.0))
        if change.get("ratio") is False:                    # its sides are set apart from now on
            change = dict(change, size="custom")
        elif change.get("ratio") or change.get("size") in ("cell", "width") or \
                ("width" in change and "height" not in change):
            change = dict(change, height=None, ratio=True)  # its own shape again
        if change.get("ratio") and photo["size"] == "custom" and photo.get("height") and "width" not in change:
            # back to its own shape at the size it has, not at the old width
            located = self.page_preview._cell_photos.get(key, {}).get("rect")
            w, h = self._size_of(photo["path"])
            if located:
                change = dict(change, width=min(located[2], located[3] * w / max(1, h)))
        photo.update(change)
        photo["trim"] = 0.0
        if photo["size"] in ("cell", "width"):
            self._cell_defaults["size"] = photo["size"]
            self.settings.setValue("word/cell_size", photo["size"])
        if chosen:
            self._cell_defaults["wrap"] = photo["wrap"]
            self.settings.setValue("word/cell_wrap", photo["wrap"])
        self._on_settings_changed()

    def _on_cell_photo_removed(self, key):
        self._placements.pop(key, None)
        if self._last_cell == key:
            self._last_cell = None
        self._on_settings_changed()

    def _on_block_drop(self, paths, para, position, before=""):
        """Photos dropped onto a line of text or into the block under it: they
        take the given position among its photos (-1: after the last), or
        stand before the photo ``before`` when that one is still there — the
        page they were dropped on may be a moment behind. What a photo had of
        its own (size, alignment) goes with it."""
        present = self._blocks.get(para, {}).get("paths", [])
        if position >= 0:                       # those moved from earlier in the same block
            position -= sum(1 for path in paths if path in present[:position])
        own = {path: dict(single) for block in self._blocks.values()
               for path, single in (block.get("own") or {}).items() if path in paths and single}
        for path in paths:
            self._take_out(path)
        block = self._blocks.setdefault(para, dict(self._block_defaults, paths=[], width=None,
                                                   height=None, ratio=True, align="center", own={}))
        if before and before in block["paths"]:
            position = block["paths"].index(before)
        if position < 0 or position > len(block["paths"]):
            position = len(block["paths"])
        block["paths"][position:position] = list(paths)
        block.setdefault("own", {}).update(own)
        self._on_settings_changed()

    def _on_block_photo_removed(self, path):
        self._take_out(path)
        self._on_settings_changed()

    def _on_block_changed(self, para, change):
        """Columns, photo width, captions or lines of one block."""
        block = self._blocks.get(para)
        if block is None:
            return
        own = block.setdefault("own", {})
        if "cols" in change and change["cols"] != block["cols"]:
            # another number in a row: the photos fill it again, in their own shape
            change = dict(change, width=None, height=None, ratio=True)
        elif change.get("ratio") or ("width" in change and "height" not in change):
            change = dict(change, height=None, ratio=True)
        for name in ("width", "height", "ratio", "align"):  # for all of them: none keeps its own
            if name in change:
                for single in own.values():
                    single.pop(name, None)
        block.update(change)
        for name in ("cols", "captions", "borders"):
            self._block_defaults[name] = block[name]
        self.settings.setValue("word/block_cols", block["cols"])
        self.settings.setValue("word/block_captions", "true" if block["captions"] else "false")
        self.settings.setValue("word/block_borders", "true" if block["borders"] else "false")
        self._on_settings_changed()

    def _on_block_photo_changed(self, para, path, change):
        """Size, shape or alignment of one photo of a block: it then differs
        from the others (see "All photos" on the bar)."""
        block = self._blocks.get(para)
        if block is None or path not in block["paths"]:
            return
        own = block.setdefault("own", {}).setdefault(path, {})
        if change.get("ratio") or ("width" in change and "height" not in change and "ratio" not in change):
            change = dict(change, height=None, ratio=True)      # its own shape
            if "width" not in change:
                shown = next((rect for _pg, rect, p in self.page_preview._blocks.get(para, {}).get("photos", ())
                              if p == path), None)
                w, h = self._size_of(path)
                if shown:
                    change["width"] = min(shown[2], shown[3] * w / max(1, h))
        own.update(change)
        self._on_settings_changed()

    def _on_photos_turned(self, paths, degrees):
        """A quarter turn, for these photos wherever they stand in the document."""
        for path in paths:
            turn = (self._rotate.get(path, 0) + int(degrees)) % 360
            if turn:
                self._rotate[path] = turn
            else:
                self._rotate.pop(path, None)
            for photo in self._placements.values():         # a turned photo has another shape:
                if photo["path"] == path:                   # a height given to it no longer fits
                    photo.update(height=None, ratio=True, trim=0.0)
            for block in self._blocks.values():
                single = (block.get("own") or {}).get(path)
                if single:
                    single.update(height=None, ratio=True)
        self._on_settings_changed()

    def _on_block_removed(self, para):
        self._blocks.pop(para, None)
        self._on_settings_changed()

    def _next_photos(self) -> list[str]:
        """Photos of the list not yet in a cell, starting after the last placed one."""
        paths = self.library.paths()
        placed = self._placed_paths()
        last = self._placements.get(self._last_cell, {}).get("path") if self._last_cell else None
        start = paths.index(last) + 1 if last in paths else 0
        return [p for p in paths[start:] + paths[:start] if p not in placed]

    def _free_below(self) -> list[tuple]:
        """Free cells under the last filled one, in its column."""
        if self._last_cell is None:
            return []
        table, row, col = self._last_cell
        return sorted({c.key for c in self._cells                  # one row may be on two pages
                       if c.table == table and c.col == col and c.row > row and self._cell_is_free(c.key)})

    def _fill_down(self):
        for path, target in zip(self._next_photos(), self._free_below()):
            self._placements[target] = self._new_photo(path)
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
        changes = bool(self._deleted or self._taken)       # deleting alone is work to save too
        if not self.library.count() and not changes:
            QMessageBox.warning(self, "Error", "No images to insert. Add them on the Photos tab.")
            return
        if not changes and not self._placements and not self._blocks \
                and not any(g["images"] for g in self._grid_groups()):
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
            + sum(len(block["paths"]) for block in self._blocks.values())
        self._kept = self._keep_copy(path) if existing else None
        self.btn_create.setEnabled(False)
        self.progress.setValue(0)
        self.worker = WordWorker(params)
        self.worker.progress.connect(self.progress.setValue)
        self.worker.status.connect(self.lbl_status.setText)
        self.worker.finished.connect(self._on_finished)
        self.worker.start()

    def _on_finished(self, error):
        self.btn_create.setEnabled(True)
        kept, self._kept = self._kept, None
        if error:
            self._drop_copy(kept)
            self.lbl_status.setText(f"Error: {error}")
            QMessageBox.critical(
                self, "Error", f"{error}\n\nIf the document is open in Word, close it and try again.")
            return
        self.progress.setValue(100)
        self.lbl_status.setText("Done!")
        self.photos_done.emit(self._count)
        if self.rb_open.isChecked():        # the photos are in the file now: start from it afresh
            self._placements.clear()
            self._blocks.clear()
            self._cell_w.clear()
            self._cell_h.clear()
            self._cell_used.clear()
            self._last_cell = None
            self._pictures, self._deleted, self._taken = {}, set(), set()
            self._on_file_mode_changed()
            self._forget_undo()
            if kept:
                self._undo = (self.le_file.text().strip(), kept)
                self.btn_undo.show()
        InfoBar.success("Done", "The document is saved.", duration=4000,
                        position=InfoBarPosition.BOTTOM, parent=self.window())

    # ── Theme / shutdown ──────────────────────────────────────────────────
    def refresh_theme(self):
        self.page_preview.refresh_theme()

    def shutdown(self):
        if self.worker is not None and self.worker.isRunning():
            self.worker.wait(10000)
        if self._renderer is not None:
            self._renderer.stop()
        self._weigher.stop()
        converter = getattr(self, "_converter", None)
        if converter is not None and converter.isRunning():
            converter.wait(60000)
        self._drop_copy(self._kept)
        self._forget_undo()
