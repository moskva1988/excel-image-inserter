"""Page preview — the Word document as it will be.

The pages are real: drawn by the layout engine from the very document that
will be saved (see core/doc_render), what it already contains included.
Whole pages stand side by side.

A photo put into the document is a thing on the page:
  * click it to select it: a bar with its settings appears beside it, a cross
    in its corner takes it out, the squares at its corners change its size;
  * drag it to another place — a table cell, a line of text, or between the
    photos of a block, where a line shows the spot it will take;
  * double-click it to look at it large.
Photos come from the list the same way: dropped on a cell, on a line of text
(a block of photos is made under it) or into a block.

Drawing the document takes a few seconds, so what was just done is sketched
at once and the true page follows.

While the engine is not available, or the pages are still being drawn, the
grid pages are sketched from their plan.
"""

from __future__ import annotations

from PyQt5.QtCore import QPointF, QRectF, Qt, pyqtSignal
from PyQt5.QtGui import QColor, QFont, QPainter, QPen
from PyQt5.QtWidgets import (
    QAbstractScrollArea, QAbstractSpinBox, QCheckBox, QComboBox, QDoubleSpinBox, QFrame,
    QHBoxLayout, QLabel, QLineEdit, QMenu, QPushButton, QVBoxLayout, QWidget,
)

from qfluentwidgets import SmoothScrollDelegate, isDarkTheme, themeColor

from app.core.doc_layout import BLOCK_COLS, DocPlan
from app.core.imaging import crop_box

PAGE_GAP = 18           # between pages, view px
EDGE = 16               # around the pages, view px
ZOOM_STEPS = [0.6, 1.0, 1.5, 2.0, 3.0]      # of "a whole page fits the view"
PATHS_MIME = "application/x-image-manager-paths"
CROSS = 18.0            # the cross in a photo's corner, view px
HANDLE = 12.0           # the squares at its corners
MIN_SIDE = 24.0         # a photo is not made narrower than this, points

SIZE_CHOICES = [("cell", "Fit cell", "Inside the cell as it is: the cell does not grow"),
                ("width", "Fit width", "As wide as the cell: the row grows as tall as the photo"),
                ("custom", "Custom", "The size you give it: drag a corner of the photo")]
WRAP_CHOICES = [("inline", "In line with text", "The photo stands in the cell with the text"),
                ("front", "In front of text", "The photo lies over the cell: nothing moves or grows")]
# how large a photo is stored in the file: its longest side in pixels (0: as it is)
FILE_CHOICES = [("800 px", 800), ("1200 px", 1200), ("1600 px", 1600), ("2400 px", 2400), ("Original", 0)]
CM = 72 / 2.54


def weight_text(size) -> str:
    """Bytes as a person reads them."""
    if size is None:
        return "..."
    if size < 1024 * 1024:
        return f"{max(1, round(size / 1024))} KB"
    return f"{size / 1024 / 1024:.1f} MB"


class _QuietSpin(QDoubleSpinBox):
    """A number field the mouse wheel does not turn: the wheel scrolls the
    page, and a size must not change because the pointer happened to be here."""

    def wheelEvent(self, event):
        event.ignore()


class _QuietCombo(QComboBox):
    def wheelEvent(self, event):
        event.ignore()


class SelectionBar(QFrame):
    """What is selected on the page, shown beside it: how it is placed, how
    large it stands on the page (centimetres, to type in) and how much it
    weighs in the file (with the stored size to choose)."""

    asked = pyqtSignal(str)         # for a picture the document had: "edit", "take" or "delete"
    changed = pyqtSignal(dict)      # {"size"/"wrap"/"cols"/"captions"/"borders": value},
    #                                 {"w_cm": v} or {"h_cm": v} typed in, {"ratio": kept or not},
    #                                 {"px": pixels} chosen, {"caption": words},
    #                                 {"align": side}, {"rotate": degrees clockwise}
    removed = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("selectionBar")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(6, 4, 6, 4)
        outer.setSpacing(3)
        self._lay = QHBoxLayout()               # how it is placed: differs with what is selected
        self._lay.setSpacing(3)
        outer.addLayout(self._lay)
        self.facts_row = QWidget()              # its size and weight: the same for every photo
        facts = QHBoxLayout(self.facts_row)
        facts.setContentsMargins(0, 0, 0, 0)
        facts.setSpacing(3)
        outer.addWidget(self.facts_row)
        self._buttons: dict[tuple, QPushButton] = {}
        self._shown = None
        self._size = (0.0, 0.0)

        self.lbl_size = QLabel("Size")
        facts.addWidget(self.lbl_size)
        self.spin_w, self.spin_h = _QuietSpin(), _QuietSpin()
        for spin, name, tip in ((self.spin_w, "w_cm", "Width of the photo on the page, cm"),
                                (self.spin_h, "h_cm", "Height of the photo on the page, cm")):
            spin.setRange(0.5, 60.0)
            spin.setDecimals(1)
            spin.setSingleStep(0.5)
            spin.setButtonSymbols(QAbstractSpinBox.NoButtons)
            spin.setKeyboardTracking(False)
            spin.setFixedWidth(50)
            spin.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            spin.setToolTip(tip + ". Type a number and press Enter; the other side follows.")
            spin.valueChanged.connect(lambda value, n=name: self.changed.emit({n: float(value)}))
        facts.addWidget(self.spin_w)
        facts.addWidget(QLabel("×"))
        facts.addWidget(self.spin_h)
        facts.addWidget(QLabel("cm"))
        self.cb_ratio = QCheckBox("Fix ratio")
        self.cb_ratio.setChecked(True)
        self.cb_ratio.setFocusPolicy(Qt.NoFocus)
        self.cb_ratio.setToolTip("On: change one side and the other follows, the photo keeps its shape.\n"
                                 "Off: width and height are set apart — the photo is cut at the edges\n"
                                 "to fill that shape; it is never stretched.")
        self.cb_ratio.clicked.connect(lambda on: self.changed.emit({"ratio": bool(on)}))
        facts.addSpacing(4)
        facts.addWidget(self.cb_ratio)
        line = QFrame()
        line.setObjectName("sep")
        line.setFixedSize(1, 16)
        facts.addSpacing(5)
        facts.addWidget(line)
        facts.addSpacing(5)
        facts.addWidget(QLabel("In file"))
        self.combo_px = _QuietCombo()
        for text, px in FILE_CHOICES:
            self.combo_px.addItem(text, px)
        self.combo_px.setToolTip("How large the photo is stored in the document: its longest side.\n"
                                 "Smaller keeps the file light; it does not change the size on the page.")
        self.combo_px.activated.connect(lambda _i: self.changed.emit({"px": int(self.combo_px.currentData())}))
        facts.addWidget(self.combo_px)
        self.lbl_weight = QLabel("")
        self.lbl_weight.setObjectName("weight")
        self.lbl_weight.setToolTip("What this photo adds to the size of the file")
        self.lbl_weight.setMinimumWidth(64)
        facts.addWidget(self.lbl_weight)
        facts.addStretch(1)

        self.look_row = QWidget()               # where it stands in its cell, and how it is turned
        look = QHBoxLayout(self.look_row)
        look.setContentsMargins(0, 0, 0, 0)
        look.setSpacing(3)
        look.addWidget(QLabel("Align"))
        self._align: dict[str, QPushButton] = {}
        for value, text, tip in (("left", "Left", "At the left of its cell"),
                                 ("center", "Center", "In the middle of its cell"),
                                 ("right", "Right", "At the right of its cell")):
            button = QPushButton(text)
            button.setCheckable(True)
            button.setCursor(Qt.PointingHandCursor)
            button.setFocusPolicy(Qt.NoFocus)
            button.setToolTip(tip)
            button.clicked.connect(lambda _on, v=value: self.changed.emit({"align": v}))
            self._align[value] = button
            look.addWidget(button)
        line = QFrame()
        line.setObjectName("sep")
        line.setFixedSize(1, 16)
        look.addSpacing(3)
        look.addWidget(line)
        look.addSpacing(3)
        look.addWidget(QLabel("Turn"))
        self.btn_turn_left, self.btn_turn_right = QPushButton("⟲ Left"), QPushButton("Right ⟳")
        for button, degrees, tip in ((self.btn_turn_left, -90, "Turn the photo a quarter to the left"),
                                     (self.btn_turn_right, 90, "Turn the photo a quarter to the right")):
            button.setCursor(Qt.PointingHandCursor)
            button.setFocusPolicy(Qt.NoFocus)
            button.setToolTip(tip + "; twice turns it upside down")
            button.clicked.connect(lambda _on, d=degrees: self.changed.emit({"rotate": d}))
            look.addWidget(button)
        line = QFrame()
        line.setObjectName("sep")
        line.setFixedSize(1, 16)
        look.addSpacing(3)
        look.addWidget(line)
        look.addSpacing(3)
        self.btn_all = QPushButton("All photos")
        self.btn_all.setCheckable(True)
        self.btn_all.setCursor(Qt.PointingHandCursor)
        self.btn_all.setFocusPolicy(Qt.NoFocus)
        self.btn_all.setToolTip("On: size, turn, alignment and stored size are changed for every photo\n"
                                "of this block at once. Off: only for the photo that is selected.")
        self.btn_all.clicked.connect(lambda on: self.changed.emit({"all": bool(on)}))
        look.addWidget(self.btn_all)
        look.addStretch(1)
        outer.addWidget(self.look_row)

        self.caption_row = QWidget()            # the words under one photo of a block
        words = QHBoxLayout(self.caption_row)
        words.setContentsMargins(0, 0, 0, 0)
        words.setSpacing(3)
        words.addWidget(QLabel("Caption"))
        self.edit_caption = QLineEdit()
        self.edit_caption.setMaxLength(160)
        self.edit_caption.setMinimumWidth(260)
        self.edit_caption.setPlaceholderText("Automatic. Write your own words here and press Enter")
        self.edit_caption.setToolTip("The caption under this photo. Empty: the automatic one "
                                     "(see Captions in the Text card).")
        self.edit_caption.editingFinished.connect(self._caption_written)
        words.addWidget(self.edit_caption, 1)
        outer.addWidget(self.caption_row)
        self._caption = ""
        self.caption_row.hide()
        # said when what the page shows is not what the buttons alone would give
        self.lbl_note = QLabel("No room under the text, so the photo lies over the cell. "
                               "“Fit width” makes the cell taller.")
        self.lbl_note.setWordWrap(True)
        outer.addWidget(self.lbl_note)
        self.lbl_note.hide()
        self.refresh_theme()
        self.hide()

    def _caption_written(self):
        text = self.edit_caption.text().strip()
        if text != self._caption:
            self._caption = text
            self.changed.emit({"caption": text})

    def refresh_theme(self):
        dark = isDarkTheme()
        accent = themeColor().name()
        on_accent = "#000000" if themeColor().lightness() > 140 else "#ffffff"
        text, back, edge, hover, field = (("#f2f2f2", "#2b2b2b", "#4a4a4a", "#3a3a3a", "#1f1f1f") if dark
                                          else ("#1f1f1f", "#ffffff", "#c9c9c9", "#ececec", "#f6f6f6"))
        self.setStyleSheet(
            f"#selectionBar {{ background: {back}; border: 1px solid {edge}; border-radius: 7px; }}"
            f"#selectionBar QLabel {{ color: {text}; font-size: 12px; padding: 0 2px; background: transparent; }}"
            f"#selectionBar QLabel#weight {{ font-weight: 600; }}"
            f"#selectionBar QPushButton {{ color: {text}; font-size: 12px; padding: 3px 8px; border: none;"
            f" border-radius: 5px; background: transparent; }}"
            f"#selectionBar QPushButton:hover {{ background: {hover}; }}"
            f"#selectionBar QPushButton:checked {{ background: {accent}; color: {on_accent}; }}"
            f"#selectionBar QDoubleSpinBox, #selectionBar QComboBox, #selectionBar QLineEdit {{ color: {text};"
            f" background: {field}; border: 1px solid {edge}; border-radius: 4px; padding: 2px 4px;"
            f" font-size: 12px; selection-background-color: {accent}; selection-color: {on_accent}; }}"
            f"#selectionBar QDoubleSpinBox:focus, #selectionBar QComboBox:focus, #selectionBar QLineEdit:focus"
            f" {{ border-color: {accent}; }}"
            f"#selectionBar QCheckBox {{ color: {text}; font-size: 12px; background: transparent; spacing: 5px; }}"
            f"#selectionBar QCheckBox::indicator {{ width: 12px; height: 12px; border: 1px solid {edge};"
            f" border-radius: 3px; background: {field}; }}"
            f"#selectionBar QCheckBox::indicator:checked {{ background: {accent}; border-color: {accent}; }}"
            f"#selectionBar QComboBox QAbstractItemView {{ color: {text}; background: {back};"
            f" selection-background-color: {accent}; selection-color: {on_accent}; }}"
            f"#selectionBar QFrame#sep {{ background: {edge}; }}")

    def _clear(self):
        while self._lay.count():
            item = self._lay.takeAt(0)
            if item.widget() is not None:
                item.widget().deleteLater()
        self._buttons = {}

    def _label(self, text):
        self._lay.addWidget(QLabel(text))

    def _sep(self):
        line = QFrame()
        line.setObjectName("sep")
        line.setFixedSize(1, 16)
        self._lay.addSpacing(3)
        self._lay.addWidget(line)
        self._lay.addSpacing(3)

    def _button(self, name, value, text, tip, change=None):
        button = QPushButton(text)
        button.setCheckable(True)
        button.setCursor(Qt.PointingHandCursor)
        button.setToolTip(tip)
        button.setFocusPolicy(Qt.NoFocus)
        button.clicked.connect(lambda _on, b=button: self.changed.emit(
            change(b.isChecked()) if change else {name: value}))
        self._buttons[(name, value)] = button
        self._lay.addWidget(button)

    def button(self, name, value) -> QPushButton:
        return self._buttons[(name, value)]

    def for_all(self) -> bool:
        """Whether a change is meant for every photo of the block."""
        return self.btn_all.isChecked()

    def set_facts(self, width: float, height: float, px, weight, whole_block: bool = False,
                  ratio: bool = True, caption=None, align: str = "center", one_of_many: bool = False):
        """Size on the page (points) and in the file of the photo the bar is
        about. ``px``: the stored size chosen for it (0: as it is); ``weight``:
        its bytes in the file, or None while that is being found out;
        ``ratio``: whether its sides keep their proportion; ``caption``: the
        words written for it ("" for the automatic caption), or None when it
        has no caption to write; ``align``: where it stands across its cell;
        ``one_of_many``: it is one photo of a block (so "All photos" is offered)."""
        for value, button in self._align.items():
            button.setChecked(value == align)
        self.btn_all.setVisible(one_of_many)
        typing = self.spin_w.hasFocus() or self.spin_h.hasFocus()
        if not typing or (round(width, 1), round(height, 1)) != tuple(round(v, 1) for v in self._size):
            for spin, value in ((self.spin_w, width), (self.spin_h, height)):
                spin.blockSignals(True)
                spin.setValue(value / CM)
                spin.blockSignals(False)
        self._size = (width, height)
        self.lbl_size.setText("Photo size" if whole_block else "Size")
        self.cb_ratio.setChecked(bool(ratio))
        index = self.combo_px.findData(int(px or 0))
        self.combo_px.blockSignals(True)
        self.combo_px.setCurrentIndex(index if index >= 0 else self.combo_px.findData(1600))
        self.combo_px.blockSignals(False)
        self.lbl_weight.setText("≈ " + weight_text(weight))
        self.caption_row.setVisible(caption is not None)
        if caption is not None and (caption != self._caption or not self.edit_caption.hasFocus()):
            self._caption = caption
            if self.edit_caption.text().strip() != caption:
                self.edit_caption.setText(caption)
        self.adjustSize()

    def show_existing(self, whole_table: bool):
        """Bar of a picture the document had before: it can be made one of
        ours (and then changed like any), taken out to the list, or deleted."""
        if self._shown != "own":
            self._clear()
            self._shown = "own"
            self._label("In the document already")
            self._sep()
            for name, text, tip in (
                    ("edit", "Edit here", "Make it a photo you can change — size, turn, place — where it stands"),
                    ("take", "Take out", "Save it as a file, put it on the list and take it off the page"),
                    ("delete", "Delete", "Take it out of the document")):
                button = QPushButton(text)
                button.setCursor(Qt.PointingHandCursor)
                button.setFocusPolicy(Qt.NoFocus)
                button.setToolTip(tip)
                button.clicked.connect(lambda _on, n=name: self.asked.emit(n))
                self._buttons[("ask", name)] = button
                self._lay.addWidget(button)
            self._lay.addStretch(1)
        self._buttons[("ask", "edit")].setToolTip(
            "Make all photos of this table yours to change — size, turn, place — where they stand"
            if whole_table else "Make it a photo you can change — size, turn, place — where it stands")
        for row in (self.facts_row, self.look_row, self.caption_row, self.lbl_note):
            row.hide()
        self.adjustSize()
        self.show()

    def show_block(self, block: dict):
        """Bar of a block of photos under a line of text."""
        for row in (self.facts_row, self.look_row):
            row.show()
        self.lbl_note.hide()
        if self._shown != "block":
            self._clear()
            self._shown = "block"
            self._label("Columns")
            for n in range(1, BLOCK_COLS + 1):
                self._button("cols", n, str(n), "One photo in a row, one under another" if n == 1
                             else f"{n} photos in a row")
            self._sep()
            self._button("captions", True, "Captions", "A caption under every photo of this block",
                         lambda on: {"captions": on})
            self._button("borders", True, "Lines", "Lines around the cells of this block",
                         lambda on: {"borders": on})
            self._sep()
            remove = QPushButton("Remove")
            remove.setCursor(Qt.PointingHandCursor)
            remove.setToolTip("Take all photos of this block out of the document")
            remove.setFocusPolicy(Qt.NoFocus)
            remove.clicked.connect(self.removed)
            self._lay.addWidget(remove)
            self._lay.addStretch(1)
        for (name, value), button in self._buttons.items():
            if button.isCheckable():
                button.setChecked(block.get(name) == value)
        self.adjustSize()
        self.show()

    def show_cell_photo(self, photo: dict):
        """Bar of a photo standing in a cell of the document's own table."""
        for row in (self.facts_row, self.look_row):
            row.show()
        if self._shown != "cell":
            self._clear()
            self._shown = "cell"
            for value, text, tip in SIZE_CHOICES:
                self._button("size", value, text, tip)
            self._sep()
            for value, text, tip in WRAP_CHOICES:
                self._button("wrap", value, text, tip)
            self._lay.addStretch(1)
        crowded = bool(photo.get("no_room"))
        shown = dict(photo, wrap="front") if crowded else photo
        for (name, value), button in self._buttons.items():
            button.setChecked(shown.get(name) == value)
        self.lbl_note.setVisible(crowded)
        self.adjustSize()
        self.show()

    def wheelEvent(self, event):
        event.ignore()

    # a click on its words or between its buttons stays here: passed on, it would
    # reach the page under the bar and take the selection away
    def mousePressEvent(self, event):
        event.accept()

    def mouseReleaseEvent(self, event):
        event.accept()

    def mouseDoubleClickEvent(self, event):
        event.accept()


class PagePreview(QAbstractScrollArea):
    zoom_changed = pyqtSignal(float)
    scale_changed = pyqtSignal()                    # the pages want a sharper drawing
    photos_swapped = pyqtSignal(str, str)           # two photos of the grid pages
    photos_dropped = pyqtSignal(list, tuple)        # paths, (table, row, col)
    cell_photo_moved = pyqtSignal(tuple, tuple)     # from cell, to cell
    cell_photo_removed = pyqtSignal(tuple)
    cell_photo_changed = pyqtSignal(tuple, dict)    # cell, {"size" / "wrap" / "width"}
    # paths, the paragraph they go under, position (-1: last), the photo they go before ("" if none)
    block_drop = pyqtSignal(list, int, int, str)
    block_photo_removed = pyqtSignal(str)
    block_changed = pyqtSignal(int, dict)           # paragraph, {"cols" / "width" / "captions" / "borders"}
    block_removed = pyqtSignal(int)
    photo_opened = pyqtSignal(str)                  # look at it large
    photo_px_changed = pyqtSignal(list, int)        # photos, how large they are stored (0: as they are)
    caption_changed = pyqtSignal(str, str)          # a photo, the words written for it ("": automatic)
    block_photo_changed = pyqtSignal(int, str, dict)    # paragraph, one photo of its block,
    #                                                     {"width" / "height" / "ratio" / "align"}
    photos_turned = pyqtSignal(list, int)           # photos, degrees clockwise (90 or -90)
    existing_removed = pyqtSignal(list)             # pictures the document had (their numbers): delete them
    existing_taken = pyqtSignal(list)               # ... save them as files and put them on the list
    existing_edit = pyqtSignal(list)                # ... make them photos of ours where they stand

    def __init__(self, thumbs, parent=None):
        super().__init__(parent)
        self._thumbs = thumbs
        self._sizes: list[tuple] = []           # (w, h) of every page, points
        self._images: list = []                 # a QPixmap per page, or None
        self._cells: list = []                  # CellBox
        self._cell_photos: dict = {}            # (table, row, col) -> {"path", "page", "rect", "size", "wrap"}
        self._blocks: dict = {}                 # paragraph -> {"frames", "photos", "cols", "captions", ...}
        self._paragraphs: list = []             # ParaBox: photos can be put under them
        self._plan: DocPlan | None = None
        self._plan_page = 0                     # page where the grid pages begin
        self._label = "Page"
        self._zoom = 1.0
        self._photo_rects: list[tuple] = []     # (PhotoBox, QRectF) of the grid photos
        self._selected = None                   # {"kind": "cell", "key"} | {"kind": "block", "para", "path"}
        self._hover = None                      # the placed photo under the pointer
        self._drag = None
        self._drop = None                       # where what is dragged would land
        self._resize = None
        self._pending: list[tuple] = []         # sketched until the page is drawn again
        self._busy = False
        self._file_info: dict = {}              # photo -> {"px", "weight", "caption"}
        self._sharp: tuple = (set(), 0.0)       # the pages drawn sharp, and at what resolution
        self._expect = None                     # a size just given, shown until the page is drawn again
        self._existing: dict = {}               # picture the document had -> {"page", "rect", "group", ...}
        self._bar_para = None                   # the block the bar was last about
        self.setFrameShape(QFrame.NoFrame)
        self.setMinimumHeight(160)
        self.setAcceptDrops(True)
        self.setFocusPolicy(Qt.StrongFocus)
        self.viewport().setMouseTracking(True)
        self.viewport().setAcceptDrops(True)
        self.verticalScrollBar().setSingleStep(30)
        self.horizontalScrollBar().setSingleStep(30)
        self._scroll = SmoothScrollDelegate(self)
        self.bar = SelectionBar(self.viewport())
        self.bar.changed.connect(self._on_bar_changed)
        self.bar.removed.connect(self._on_bar_removed)
        self.bar.asked.connect(self._on_bar_asked)
        self.verticalScrollBar().valueChanged.connect(self._place_bar)
        self.horizontalScrollBar().valueChanged.connect(self._place_bar)
        self.verticalScrollBar().valueChanged.connect(self._want_sharper)
        self.horizontalScrollBar().valueChanged.connect(self._want_sharper)
        thumbs.ready.connect(lambda _path: self.viewport().update())

    # ── Content ───────────────────────────────────────────────────────────
    def set_plan(self, plan: DocPlan | None, page_label: str = "Page"):
        """Sketch the grid pages from their plan (no drawn pages yet)."""
        self._plan, self._plan_page, self._label = plan, 0, page_label
        self._sizes = [(plan.page_w, plan.page_h)] * plan.pages if plan is not None else []
        self._images = [None] * len(self._sizes)
        self._cells, self._cell_photos, self._blocks, self._paragraphs = [], {}, {}, []
        self._existing = {}
        self._pending, self._busy, self._selected, self._hover = [], False, None, None
        self._update_scroll_range()
        self._place_bar()
        self.viewport().update()

    def set_document(self, sizes, images, cells, plan: DocPlan | None, plan_page: int,
                     paragraphs=(), cell_photos=None, blocks=None, existing=None):
        """Show the drawn document. ``plan_page``: the page its grid pages
        (``plan``) begin on. ``paragraphs``: where photos can be put under a
        line of text. ``cell_photos``: {(table, row, col): {"path", "page",
        "rect", "size", "wrap"}} — the photos in the document's own cells
        ("rect" None when the picture was not found on the page).
        ``blocks``: {paragraph: {"frames": [(page, rect)], "photos": [(page,
        rect, path)], "cols", "captions", "borders", "width"}}.
        ``existing``: {number: {"page", "rect", "group"}} — the pictures the
        document had before ("group": set for the photos of one table)."""
        self._existing = dict(existing or {})
        self._sizes, self._images = list(sizes), list(images)
        self._cells = list(cells)
        self._cell_photos = dict(cell_photos or {})
        self._blocks = dict(blocks or {})
        self._paragraphs = list(paragraphs)
        self._plan, self._plan_page, self._label = plan, plan_page, "Page"
        self._pending, self._busy, self._hover, self._expect = [], False, None, None
        sel = self._selected
        if sel is not None:                     # what was selected may be gone, or have moved
            if sel["kind"] == "cell" and sel["key"] not in self._cell_photos:
                self._selected = None
            elif sel["kind"] == "own" and sel["k"] not in self._existing:
                self._selected = None
            elif sel["kind"] == "block":
                block = self._blocks.get(sel["para"])
                if block is None:
                    self._selected = None
                elif sel.get("path") and sel["path"] not in [p for _pg, _r, p in block["photos"]]:
                    sel["path"] = None
        self._update_scroll_range()
        self._place_bar()
        self.viewport().update()

    def settled(self):
        """The page is drawn for what was asked last, though nothing on it
        changed: what was sketched meanwhile goes, and so does the waiting."""
        self._pending, self._expect = [], None
        self.set_busy(False)
        self._place_bar()

    def set_images(self, images, sharp=None, dpi: float = 0.0):
        """The same pages drawn anew: those in ``sharp`` at ``dpi``, the rest small."""
        if len(images) == len(self._sizes):
            self._images = list(images)
            self._sharp = (set(range(len(images))) if sharp is None else set(sharp), dpi)
            self.viewport().update()

    def visible_pages(self) -> set:
        """Pages on the screen, and one on either side of them."""
        view = QRectF(self.viewport().rect())
        seen = {i for i, (w, h) in enumerate(self._sizes) if self._on_page(i, (0, 0, w, h)).intersects(view)}
        if not seen:
            return set(range(min(3, len(self._sizes))))
        return {i for page in seen for i in (page - 1, page, page + 1) if 0 <= i < len(self._sizes)}

    def _want_sharper(self, *_):
        """Scrolled to pages that were drawn small: ask for them."""
        sharp, dpi = self._sharp
        if self._sizes and (not self.visible_pages() <= sharp or abs(dpi - self.wanted_dpi()) > 1):
            self.scale_changed.emit()

    def set_file_info(self, info: dict):
        """{photo: {"px": stored size in pixels or 0, "weight": its bytes in the
        file or None, "caption": the words written for it or ""}}."""
        self._file_info = dict(info)
        self._place_bar()

    def set_busy(self, busy: bool):
        """The document is being drawn again: say so on the page."""
        if busy != self._busy:
            self._busy = busy
            self.viewport().update()

    def selected(self):
        return dict(self._selected) if self._selected else None

    def select_block(self, para: int, path=None):
        self._selected = {"kind": "block", "para": para, "path": path}
        self._place_bar()
        self.viewport().update()

    def select_cell(self, key: tuple):
        self._selected = {"kind": "cell", "key": tuple(key)}
        self._place_bar()
        self.viewport().update()

    def clear_selection(self):
        self._selected = None
        self._place_bar()
        self.viewport().update()

    def zoom(self) -> float:
        return self._zoom

    def step_zoom(self, direction: int):
        nearest = min(range(len(ZOOM_STEPS)), key=lambda i: abs(ZOOM_STEPS[i] - self._zoom))
        index = max(0, min(len(ZOOM_STEPS) - 1, nearest + direction))
        if ZOOM_STEPS[index] != self._zoom:
            # the point in the middle of the view stays there: one zooms into what one looks at
            middle = QPointF(self.viewport().rect().center())
            spot = None
            if self._sizes:
                page = min(range(len(self._sizes)), key=lambda i: self._away(i, middle))
                k, origin = self._scale(), self._on_page(page, (0, 0, 0, 0))
                spot = (page, (middle.x() - origin.left()) / k, (middle.y() - origin.top()) / k)
            self._zoom = ZOOM_STEPS[index]
            self._update_scroll_range()
            if spot is not None:
                page, x, y = spot
                now = self._on_page(page, (x, y, 0, 0))
                for bar, by in ((self.horizontalScrollBar(), now.left() - middle.x()),
                                (self.verticalScrollBar(), now.top() - middle.y())):
                    bar.setValue(int(round(bar.value() + by)))
            self._place_bar()
            self.viewport().update()
            self.zoom_changed.emit(self._zoom)
            self.scale_changed.emit()

    def wanted_dpi(self) -> float:
        """Resolution at which the pages are sharp at the present size."""
        dpi = self._scale() * 72 * self.devicePixelRatioF()
        return float(min(220, max(60, round(dpi / 10) * 10)))

    def refresh_theme(self):
        self.bar.refresh_theme()
        self.viewport().update()

    # ── Geometry ──────────────────────────────────────────────────────────
    def _slot(self) -> tuple[float, float]:
        """The largest page: every page gets a place of this size."""
        if not self._sizes:
            return 595.3, 841.9
        return max(w for w, _h in self._sizes), max(h for _w, h in self._sizes)

    def _scale(self) -> float:
        """View px per point: at zoom 1 a whole page fits the view."""
        slot_w, slot_h = self._slot()
        view = self.viewport().size()
        fit = min((view.height() - 2 * EDGE) / slot_h, (view.width() - 2 * EDGE) / slot_w)
        return max(0.05, fit * self._zoom)

    def _per_row(self) -> int:
        slot_w = self._slot()[0] * self._scale()
        return max(1, int((self.viewport().width() - 2 * EDGE + PAGE_GAP) // (slot_w + PAGE_GAP)))

    def _page_origin(self, page: int) -> tuple[float, float]:
        """Top-left of a page in content px (before scrolling)."""
        k = self._scale()
        slot_w, slot_h = (v * k for v in self._slot())
        per_row = self._per_row()
        shown = min(per_row, max(1, len(self._sizes)))
        row_w = shown * slot_w + (shown - 1) * PAGE_GAP
        x0 = max(EDGE, (self.viewport().width() - row_w) / 2)       # the row of pages is centred
        w, h = self._sizes[page]
        return (x0 + (page % per_row) * (slot_w + PAGE_GAP) + (slot_w - w * k) / 2,
                EDGE + (page // per_row) * (slot_h + PAGE_GAP) + (slot_h - h * k) / 2)

    def _update_scroll_range(self):
        if not self._sizes:
            self.verticalScrollBar().setRange(0, 0)
            self.horizontalScrollBar().setRange(0, 0)
            return
        k = self._scale()
        slot_w, slot_h = (v * k for v in self._slot())
        rows = -(-len(self._sizes) // self._per_row())
        height = 2 * EDGE + rows * slot_h + (rows - 1) * PAGE_GAP
        width = 2 * EDGE + slot_w
        view = self.viewport().size()
        self.verticalScrollBar().setPageStep(view.height())
        self.horizontalScrollBar().setPageStep(view.width())
        self.verticalScrollBar().setRange(0, max(0, int(height - view.height())))
        self.horizontalScrollBar().setRange(0, max(0, int(width - view.width())))

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._update_scroll_range()
        self._place_bar()
        self.scale_changed.emit()

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            self.step_zoom(1 if event.angleDelta().y() > 0 else -1)
            event.accept()
        else:
            super().wheelEvent(event)

    def _on_page(self, page: int, rect) -> QRectF:
        """A rect given in points on a page → view px."""
        k = self._scale()
        ox, oy = self._page_origin(page)
        sx, sy = self.horizontalScrollBar().value(), self.verticalScrollBar().value()
        return QRectF(ox + rect[0] * k - sx, oy + rect[1] * k - sy, rect[2] * k, rect[3] * k)

    def _to_page(self, page: int, rect: QRectF) -> tuple:
        """A view rect → points on a page."""
        k = self._scale()
        origin = self._on_page(page, (0, 0, 0, 0))
        return ((rect.left() - origin.left()) / k, (rect.top() - origin.top()) / k,
                rect.width() / k, rect.height() / k)

    def _away(self, page: int, point: QPointF) -> float:
        """How far a point of the view is from a page, view px (0: on it)."""
        w, h = self._sizes[page]
        sheet = self._on_page(page, (0, 0, w, h))
        return max(sheet.left() - point.x(), point.x() - sheet.right(), 0.0) + \
            max(sheet.top() - point.y(), point.y() - sheet.bottom(), 0.0)

    def _page_at(self, pos):
        point = QPointF(pos)
        return next((i for i, (w, h) in enumerate(self._sizes)
                     if self._on_page(i, (0, 0, w, h)).contains(point)), None)

    # ── The photos placed in the document ─────────────────────────────────
    def _cell_rect(self, key):
        return next(((c.page, c.rect) for c in self._cells if c.key == key), None)

    def _items(self) -> list[dict]:
        """Every photo placed in the document, as something on a page."""
        out = []
        for key, photo in self._cell_photos.items():
            page, rect = photo.get("page"), photo.get("rect")
            if rect is None:                    # not found on the page: its cell stands for it
                where = self._cell_rect(key)
                if where is None:
                    continue
                page, (x, y, w, h) = where
                rect = (x + 2, y + 2, max(4.0, w - 4), max(4.0, h - 4))
            out.append({"kind": "cell", "key": key, "path": photo["path"], "page": page, "rect": rect})
        for para, block in self._blocks.items():
            for order, (page, rect, path) in enumerate(block["photos"]):
                out.append({"kind": "block", "para": para, "order": order, "path": path,
                            "page": page, "rect": rect})
        for k, picture in self._existing.items():   # what the document had before
            out.append({"kind": "own", "k": k, "path": None, "page": picture["page"],
                        "rect": picture["rect"], "group": picture.get("group")})
        return out

    def _item_at(self, pos):
        point = QPointF(pos)
        for item in reversed(self._items()):
            if self._on_page(item["page"], item["rect"]).contains(point):
                return item
        return None

    def _same(self, a, b) -> bool:
        if a is None or b is None or a["kind"] != b["kind"]:
            return False
        if a["kind"] == "own":
            return a["k"] == b["k"]
        return a["key"] == b["key"] if a["kind"] == "cell" else \
            (a["para"] == b["para"] and a.get("path") == b.get("path"))

    def _selected_item(self):
        sel = self._selected
        if sel is None or (sel["kind"] == "block" and not sel.get("path")):
            return None
        return next((item for item in self._items() if self._same(item, sel)), None)

    def select_existing(self, k: int):
        self._selected = {"kind": "own", "k": k}
        self._place_bar()
        self.viewport().update()

    def _cross(self, item) -> QRectF:
        """The cross that takes a photo out: inside its top right corner, clear
        of the corner itself — that is where one pulls to change the size."""
        rect = self._on_page(item["page"], item["rect"])
        if rect.width() >= 4 * CROSS and rect.height() >= 3 * CROSS:
            return QRectF(rect.right() - CROSS - 8.0, rect.top() + 8.0, CROSS, CROSS)
        # a small photo: beside it, or the cross would cover what one grabs to drag it
        return QRectF(rect.right() + HANDLE / 2 + 3.0, rect.top() - CROSS / 2, CROSS, CROSS)

    def _reach(self, item) -> QRectF:
        """The photo together with its cross: while the pointer is in here the cross stays."""
        return self._on_page(item["page"], item["rect"]).united(self._cross(item)).adjusted(-4, -4, 4, 4)

    def _handles(self, item) -> list[tuple]:
        """(corner name, square) for the four corners."""
        r = self._on_page(item["page"], item["rect"])
        spots = {"tl": r.topLeft(), "tr": r.topRight(), "bl": r.bottomLeft(), "br": r.bottomRight()}
        return [(name, QRectF(pt.x() - HANDLE / 2, pt.y() - HANDLE / 2, HANDLE, HANDLE))
                for name, pt in spots.items()]

    def _block_at(self, pos):
        point = QPointF(pos)
        for para, block in self._blocks.items():
            for page, rect in block["frames"]:
                if self._on_page(page, rect).adjusted(-4, -4, 4, 4).contains(point):
                    return para
        return None

    def _cell_at(self, pos):
        point = QPointF(pos)
        for cell in self._cells:
            if self._on_page(cell.page, cell.rect).contains(point):
                return cell
        return None

    def _grid_photo_at(self, pos):
        for box, rect in reversed(self._photo_rects):
            if rect.contains(QPointF(pos)):
                return box
        return None

    def _para_at(self, pos):
        """The paragraph a photo dropped here would go under: the line of text
        under the pointer, or the nearest one just above or below it."""
        point = QPointF(pos)
        page = self._page_at(pos)
        if page is None:
            return None
        reach = 14.0 * self._scale()
        best, best_gap = None, reach
        for para in self._paragraphs:
            if para.page != page:
                continue
            rect = self._on_page(page, para.rect)
            gap = max(rect.top() - point.y(), point.y() - rect.bottom(), 0.0)
            if gap < best_gap or (gap == best_gap and best is None):
                best, best_gap = para, gap
        return best

    def _spot_in_block(self, para: int, pos):
        """Where in a block a photo dropped at ``pos`` would stand: (position
        among the block's photos, the line that marks it as (page, x, top,
        height) in points)."""
        photos = self._blocks[para]["photos"]
        if not photos:
            return -1, None
        point = QPointF(pos)
        rows: list[list] = []                    # the photos row by row: [(order, page, rect)]
        for order, (page, rect, _path) in enumerate(photos):
            if rows and rows[-1][0][1] == page and abs(rows[-1][0][2][1] - rect[1]) < 6:
                rows[-1].append((order, page, rect))
            else:
                rows.append([(order, page, rect)])

        def span(row):
            top = min(r[1] for _o, _p, r in row)
            return top, max(r[1] + r[3] for _o, _p, r in row) - top

        def away(row):
            top, height = span(row)
            box = self._on_page(row[0][1], (0, top, 1, height))
            return max(box.top() - point.y(), point.y() - box.bottom(), 0.0)

        row = min(rows, key=away)
        top, height = span(row)
        gap = (row[1][2][0] - (row[0][2][0] + row[0][2][2])) if len(row) > 1 else 8.0
        for order, page, rect in row:
            if point.x() < self._on_page(page, rect).center().x():
                return order, (page, rect[0] - gap / 2, top, height)
        order, page, rect = row[-1]
        return order + 1, (page, rect[0] + rect[2] + gap / 2, top, height)

    def _target(self, pos, source=None):
        """Where something dropped at ``pos`` would land: None, ("cell",
        CellBox), ("spot", paragraph, position, marker) inside a block, or
        ("under", ParaBox) for a line of text."""
        para = self._block_at(pos)
        if para is not None:
            position, marker = self._spot_in_block(para, pos)
            return ("spot", para, position, marker)
        cell = self._cell_at(pos)
        if cell is not None:
            if source is not None and source["kind"] == "cell" and source["key"] == cell.key:
                return None
            return ("cell", cell)
        line = self._para_at(pos)
        return ("under", line) if line is not None else None

    # ── The bar ───────────────────────────────────────────────────────────
    def _subject(self):
        """The photo the bar's size and weight are about: the selected one,
        or the first photo of a selected block."""
        item = self._selected_item()
        sel = self._selected
        if item is None and sel is not None and sel["kind"] == "block":
            item = next((i for i in self._items() if i["kind"] == "block" and i["para"] == sel["para"]), None)
        return item

    def _place_bar(self, *_):
        sel = self._selected
        para = sel["para"] if sel is not None and sel["kind"] == "block" else None
        if para != self._bar_para:              # "All photos" was meant for that block only
            self._bar_para = para
            self.bar.btn_all.setChecked(False)
        if self._resize is not None or (self._drag is not None and self._drag["active"]):
            self.bar.hide()                     # it would cover where the photo is going
            return
        anchor = None
        if sel is not None and sel["kind"] == "block" and sel["para"] in self._blocks:
            block = self._blocks[sel["para"]]
            frames = [self._on_page(page, rect) for page, rect in block["frames"]]
            view = QRectF(self.viewport().rect())
            anchor = next((f for f in frames if f.intersects(view)), frames[0] if frames else None)
            chosen = self._selected_item()
            if chosen is not None:              # one photo of it: the block may go over two pages
                anchor = self._on_page(chosen["page"], chosen["rect"])
            if anchor is not None:
                self.bar.show_block(block)
        elif sel is not None and sel["kind"] == "cell" and sel["key"] in self._cell_photos:
            item = self._selected_item()
            if item is not None:
                anchor = self._on_page(item["page"], item["rect"])
                self.bar.show_cell_photo(self._cell_photos[sel["key"]])
        elif sel is not None and sel["kind"] == "own" and sel["k"] in self._existing:
            picture = self._existing[sel["k"]]
            anchor = self._on_page(picture["page"], picture["rect"])
            self.bar.show_existing(picture.get("group") is not None)
        if anchor is None or not anchor.intersects(QRectF(self.viewport().rect())):
            self.bar.hide()
            return
        subject = self._subject() if sel["kind"] != "own" else None
        if subject is not None:
            info = self._file_info.get(subject["path"], {})
            weight = info.get("weight")
            whole = sel["kind"] == "block" and not sel.get("path")
            caption = None
            if sel["kind"] == "block":
                if whole:                       # the whole block: what all its photos weigh
                    known = [self._file_info.get(path, {}).get("weight") for _pg, _r, path in block["photos"]]
                    weight = sum(known) if all(v is not None for v in known) else None
                elif block.get("captions"):
                    caption = info.get("caption") or ""
            width, height = subject["rect"][2], subject["rect"][3]
            if self._expect is not None and self._expect["sel"] == sel:
                width, height = self._expect["size"]        # just given: the page follows in a moment
            self.bar.set_facts(width, height, info.get("px", 1600), weight,
                               whole, self._keeps_ratio(sel), caption, self._setting(sel, "align", "center"),
                               sel["kind"] == "block" and not whole and len(block["photos"]) > 1)
        size = self.bar.sizeHint()
        x = max(4.0, min(anchor.left(), self.viewport().width() - size.width() - 4.0))
        y = anchor.top() - size.height() - 10.0
        if y < 4.0:
            y = min(anchor.bottom() + 10.0, self.viewport().height() - size.height() - 4.0)
        self.bar.move(int(x), int(y))

    def _setting(self, sel, name: str, default):
        """A setting of what is selected: for a photo of a block its own, else
        the block's; for a photo in a cell, its own."""
        if sel["kind"] == "cell":
            value = self._cell_photos.get(sel["key"], {}).get(name)
        else:
            block = self._blocks.get(sel["para"], {})
            value = (block.get("own") or {}).get(sel.get("path"), {}).get(name) if sel.get("path") else None
            if value is None:
                value = block.get(name)
        return default if value is None else value

    def _keeps_ratio(self, sel) -> bool:
        return bool(self._setting(sel, "ratio", True))

    def _for_all(self, sel) -> bool:
        """Whether a change goes to every photo of the selected block."""
        return sel["kind"] == "block" and (not sel.get("path") or self.bar.for_all())

    def _remember(self, sel, change: dict, for_all: bool):
        """Take a change into what the page knows about its photos at once.
        The page itself is drawn again a moment later; until then the bar
        must show what was just chosen, not what it was before."""
        shown = ("size", "wrap", "ratio", "align", "cols", "captions", "borders")
        news = {name: value for name, value in change.items() if name in shown}
        if sel["kind"] == "cell":
            photo = self._cell_photos.get(sel["key"], {})
            photo.update(news)
            if news.get("size") in ("width", "custom") or news.get("wrap") == "front":
                photo["no_room"] = False
        else:
            block = self._blocks.get(sel["para"])
            if block is None:
                return
            if for_all:
                block.update(news)
                for single in (block.get("own") or {}).values():
                    for name in news:
                        single.pop(name, None)
            else:
                block.setdefault("own", {}).setdefault(sel["path"], {}).update(news)
        if change.get("width"):
            subject = self._subject()
            if subject is not None:
                _x, _y, w, h = subject["rect"]
                height = change.get("height") or change["width"] * h / max(1.0, w)
                self._expect = {"sel": dict(sel), "size": (change["width"], height)}

    def _apply(self, sel, change: dict):
        """Send a change of size, ratio or alignment where it belongs."""
        whole = sel["kind"] == "block" and (self._for_all(sel) or bool(set(change) & {"cols", "captions", "borders"}))
        self._remember(sel, change, whole)
        self._place_bar()
        if sel["kind"] == "cell":
            self.cell_photo_changed.emit(sel["key"], change)
        elif self._for_all(sel) or set(change) & {"cols", "captions", "borders"}:
            self.block_changed.emit(sel["para"], change)
        else:
            self.block_photo_changed.emit(sel["para"], sel["path"], change)

    def _on_bar_changed(self, change: dict):
        sel = self._selected
        if sel is None:
            return
        subject = self._subject()
        if "all" in change:                     # only says whom the next changes are for
            return
        if "px" in change or "rotate" in change:        # how large it is stored; how it is turned
            if self._for_all(sel):
                paths = [path for _pg, _r, path in self._blocks[sel["para"]]["photos"]]
            else:
                paths = [subject["path"]] if subject is not None else []
            if paths and "px" in change:
                self.photo_px_changed.emit(paths, int(change["px"]))
            elif paths:
                for item in self._items():
                    if item["path"] in paths:
                        self._pending.append(("frame", item["page"], item["rect"], None))
                self.viewport().update()
                self.photos_turned.emit(paths, int(change["rotate"]))
            return
        if "caption" in change:
            if subject is not None:
                self.caption_changed.emit(subject["path"], change["caption"])
            return
        if "ratio" in change and not change["ratio"] and subject is not None:
            # from now on its sides are set apart: they begin as they are
            change = dict(change, width=subject["rect"][2], height=subject["rect"][3])
        if "w_cm" in change or "h_cm" in change:        # a size typed in
            if subject is None:
                return
            x, y, w, h = subject["rect"]
            if self._keeps_ratio(sel):
                width = change["w_cm"] * CM if "w_cm" in change else w * (change["h_cm"] * CM) / max(1.0, h)
                width = max(MIN_SIDE, width)
                change, frame = {"width": width}, (x, y, width, width * h / max(1.0, w))
            else:
                width = max(MIN_SIDE, change["w_cm"] * CM) if "w_cm" in change else w
                height = max(MIN_SIDE / 2, change["h_cm"] * CM) if "h_cm" in change else h
                change, frame = {"width": width, "height": height}, (x, y, width, height)
            self._pending.append(("frame", subject["page"], frame, None))
            self.viewport().update()
            if sel["kind"] == "cell":
                change["size"] = "custom"
        self._apply(sel, change)

    def _on_bar_asked(self, what: str):
        """Edit here / Take out / Delete, for a picture the document had."""
        sel = self._selected
        if sel is None or sel["kind"] != "own" or sel["k"] not in self._existing:
            return
        k, picture = sel["k"], self._existing[sel["k"]]
        if what == "delete":
            return self._remove({"kind": "own", "k": k, "page": picture["page"], "rect": picture["rect"]})
        group = picture.get("group")
        together = sorted(n for n, other in self._existing.items() if other.get("group") == group) \
            if what == "edit" and group is not None else [k]
        for n in together:
            self._pending.append(("veil", self._existing[n]["page"], self._existing[n]["rect"], None))
        self._selected = None
        self._place_bar()
        self.viewport().update()
        (self.existing_edit if what == "edit" else self.existing_taken).emit(together)

    def _on_bar_removed(self):
        sel = self._selected
        if sel is not None and sel["kind"] == "block":
            for page, rect in self._blocks.get(sel["para"], {}).get("frames", ()):
                self._pending.append(("veil", page, rect, None))
            self._selected = None
            self._place_bar()
            self.viewport().update()
            self.block_removed.emit(sel["para"])

    def _forget(self, item):
        """A photo leaves its place on the page at once: veiled until the page
        is drawn again, it must not be grabbed, moved or taken out a second time."""
        if item["kind"] == "cell":
            self._cell_photos.pop(item["key"], None)
        elif item["kind"] == "own":
            self._existing.pop(item["k"], None)
        elif item["para"] in self._blocks:
            block = self._blocks[item["para"]]
            block["photos"] = [photo for photo in block["photos"] if photo[2] != item["path"]]

    def _remove(self, item):
        """Take a placed photo out of the document."""
        self._pending.append(("veil", item["page"], item["rect"], None))
        if self._same(item, self._selected):
            self._selected = {"kind": "block", "para": item["para"], "path": None} \
                if item["kind"] == "block" else None
        self._hover = None
        self._forget(item)
        self._place_bar()
        self.viewport().update()
        if item["kind"] == "cell":
            self.cell_photo_removed.emit(item["key"])
        elif item["kind"] == "own":
            self.existing_removed.emit([item["k"]])
        else:
            self.block_photo_removed.emit(item["path"])

    # ── The mouse ─────────────────────────────────────────────────────────
    def mousePressEvent(self, event):
        if event.button() != Qt.LeftButton:
            return super().mousePressEvent(event)
        self.setFocus(Qt.MouseFocusReason)
        pos = event.pos()
        chosen = self._selected_item()
        if chosen is not None and chosen["kind"] != "own":
            for corner, square in self._handles(chosen):
                if square.adjusted(-3, -3, 3, 3).contains(QPointF(pos)):
                    rect = self._on_page(chosen["page"], chosen["rect"])
                    fixed = {"tl": rect.bottomRight(), "tr": rect.bottomLeft(), "bl": rect.topRight(),
                             "br": rect.topLeft()}[corner]
                    self._resize = {"item": chosen, "fixed": fixed, "start": QRectF(rect), "rect": QRectF(rect),
                                    "free": not self._keeps_ratio(self._selected)}
                    self.bar.hide()
                    return
        for item in (chosen, self._hover):
            if item is not None and self._cross(item).contains(QPointF(pos)):
                return self._remove(item)
        item = self._item_at(pos)
        if item is not None and item["kind"] == "own":      # a picture the document had: selected, not dragged
            self._selected = {"kind": "own", "k": item["k"]}
            self._place_bar()
            self.viewport().update()
            return
        if item is not None:
            self._selected = {"kind": "cell", "key": item["key"]} if item["kind"] == "cell" \
                else {"kind": "block", "para": item["para"], "path": item["path"]}
            self._drag = dict(item, start=pos, at=pos, active=False)
            self._place_bar()
            self.viewport().setCursor(Qt.ClosedHandCursor)
            self.viewport().update()
            return
        box = self._grid_photo_at(pos)
        if box is not None:
            self._selected = None
            self._place_bar()
            self._drag = {"kind": "grid", "path": box.path, "box": box, "start": pos, "at": pos, "active": False}
            self.viewport().setCursor(Qt.ClosedHandCursor)
            self.viewport().update()
            return
        para = self._block_at(pos)
        self._selected = {"kind": "block", "para": para, "path": None} if para is not None else None
        self._place_bar()
        self.viewport().update()

    def mouseMoveEvent(self, event):
        pos = event.pos()
        if self._resize is not None:
            r = self._resize
            start, fixed = r["start"], r["fixed"]
            width = max(MIN_SIDE * self._scale(), abs(pos.x() - fixed.x()))
            if r["free"]:                       # each side by itself
                height = max(MIN_SIDE / 2 * self._scale(), abs(pos.y() - fixed.y()))
            else:
                height = width * start.height() / max(1.0, start.width())
            left = fixed.x() if pos.x() >= fixed.x() else fixed.x() - width
            top = fixed.y() if abs(fixed.y() - start.top()) < 0.5 else fixed.y() - height
            r["rect"] = QRectF(left, top, width, height)
            self.viewport().update()
            return
        drag = self._drag
        if drag is None:
            hover = self._item_at(pos)
            chosen = self._selected_item()
            if hover is None and self._hover is not None and self._reach(self._hover).contains(QPointF(pos)):
                hover = self._hover             # on the way to a cross that stands beside its photo
            if not self._same(hover, self._hover) and not (hover is None and self._hover is None):
                self._hover = hover
                self.viewport().update()
            cursor = Qt.ArrowCursor
            if chosen is not None and chosen["kind"] != "own" and any(
                    sq.adjusted(-3, -3, 3, 3).contains(QPointF(pos)) for _c, sq in self._handles(chosen)):
                corner = next(c for c, sq in self._handles(chosen) if sq.adjusted(-3, -3, 3, 3).contains(QPointF(pos)))
                cursor = Qt.SizeFDiagCursor if corner in ("tl", "br") else Qt.SizeBDiagCursor
            elif any(item is not None and self._cross(item).contains(QPointF(pos)) for item in (chosen, hover)):
                cursor = Qt.PointingHandCursor
            elif hover is not None and hover["kind"] == "own":
                cursor = Qt.PointingHandCursor
            elif hover is not None or self._grid_photo_at(pos) is not None:
                cursor = Qt.OpenHandCursor
            self.viewport().setCursor(cursor)
            return super().mouseMoveEvent(event)
        if not drag["active"] and (pos - drag["start"]).manhattanLength() < 10:
            return
        if not drag["active"]:
            self.bar.hide()
        drag["active"], drag["at"] = True, pos
        other = self._grid_photo_at(pos) if drag["kind"] == "grid" else None
        if other is not None and other.path != drag["path"]:
            self._drop = ("swap", other)
        else:
            self._drop = self._target(pos, drag)
        self.viewport().update()

    def mouseReleaseEvent(self, event):
        if self._resize is not None:
            r, self._resize = self._resize, None
            item = r["item"]
            if abs(r["rect"].width() - r["start"].width()) > 2 or \
                    (r["free"] and abs(r["rect"].height() - r["start"].height()) > 2):
                change = {"width": r["rect"].width() / self._scale()}
                if r["free"]:
                    change["height"] = r["rect"].height() / self._scale()
                self._pending.append(("frame", item["page"], self._to_page(item["page"], r["rect"]), None))
                if item["kind"] == "cell":
                    self.cell_photo_changed.emit(item["key"], dict(change, size="custom"))
                else:
                    self._apply({"kind": "block", "para": item["para"], "path": item["path"]}, change)
            self._place_bar()
            self.viewport().update()
            return
        drag, self._drag = self._drag, None
        drop, self._drop = self._drop, None
        if drag is None:
            return super().mouseReleaseEvent(event)
        self.viewport().setCursor(Qt.OpenHandCursor)
        self.viewport().update()
        if not drag["active"] or drop is None:
            return self._place_bar()
        self._land([drag["path"]], drop, drag)

    def _land(self, paths, drop, source=None):
        """Carry out a drop; sketch it until the page is drawn again."""
        if drop[0] == "swap":
            self.photos_swapped.emit(paths[0], drop[1].path)
            return
        before = ""                             # the photo a drop into a block stands before
        if drop[0] == "spot":
            photos = self._blocks.get(drop[1], {}).get("photos", [])
            before = photos[drop[2]][2] if 0 <= drop[2] < len(photos) else ""
        moved = None
        if source is not None and source["kind"] in ("cell", "block"):
            self._pending.append(("veil", source["page"], source["rect"], None))
            moved = self._cell_photos.get(source["key"]) if source["kind"] == "cell" else None
            if not (drop[0] == "spot" and source["kind"] == "block" and source["para"] == drop[1]
                    and drop[2] in (source["order"], source["order"] + 1)):
                self._forget(source)
        if drop[0] == "cell":
            cell = drop[1]
            if moved is not None:               # it stands in that cell now; one there takes its place
                swapped = self._cell_photos.pop(cell.key, None)
                self._cell_photos[cell.key] = dict(moved, page=None, rect=None)
                if swapped is not None:
                    self._cell_photos[source["key"]] = dict(swapped, page=None, rect=None)
            x, y, w, h = cell.rect
            self._pending.append(("photo", cell.page, (x + 3, y + 3, max(6.0, w - 6), max(6.0, h - 6)), paths[0]))
            self._selected = {"kind": "cell", "key": cell.key}
            if source is not None and source["kind"] == "cell":
                self.cell_photo_moved.emit(source["key"], cell.key)
            else:
                self.photos_dropped.emit(list(paths), cell.key)
        elif drop[0] == "spot":
            _kind, para, position, marker = drop
            if source is not None and source["kind"] == "block" and source["para"] == para \
                    and position in (source["order"], source["order"] + 1):
                self._pending = [entry for entry in self._pending if entry[0] != "veil"]
                self._place_bar()
                return self.viewport().update()     # put down where it was: nothing to do
            if marker is not None:
                page, x, top, height = marker
                self._pending.append(("photo", page, (x - height * 0.3, top, height * 0.6, height), paths[0]))
            self._selected = {"kind": "block", "para": para, "path": paths[0]}
            self.block_drop.emit(list(paths), para, position, before)
        elif drop[0] == "under":
            line = drop[1]
            _x, y, _w, h = line.rect
            page_w = self._sizes[line.page][0]
            side, shown = 64.0, paths[:6]
            for i, path in enumerate(shown):
                self._pending.append(("photo", line.page, (page_w / 2 - len(shown) * (side + 6) / 2
                                                           + i * (side + 6), y + h + 6, side, side * 0.75), path))
            self._selected = {"kind": "block", "para": line.index, "path": paths[0]}
            self.block_drop.emit(list(paths), line.index, -1, "")
        self._place_bar()
        self.viewport().update()

    def mouseDoubleClickEvent(self, event):
        item = self._item_at(event.pos())
        box = self._grid_photo_at(event.pos()) if item is None else None
        path = item["path"] if item is not None else (box.path if box is not None else None)
        if path:
            self._drag = None
            self.photo_opened.emit(path)

    def keyPressEvent(self, event):
        item = self._selected_item()
        if event.key() in (Qt.Key_Delete, Qt.Key_Backspace) and item is not None:
            self._remove(item)
        elif event.key() == Qt.Key_Escape and self._selected is not None:
            self.clear_selection()
        else:
            super().keyPressEvent(event)

    def leaveEvent(self, event):
        if self._hover is not None:
            self._hover = None
            self.viewport().update()
        super().leaveEvent(event)

    def contextMenuEvent(self, event):
        pos = self.viewport().mapFromGlobal(event.globalPos())
        item = self._item_at(pos)
        if item is None:
            return
        menu = QMenu(self)
        if item["kind"] == "own":
            menu.addAction("Take it out to the list", lambda: self.existing_taken.emit([item["k"]]))
            menu.addAction("Delete it from the document", lambda: self._remove(item))
        else:
            menu.addAction("Look at the photo", lambda: self.photo_opened.emit(item["path"]))
            menu.addAction("Take the photo out of the document", lambda: self._remove(item))
        menu.exec_(event.globalPos())

    # ── Photos dragged in from the list ───────────────────────────────────
    def dragEnterEvent(self, event):
        if event.mimeData().hasFormat(PATHS_MIME):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if not event.mimeData().hasFormat(PATHS_MIME):
            return event.ignore()
        self._drop = self._target(event.pos())
        self.viewport().update()
        if self._drop is not None:
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, _event):
        self._drop = None
        self.viewport().update()

    def dropEvent(self, event):
        drop, self._drop = self._target(event.pos()), None
        self.viewport().update()
        if drop is None or not event.mimeData().hasFormat(PATHS_MIME):
            return event.ignore()
        paths = [p for p in bytes(event.mimeData().data(PATHS_MIME)).decode("utf-8").split("\n") if p]
        if not paths:
            return event.ignore()
        self._land(paths, drop)
        event.acceptProposedAction()

    # ── Painting ──────────────────────────────────────────────────────────
    def _draw_photo(self, p, rect: QRectF, path, crop=None, whole=False) -> QRectF:
        pm = self._thumbs.pixmap(path)
        if pm is not None and not pm.isNull():
            if whole:                           # all of the photo, inside the rect
                k = min(rect.width() / pm.width(), rect.height() / pm.height())
                fitted = QRectF(0, 0, pm.width() * k, pm.height() * k)
                fitted.moveCenter(rect.center())
                p.drawPixmap(fitted, pm, QRectF(pm.rect()))
                return fitted
            l, t, r, b = crop_box(pm.width(), pm.height(), crop)
            p.drawPixmap(rect, pm, QRectF(l, t, r - l, b - t))
        else:
            accent = themeColor()
            p.fillRect(rect, QColor(accent.red(), accent.green(), accent.blue(), 110))
        return rect

    def _sketch_plan(self, p, k):
        """The grid pages drawn from their plan (while there is no drawn page)."""
        plan = self._plan
        doc_font = QFont(self.font())
        doc_font.setFamilies(["Calibri", "Carlito", "Arial", "Helvetica Neue"])
        for line in plan.texts:
            if not self._bare(self._plan_page + line.page):
                continue
            doc_font.setBold(True)
            doc_font.setPixelSize(max(6, int((16 if line.kind == "title" else 13) * k)))
            p.setFont(doc_font)
            p.setPen(QColor("#000000"))
            p.drawText(self._on_page(self._plan_page + line.page, line.rect),
                       Qt.AlignLeft | Qt.AlignVCenter, line.text)
        for box in plan.photos:
            if not self._bare(self._plan_page + box.page):
                continue
            self._draw_photo(p, self._on_page(self._plan_page + box.page, box.rect), box.path, box.crop)
            if box.caption_rect is not None and box.caption:
                doc_font.setBold(False)
                doc_font.setPixelSize(max(5, int(plan.caption_h / 1.45 * k)))
                p.setFont(doc_font)
                p.setPen(QColor("#000000"))
                cap = self._on_page(self._plan_page + box.page, box.caption_rect)
                p.drawText(cap, Qt.AlignHCenter | Qt.AlignVCenter,
                           p.fontMetrics().elidedText(box.caption, Qt.ElideMiddle, int(cap.width() - 4)))

    def _tag(self, p, font, text, center_x, top, accent):
        p.setFont(font)
        width = p.fontMetrics().horizontalAdvance(text) + 12
        tag = QRectF(center_x - width / 2, top, width, 17)
        p.setPen(Qt.NoPen)
        p.setBrush(accent)
        p.drawRoundedRect(tag, 3, 3)
        p.setPen(QColor("#000000") if accent.lightness() > 140 else QColor("#ffffff"))
        p.drawText(tag, Qt.AlignCenter, text)

    def paintEvent(self, _event):
        p = QPainter(self.viewport())
        try:
            self._paint(p)
        finally:
            p.end()                                     # also when drawing fails or stops early: a painter
                                                        # left open aborts the program on macOS

    def _bare(self, page: int) -> bool:
        """Whether this page is there but has no drawn picture yet. A plan with only a
        title (no photos) has a page the document does not: nothing to sketch on it."""
        return 0 <= page < len(self._images) and self._images[page] is None

    def _paint(self, p):
        p.setRenderHint(QPainter.Antialiasing)
        p.setRenderHint(QPainter.SmoothPixmapTransform)
        view = QRectF(self.viewport().rect())
        p.fillRect(view, QColor("#1a1a1a") if isDarkTheme() else QColor("#e3e3e3"))
        self._photo_rects = []
        if not self._sizes:
            return
        accent = themeColor()
        tint = QColor(accent.red(), accent.green(), accent.blue(), 70)
        k = self._scale()
        drag = self._drag if self._drag and self._drag["active"] else None
        label_font = QFont(self.font())
        label_font.setPixelSize(10)
        badge_font = QFont(label_font)
        badge_font.setBold(True)

        for page, (w, h) in enumerate(self._sizes):
            sheet = self._on_page(page, (0, 0, w, h))
            if not sheet.intersects(view):
                continue
            p.setPen(QPen(QColor(0, 0, 0, 90), 1))
            p.setBrush(QColor("#ffffff"))               # paper is white in either theme
            p.drawRect(sheet)
            image = self._images[page] if page < len(self._images) else None
            if image is not None:
                p.drawPixmap(sheet, image, QRectF(image.rect()))
            p.setFont(label_font)
            p.setPen(QColor(0, 0, 0, 120))
            p.drawText(QRectF(sheet.left() + 6, sheet.bottom() - 18, sheet.width() - 12, 14),
                       Qt.AlignRight | Qt.AlignVCenter, f"{self._label} {page + 1}")

        if self._plan is not None:
            self._sketch_plan(p, k)
            for box in self._plan.photos:               # numbers, and what can be grabbed
                page = self._plan_page + box.page
                if not 0 <= page < len(self._sizes):
                    continue
                rect = self._on_page(page, box.rect)
                self._photo_rects.append((box, self._on_page(page, box.cell)))
                if not rect.intersects(view):
                    continue
                if drag is not None and drag["kind"] == "grid" and drag["path"] == box.path:
                    p.fillRect(rect, QColor(255, 255, 255, 170))        # lifted off the page
                if self._drop is not None and self._drop[0] == "swap" and self._drop[1].path == box.path:
                    p.setPen(QPen(accent, 3))
                    p.setBrush(tint)
                    p.drawRect(self._on_page(page, box.cell))
                label = str(box.index)
                p.setFont(badge_font)
                bw = max(18, p.fontMetrics().horizontalAdvance(label) + 8)
                if rect.width() > bw + 6 and rect.height() > 22:
                    badge = QRectF(rect.left() + 3, rect.top() + 3, bw, 16)
                    p.setPen(Qt.NoPen)
                    p.setBrush(QColor(0, 0, 0, 150))
                    p.drawRoundedRect(badge, 3, 3)
                    p.setPen(QColor("#ffffff"))
                    p.drawText(badge, Qt.AlignCenter, label)

        sel = self._selected
        shown_blocks = {sel["para"]} if sel is not None and sel["kind"] == "block" else set()
        if self._hover is not None and self._hover["kind"] == "block":
            shown_blocks.add(self._hover["para"])
        if drag is not None or (self._drop is not None and self._drop[0] in ("spot", "under")):
            shown_blocks.update(self._blocks)           # while dragging, every block shows itself
        for para in shown_blocks:                       # the frame of a block of photos
            for page, rect in self._blocks.get(para, {}).get("frames", ()):
                frame = self._on_page(page, rect).adjusted(-3, -3, 3, 3)
                if frame.intersects(view):
                    chosen = sel is not None and sel["kind"] == "block" and sel["para"] == para
                    p.setPen(QPen(accent, 1.5 if chosen else 1, Qt.DashLine))
                    p.setBrush(Qt.NoBrush)
                    p.drawRect(frame)

        chosen_item = self._selected_item()
        for item in self._items():                      # the placed photos
            rect = self._on_page(item["page"], item["rect"])
            if not rect.intersects(view):
                continue
            if drag is not None and self._same(drag, item):
                p.fillRect(rect, QColor(255, 255, 255, 170))
            is_chosen = self._same(item, chosen_item)
            if is_chosen or self._same(item, self._hover):
                p.setPen(QPen(accent, 2 if is_chosen else 1.5))
                p.setBrush(Qt.NoBrush)
                p.drawRect(rect)

        for kind, page, rect, path in self._pending:    # what was just done, until the page follows
            frame = self._on_page(page, rect)
            if kind == "veil":
                p.fillRect(frame, QColor(255, 255, 255, 215))
            elif kind == "photo":
                p.setOpacity(0.75)
                shown = self._draw_photo(p, frame, path, whole=True)
                p.setOpacity(1.0)
                p.setPen(QPen(accent, 1.5, Qt.DashLine))
                p.setBrush(Qt.NoBrush)
                p.drawRect(shown)
            else:
                p.setPen(QPen(accent, 1.5, Qt.DashLine))
                p.setBrush(tint)
                p.drawRect(frame)

        drop = self._drop
        if drop is not None and drop[0] == "cell":      # where the photo will land
            p.setPen(QPen(accent, 3))
            p.setBrush(tint)
            p.drawRect(self._on_page(drop[1].page, drop[1].rect))
        elif drop is not None and drop[0] == "spot" and drop[3] is not None:
            page, x, top, height = drop[3]
            line = self._on_page(page, (x, top, 0, height))
            a, b = QPointF(line.left(), line.top() - 4), QPointF(line.left(), line.bottom() + 4)
            p.setPen(QPen(QColor("#ffffff"), 7, Qt.SolidLine, Qt.RoundCap))     # stands out on any photo
            p.drawLine(a, b)
            p.setPen(QPen(accent, 4, Qt.SolidLine, Qt.RoundCap))
            p.drawLine(a, b)
            p.setPen(QPen(QColor("#ffffff"), 1.5))
            p.setBrush(accent)
            for end in (a, b):
                p.drawEllipse(end, 5.0, 5.0)
        elif drop is not None and drop[0] == "under":   # ... or the line it will go under
            para = drop[1]
            w, _h = self._sizes[para.page]
            line = self._on_page(para.page, para.rect)
            sheet = self._on_page(para.page, (0, 0, w, 1))
            p.setPen(Qt.NoPen)
            p.setBrush(tint)
            p.drawRect(line)
            y = line.bottom() + 2
            p.setPen(QPen(accent, 2, Qt.DashLine))
            p.drawLine(QPointF(sheet.left() + 8, y), QPointF(sheet.right() - 8, y))
            self._tag(p, badge_font, "Drop photos here", sheet.center().x(), y + 3, accent)

        if drag is None and self._resize is None:       # the cross, and the corners to pull
            for item in (chosen_item, self._hover):
                if item is None or (item is self._hover and self._same(item, chosen_item)):
                    continue
                cross = self._cross(item)
                p.setPen(QPen(QColor(0, 0, 0, 110), 1))
                p.setBrush(QColor("#ffffff"))
                p.drawEllipse(cross)
                p.setPen(QPen(QColor("#202020"), 1.6, Qt.SolidLine, Qt.RoundCap))
                c, a = cross.center(), CROSS * 0.2
                p.drawLine(QPointF(c.x() - a, c.y() - a), QPointF(c.x() + a, c.y() + a))
                p.drawLine(QPointF(c.x() - a, c.y() + a), QPointF(c.x() + a, c.y() - a))
            if chosen_item is not None and chosen_item["kind"] != "own":
                p.setPen(QPen(accent, 1.5))
                p.setBrush(QColor("#ffffff"))
                for _corner, square in self._handles(chosen_item):
                    p.drawRect(square)

        if self._resize is not None:                    # the size being pulled out
            rect = self._resize["rect"]
            p.setPen(QPen(accent, 1.5, Qt.DashLine))
            p.setBrush(tint)
            p.drawRect(rect)
            cm = 2.54 / 72 / k
            self._tag(p, badge_font, f"{rect.width() * cm:.1f} × {rect.height() * cm:.1f} cm",
                      rect.center().x(), rect.bottom() + 4, accent)

        if drag is not None:                            # the photo follows the pointer
            size = 72.0                                 # beside the pointer: the spot stays in sight
            ghost = QRectF(drag["at"].x() + 14, drag["at"].y() + 14, size, size * 0.75)
            p.setOpacity(0.9)
            self._draw_photo(p, ghost, drag["path"])
            p.setOpacity(1.0)
            p.setPen(QPen(accent, 2))
            p.setBrush(Qt.NoBrush)
            p.drawRect(ghost)

        if self._busy:                                  # the true page is on its way
            self._tag(p, badge_font, "Updating the page...", view.right() - 80, view.top() + 8, accent)
