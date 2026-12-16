"""Page preview — the Word document as it will be.

The pages are real: drawn by the layout engine from the very document that
will be saved (see core/doc_render), what it already contains included.
Whole pages stand side by side.

What can be done with the mouse:
  * drop photos from the list onto a table cell — they go into that cell,
    and when several are dropped, into the cells below it;
  * drop photos onto a line of text — a table is made under that paragraph,
    with a cell for each of them;
  * drag a photo of the grid pages onto another one to swap them, or onto a
    table cell or a line of text to put it there;
  * drag a photo from one place to another; right-click it to take it out.

While the engine is not available, or the pages are still being drawn, the
grid pages are sketched from their plan.
"""

from __future__ import annotations

from PyQt5.QtCore import QPointF, QRectF, Qt, pyqtSignal
from PyQt5.QtGui import QColor, QFont, QPainter, QPen
from PyQt5.QtWidgets import QAbstractScrollArea, QFrame, QMenu

from qfluentwidgets import SmoothScrollDelegate, isDarkTheme, themeColor

from app.core.doc_layout import DocPlan
from app.core.imaging import crop_box

PAGE_GAP = 18           # between pages, view px
EDGE = 16               # around the pages, view px
ZOOM_STEPS = [0.6, 1.0, 1.5, 2.0, 3.0]      # of "a whole page fits the view"
PATHS_MIME = "application/x-image-manager-paths"


class PagePreview(QAbstractScrollArea):
    zoom_changed = pyqtSignal(float)
    photos_swapped = pyqtSignal(str, str)           # two photos of the grid pages
    photos_dropped = pyqtSignal(list, tuple)        # paths, (table, row, col)
    cell_photo_moved = pyqtSignal(tuple, tuple)     # from cell, to cell
    cell_photo_removed = pyqtSignal(tuple)
    photos_dropped_under = pyqtSignal(list, int)    # paths, the paragraph they go under
    under_photo_removed = pyqtSignal(str)           # a photo standing under a paragraph
    under_photos_swapped = pyqtSignal(str, str)
    scale_changed = pyqtSignal()                    # the pages want a sharper drawing

    def __init__(self, thumbs, parent=None):
        super().__init__(parent)
        self._thumbs = thumbs
        self._sizes: list[tuple] = []           # (w, h) of every page, points
        self._images: list = []                 # a QPixmap per page, or None
        self._cells: list = []                  # CellBox
        self._placed: dict = {}                 # (table, row, col) -> photo path
        self._plan: DocPlan | None = None
        self._plan_page = 0                     # page where the grid pages begin
        self._label = "Page"
        self._zoom = 1.0
        self._photo_rects: list[tuple] = []     # (PhotoBox, QRectF) of the grid photos
        self._drag = None
        self._drop_cell = None                  # cell under something being dragged
        self._paragraphs: list = []             # ParaBox: photos can be put under them
        self._under: list[tuple] = []           # (page, rect, path) of the photos put under paragraphs
        self._drop_para = None                  # paragraph under something being dragged
        self.setFrameShape(QFrame.NoFrame)
        self.setMinimumHeight(160)
        self.setAcceptDrops(True)
        self.viewport().setMouseTracking(True)
        self.viewport().setAcceptDrops(True)
        self.verticalScrollBar().setSingleStep(30)
        self.horizontalScrollBar().setSingleStep(30)
        self._scroll = SmoothScrollDelegate(self)
        thumbs.ready.connect(lambda _path: self.viewport().update())

    # ── Content ───────────────────────────────────────────────────────────
    def set_plan(self, plan: DocPlan | None, page_label: str = "Page"):
        """Sketch the grid pages from their plan (no drawn pages yet)."""
        self._plan, self._plan_page, self._label = plan, 0, page_label
        self._sizes = [(plan.page_w, plan.page_h)] * plan.pages if plan is not None else []
        self._images = [None] * len(self._sizes)
        self._cells, self._placed = [], {}
        self._paragraphs, self._under = [], []
        self._update_scroll_range()
        self.viewport().update()

    def set_document(self, sizes, images, cells, placed, plan: DocPlan | None, plan_page: int,
                     paragraphs=(), under=()):
        """Show the drawn document. ``plan_page``: the page its grid pages
        (``plan``) begin on. ``paragraphs``: where photos can be put under a
        line of text; ``under``: (page, rect, path) of those already there."""
        self._sizes, self._images = list(sizes), list(images)
        self._cells, self._placed = list(cells), dict(placed)
        self._paragraphs, self._under = list(paragraphs), list(under)
        self._plan, self._plan_page, self._label = plan, plan_page, "Page"
        self._update_scroll_range()
        self.viewport().update()

    def set_images(self, images):
        """The same pages drawn sharper."""
        if len(images) == len(self._sizes):
            self._images = list(images)
            self.viewport().update()

    def zoom(self) -> float:
        return self._zoom

    def step_zoom(self, direction: int):
        nearest = min(range(len(ZOOM_STEPS)), key=lambda i: abs(ZOOM_STEPS[i] - self._zoom))
        index = max(0, min(len(ZOOM_STEPS) - 1, nearest + direction))
        if ZOOM_STEPS[index] != self._zoom:
            self._zoom = ZOOM_STEPS[index]
            self._update_scroll_range()
            self.verticalScrollBar().setValue(0)
            self.viewport().update()
            self.zoom_changed.emit(self._zoom)
            self.scale_changed.emit()

    def wanted_dpi(self) -> float:
        """Resolution at which the pages are sharp at the present size."""
        dpi = self._scale() * 72 * self.devicePixelRatioF()
        return float(min(220, max(60, round(dpi / 10) * 10)))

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

    # ── What is under the pointer ─────────────────────────────────────────
    def _cell_at(self, pos):
        point = QPointF(pos)
        for cell in self._cells:
            if self._on_page(cell.page, cell.rect).contains(point):
                return cell
        return None

    def _photo_at(self, pos):
        for box, rect in reversed(self._photo_rects):
            if rect.contains(QPointF(pos)):
                return box
        return None

    def _under_at(self, pos):
        """A photo standing under a paragraph: (page, rect, path)."""
        point = QPointF(pos)
        for entry in self._under:
            if self._on_page(entry[0], entry[1]).contains(point):
                return entry
        return None

    def _para_at(self, pos):
        """The paragraph a photo dropped here would go under: the line of text
        under the pointer, or the nearest one just above or below it."""
        point = QPointF(pos)
        page = next((i for i, (w, h) in enumerate(self._sizes)
                     if self._on_page(i, (0, 0, w, h)).contains(point)), None)
        if page is None or self._under_at(pos) is not None:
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

    def _targets(self, pos, source=None):
        """(cell, paragraph) a photo dropped at ``pos`` would go to — one of
        them, or neither."""
        cell = self._cell_at(pos)
        if cell is not None and source is not None and source["kind"] == "cell" \
                and cell.key == source["cell"].key:
            return None, None
        if cell is not None:
            return cell, None
        return None, self._para_at(pos)

    # ── Dragging inside the preview ───────────────────────────────────────
    def mousePressEvent(self, event):
        if event.button() != Qt.LeftButton:
            return super().mousePressEvent(event)
        box = self._photo_at(event.pos())
        cell = self._cell_at(event.pos())
        under = self._under_at(event.pos())
        if box is not None:
            source = {"kind": "grid", "path": box.path, "box": box}
        elif under is not None:
            source = {"kind": "under", "path": under[2]}
        elif cell is not None and cell.key in self._placed:
            source = {"kind": "cell", "path": self._placed[cell.key], "cell": cell}
        else:
            return super().mousePressEvent(event)
        self._drag = dict(source, start=event.pos(), at=event.pos(), active=False, target=None)
        self.viewport().setCursor(Qt.ClosedHandCursor)

    def mouseMoveEvent(self, event):
        drag = self._drag
        if drag is None:
            cell = self._cell_at(event.pos())
            grab = self._photo_at(event.pos()) is not None or \
                self._under_at(event.pos()) is not None or \
                (cell is not None and cell.key in self._placed)
            self.viewport().setCursor(Qt.OpenHandCursor if grab else Qt.ArrowCursor)
            return super().mouseMoveEvent(event)
        if not drag["active"] and (event.pos() - drag["start"]).manhattanLength() < 6:
            return
        drag["active"], drag["at"] = True, event.pos()
        other = self._photo_at(event.pos())
        drag["target"] = other if (drag["kind"] == "grid" and other is not None
                                   and other.path != drag["path"]) else None
        mate = self._under_at(event.pos()) if drag["kind"] == "under" else None
        drag["mate"] = mate if mate is not None and mate[2] != drag["path"] else None
        if drag["target"] is None and drag["mate"] is None:
            self._drop_cell, self._drop_para = self._targets(event.pos(), drag)
        else:
            self._drop_cell = self._drop_para = None
        self.viewport().update()

    def mouseReleaseEvent(self, event):
        drag, self._drag = self._drag, None
        cell, self._drop_cell = self._drop_cell, None
        para, self._drop_para = self._drop_para, None
        if drag is None:
            return super().mouseReleaseEvent(event)
        self.viewport().setCursor(Qt.OpenHandCursor)
        self.viewport().update()
        if not drag["active"]:
            return
        if drag["target"] is not None:
            self.photos_swapped.emit(drag["path"], drag["target"].path)
        elif drag.get("mate") is not None:
            self.under_photos_swapped.emit(drag["path"], drag["mate"][2])
        elif cell is not None and drag["kind"] == "cell":
            self.cell_photo_moved.emit(drag["cell"].key, cell.key)
        elif cell is not None:
            self.photos_dropped.emit([drag["path"]], cell.key)
        elif para is not None:
            self.photos_dropped_under.emit([drag["path"]], para.index)

    def contextMenuEvent(self, event):
        pos = self.viewport().mapFromGlobal(event.globalPos())
        under = self._under_at(pos)
        cell = self._cell_at(pos)
        menu = QMenu(self)
        if under is not None:
            menu.addAction("Take the photo out of the document",
                           lambda path=under[2]: self.under_photo_removed.emit(path))
        elif cell is not None and cell.key in self._placed:
            menu.addAction("Take the photo out of this cell",
                           lambda key=cell.key: self.cell_photo_removed.emit(key))
        else:
            return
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
        cell, para = self._targets(event.pos())
        if cell is not self._drop_cell or para is not self._drop_para:
            self._drop_cell, self._drop_para = cell, para
            self.viewport().update()
        if cell is not None or para is not None:
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, _event):
        self._drop_cell = self._drop_para = None
        self.viewport().update()

    def dropEvent(self, event):
        cell, para = self._targets(event.pos())
        self._drop_cell = self._drop_para = None
        self.viewport().update()
        if (cell is None and para is None) or not event.mimeData().hasFormat(PATHS_MIME):
            return event.ignore()
        paths = [p for p in bytes(event.mimeData().data(PATHS_MIME)).decode("utf-8").split("\n") if p]
        if not paths:
            return event.ignore()
        if cell is not None:
            self.photos_dropped.emit(paths, cell.key)
        else:
            self.photos_dropped_under.emit(paths, para.index)
        event.acceptProposedAction()

    # ── Painting ──────────────────────────────────────────────────────────
    def _draw_photo(self, p, rect: QRectF, path, crop=None):
        pm = self._thumbs.pixmap(path)
        if pm is not None and not pm.isNull():
            l, t, r, b = crop_box(pm.width(), pm.height(), crop)
            p.drawPixmap(rect, pm, QRectF(l, t, r - l, b - t))
        else:
            accent = themeColor()
            p.fillRect(rect, QColor(accent.red(), accent.green(), accent.blue(), 110))

    def _sketch_plan(self, p, k):
        """The grid pages drawn from their plan (while there is no drawn page)."""
        plan = self._plan
        doc_font = QFont(self.font())
        doc_font.setFamilies(["Calibri", "Carlito", "Arial", "Helvetica Neue"])
        for line in plan.texts:
            if self._images[self._plan_page + line.page] is not None:
                continue
            doc_font.setBold(True)
            doc_font.setPixelSize(max(6, int((16 if line.kind == "title" else 13) * k)))
            p.setFont(doc_font)
            p.setPen(QColor("#000000"))
            p.drawText(self._on_page(self._plan_page + line.page, line.rect),
                       Qt.AlignLeft | Qt.AlignVCenter, line.text)
        for box in plan.photos:
            if self._images[self._plan_page + box.page] is not None:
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

    def paintEvent(self, _event):
        p = QPainter(self.viewport())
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
                rect = self._on_page(page, box.rect)
                self._photo_rects.append((box, self._on_page(page, box.cell)))
                if not rect.intersects(view):
                    continue
                if drag is not None and drag["path"] == box.path:
                    p.fillRect(rect, QColor(255, 255, 255, 170))        # lifted off the page
                if drag is not None and drag["target"] is not None and drag["target"].path == box.path:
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

        for cell in self._cells:                        # photos put into the document's own cells
            if cell.key not in self._placed:
                continue
            rect = self._on_page(cell.page, cell.rect)
            if rect.intersects(view):
                p.setPen(QPen(accent, 1.5))
                p.setBrush(QColor(255, 255, 255, 170) if drag is not None and drag["kind"] == "cell"
                           and drag["cell"].key == cell.key else Qt.NoBrush)
                p.drawRect(rect.adjusted(1, 1, -1, -1))

        for page, rect, path in self._under:            # photos put under paragraphs
            frame = self._on_page(page, rect)
            if not frame.intersects(view):
                continue
            lifted = drag is not None and drag["kind"] == "under" and drag["path"] == path
            swap = drag is not None and drag.get("mate") is not None and drag["mate"][2] == path
            p.setPen(QPen(accent, 3 if swap else 1.5))
            p.setBrush(QColor(255, 255, 255, 170) if lifted else (tint if swap else Qt.NoBrush))
            p.drawRect(frame.adjusted(1, 1, -1, -1))

        if self._drop_cell is not None:                 # where the photo will land
            rect = self._on_page(self._drop_cell.page, self._drop_cell.rect)
            p.setPen(QPen(accent, 3))
            p.setBrush(tint)
            p.drawRect(rect)

        if self._drop_para is not None:                 # ... or the line it will go under
            para = self._drop_para
            w, _h = self._sizes[para.page]
            line = self._on_page(para.page, para.rect)
            sheet = self._on_page(para.page, (0, 0, w, 1))
            p.setPen(Qt.NoPen)
            p.setBrush(tint)
            p.drawRect(line)
            p.setPen(QPen(accent, 3))
            y = line.bottom() + 2
            p.drawLine(QPointF(sheet.left() + 8, y), QPointF(sheet.right() - 8, y))
            note = "A table for the photos goes here"
            p.setFont(badge_font)
            tw = p.fontMetrics().horizontalAdvance(note) + 12
            tag = QRectF(sheet.center().x() - tw / 2, y + 3, tw, 17)
            p.setPen(Qt.NoPen)
            p.setBrush(accent)
            p.drawRoundedRect(tag, 3, 3)
            p.setPen(QColor("#000000") if accent.lightness() > 140 else QColor("#ffffff"))
            p.drawText(tag, Qt.AlignCenter, note)

        if drag is not None:                            # the photo follows the pointer
            size = 90.0
            ghost = QRectF(0, 0, size, size * 0.75)
            ghost.moveCenter(QPointF(drag["at"]))
            p.setOpacity(0.9)
            self._draw_photo(p, ghost, drag["path"])
            p.setOpacity(1.0)
            p.setPen(QPen(accent, 2))
            p.setBrush(Qt.NoBrush)
            p.drawRect(ghost)
        p.end()
