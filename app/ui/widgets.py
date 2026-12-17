"""Small building blocks shared by the tabs."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from PyQt5.QtCore import QPointF, QRectF, Qt, QSize, QDateTime, pyqtSignal
from PyQt5.QtGui import QColor, QIcon, QPainter, QPen, QPixmap
from PyQt5.QtWidgets import (
    QAbstractItemView, QFrame, QListView, QListWidget, QListWidgetItem,
    QVBoxLayout, QWidget,
)

from qfluentwidgets import (
    CardWidget, DateTimeEdit, SingleDirectionScrollArea, SmoothScrollDelegate,
    StrongBodyLabel, isDarkTheme, themeColor,
)

from app.core.imaging import is_supported
from app.core.models import THUMB_SIZE

PATH_ROLE = Qt.UserRole + 2
SETTINGS_WIDTH = 530      # the settings column, same on every tab


def make_card(title: str = "") -> tuple:
    """A card in the app's style: (card, its inner QVBoxLayout)."""
    card = CardWidget()
    lay = QVBoxLayout(card)
    lay.setContentsMargins(10, 8, 10, 8)
    lay.setSpacing(6)
    if title:
        lay.addWidget(StrongBodyLabel(title))
    return card, lay


def settings_column(width: int = SETTINGS_WIDTH) -> tuple:
    """A fixed-width, scrollable column for setting cards:
    (scroll area, layout to add the cards to)."""
    scroll = SingleDirectionScrollArea(orient=Qt.Vertical)
    scroll.setWidgetResizable(True)
    scroll.setFrameShape(QFrame.NoFrame)
    scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    scroll.setFixedWidth(width)
    inner = QWidget()
    lay = QVBoxLayout(inner)
    lay.setContentsMargins(0, 0, 12, 0)     # room for the scroll bar
    lay.setSpacing(6)
    scroll.setWidget(inner)
    scroll.enableTransparentBackground()
    return scroll, lay


def themed_datetime_edit() -> DateTimeEdit:
    edit = DateTimeEdit()
    edit.setDisplayFormat("yyyy-MM-dd HH:mm")
    edit.setDateTime(QDateTime.currentDateTime())
    return edit


def to_py_datetime(qdt: QDateTime) -> datetime | None:
    if qdt is None or not qdt.isValid():
        return None
    d, t = qdt.date(), qdt.time()
    return datetime(d.year(), d.month(), d.day(), t.hour(), t.minute(), t.second())


def placeholder_icon(size: int = THUMB_SIZE) -> QIcon:
    """Neutral square shown until a thumbnail is decoded."""
    pm = QPixmap(size, size)
    pm.fill(QColor(128, 128, 128, 40))
    return QIcon(pm)


class PreviewView(QWidget):
    """Shows one image, fitted and centered.

    It can also show the areas that will be erased — a dashed frame with a
    remove button in its top-right corner — and let the user mark a new area
    by dragging. Area coordinates are pixels of the original photo.
    """

    area_removed = pyqtSignal(dict)
    rect_drawn = pyqtSignal(int, int, int, int)

    BUTTON = 20

    def __init__(self, parent=None):
        super().__init__(parent)
        self._pixmap: QPixmap | None = None
        self._message = "Add photos to see a preview"
        self._view_box = None           # part of the original the image shows
        self._areas: list[dict] = []
        self._img_rect = QRectF()
        self._select = False
        self._drag_from = self._drag_to = None
        self._hover = -1
        self._upscale = 1.0
        self.setMinimumHeight(160)
        self.setMouseTracking(True)

    # ── Content ───────────────────────────────────────────────────────────
    def set_pixmap(self, pixmap: QPixmap | None, view_box=None, areas=(), upscale: float = 1.0):
        """``view_box``: (l, t, r, b) of the original shown by the image, or
        None when areas can't be drawn on it. ``upscale``: how far a small
        image may be enlarged (a close-up is worth enlarging)."""
        self._pixmap = pixmap if pixmap is not None and not pixmap.isNull() else None
        self._view_box = view_box if self._pixmap is not None else None
        self._areas = list(areas) if self._view_box else []
        self._upscale = upscale
        self._hover = -1
        self.update()

    def set_message(self, text: str):
        self._message = text
        if self._pixmap is None:
            self.update()

    def set_select_mode(self, on: bool):
        self._select = on
        self._drag_from = self._drag_to = None
        self.setCursor(Qt.CrossCursor if on else Qt.ArrowCursor)
        self.update()

    # ── Geometry ──────────────────────────────────────────────────────────
    def _to_widget(self, box) -> QRectF:
        l, t, r, b = self._view_box
        sx = self._img_rect.width() / max(1, r - l)
        sy = self._img_rect.height() / max(1, b - t)
        return QRectF(self._img_rect.x() + (box[0] - l) * sx, self._img_rect.y() + (box[1] - t) * sy,
                      (box[2] - box[0]) * sx, (box[3] - box[1]) * sy)

    def _to_photo(self, pos: QPointF) -> tuple[float, float]:
        l, t, r, b = self._view_box
        fx = (pos.x() - self._img_rect.x()) / max(1.0, self._img_rect.width())
        fy = (pos.y() - self._img_rect.y()) / max(1.0, self._img_rect.height())
        return l + min(1.0, max(0.0, fx)) * (r - l), t + min(1.0, max(0.0, fy)) * (b - t)

    def _button_rect(self, frame: QRectF) -> QRectF:
        """Remove button on the frame's top-right corner, kept inside the widget."""
        size = self.BUTTON
        x = min(self.width() - size - 2, max(2, frame.right() - size / 2))
        y = min(self.height() - size - 2, max(2, frame.top() - size / 2))
        return QRectF(x, y, size, size)

    def _frames(self):
        """(area, frame on screen) for the areas that are in view."""
        if not self._view_box:
            return []
        out = []
        for area in self._areas:
            frame = self._to_widget(area["box"]).intersected(self._img_rect)
            if frame.width() > 1 and frame.height() > 1:
                out.append((area, frame.adjusted(-3, -3, 3, 3)))
        return out

    def _button_at(self, pos) -> int:
        for i, (_area, frame) in enumerate(self._frames()):
            if self._button_rect(frame).contains(pos):
                return i
        return -1

    # ── Mouse ─────────────────────────────────────────────────────────────
    def mousePressEvent(self, event):
        if event.button() != Qt.LeftButton or not self._view_box:
            return
        i = self._button_at(event.pos())
        if i >= 0:
            self.area_removed.emit(self._frames()[i][0])
        elif self._select and self._img_rect.contains(event.pos()):
            self._drag_from = self._drag_to = QPointF(event.pos())

    def mouseMoveEvent(self, event):
        if self._drag_from is not None:
            self._drag_to = QPointF(event.pos())
            self.update()
            return
        hover = self._button_at(event.pos())
        if hover != self._hover:
            self._hover = hover
            self.setCursor(Qt.PointingHandCursor if hover >= 0
                           else Qt.CrossCursor if self._select else Qt.ArrowCursor)
            self.update()

    def mouseReleaseEvent(self, event):
        if self._drag_from is None:
            return
        start, end = self._drag_from, QPointF(event.pos())
        self._drag_from = self._drag_to = None
        self.update()
        if abs(end.x() - start.x()) < 6 or abs(end.y() - start.y()) < 6:
            return
        x1, y1 = self._to_photo(start)
        x2, y2 = self._to_photo(end)
        self.rect_drawn.emit(int(min(x1, x2)), int(min(y1, y2)),
                             int(round(max(x1, x2))), int(round(max(y1, y2))))

    def leaveEvent(self, _event):
        if self._hover != -1:
            self._hover = -1
            self.update()

    # ── Painting ──────────────────────────────────────────────────────────
    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setRenderHint(QPainter.SmoothPixmapTransform)
        dark = isDarkTheme()
        p.fillRect(self.rect(), QColor(0, 0, 0, 60) if dark else QColor(0, 0, 0, 14))
        if self._pixmap is None:
            p.setPen(QColor(255, 255, 255, 140) if dark else QColor(0, 0, 0, 120))
            p.drawText(self.rect(), Qt.AlignCenter, self._message)
            return
        ratio = self.devicePixelRatioF()
        avail = self.size() * ratio
        size = self._pixmap.size()
        limit = size * self._upscale
        if limit.width() > avail.width() or limit.height() > avail.height():
            size = size.scaled(avail, Qt.KeepAspectRatio)
        else:
            size = limit
        w, h = size.width() / ratio, size.height() / ratio
        self._img_rect = QRectF((self.width() - w) / 2, (self.height() - h) / 2, w, h)
        p.drawPixmap(self._img_rect, self._pixmap, QRectF(self._pixmap.rect()))

        accent = themeColor()
        for i, (area, frame) in enumerate(self._frames()):
            p.setBrush(Qt.NoBrush)
            p.setPen(QPen(QColor(0, 0, 0, 170), 3))            # dark edge under the dashes,
            p.drawRect(frame)                                  # so they show on any photo
            # the area the AI works on, in the accent colour: not one to erase
            pen = QPen(accent if area.get("kind") == "ai" else QColor("#ffffff"), 1.6, Qt.DashLine)
            pen.setDashPattern([4, 3])
            p.setPen(pen)
            p.drawRect(frame)
            button = self._button_rect(frame)
            p.setPen(QPen(QColor("#ffffff"), 1.4))
            p.setBrush(QColor("#d13438") if i == self._hover else QColor(20, 20, 20, 230))
            p.drawEllipse(button)
            c, d = button.center(), self.BUTTON * 0.2
            p.setPen(QPen(QColor("#ffffff"), 1.8))
            p.drawLine(QPointF(c.x() - d, c.y() - d), QPointF(c.x() + d, c.y() + d))
            p.drawLine(QPointF(c.x() - d, c.y() + d), QPointF(c.x() + d, c.y() - d))

        if self._drag_from is not None and self._drag_to is not None:
            band = QRectF(self._drag_from, self._drag_to).normalized().intersected(self._img_rect)
            p.setPen(QPen(QColor(0, 0, 0, 170), 3))
            p.setBrush(QColor(accent.red(), accent.green(), accent.blue(), 50))
            p.drawRect(band)
            pen = QPen(accent, 1.6, Qt.DashLine)
            pen.setDashPattern([4, 3])
            p.setPen(pen)
            p.setBrush(Qt.NoBrush)
            p.drawRect(band)


class ThumbGrid(QListWidget):
    """Thumbnails of the shared photo list. Files and folders can be dropped in."""

    files_dropped = pyqtSignal(list)

    def __init__(self, thumbs, parent=None):
        super().__init__(parent)
        self._thumbs = thumbs
        self._placeholder = placeholder_icon()
        self._by_path: dict[str, QListWidgetItem] = {}
        self._flagged: set[str] = set()
        self.setViewMode(QListView.IconMode)
        self.setResizeMode(QListView.Adjust)
        self.setMovement(QListView.Static)
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setIconSize(QSize(THUMB_SIZE, THUMB_SIZE))
        self.setGridSize(QSize(THUMB_SIZE + 20, THUMB_SIZE + 36))
        self.setUniformItemSizes(True)
        self.setWordWrap(False)
        self.setTextElideMode(Qt.ElideMiddle)
        self.setAcceptDrops(True)
        self.setFrameShape(QFrame.NoFrame)
        self.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self._scroll = SmoothScrollDelegate(self)
        thumbs.ready.connect(self._on_thumb_ready)
        self.apply_theme()

    def apply_theme(self):
        accent = themeColor()
        text = "#f0f0f0" if isDarkTheme() else "#1a1a1a"
        hover = "rgba(255,255,255,18)" if isDarkTheme() else "rgba(0,0,0,12)"
        self.setStyleSheet(
            "QListWidget { background: transparent; border: none; outline: none; }"
            f"QListWidget::item {{ color: {text}; border: 2px solid transparent;"
            " border-radius: 6px; padding: 2px; }"
            f"QListWidget::item:hover {{ background: {hover}; }}"
            f"QListWidget::item:selected {{ color: {text};"
            f" background: rgba({accent.red()},{accent.green()},{accent.blue()},45);"
            f" border: 2px solid {accent.name()}; }}"
        )

    # ── Content ───────────────────────────────────────────────────────────
    def set_paths(self, paths):
        selected = set(self.selected_paths())
        current = self.current_path()
        self.blockSignals(True)
        self.clear()
        self._by_path = {}
        for p in paths:
            item = QListWidgetItem(self._label(p))
            item.setData(PATH_ROLE, p)
            item.setToolTip(p)
            item.setTextAlignment(Qt.AlignHCenter | Qt.AlignBottom)
            pm = self._thumbs.pixmap(p)
            item.setIcon(QIcon(pm) if pm is not None and not pm.isNull() else self._placeholder)
            self.addItem(item)
            self._by_path[p] = item
            if p in selected:
                item.setSelected(True)
        if current in self._by_path:
            self.setCurrentItem(self._by_path[current])
        self.blockSignals(False)
        self.itemSelectionChanged.emit()

    def _on_thumb_ready(self, path):
        item = self._by_path.get(path)
        if item is not None:
            pm = self._thumbs.pixmap(path)
            if pm is not None and not pm.isNull():
                item.setIcon(QIcon(pm))

    def _label(self, path) -> str:
        return ("⚠ " if path in self._flagged else "") + Path(path).name

    def set_flagged(self, paths):
        """Mark photos that need a look (shown with a warning sign)."""
        self._flagged = set(paths)
        for path, item in self._by_path.items():
            item.setText(self._label(path))

    def select_paths(self, paths):
        self.clearSelection()
        first = None
        for path in paths:
            item = self._by_path.get(path)
            if item is not None:
                item.setSelected(True)
                first = first or item
        if first is not None:
            self.setCurrentItem(first)
            for path in paths:              # setCurrentItem keeps only one selected
                if path in self._by_path:
                    self._by_path[path].setSelected(True)

    def selected_paths(self) -> list[str]:
        rows = sorted(self.row(i) for i in self.selectedItems())
        return [self.item(r).data(PATH_ROLE) for r in rows]

    def current_path(self) -> str | None:
        item = self.currentItem()
        return item.data(PATH_ROLE) if item is not None else None

    def select_path(self, path):
        item = self._by_path.get(path)
        if item is not None:
            self.setCurrentItem(item)

    # ── Drops from the file manager ───────────────────────────────────────
    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    dragMoveEvent = dragEnterEvent

    def dropEvent(self, event):
        found = []
        for url in event.mimeData().urls():
            p = Path(url.toLocalFile())
            if p.is_dir():
                found += sorted(str(f) for f in p.iterdir() if f.is_file() and is_supported(f))
            elif p.is_file():
                found.append(str(p))
        if found:
            self.files_dropped.emit(found)
            event.acceptProposedAction()
