"""Small building blocks shared by the tabs."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from PyQt5.QtCore import Qt, QSize, QDateTime, pyqtSignal
from PyQt5.QtGui import QColor, QIcon, QPainter, QPixmap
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
    """Shows one image, fitted and centered."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._pixmap: QPixmap | None = None
        self._message = "Add photos to see a preview"
        self.setMinimumHeight(160)

    def set_pixmap(self, pixmap: QPixmap | None):
        self._pixmap = pixmap if pixmap is not None and not pixmap.isNull() else None
        self.update()

    def set_message(self, text: str):
        self._message = text
        if self._pixmap is None:
            self.update()

    def paintEvent(self, _event):
        p = QPainter(self)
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
        if size.width() > avail.width() or size.height() > avail.height():
            size = size.scaled(avail, Qt.KeepAspectRatio)      # never enlarge
        w, h = size.width() / ratio, size.height() / ratio
        x, y = (self.width() - w) / 2, (self.height() - h) / 2
        p.drawPixmap(int(x), int(y), int(w), int(h), self._pixmap)


class ThumbGrid(QListWidget):
    """Thumbnails of the shared photo list. Files and folders can be dropped in."""

    files_dropped = pyqtSignal(list)

    def __init__(self, thumbs, parent=None):
        super().__init__(parent)
        self._thumbs = thumbs
        self._placeholder = placeholder_icon()
        self._by_path: dict[str, QListWidgetItem] = {}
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
            item = QListWidgetItem(Path(p).name)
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
