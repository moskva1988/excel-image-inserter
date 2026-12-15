"""Thumbnails and previews, decoded off the UI thread."""

from __future__ import annotations

import os
import queue

from PyQt5.QtCore import QObject, QThread, pyqtSignal
from PyQt5.QtGui import QImage, QPixmap

from app.core import imaging
from app.core.models import THUMB_SIZE


def pil_to_qimage(img) -> QImage:
    if img.mode == "RGBA":
        fmt, channels = QImage.Format_RGBA8888, 4
    else:
        if img.mode != "RGB":
            img = img.convert("RGB")
        fmt, channels = QImage.Format_RGB888, 3
    data = img.tobytes()
    # .copy() detaches the QImage from the Python buffer before it goes away
    return QImage(data, img.width, img.height, img.width * channels, fmt).copy()


def _stamp(path) -> float:
    try:
        return os.path.getmtime(path)
    except OSError:
        return 0.0


class _ThumbLoader(QThread):
    loaded = pyqtSignal(str, float, QImage, int, int)

    def __init__(self, size: int):
        super().__init__()
        self.size = size
        self.jobs: queue.Queue = queue.Queue()

    def run(self):
        while True:
            path = self.jobs.get()
            if path is None:
                return
            stamp = _stamp(path)
            try:
                w, h = imaging.image_size(path)
                img, _ = imaging.open_image(path, max_side=self.size * 2)
                img.thumbnail((self.size * 2, self.size * 2))
                self.loaded.emit(path, stamp, pil_to_qimage(img), w, h)
            except Exception:
                self.loaded.emit(path, stamp, QImage(), 0, 0)


class ThumbCache(QObject):
    """Hands out thumbnails; ones not ready yet arrive later via ``ready``.

    A thumbnail is tied to the file's modification time, so a photo that was
    processed in place gets a fresh one.
    """

    ready = pyqtSignal(str)

    def __init__(self, size: int = THUMB_SIZE, parent=None):
        super().__init__(parent)
        self._items: dict[str, tuple[float, QPixmap, int, int]] = {}
        self._pending: set[str] = set()
        self._loader = _ThumbLoader(size)
        self._loader.loaded.connect(self._on_loaded)
        self._loader.start()

    def pixmap(self, path: str) -> QPixmap | None:
        item = self._items.get(path)
        if item is not None and item[0] == _stamp(path):
            return item[1]
        if path not in self._pending:
            self._pending.add(path)
            self._loader.jobs.put(path)
        return item[1] if item is not None else None

    def size_of(self, path: str) -> tuple[int, int]:
        item = self._items.get(path)
        return (item[2], item[3]) if item is not None else (0, 0)

    def forget(self, paths):
        """Drop thumbnails of files that were rewritten (their date may be unchanged)."""
        for p in paths:
            self._items.pop(p, None)

    def _on_loaded(self, path, stamp, image, w, h):
        self._pending.discard(path)
        self._items[path] = (stamp, QPixmap.fromImage(image), w, h)
        self.ready.emit(path)

    def stop(self):
        self._loader.jobs.put(None)
        self._loader.wait(3000)


class PreviewRenderer(QThread):
    """Renders the processed preview; only the newest request matters."""

    rendered = pyqtSignal(int, QImage, int, int)   # token, image, final w, final h
    failed = pyqtSignal(int, str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._jobs: queue.Queue = queue.Queue()

    def request(self, token: int, path: str, cfg: dict | None, max_side: int = 1400):
        self._jobs.put((token, path, cfg, max_side))

    def run(self):
        while True:
            job = self._jobs.get()
            while job is not None and not self._jobs.empty():   # skip stale requests
                job = self._jobs.get()
            if job is None:
                return
            token, path, cfg, max_side = job
            try:
                if cfg is None:     # the untouched original
                    img, _ = imaging.open_image(path, max_side=max_side)
                    w, h = imaging.image_size(path)
                else:
                    img, (w, h) = imaging.render_preview(path, cfg, max_side=max_side)
                self.rendered.emit(token, pil_to_qimage(img), w, h)
            except Exception as e:
                self.failed.emit(token, str(e))

    def stop(self):
        self._jobs.put(None)
        self.wait(3000)
