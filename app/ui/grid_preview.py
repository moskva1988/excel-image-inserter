"""Sheet preview — the worksheet as the file will be laid out.

Drawn to scale from the same plan the Excel writer uses, on top of what the
sheet already contains. Cells keep their size however long the report is; the
view scrolls and jumps to the start cell when it changes.

The new photos can be dragged: onto the sheet to move the whole block (the
start cell follows, cell by cell), or onto another photo to swap the two.
"""

from __future__ import annotations

from PyQt5.QtCore import QPointF, QRectF, Qt, pyqtSignal
from PyQt5.QtGui import QColor, QFont, QPainter, QPen, QPixmap
from PyQt5.QtWidgets import QAbstractScrollArea, QFrame, QMenu, QToolTip
from openpyxl.utils import get_column_letter

from qfluentwidgets import SmoothScrollDelegate, themeColor

from app.core.imaging import crop_box
from app.core.sheet_layout import Axis, DEFAULT_COL_PX, DEFAULT_ROW_PX, SheetPlan
from app.core.thumbs import pil_to_qimage

ZOOM_STEPS = [0.4, 0.5, 0.7, 1.0]
MAX_COL, MAX_ROW = 16384, 1048576


class GridPreview(QAbstractScrollArea):
    HEADER_H = 20
    ROW_NUM_W = 44

    zoom_changed = pyqtSignal(float)
    start_cell_dragged = pyqtSignal(int, int)       # new start column, row (1-based)
    photos_swapped = pyqtSignal(str, str)
    picture_removed = pyqtSignal(int)               # a picture the sheet had (PictureView.index): delete it
    picture_taken = pyqtSignal(int)                 # ... save it as a file and put it on the list

    def __init__(self, thumbs, parent=None):
        super().__init__(parent)
        self._thumbs = thumbs
        self._plan: SheetPlan | None = None
        self._snapshot = None
        self._crop_ratio = None
        self._zoom = 0.7
        self._origin = None             # start cell the scroll position belongs to
        self._keep_scroll = False
        self._cols = Axis(DEFAULT_COL_PX)
        self._rows = Axis(DEFAULT_ROW_PX)
        self._cells_by_row: dict[int, list] = {}
        self._merge_at: dict[tuple, tuple] = {}
        self._occupied: set[tuple] = set()
        self._pictures: list[tuple] = []        # (PictureView, QPixmap | None)
        self._photo_rects: list[tuple] = []     # (Placement, QRectF on screen)
        self._picture_rects: list[tuple] = []   # (PictureView, QRectF on screen) of what the sheet had
        self._gone: set[int] = set()            # of those, the ones taken off the sheet
        self._hover_picture = None              # the one under the pointer: it shows its buttons
        self._drag = None
        self.setFrameShape(QFrame.NoFrame)
        self.setMinimumHeight(140)
        self.viewport().setMouseTracking(True)
        self.horizontalScrollBar().setSingleStep(24)
        self.verticalScrollBar().setSingleStep(24)
        self._scroll = SmoothScrollDelegate(self)
        thumbs.ready.connect(lambda _path: self.viewport().update())

    # ── Content ───────────────────────────────────────────────────────────
    def set_snapshot(self, snapshot):
        """What the sheet already contains (see sheet_view), or None."""
        self._snapshot = snapshot
        self._cells_by_row, self._merge_at, self._occupied, self._pictures = {}, {}, set(), []
        if snapshot is not None:
            for cell in snapshot.cells:
                self._cells_by_row.setdefault(cell.row, []).append(cell)
                if cell.text:
                    self._occupied.add((cell.row, cell.col))
            for r1, c1, r2, c2 in snapshot.merges:
                self._merge_at[(r1, c1)] = (r2, c2)
            for pic in snapshot.pictures:
                pm = QPixmap.fromImage(pil_to_qimage(pic.image)) if pic.image is not None else None
                self._pictures.append((pic, pm))
        self._origin = None             # show the start cell on the new sheet
        self._gone, self._hover_picture = set(), None

    def set_gone(self, numbers):
        """Pictures of the sheet that are deleted or taken out: no longer shown."""
        self._gone = set(numbers)
        self._hover_picture = None
        self.viewport().update()

    # ── The pictures the sheet had before ─────────────────────────────────
    def _picture_at(self, pos):
        for pic, rect in reversed(self._picture_rects):
            if rect.contains(QPointF(pos)):
                return pic, rect
        return None

    def _picture_buttons(self, rect: QRectF) -> tuple[QRectF, QRectF]:
        """(delete, take out): two round buttons in the picture's top right corner."""
        side = 20.0
        cross = QRectF(rect.right() - side - 3, rect.top() + 3, side, side)
        return cross, cross.translated(-side - 4, 0)

    def _hovered(self):
        """(PictureView, its rect) of the picture whose buttons are shown."""
        return next(((pic, rect) for pic, rect in self._picture_rects
                     if pic.index == self._hover_picture), None)

    def contextMenuEvent(self, event):
        pos = self.viewport().mapFromGlobal(event.globalPos())
        hit = self._picture_at(pos) if self._photo_at(pos) is None else None
        if hit is None:
            return
        menu = QMenu(self)
        menu.addAction("Take it out to the list", lambda: self.picture_taken.emit(hit[0].index))
        menu.addAction("Delete it from the sheet", lambda: self.picture_removed.emit(hit[0].index))
        menu.exec_(event.globalPos())

    def set_plan(self, plan: SheetPlan | None, crop_ratio=None):
        self._plan = plan
        self._crop_ratio = crop_ratio
        if plan is not None:
            self._cols, self._rows = plan.axes(self._snapshot)
        elif self._snapshot is not None:
            self._cols = Axis(self._snapshot.default_col_px, self._snapshot.col_px_custom)
            self._rows = Axis(self._snapshot.default_row_px, self._snapshot.row_px_custom)
        else:
            self._cols, self._rows = Axis(DEFAULT_COL_PX), Axis(DEFAULT_ROW_PX)
        origin = (plan.start_col, plan.start_row) if plan else None
        self._update_scroll_range()
        if origin != self._origin and not self._keep_scroll:
            self.scroll_to_start()
        self._origin = origin
        self._keep_scroll = False
        self.viewport().update()

    def scroll_to_start(self):
        """Bring the start cell to the top-left, with a little of what is
        before it still in view."""
        if self._plan is None:
            return
        x = self._cols.offset(self._plan.start_col) - (0.5 * self._cols.default
                                                       if self._plan.start_col > 1 else 0)
        y = self._rows.offset(self._plan.start_row) - (1.5 * self._rows.default
                                                       if self._plan.start_row > 1 else 0)
        self.horizontalScrollBar().setValue(int(max(0, x) * self._zoom))
        self.verticalScrollBar().setValue(int(max(0, y) * self._zoom))

    def zoom(self) -> float:
        return self._zoom

    def step_zoom(self, direction: int):
        nearest = min(range(len(ZOOM_STEPS)), key=lambda i: abs(ZOOM_STEPS[i] - self._zoom))
        index = max(0, min(len(ZOOM_STEPS) - 1, nearest + direction))
        if ZOOM_STEPS[index] != self._zoom:
            centre_x = (self.horizontalScrollBar().value() + self.viewport().width() / 2) / self._zoom
            centre_y = (self.verticalScrollBar().value() + self.viewport().height() / 2) / self._zoom
            self._zoom = ZOOM_STEPS[index]
            self._update_scroll_range()
            self.horizontalScrollBar().setValue(int(centre_x * self._zoom - self.viewport().width() / 2))
            self.verticalScrollBar().setValue(int(centre_y * self._zoom - self.viewport().height() / 2))
            self.viewport().update()
            self.zoom_changed.emit(self._zoom)

    # ── Geometry (sheet px, from A1) ──────────────────────────────────────
    def _photo_sheet_rect(self, place) -> tuple[float, float, float, float]:
        return (self._cols.offset(place.col) + place.x_off,
                self._rows.offset(place.row) + place.y_off, place.w, place.h)

    def _picture_sheet_rect(self, pic) -> tuple[float, float, float, float]:
        x = self._cols.offset(pic.col) + pic.x_off
        y = self._rows.offset(pic.row) + pic.y_off
        if pic.w is not None:
            return x, y, pic.w, pic.h
        col, row, x_off, y_off = pic.to
        return x, y, self._cols.offset(col) + x_off - x, self._rows.offset(row) + y_off - y

    def _content_size(self) -> tuple[float, float]:
        w = h = 0.0
        if self._plan is not None:
            for place in self._plan.images:
                x, y, pw, ph = self._photo_sheet_rect(place)
                w, h = max(w, x + pw), max(h, y + ph)
            w = max(w, self._cols.offset(self._plan.start_col + 1))
            h = max(h, self._rows.offset(self._plan.end_row))
        if self._snapshot is not None:
            w = max(w, self._cols.offset(min(self._snapshot.max_col, 200) + 1))
            h = max(h, self._rows.offset(min(self._snapshot.max_row, 5000) + 1))
            for pic, _pm in self._pictures:
                x, y, pw, ph = self._picture_sheet_rect(pic)
                w, h = max(w, x + pw), max(h, y + ph)
        # some empty sheet after the last thing on it
        return (w + 3 * self._cols.default) * self._zoom, (h + 6 * self._rows.default) * self._zoom

    def _update_scroll_range(self):
        w, h = self._content_size()
        view = self.viewport().size()
        page_w = max(1, view.width() - self.ROW_NUM_W)
        page_h = max(1, view.height() - self.HEADER_H)
        self.horizontalScrollBar().setPageStep(page_w)
        self.verticalScrollBar().setPageStep(page_h)
        self.horizontalScrollBar().setRange(0, max(0, int(w - page_w)))
        self.verticalScrollBar().setRange(0, max(0, int(h - page_h)))

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._update_scroll_range()

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            self.step_zoom(1 if event.angleDelta().y() > 0 else -1)
            event.accept()
        else:
            super().wheelEvent(event)

    def _visible(self, axis: Axis, scroll: float, length: float, limit: int):
        """(index, start in view px, size in view px) of what is in view."""
        z = self._zoom
        index = axis.index_at(scroll / z)
        pos = axis.offset(index) * z - scroll
        out = []
        while pos < length and index <= limit and len(out) < 3000:
            size = axis.size(index) * z
            out.append((index, pos, size))
            pos += size
            index += 1
        return out

    def _cell_at(self, pos) -> tuple[int, int]:
        """(column, row) under a point of the viewport."""
        x = (pos.x() - self.ROW_NUM_W + self.horizontalScrollBar().value()) / self._zoom
        y = (pos.y() - self.HEADER_H + self.verticalScrollBar().value()) / self._zoom
        return self._cols.index_at(max(0.0, x)), self._rows.index_at(max(0.0, y))

    # ── Dragging the new photos ───────────────────────────────────────────
    def _photo_at(self, pos):
        for place, rect in reversed(self._photo_rects):
            if rect.contains(QPointF(pos)):
                return place
        return None

    def mousePressEvent(self, event):
        shown = self._hovered() if event.button() == Qt.LeftButton else None
        if shown is not None:
            cross, take = self._picture_buttons(shown[1])
            if cross.contains(QPointF(event.pos())):
                return self.picture_removed.emit(shown[0].index)
            if take.contains(QPointF(event.pos())):
                return self.picture_taken.emit(shown[0].index)
        place = self._photo_at(event.pos()) if event.button() == Qt.LeftButton else None
        if place is None or self._plan is None:
            return super().mousePressEvent(event)
        self._drag = {"place": place, "from": event.pos(), "cell": self._cell_at(event.pos()),
                      "active": False, "target": None, "start": None}
        self.viewport().setCursor(Qt.ClosedHandCursor)

    def mouseMoveEvent(self, event):
        drag = self._drag
        if drag is None:
            over = self._photo_at(event.pos()) is not None
            hit = None if over else self._picture_at(event.pos())
            hovered = hit[0].index if hit is not None else None
            if hovered != self._hover_picture:
                self._hover_picture = hovered
                self.viewport().update()
            on_button = None
            if hit is not None:
                cross, take = self._picture_buttons(hit[1])
                on_button = "Delete this picture from the sheet" if cross.contains(QPointF(event.pos())) else \
                    "Take it out: save it as a file and put it on the list" \
                    if take.contains(QPointF(event.pos())) else None
            if on_button:
                QToolTip.showText(event.globalPos(), on_button, self.viewport())
            self.viewport().setCursor(Qt.OpenHandCursor if over else
                                      Qt.PointingHandCursor if on_button else Qt.ArrowCursor)
            return super().mouseMoveEvent(event)
        if not drag["active"] and (event.pos() - drag["from"]).manhattanLength() < 6:
            return
        drag["active"] = True
        other = self._photo_at(event.pos())
        if other is not None and other.path != drag["place"].path:
            drag["target"], drag["start"] = other, None
        else:
            col, row = self._cell_at(event.pos())
            from_col, from_row = drag["cell"]
            drag["target"] = None
            drag["start"] = (min(MAX_COL, max(1, self._plan.start_col + col - from_col)),
                             min(MAX_ROW, max(1, self._plan.start_row + row - from_row)))
        self.viewport().update()

    def mouseReleaseEvent(self, event):
        drag, self._drag = self._drag, None
        if drag is None:
            return super().mouseReleaseEvent(event)
        self.viewport().setCursor(Qt.OpenHandCursor)
        self.viewport().update()
        if not drag["active"]:
            return
        if drag["target"] is not None:
            self._keep_scroll = True
            self.photos_swapped.emit(drag["place"].path, drag["target"].path)
        elif drag["start"] and drag["start"] != (self._plan.start_col, self._plan.start_row):
            self._keep_scroll = True        # the user is looking at where they dropped it
            self.start_cell_dragged.emit(*drag["start"])

    # ── Painting ──────────────────────────────────────────────────────────
    def paintEvent(self, _event):
        p = QPainter(self.viewport())
        p.setRenderHint(QPainter.Antialiasing)
        p.setRenderHint(QPainter.SmoothPixmapTransform)
        # The sheet looks the same in the light and the dark theme: Excel's own
        # sheet stays white, and so does the file.
        sheet_bg = QColor("#ffffff")
        head_bg = QColor("#ececec")
        corner_bg = QColor("#dddddd")
        line_col = QColor("#dcdcdc")
        divider_col = QColor("#a8a8a8")
        text_col = QColor("#222222")
        link_col = QColor("#0563c1")
        border_col = QColor("#404040")
        accent = themeColor()

        view = self.viewport().rect()
        rw, hh, z = self.ROW_NUM_W, self.HEADER_H, self._zoom
        sx, sy = self.horizontalScrollBar().value(), self.verticalScrollBar().value()
        p.fillRect(view, sheet_bg)
        cols = self._visible(self._cols, sx, view.width() - rw, MAX_COL)
        rows = self._visible(self._rows, sy, view.height() - hh, MAX_ROW)

        def on_screen(x, y, w, h) -> QRectF:        # sheet px → sheet-area px
            return QRectF(x * z - sx, y * z - sy, w * z, h * z)

        plan, snap = self._plan, self._snapshot
        area = QRectF(0, 0, view.width() - rw, view.height() - hh)
        p.save()
        p.setClipRect(rw, hh, view.width() - rw, view.height() - hh)
        p.translate(rw, hh)

        p.setPen(QPen(line_col, 1))
        for _c, x, w in cols:
            p.drawLine(int(x + w), 0, int(x + w), view.height())
        for _r, y, h in rows:
            p.drawLine(0, int(y + h), view.width(), int(y + h))

        # ── what the sheet already has ──
        if snap is not None:
            def cell_rect(cell) -> QRectF | None:
                r2, c2 = self._merge_at.get((cell.row, cell.col), (cell.row, cell.col))
                x, y = self._cols.offset(cell.col), self._rows.offset(cell.row)
                rect = on_screen(x, y, self._cols.offset(c2 + 1) - x, self._rows.offset(r2 + 1) - y)
                return rect if rect.intersects(area) and rect.width() > 0 and rect.height() > 0 else None

            shown = []
            first_row, last_row = (rows[0][0], rows[-1][0]) if rows else (1, 0)
            for (r1, _c1), (r2, _c2) in self._merge_at.items():     # merges that start above
                if r1 < first_row <= r2:
                    first_row = r1
            for row in range(first_row, last_row + 1):
                for cell in self._cells_by_row.get(row, ()):
                    rect = cell_rect(cell)
                    if rect is not None:
                        shown.append((cell, rect))
            for cell, rect in shown:
                if cell.fill is not None:
                    p.fillRect(rect.adjusted(0, 0, 1, 1), QColor(*cell.fill))
            p.setPen(QPen(border_col, 1))
            for cell, rect in shown:
                left, top, right, bottom = cell.borders
                if left:
                    p.drawLine(rect.topLeft(), rect.bottomLeft())
                if top:
                    p.drawLine(rect.topLeft(), rect.topRight())
                if right:
                    p.drawLine(rect.topRight(), rect.bottomRight())
                if bottom:
                    p.drawLine(rect.bottomLeft(), rect.bottomRight())
            font = QFont(self.font())
            # Excel's own font where it is installed, so text takes the width it has there
            font.setFamilies(["Calibri", "Carlito", "Arial", "Helvetica Neue"])
            for cell, rect in shown:
                size = cell.size * 4 / 3 * z
                if not cell.text or size < 5:
                    continue
                font.setPixelSize(max(6, int(size)))
                font.setBold(cell.bold)
                font.setItalic(cell.italic)
                font.setUnderline(cell.underline)
                p.setFont(font)
                clip = QRectF(rect)
                if cell.align == "left" and (cell.row, cell.col) not in self._merge_at:
                    col = cell.col + 1      # text runs over the empty cells to its right
                    while col <= cell.col + 12 and (cell.row, col) not in self._occupied:
                        clip.setRight(clip.right() + self._cols.size(col) * z)
                        col += 1
                if cell.color is not None:
                    p.setPen(QColor(*cell.color))
                else:
                    p.setPen(QColor("#ffffff") if cell.fill is not None and sum(cell.fill) <= 380
                             else text_col)
                flags = {"left": Qt.AlignLeft, "center": Qt.AlignHCenter,
                         "right": Qt.AlignRight}[cell.align] | Qt.AlignVCenter
                p.save()
                p.setClipRect(clip.intersected(area))
                p.drawText(clip.adjusted(3, 0, -3, 0) if cell.align != "center" else rect, flags, cell.text)
                p.restore()
            self._picture_rects = []
            for pic, pm in self._pictures:
                if pic.index in self._gone:
                    continue
                rect = on_screen(*self._picture_sheet_rect(pic))
                self._picture_rects.append((pic, rect.translated(rw, hh)))
                if not rect.intersects(area):
                    continue
                if pm is not None:
                    p.drawPixmap(rect, pm, QRectF(pm.rect()))
                else:
                    p.fillRect(rect, QColor(128, 128, 128, 90))
                p.setPen(QPen(divider_col, 1))
                p.setBrush(Qt.NoBrush)
                p.drawRect(rect)

        # ── the new photos ──
        self._photo_rects = []
        if plan is not None:
            font = QFont(self.font())
            for cell in plan.texts:
                h = self._rows.size(cell.row) * z
                if h <= 0:
                    continue
                x, y = self._cols.offset(cell.col) * z - sx, self._rows.offset(cell.row) * z - sy
                font.setPixelSize(max(8, int((12 if cell.kind == "header" else 11) * 1.25 * z)))
                font.setBold(cell.kind in ("header", "toc_title"))
                font.setUnderline(cell.kind == "toc_link")
                font.setItalic(False)
                p.setFont(font)
                p.setPen(link_col if cell.kind == "toc_link" else text_col)
                p.drawText(QRectF(x + 3, y, 4000, h), Qt.AlignLeft | Qt.AlignVCenter, cell.text)

            badge_font = QFont(self.font())
            badge_font.setPixelSize(10)
            badge_font.setBold(True)
            drag = self._drag if self._drag and self._drag["active"] else None
            for place in plan.images:
                rect = on_screen(*self._photo_sheet_rect(place))
                self._photo_rects.append((place, rect.translated(rw, hh)))
                if not rect.intersects(area):
                    continue
                moving = drag is not None and (drag["start"] is not None
                                               or drag["place"].path == place.path)
                p.setOpacity(0.35 if moving else 1.0)
                pm = self._thumbs.pixmap(place.path)
                if pm is not None and not pm.isNull():
                    l, t, r, b = crop_box(pm.width(), pm.height(), self._crop_ratio)
                    p.drawPixmap(rect, pm, QRectF(l, t, r - l, b - t))
                else:
                    p.fillRect(rect, QColor(accent.red(), accent.green(), accent.blue(), 110))
                p.setOpacity(1.0)
                target = drag is not None and drag["target"] is not None \
                    and drag["target"].path == place.path
                p.setPen(QPen(accent, 3 if target else 1.5))
                p.setBrush(QColor(accent.red(), accent.green(), accent.blue(), 70) if target
                           else Qt.NoBrush)
                p.drawRect(rect)
                label = str(place.index)
                p.setFont(badge_font)
                bw = max(18, p.fontMetrics().horizontalAdvance(label) + 8)
                badge = QRectF(rect.left() + 3, rect.top() + 3, bw, 16)
                if rect.width() > bw + 6 and rect.height() > 22:
                    p.setPen(Qt.NoPen)
                    p.setBrush(QColor(0, 0, 0, 150))
                    p.drawRoundedRect(badge, 3, 3)
                    p.setPen(QColor("#ffffff"))
                    p.drawText(badge, Qt.AlignCenter, label)

            if drag is not None and drag["start"] is not None:
                # where the block lands: every photo shifted by whole cells
                col, row = drag["start"]
                dx = (self._cols.offset(col) - self._cols.offset(plan.start_col)) * z
                dy = (self._rows.offset(row) - self._rows.offset(plan.start_row)) * z
                pen = QPen(accent, 2, Qt.DashLine)
                p.setPen(pen)
                p.setBrush(QColor(accent.red(), accent.green(), accent.blue(), 45))
                for place in plan.images:
                    p.drawRect(on_screen(*self._photo_sheet_rect(place)).translated(dx, dy))
                cell = on_screen(self._cols.offset(col), self._rows.offset(row),
                                 self._cols.size(col), self._rows.size(row))
                p.setPen(QPen(accent, 2))
                p.setBrush(Qt.NoBrush)
                p.drawRect(cell)
                tag = f"{get_column_letter(col)}{row}"
                p.setFont(badge_font)
                tw = p.fontMetrics().horizontalAdvance(tag) + 10
                tag_rect = QRectF(cell.left(), max(0.0, cell.top() - 18), tw, 17)
                p.setPen(Qt.NoPen)
                p.setBrush(accent)
                p.drawRoundedRect(tag_rect, 3, 3)
                p.setPen(QColor("#000000") if accent.lightness() > 140 else QColor("#ffffff"))
                p.drawText(tag_rect, Qt.AlignCenter, tag)
        p.restore()

        # ── pinned headers ──
        shown = self._hovered() if self._drag is None else None
        if shown is not None:                       # what can be done with a picture the sheet had
            p.save()
            p.setClipRect(rw, hh, view.width() - rw, view.height() - hh)
            p.setPen(QPen(accent, 2))
            p.setBrush(Qt.NoBrush)
            p.drawRect(shown[1])
            cross, take = self._picture_buttons(shown[1])
            for button in (cross, take):
                p.setPen(QPen(QColor(0, 0, 0, 110), 1))
                p.setBrush(QColor("#ffffff"))
                p.drawEllipse(button)
            p.setPen(QPen(QColor("#202020"), 1.7, Qt.SolidLine, Qt.RoundCap))
            c, a = cross.center(), 4.0
            p.drawLine(QPointF(c.x() - a, c.y() - a), QPointF(c.x() + a, c.y() + a))
            p.drawLine(QPointF(c.x() - a, c.y() + a), QPointF(c.x() + a, c.y() - a))
            c = take.center()                       # an arrow out of a tray
            p.drawLine(QPointF(c.x(), c.y() + 2), QPointF(c.x(), c.y() - 5))
            p.drawLine(QPointF(c.x() - 3, c.y() - 2), QPointF(c.x(), c.y() - 5))
            p.drawLine(QPointF(c.x() + 3, c.y() - 2), QPointF(c.x(), c.y() - 5))
            p.drawLine(QPointF(c.x() - 5, c.y() + 5), QPointF(c.x() + 5, c.y() + 5))
            p.restore()

        start = (plan.start_col, plan.start_row) if plan is not None else (0, 0)
        if self._drag and self._drag["active"] and self._drag["start"]:
            start = self._drag["start"]
        p.fillRect(rw, 0, view.width() - rw, hh, head_bg)
        p.fillRect(0, hh, rw, view.height() - hh, head_bg)
        head_font = QFont(self.font())
        head_font.setPixelSize(10)
        p.setFont(head_font)
        mark = QColor(accent.red(), accent.green(), accent.blue(), 90)
        p.setClipRect(rw, 0, view.width() - rw, hh)
        for c, x, w in cols:
            if c == start[0]:
                p.fillRect(QRectF(rw + x, 0, w, hh), mark)
            p.setPen(QPen(line_col, 1))
            p.drawLine(int(rw + x + w), 0, int(rw + x + w), hh)
            if w >= 14:
                p.setPen(text_col)
                p.drawText(QRectF(rw + x, 0, w, hh), Qt.AlignCenter, get_column_letter(c))
        p.setClipRect(0, hh, rw, view.height() - hh)
        for r, y, h in rows:
            if h <= 0:
                continue
            if r == start[1]:
                p.fillRect(QRectF(0, hh + y, rw, h), mark)
            p.setPen(QPen(line_col, 1))
            p.drawLine(0, int(hh + y + h), rw, int(hh + y + h))
            if h >= 9:
                p.setPen(text_col)
                p.drawText(QRectF(0, hh + y, rw - 4, h), Qt.AlignRight | Qt.AlignVCenter, str(r))
        p.setClipping(False)
        p.fillRect(0, 0, rw, hh, corner_bg)
        p.setPen(QPen(divider_col, 1))
        p.drawLine(0, hh, view.width(), hh)
        p.drawLine(rw, 0, rw, view.height())
        p.end()
