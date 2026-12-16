"""«Support the author» in the program's own look: the window with the QR
code of the support page, and the offer that appears now and then.
(When and how often — app/core/support_offer.py.)"""

from __future__ import annotations

from PyQt5.QtCore import QEvent, QObject, QUrl, Qt, pyqtSignal
from PyQt5.QtGui import QColor, QDesktopServices, QImage, QPainter, QPixmap
from PyQt5.QtWidgets import QApplication, QHBoxLayout, QLabel, QWidget

from qfluentwidgets import (
    BodyLabel, CaptionLabel, FluentIcon, InfoBar, InfoBarPosition, LineEdit,
    MessageBoxBase, PrimaryPushButton, PushButton, StrongBodyLabel, SubtitleLabel,
)

from app.core.support_offer import OFFER_SECONDS, qr_matrix

TEXT = "{project} is free. If it helps you, you can support the author."
SCAN = "Scan the code with your phone"
PAGE_NOTE = "The page shows the ways to support the author."
OFFER = "If you like {project}, you can support the author."
B_SUPPORT, B_LATER = "Support ♥", "Not now"


def qr_pixmap(text: str, size: int = 232, ratio: float = 1.0) -> QPixmap:
    """The code on a white tile with its quiet zone — dark on white in either
    theme, or a phone will not read it."""
    matrix = qr_matrix(text)
    n, border = len(matrix), 3
    cell = max(1, int(size * ratio) // (n + 2 * border))
    side = cell * (n + 2 * border)
    img = QImage(side, side, QImage.Format_RGB32)
    img.fill(QColor("#ffffff"))
    p = QPainter(img)
    p.setPen(Qt.NoPen)
    p.setBrush(QColor("#111827"))
    for y, row in enumerate(matrix):
        for x, dark in enumerate(row):
            if dark:
                p.drawRect((x + border) * cell, (y + border) * cell, cell, cell)
    p.end()
    pm = QPixmap.fromImage(img)
    pm.setDevicePixelRatio(ratio)
    return pm


class SupportDialog(MessageBoxBase):
    """The support page as a QR code, with its address to copy or open."""

    def __init__(self, parent, project: str, url: str):
        super().__init__(parent)
        self.url = url
        title = SubtitleLabel(f"Support {project}")
        lead = BodyLabel(TEXT.format(project=project))
        lead.setWordWrap(True)

        self.qr = QLabel()
        self.qr.setAlignment(Qt.AlignCenter)
        self.qr.setPixmap(qr_pixmap(url, ratio=self.devicePixelRatioF()))
        self.qr.setStyleSheet("background: #ffffff; border-radius: 8px; padding: 6px;")
        qr_row = QHBoxLayout()
        qr_row.addStretch()
        qr_row.addWidget(self.qr)
        qr_row.addStretch()

        scan = StrongBodyLabel(SCAN)
        scan.setAlignment(Qt.AlignCenter)
        note = CaptionLabel(PAGE_NOTE)
        note.setAlignment(Qt.AlignCenter)

        self.address = LineEdit()
        self.address.setText(url)
        self.address.setReadOnly(True)
        self.address.setCursorPosition(0)
        self.btn_copy = PushButton(FluentIcon.COPY, "Copy")
        self.btn_copy.clicked.connect(self._copy)
        link_row = QHBoxLayout()
        link_row.setSpacing(6)
        link_row.addWidget(self.address, 1)
        link_row.addWidget(self.btn_copy)

        self.viewLayout.setSpacing(10)
        self.viewLayout.addWidget(title)
        self.viewLayout.addWidget(lead)
        self.viewLayout.addSpacing(4)
        self.viewLayout.addLayout(qr_row)
        self.viewLayout.addWidget(scan)
        self.viewLayout.addWidget(note)
        self.viewLayout.addSpacing(4)
        self.viewLayout.addLayout(link_row)

        self.yesButton.setText("Open the page")
        self.cancelButton.setText("Close")
        self.yesButton.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(self.url)))
        self.widget.setMinimumWidth(400)

    def _copy(self):
        QApplication.clipboard().setText(self.url)
        self.btn_copy.setText("Copied")


class SupportOffer(QObject):
    """The offer: a small card in the middle of the window with two answers.
    It does not take the keyboard or block the window, and it leaves by itself."""

    answered = pyqtSignal(str)          # 'support' | 'later'

    def __init__(self, project: str, parent=None):
        super().__init__(parent)
        self.project = project
        self.bar: InfoBar | None = None

    def is_visible(self) -> bool:
        return self.bar is not None

    def show(self, window):
        if self.bar is not None:
            return
        bar = InfoBar(FluentIcon.HEART, "", OFFER.format(project=self.project),
                      orient=Qt.Vertical, isClosable=True, duration=OFFER_SECONDS * 1000,
                      position=InfoBarPosition.NONE, parent=window)
        self.btn_support = PrimaryPushButton(B_SUPPORT)
        self.btn_later = PushButton(B_LATER)
        for button in (self.btn_support, self.btn_later):
            button.setFocusPolicy(Qt.NoFocus)
        self.btn_support.clicked.connect(lambda: self._answer("support"))
        self.btn_later.clicked.connect(lambda: self._answer("later"))
        answers = QWidget()
        row = QHBoxLayout(answers)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(8)
        row.addWidget(self.btn_support)
        row.addWidget(self.btn_later)
        row.addStretch()
        bar.addWidget(answers)
        bar.closedSignal.connect(lambda: self._answer("later"))    # closed, or left by itself
        self.bar = bar
        self._window = window
        window.installEventFilter(self)     # stay in the middle when the window is resized
        bar.show()
        self._centre()

    def _centre(self):
        if self.bar is not None:
            self.bar.adjustSize()
            self.bar.move((self._window.width() - self.bar.width()) // 2,
                          (self._window.height() - self.bar.height()) // 2)
            self.bar.raise_()

    def eventFilter(self, watched, event):
        if event.type() == QEvent.Resize and self.bar is not None:
            self._centre()
        return False

    def _answer(self, answer: str):
        bar, self.bar = self.bar, None
        if bar is None:
            return                      # already answered
        bar.close()
        self.answered.emit(answer)

    def hide(self):
        bar, self.bar = self.bar, None
        if bar is not None:
            bar.close()
