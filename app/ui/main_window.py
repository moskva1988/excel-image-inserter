"""Main window: header, tab switcher and the tabs, in work order —
manage the photos first, then send them to a document."""

from __future__ import annotations

import os

from PyQt5.QtCore import QSettings, QTimer
from PyQt5.QtWidgets import (
    QApplication, QHBoxLayout, QMainWindow, QMessageBox, QStackedWidget,
    QVBoxLayout, QWidget,
)

from qfluentwidgets import (
    CaptionLabel, ComboBox, FluentIcon, PushButton, SegmentedWidget, Theme, TitleLabel,
    TransparentToolButton, isDarkTheme, setTheme,
)

from app.core.library import ImageLibrary
from app.core.models import APP_NAME, APP_VERSION, BUILD_NUMBER, SETTINGS_ORG, SUPPORT_KEY
from app.core.support_offer import OfferState, support_url
from app.core.thumbs import ThumbCache
from app.ui.excel_tab import ExcelTab
from app.ui.photos_tab import PhotosTab
from app.ui.support import SupportDialog, SupportOffer
from app.ui.word_tab import WordTab

THEMES = {"Light": Theme.LIGHT, "Dark": Theme.DARK, "System": Theme.AUTO}


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_NAME)
        self.setMinimumSize(1100, 680)
        self._settings = QSettings(SETTINGS_ORG, SETTINGS_ORG)
        self.library = ImageLibrary(self)
        self.thumbs = ThumbCache(parent=self)
        self._build_ui()
        self._apply_window_background()

        # «Support the author»: an offer now and then, right after the program
        # has helped (see core/support_offer.py and ui/support.py)
        self._offer_state = OfferState(self._settings)
        self.offer = SupportOffer(APP_NAME, self)
        self.offer.answered.connect(self._offer_answered)
        self._offer_timer = QTimer(self)
        self._offer_timer.setSingleShot(True)
        self._offer_timer.timeout.connect(self._show_offer)
        self.photos_tab.photos_done.connect(self._photos_done)
        self.excel_tab.photos_done.connect(self._photos_done)
        self.word_tab.photos_done.connect(self._photos_done)
        # To look at the offer without waiting for its day: start the program
        # with IMAGE_MANAGER_SHOW_OFFER=1 and it comes once, two seconds later.
        # Everything after that follows the usual rule.
        self._offer_demo = os.environ.get("IMAGE_MANAGER_SHOW_OFFER") == "1"
        if self._offer_demo:
            self._offer_timer.start(2000)

    def _build_ui(self):
        central = QWidget()
        central.setObjectName("appRoot")
        self.setCentralWidget(central)
        outer = QVBoxLayout(central)
        outer.setSpacing(6)

        header = QHBoxLayout()
        self.lbl_app_title = TitleLabel(APP_NAME)
        header.addWidget(self.lbl_app_title)
        header.addStretch()
        header.addWidget(CaptionLabel("Theme:"))
        self.combo_theme = ComboBox()
        self.combo_theme.addItems(["System", "Light", "Dark"])
        self.combo_theme.setMinimumWidth(110)
        saved = self._settings.value("ui/theme", "System")
        if saved in THEMES:
            self.combo_theme.setCurrentText(saved)
        self.combo_theme.currentTextChanged.connect(self._on_theme_changed)
        header.addWidget(self.combo_theme)
        self.btn_support = PushButton(FluentIcon.HEART, "Support")
        self.btn_support.setToolTip("Support the author")
        self.btn_support.clicked.connect(self.open_support)
        header.addWidget(self.btn_support)
        self.btn_about = TransparentToolButton(FluentIcon.HELP)
        self.btn_about.setFixedSize(28, 28)
        self.btn_about.setToolTip("About")
        self.btn_about.clicked.connect(self._show_about)
        header.addWidget(self.btn_about)
        outer.addLayout(header)

        self.tab_stack = QStackedWidget()
        self.photos_tab = PhotosTab(self.library, self.thumbs, self._settings)
        self.excel_tab = ExcelTab(self.library, self.thumbs, self._settings)
        self.word_tab = WordTab(self.library, self.thumbs, self._settings)
        self.tab_stack.addWidget(self.photos_tab)
        self.tab_stack.addWidget(self.excel_tab)
        self.tab_stack.addWidget(self.word_tab)

        self.tab_switcher = SegmentedWidget()
        self.tab_switcher.addItem("photos", "Photos", lambda: self.tab_stack.setCurrentIndex(0))
        self.tab_switcher.addItem("excel", "Insert into Excel",
                                  lambda: self.tab_stack.setCurrentIndex(1))
        self.tab_switcher.addItem("word", "Insert into Word",
                                  lambda: self.tab_stack.setCurrentIndex(2))
        outer.addWidget(self.tab_switcher)
        outer.addWidget(self.tab_stack, 1)
        self.tab_switcher.setCurrentItem("photos")
        self.tab_stack.setCurrentIndex(0)

    # ── Theme ─────────────────────────────────────────────────────────────
    def _apply_window_background(self):
        """The window itself follows the chosen theme, not the system palette."""
        color = "#202020" if isDarkTheme() else "#f3f3f3"
        self.centralWidget().setStyleSheet(f"QWidget#appRoot {{ background: {color}; }}")

    def _on_theme_changed(self, value):
        setTheme(THEMES.get(value, Theme.AUTO))
        self._settings.setValue("ui/theme", value)
        app = QApplication.instance()
        if app is not None:
            app.setStyleSheet(app.styleSheet())     # make Fluent repolish open widgets
        self._apply_window_background()
        self.photos_tab.refresh_theme()
        self.excel_tab.refresh_theme()
        self.word_tab.refresh_theme()
        self.update()

    def _show_about(self):
        QMessageBox.about(
            self, f"About {APP_NAME}",
            f"<h3>{APP_NAME}</h3>"
            f"<p>Version {APP_VERSION} (build {BUILD_NUMBER})</p>"
            f"<p>Created by I.Moskvin using Claude</p>"
            f"<p>Resize, crop, stamp and re-date photos,<br>"
            f"then lay them out in Excel and Word files<br>"
            f"with grouping, captions and layout control.</p>"
        )

    # ── Support the author ────────────────────────────────────────────────
    def open_support(self):
        """The Support window (the button or the offer). Having seen it, the
        person is not reminded again for a month."""
        self._offer_state.answered("support")
        SupportDialog(self, APP_NAME, support_url(SUPPORT_KEY)).exec()

    def _photos_done(self, count: int):
        self._offer_state.add_photos(count)
        self._offer_timer.start(1500)       # a moment later, not on top of the result

    def _show_offer(self):
        demo, self._offer_demo = self._offer_demo, False      # the demo is one showing
        if self.offer.is_visible() or not self.isVisible():
            return
        if demo or self._offer_state.ready():
            self.offer.show(self)

    def _offer_answered(self, answer: str):
        if answer == "support":
            self.open_support()
        else:                               # «Not now», or the offer left by itself
            self._offer_state.answered(answer)

    def closeEvent(self, event):
        self._offer_timer.stop()
        self.offer.hide()
        self.photos_tab.shutdown()
        self.excel_tab.shutdown()
        self.word_tab.shutdown()
        self.thumbs.stop()
        super().closeEvent(event)
