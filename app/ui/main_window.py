"""Main window: header, tab switcher and the tabs, in work order —
manage the photos first, then send them to a document."""

from __future__ import annotations

from PyQt5.QtCore import QSettings
from PyQt5.QtWidgets import (
    QApplication, QHBoxLayout, QMainWindow, QMessageBox, QStackedWidget,
    QVBoxLayout, QWidget,
)

from qfluentwidgets import (
    CaptionLabel, ComboBox, FluentIcon, SegmentedWidget, Theme, TitleLabel,
    TransparentToolButton, isDarkTheme, setTheme,
)

from app.core.library import ImageLibrary
from app.core.models import APP_NAME, APP_VERSION, BUILD_NUMBER, SETTINGS_ORG
from app.core.thumbs import ThumbCache
from app.ui.excel_tab import ExcelTab
from app.ui.photos_tab import PhotosTab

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
        self.btn_about = TransparentToolButton(FluentIcon.HELP)
        self.btn_about.setFixedSize(28, 28)
        self.btn_about.setToolTip("About")
        self.btn_about.clicked.connect(self._show_about)
        header.addWidget(self.btn_about)
        outer.addLayout(header)

        self.tab_stack = QStackedWidget()
        self.photos_tab = PhotosTab(self.library, self.thumbs, self._settings)
        self.excel_tab = ExcelTab(self.library, self.thumbs, self._settings)
        self.tab_stack.addWidget(self.photos_tab)
        self.tab_stack.addWidget(self.excel_tab)

        self.tab_switcher = SegmentedWidget()
        self.tab_switcher.addItem("photos", "Photos", lambda: self.tab_stack.setCurrentIndex(0))
        self.tab_switcher.addItem("excel", "Insert into Excel",
                                  lambda: self.tab_stack.setCurrentIndex(1))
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
        self.update()

    def _show_about(self):
        QMessageBox.about(
            self, f"About {APP_NAME}",
            f"<h3>{APP_NAME}</h3>"
            f"<p>Version {APP_VERSION} (build {BUILD_NUMBER})</p>"
            f"<p>Created by I.Moskvin using Claude</p>"
            f"<p>Resize, crop, stamp and re-date photos,<br>"
            f"then lay them out in Excel .xlsx files<br>"
            f"with grouping, contents and layout control.</p>"
        )

    def closeEvent(self, event):
        self.photos_tab.shutdown()
        self.excel_tab.shutdown()
        self.thumbs.stop()
        super().closeEvent(event)
