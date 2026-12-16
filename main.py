#!/usr/bin/env python3
"""Image Manager — resize, crop, stamp and re-date photos, then lay them out in Excel."""

import os
import sys
import tempfile
import traceback as _tb

# Debug logging: redirect stdout/stderr to file in OS temp dir + capture unhandled exceptions
_LOG_PATH = os.path.join(tempfile.gettempdir(), "image-manager.log")
try:
    _log_fh = open(_LOG_PATH, "a", encoding="utf-8", buffering=1)
    _log_fh.write(f"\n{'='*60}\nApp start: {__import__('datetime').datetime.now().isoformat()}\nLog: {_LOG_PATH}\n{'='*60}\n")
    sys.stdout = _log_fh
    sys.stderr = _log_fh
except Exception:
    pass

def _excepthook(exc_type, exc_value, exc_tb):
    msg = "".join(_tb.format_exception(exc_type, exc_value, exc_tb))
    try:
        sys.stderr.write(f"\nUNHANDLED EXCEPTION:\n{msg}\n")
        sys.stderr.flush()
    except Exception:
        pass
sys.excepthook = _excepthook

from PyQt5.QtCore import Qt, QSettings
from PyQt5.QtWidgets import QApplication

# HiDPI must be set BEFORE QApplication is constructed
QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)

from qfluentwidgets import setTheme, Theme  # noqa: E402

from app.core.models import SETTINGS_ORG  # noqa: E402
from app.ui.main_window import MainWindow  # noqa: E402


def _load_initial_theme():
    """Read persisted theme preference (System/Light/Dark) and apply it."""
    settings = QSettings(SETTINGS_ORG, SETTINGS_ORG)
    pref = settings.value("ui/theme", "System")
    mapping = {"Light": Theme.LIGHT, "Dark": Theme.DARK, "System": Theme.AUTO}
    setTheme(mapping.get(pref, Theme.AUTO))


def self_check() -> int:
    """``--self-check [report file]``: see app/selfcheck.py. A windowed program
    has no console, so the report goes to a file when one is named."""
    from app import selfcheck
    target = sys.argv[sys.argv.index("--self-check") + 1:]
    lines = []

    def report(line):
        lines.append(line)
        print(line, flush=True)

    code = selfcheck.run(report)
    if target:
        with open(target[0], "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines) + "\n")
    return code


def main():
    if "--self-check" in sys.argv:
        sys.exit(self_check())
    app = QApplication(sys.argv)
    _load_initial_theme()
    win = MainWindow()
    screen = app.primaryScreen().availableGeometry()
    w = min(1280, screen.width() - 40)
    h = min(860, screen.height() - 60)
    win.resize(w, h)
    win.move(screen.x() + (screen.width() - w) // 2, screen.y() + (screen.height() - h) // 2)
    win.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
