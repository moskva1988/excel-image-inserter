import os

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")     # tests never need a screen


@pytest.fixture(scope="session", autouse=True)
def qt_application():
    from PyQt5.QtWidgets import QApplication
    yield QApplication.instance() or QApplication([])
