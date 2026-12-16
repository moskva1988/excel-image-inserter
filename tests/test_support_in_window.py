"""The reminder inside the real main window: how often it may come."""

from datetime import date, timedelta

import pytest
from PyQt5.QtCore import QSettings

import app.ui.main_window as mw
from app.core.models import OFFER_AFTER_PHOTOS

ORG = "ImageManagerTests"


@pytest.fixture
def window(qt_application, monkeypatch):
    monkeypatch.setattr(mw, "SETTINGS_ORG", ORG)          # never the person's own settings
    monkeypatch.delenv("IMAGE_MANAGER_SHOW_OFFER", raising=False)
    QSettings(ORG, ORG).clear()
    made = []

    def make():
        win = mw.MainWindow()
        win.resize(1200, 760)
        win.show()
        made.append(win)
        return win

    yield make
    for win in made:
        win.close()
    QSettings(ORG, ORG).clear()


def work(win, photos):
    """The program has just finished a job of ``photos`` photos; let the offer come if it will."""
    win._photos_done(photos)
    win._offer_timer.stop()
    win._show_offer()
    return win.offer.is_visible()


def test_no_offer_before_the_first_fifty_photos(window):
    win = window()
    assert not win.offer.is_visible()                     # never at start-up
    assert not work(win, 20)                              # the first job
    assert not work(win, 29)
    assert work(win, 1)                                   # the fiftieth photo


def test_offer_comes_once_not_after_every_action(window):
    win = window()
    assert work(win, OFFER_AFTER_PHOTOS)
    win.offer.btn_later.click()
    for _ in range(10):                                   # ten more jobs the same day
        assert not work(win, 500)
    assert win._offer_state.day == (date.today() + timedelta(days=14)).isoformat()


def test_unanswered_offer_is_not_shown_twice(window):
    win = window()
    assert work(win, OFFER_AFTER_PHOTOS)
    first = win.offer.bar
    assert work(win, 500) and win.offer.bar is first      # still the same one on screen
    win.offer.bar.close()                                 # it left by itself
    for _ in range(5):
        assert not work(win, 500)


def test_after_the_support_window_it_is_quiet_for_a_month(window, monkeypatch):
    opened = []
    monkeypatch.setattr(mw.SupportDialog, "exec", lambda self: opened.append(1))
    win = window()
    win.btn_support.click()
    assert opened == [1]
    for _ in range(6):
        assert not work(win, 5000)
    assert win._offer_state.day == (date.today() + timedelta(days=30)).isoformat()


def test_demo_start_shows_it_once_only(window, monkeypatch):
    monkeypatch.setenv("IMAGE_MANAGER_SHOW_OFFER", "1")
    win = window()
    win._offer_state.day = (date.today() + timedelta(days=10)).isoformat()   # its day has not come
    win._offer_timer.stop()
    win._show_offer()
    assert win.offer.is_visible()                         # the one demo showing
    win.offer.btn_later.click()
    for _ in range(5):
        assert not work(win, 500)                         # and then the usual rule
