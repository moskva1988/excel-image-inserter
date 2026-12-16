from datetime import date, timedelta

from PyQt5.QtCore import QSettings
from PyQt5.QtWidgets import QWidget

from app.core import support_offer as so
from app.core.models import OFFER_AFTER_PHOTOS, SUPPORT_KEY
from app.core.support_offer import OfferState, offer_ready
from app.ui.support import SupportDialog, SupportOffer

TODAY = date(2026, 12, 15)


def settings(tmp_path):
    return QSettings(str(tmp_path / "settings.ini"), QSettings.IniFormat)


def test_days_between_offers():
    assert so.next_offer("", TODAY) == "2026-12-15"              # first start: no days to wait
    assert so.next_offer("later", TODAY) == "2026-12-29"         # not now: two weeks
    assert so.next_offer("support", TODAY) == "2027-01-14"       # window opened: a month
    assert so.offer_due("2026-12-15", TODAY) and not so.offer_due("2026-12-16", TODAY)
    assert not so.offer_due("", TODAY)
    # a day far ahead comes from a wrong clock: not waited for
    assert so.offer_due("2031-01-01", TODAY)


def test_offer_needs_both_the_day_and_the_photos():
    assert OFFER_AFTER_PHOTOS == 50
    due, not_due = "2026-12-01", "2026-12-20"
    assert offer_ready(due, 50, TODAY)
    assert not offer_ready(due, 49, TODAY)                       # not enough photos yet
    assert not offer_ready(not_due, 5000, TODAY)                 # too soon after the last offer


def test_first_offer_comes_after_the_first_fifty_photos(tmp_path):
    state = OfferState(settings(tmp_path), today=TODAY)
    assert state.day == "2026-12-15" and not state.ready(TODAY)  # nothing at the first start
    state.add_photos(30)
    assert not state.ready(TODAY) and not state.ready(TODAY + timedelta(days=400))
    state.add_photos(0)
    state.add_photos(20)
    assert state.photos == 50 and state.ready(TODAY)


def test_state_survives_a_restart(tmp_path):
    store = settings(tmp_path)
    state = OfferState(store, today=TODAY)
    state.add_photos(30)
    again = OfferState(store, today=TODAY + timedelta(days=3))   # the program started again
    assert (again.photos, again.day) == (30, state.day)
    assert not again.ready(TODAY + timedelta(days=3))
    again.add_photos(20)
    assert again.ready(TODAY + timedelta(days=3))


def test_two_weeks_after_a_refusal_a_month_after_the_window(tmp_path):
    state = OfferState(settings(tmp_path), today=TODAY)
    state.add_photos(60)
    assert state.ready(TODAY)
    state.answered("later", TODAY)
    assert (state.photos, state.day) == (0, "2026-12-29")
    assert not state.ready(TODAY + timedelta(days=14))           # the day came, the photos did not
    state.add_photos(500)
    assert not state.ready(TODAY + timedelta(days=13))           # not more than once in two weeks
    assert state.ready(TODAY + timedelta(days=14))
    state.answered("support", TODAY + timedelta(days=14))
    state.add_photos(500)
    assert not state.ready(TODAY + timedelta(days=14 + 29))      # not more than once a month
    assert state.ready(TODAY + timedelta(days=14 + 30))


def test_support_window_carries_only_the_page_address(qt_application):
    host = QWidget()
    host.resize(900, 700)
    url = so.support_url(SUPPORT_KEY)
    assert url == "https://moskva1988.github.io/support/?app=image-manager"
    dialog = SupportDialog(host, "Image Manager", url)
    assert dialog.address.text() == url and not dialog.qr.pixmap().isNull()
    dialog._copy()
    assert qt_application.clipboard().text() == url and dialog.btn_copy.text() == "Copied"
    # the code really holds the address: a finder pattern in three corners, sized for it
    matrix = so.qr_matrix(url)
    assert len(matrix) == len(matrix[0]) >= 29 and matrix[0][:7] == [True] * 7


def test_offer_has_two_answers_and_leaves_as_not_now(qt_application):
    host = QWidget()
    host.resize(900, 700)
    host.show()
    offer = SupportOffer("Image Manager", host)
    answers = []
    offer.answered.connect(answers.append)
    offer.show(host)
    assert offer.is_visible()
    centre = offer.bar.geometry().center()
    assert abs(centre.x() - 450) <= 2 and abs(centre.y() - 350) <= 2     # the middle of the window
    host.resize(1200, 800)
    qt_application.processEvents()
    centre = offer.bar.geometry().center()
    assert abs(centre.x() - 600) <= 2 and abs(centre.y() - 400) <= 2     # and it stays there
    assert (offer.btn_support.text(), offer.btn_later.text()) == ("Support ♥", "Not now")
    assert "If you like Image Manager, you can support the author." in offer.bar.content
    offer.btn_support.click()
    assert answers == ["support"] and not offer.is_visible()
    offer.show(host)
    offer.bar.close()                                            # closed, or its time ran out
    assert answers == ["support", "later"] and not offer.is_visible()
