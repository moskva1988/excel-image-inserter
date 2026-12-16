"""«Support the author»: when to offer it, and where it leads.

The program carries no way to pay — only one address, the author's support
page with the program's key:

    https://moskva1988.github.io/support/?app=image-manager

The page lists the ways to support, and they are changed there for every copy
of every program. The key tells the page which program sent the person.
The program itself sends nothing anywhere; the address is shown as a QR code
drawn on the spot, so no network is needed.

The reminder comes right after the program has helped, never at start-up:
enough photos processed since the last offer AND its day has come.

    the first offer             after the first 50 photos
    «Not now», or no answer     not sooner than two weeks later
    the Support window opened   not sooner than a month later
"""

from __future__ import annotations

from datetime import date, timedelta

from app.core.models import OFFER_AFTER_PHOTOS

SUPPORT_PAGE = "https://moskva1988.github.io/support/"

FIRST_DAYS = 0      # the first offer: no days to wait, only the photos
LATER_DAYS = 14     # «Not now», or no answer at all: not more than once in two weeks
AGAIN_DAYS = 30     # the Support window was opened: not more than once a month
WAIT = {"": FIRST_DAYS, "later": LATER_DAYS, "support": AGAIN_DAYS}
OFFER_SECONDS = 40  # an unanswered offer leaves by itself and counts as «Not now»

KEY_DAY = "support/offer_next"          # ISO day of the next offer
KEY_PHOTOS = "support/photos_since"     # photos processed since the last offer


def support_url(app_key: str) -> str:
    return f"{SUPPORT_PAGE}?app={app_key}"


def qr_matrix(text: str) -> list[list[bool]]:
    """The QR code of ``text`` as rows of dark / light modules."""
    import segno
    return [[bool(cell) for cell in row] for row in segno.make(text, error="m").matrix]


def next_offer(answer: str, today: date) -> str:
    """The day of the next offer after this answer ('' — the program is started
    for the first time; an unknown answer counts as «Not now»)."""
    return (today + timedelta(days=WAIT.get(answer, LATER_DAYS))).isoformat()


def offer_due(day: str, today: date) -> bool:
    """Is it time to offer? A line that is not a day means the count has not begun."""
    try:
        when = date.fromisoformat(day)
    except (TypeError, ValueError):
        return False
    # a day too far ahead comes from a clock that was wrong: do not wait for it for years
    return today >= when or (when - today).days > max(WAIT.values())


def offer_ready(day: str, photos: int, today: date) -> bool:
    """Enough work done since the last offer AND its day has come."""
    return photos >= OFFER_AFTER_PHOTOS and offer_due(day, today)


class OfferState:
    """What the reminder keeps in the program's settings: the day of the next
    offer and the photos processed since the last one."""

    def __init__(self, settings, today: date | None = None):
        self.settings = settings
        if not self.day:                # first start: the count of days begins
            self.day = next_offer("", today or date.today())

    @property
    def day(self) -> str:
        return str(self.settings.value(KEY_DAY, "") or "")

    @day.setter
    def day(self, value: str):
        self.settings.setValue(KEY_DAY, value)

    @property
    def photos(self) -> int:
        try:
            return int(self.settings.value(KEY_PHOTOS, 0) or 0)
        except (TypeError, ValueError):
            return 0

    @photos.setter
    def photos(self, value: int):
        self.settings.setValue(KEY_PHOTOS, int(value))

    def add_photos(self, count: int):
        """The program has just processed or inserted so many photos."""
        if count > 0:
            self.photos = self.photos + count

    def ready(self, today: date | None = None) -> bool:
        return offer_ready(self.day, self.photos, today or date.today())

    def answered(self, answer: str, today: date | None = None):
        """'support' (the window was opened), 'later' or no answer. Either way
        the count of photos starts again."""
        self.day = next_offer(answer, today or date.today())
        self.photos = 0
