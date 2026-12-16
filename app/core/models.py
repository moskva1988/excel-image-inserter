# ── Constants ──────────────────────────────────────────────────────────────────
APP_NAME = "Image Manager"
APP_VERSION = "2.0.0"
BUILD_NUMBER = "20261216"
SETTINGS_ORG = "ImageManager"
# «Support the author»: the program's key on the support page, and how many
# photos it must have processed or inserted since the last offer before the next
# one may come. A person is never asked before the program has worked for them.
SUPPORT_KEY = "image-manager"
OFFER_AFTER_PHOTOS = 50
CM_TO_PX_96 = 96 / 2.54
CROP_PRESETS = {
    "None": None,
    "1:1": (1, 1),
    "4:3": (4, 3),
    "3:2": (3, 2),
    "16:9": (16, 9),
    "3:4": (3, 4),
    "2:3": (2, 3),
    "9:16": (9, 16),
}
THUMB_SIZE = 104
GROUP_ICON = "▼"
GROUP_ICON_COLLAPSED = "▶"
