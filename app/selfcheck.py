"""A check a packaged build runs on itself: ``ImageManager --self-check``.

A packaged program can lose a module or a data file that is only reached when
a person presses a certain button. This check reaches for each of them at
once, without showing a window: the photo retouching, an Excel file with a
picture, a Word file drawn as a page, the QR code of the support window, and
the main window itself, and the AI model that comes with it. It prints one line per step and returns 0 when every
step passed.
"""

from __future__ import annotations

import io
import os
import tempfile
import traceback


def _photo_retouching():
    import cv2
    import numpy as np
    picture = np.full((48, 64, 3), 128, np.uint8)
    hole = np.zeros((48, 64), np.uint8)
    hole[20:28, 24:40] = 255
    assert cv2.inpaint(picture, hole, 3, cv2.INPAINT_TELEA).shape == picture.shape
    filled = np.zeros_like(picture)
    cv2.xphoto.inpaint(picture, cv2.bitwise_not(hole), filled, cv2.xphoto.INPAINT_FSR_FAST)
    assert filled[24, 32].any()


def _photo_file(folder: str) -> str:
    import piexif
    from PIL import Image
    path = os.path.join(folder, "photo.jpg")
    exif = piexif.dump({"Exif": {piexif.ExifIFD.DateTimeOriginal: b"2026:01:02 03:04:05"}})
    Image.new("RGB", (320, 240), (40, 90, 150)).save(path, quality=85, exif=exif)
    assert piexif.load(path)["Exif"][piexif.ExifIFD.DateTimeOriginal].startswith(b"2026")
    return path


def _date_on_a_large_photo(folder: str) -> str:
    """A date on a 12-megapixel photo, found and erased the way the Photos tab
    does it: in a thread of its own. Returns how long it took."""
    import threading
    import time
    from PIL import Image, ImageDraw, ImageFont
    from app.core import imaging
    photo = Image.linear_gradient("L").resize((4000, 3000)).convert("RGB")
    draw = ImageDraw.Draw(photo)
    for y in range(300, 2700, 200):                 # a notice in the scene: not a date
        draw.text((300, y), "NO SMOKING  PUMP ROOM  VALVE 12", fill=(20, 20, 20),
                  font=ImageFont.load_default(110))
    draw.text((2700, 2800), "2024/10/06 10:51", fill=(255, 150, 20), font=ImageFont.load_default(120))
    path = os.path.join(folder, "large.jpg")
    photo.save(path, quality=88)
    cfg = imaging.with_defaults({"erase": {"auto": True}})
    result = {}

    def work():
        started = time.time()
        result["areas"] = len(imaging.erase_hits(path, cfg))
        result["seconds"] = time.time() - started

    thread = threading.Thread(target=work, daemon=True)
    thread.start()
    thread.join(90)
    assert not thread.is_alive(), "still busy after 90 seconds"
    assert result["areas"] == 1, f"{result['areas']} areas found instead of the one date"
    return f"{result['seconds']:.1f} s"


def _excel_file(folder: str, photo: str):
    import openpyxl
    from openpyxl.drawing.image import Image as SheetImage
    book = openpyxl.Workbook()
    book.active.add_image(SheetImage(photo), "B2")
    path = os.path.join(folder, "book.xlsx")
    book.save(path)
    assert len(openpyxl.load_workbook(path).active._images) == 1


def _word_file(photo: str):
    import docx
    from docx.shared import Cm
    from app.core import doc_render
    document = docx.Document()                  # needs the template kept inside python-docx
    document.add_paragraph("Self-check")
    table = document.add_table(rows=1, cols=2)
    table.cell(0, 0).paragraphs[0].add_run().add_picture(photo, width=Cm(4))
    data = io.BytesIO()
    document.save(data)
    assert doc_render.available(), "the page drawing engine (rdocx) is missing"
    drawn = doc_render.RenderedDoc(data.getvalue())
    assert drawn.page_count == 1
    assert drawn.page_png(0, 40)[:4] == b"\x89PNG"


def _ai_upscale():
    """The small AI model is packed in, and the OpenCV packed with it runs it."""
    from PIL import Image
    from app.core import ai_upscale
    assert ai_upscale.available("small"), "the small AI model is missing from the program"
    big = ai_upscale.enlarge4(Image.linear_gradient("L").resize((40, 30)).convert("RGB"), "small")
    assert big.size == (160, 120)


def _support_code():
    from app.core.models import SUPPORT_KEY
    from app.core.support_offer import qr_matrix, support_url
    assert len(qr_matrix(support_url(SUPPORT_KEY))) > 20


def _main_window():
    from PyQt5.QtCore import QSettings, Qt
    from PyQt5.QtWidgets import QApplication
    from app.ui import main_window
    app = QApplication.instance() or QApplication([])
    kept = main_window.SETTINGS_ORG
    main_window.SETTINGS_ORG = "ImageManagerSelfCheck"      # never the person's own settings
    try:
        window = main_window.MainWindow()
        window.setAttribute(Qt.WA_DontShowOnScreen, True)
        window.resize(1280, 860)
        window.show()
        app.processEvents()
        assert not window.grab().isNull()
        window.close()
        app.processEvents()
    finally:
        QSettings("ImageManagerSelfCheck", "ImageManagerSelfCheck").clear()
        main_window.SETTINGS_ORG = kept


def run(report=print) -> int:
    failed = 0
    with tempfile.TemporaryDirectory() as folder:
        photo = None
        steps = [
            ("photo retouching", _photo_retouching),
            ("photo file and its dates", lambda: _photo_file(folder)),
            ("date erased on a large photo", lambda: _date_on_a_large_photo(folder)),
            ("Excel file with a picture", lambda: _excel_file(folder, photo)),
            ("Word file drawn as a page", lambda: _word_file(photo)),
            ("AI upscale model", _ai_upscale),
            ("support QR code", _support_code),
            ("main window", _main_window),
        ]
        for name, step in steps:
            try:
                result = step()
                if name.startswith("photo file"):
                    photo = result
                    result = None
                report(f"SELF-CHECK ok: {name}" + (f" ({result})" if result else ""))
            except Exception:
                failed += 1
                report(f"SELF-CHECK FAILED: {name}\n{traceback.format_exc()}")
    report("SELF-CHECK PASSED" if not failed else f"SELF-CHECK: {failed} step(s) failed")
    return 1 if failed else 0
