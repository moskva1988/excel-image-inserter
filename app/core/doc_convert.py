"""Tells what a "Word file" really is, and turns old ones into .docx.

Files named .docx are not always in the .docx format. A common case is an old
Word 97-2003 document (.doc) that was given the new extension when it was
downloaded or renamed: Word opens it without a word, but the modern format is
a different thing altogether and nothing here can read the old one.

Conversion is left to a real word processor found on the computer — Microsoft
Word (Windows) or LibreOffice — because only they keep the tables, pictures
and layout. Pages on a Mac can do it too, but only by hand (File → Export To →
Word): driven by a script it answered once and then refused every command, so
it is not offered as a button. A copy is made next to the original; the original is not changed.
"""

from __future__ import annotations

import os
import platform
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

_OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"     # compound file: .doc, .xls, .ppt of Office 97-2003


class NotADocx(Exception):
    """The file is not a .docx document. ``kind`` says what it is; the
    message is ready to show to the person."""

    def __init__(self, kind: str, message: str):
        super().__init__(message)
        self.kind = kind


def sniff(path) -> str:
    """"docx", "doc" (old Word format), "rtf", "missing" or "unknown" — by what
    the file contains, not by its name."""
    try:
        with open(path, "rb") as f:
            head = f.read(8)
    except OSError:
        return "missing"
    if head.startswith(_OLE):
        return "doc"
    if head.startswith(b"{\\rtf"):
        return "rtf"
    if head.startswith(b"PK"):
        try:
            with zipfile.ZipFile(path) as z:
                if "word/document.xml" in z.namelist():
                    return "docx"
        except zipfile.BadZipFile:
            pass
    return "unknown"


def explain(kind: str, name: str = "") -> str:
    """What to tell the person about a file that is not a .docx."""
    named_docx = name.lower().endswith(".docx")
    if kind == "doc":
        text = "This file is in the old Word 97-2003 format (.doc)"
        text += ", although its name ends in .docx." if named_docx else "."
        return text + " Image Manager works with the present .docx format."
    if kind == "rtf":
        return "This file is an RTF document, not a .docx one."
    if kind == "missing":
        return "This file does not exist or cannot be opened."
    return "This file is not a Word .docx document."


def check_docx(path) -> None:
    """Raise NotADocx unless the file really is a .docx document."""
    kind = sniff(path)
    if kind != "docx":
        raise NotADocx(kind, explain(kind, str(path)))


# ── Converters on this computer ───────────────────────────────────────────────
def find_soffice() -> str | None:
    """LibreOffice's command-line program, if LibreOffice is installed."""
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    for candidate in (
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/lib/libreoffice/program/soffice",
        "/opt/libreoffice/program/soffice",
    ):
        if os.path.exists(candidate):
            return candidate
    return None


def word_is_installed() -> bool:
    """Microsoft Word that can be driven from here (Windows only)."""
    if platform.system() != "Windows":
        return False
    try:
        import winreg  # type: ignore
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"))
        return True
    except Exception:
        return False


PROGRAM_NAMES = {"word": "Microsoft Word", "libreoffice": "LibreOffice"}


def converters() -> list[str]:
    """What can convert an old document here, best first."""
    found = []
    if word_is_installed():
        found.append("word")
    if find_soffice():
        found.append("libreoffice")
    return found


def converted_path(path) -> Path:
    """A free name for the copy, next to the original."""
    src = Path(path)
    candidate = src.with_name(f"{src.stem} (converted).docx")
    n = 2
    while candidate.exists():
        candidate = src.with_name(f"{src.stem} (converted {n}).docx")
        n += 1
    return candidate


def _convert_with_word(src: str, dst: str) -> None:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore
    pythoncom.CoInitialize()
    try:
        word = win32com.client.DispatchEx("Word.Application")     # an instance of our own
        try:
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(os.path.abspath(src), ConfirmConversions=False,
                                      ReadOnly=True, AddToRecentFiles=False)
            try:
                doc.SaveAs2(os.path.abspath(dst), FileFormat=12)   # wdFormatXMLDocument: .docx
            finally:
                doc.Close(False)
        finally:
            word.Quit()
    finally:
        pythoncom.CoUninitialize()


def _convert_with_libreoffice(soffice: str, src: str, dst: str) -> None:
    with tempfile.TemporaryDirectory() as tmp:
        # LibreOffice goes by content, not by name; a .doc suffix just keeps the output name clear
        work = Path(tmp) / "source.doc"
        shutil.copyfile(src, work)
        done = subprocess.run(
            [soffice, "--headless", "--norestore", "--convert-to", "docx:MS Word 2007 XML",
             "--outdir", tmp, str(work)],
            capture_output=True, text=True, timeout=180)
        made = Path(tmp) / "source.docx"
        if not made.exists():
            raise RuntimeError((done.stderr or done.stdout or "LibreOffice produced no file").strip()[:300])
        shutil.move(str(made), dst)


def convert_to_docx(path, using: str | None = None) -> str:
    """Make a .docx copy of an old document next to it and return its path.
    The original is not changed. Raises RuntimeError when no converter is
    available or the conversion gives no usable document."""
    available = converters()
    using = using or (available[0] if available else None)
    if using not in available:
        raise RuntimeError("Neither Microsoft Word nor LibreOffice was found on this computer.")
    dst = str(converted_path(path))
    if using == "word":
        _convert_with_word(str(path), dst)
    else:
        _convert_with_libreoffice(find_soffice(), str(path), dst)
    if sniff(dst) != "docx":
        try:
            os.remove(dst)
        except OSError:
            pass
        raise RuntimeError("The converter did not produce a .docx document.")
    return dst
