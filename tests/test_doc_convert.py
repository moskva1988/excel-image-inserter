import io
import os
import stat
import zipfile

import pytest
from docx import Document

from app.core import doc_convert
from app.core.word_writer import build_document, read_page_setup


def real_docx(path):
    doc = Document()
    doc.add_paragraph("Routine inspection report")
    doc.save(path)
    return str(path)


def old_doc_named_docx(path):
    """An old Word 97-2003 file with a .docx name, as they come from e-mail: a
    compound file that carries a small zip of theme data at its end — which is
    what makes a .docx reader say "themeManager"."""
    theme = io.BytesIO()
    with zipfile.ZipFile(theme, "w") as z:
        z.writestr("[Content_Types].xml",
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/theme/theme/themeManager.xml" '
                   'ContentType="application/vnd.openxmlformats-officedocument.themeManager+xml"/></Types>')
        z.writestr("_rels/.rels",
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                   'relationships/officeDocument" Target="theme/theme/themeManager.xml"/></Relationships>')
        z.writestr("theme/theme/themeManager.xml", "<a/>")
    path.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 4096 + theme.getvalue())
    return str(path)


def test_format_is_told_by_content_not_by_name(tmp_path):
    assert doc_convert.sniff(real_docx(tmp_path / "a.docx")) == "docx"
    assert doc_convert.sniff(old_doc_named_docx(tmp_path / "old.docx")) == "doc"
    (tmp_path / "text.docx").write_bytes(b"{\\rtf1\\ansi hello}")
    assert doc_convert.sniff(tmp_path / "text.docx") == "rtf"
    (tmp_path / "junk.docx").write_bytes(b"not a document at all")
    assert doc_convert.sniff(tmp_path / "junk.docx") == "unknown"
    assert doc_convert.sniff(tmp_path / "missing.docx") == "missing"
    with zipfile.ZipFile(tmp_path / "book.docx", "w") as z:      # some other zip package
        z.writestr("xl/workbook.xml", "<a/>")
    assert doc_convert.sniff(tmp_path / "book.docx") == "unknown"


def test_old_document_gets_a_plain_explanation(tmp_path):
    old = old_doc_named_docx(tmp_path / "Routine Inspection Report (1).docx")
    with pytest.raises(doc_convert.NotADocx) as caught:
        read_page_setup(old)
    assert caught.value.kind == "doc"
    message = str(caught.value)
    assert "old Word 97-2003 format (.doc)" in message and "although its name ends in .docx" in message
    assert "themeManager" not in message and "content type" not in message      # no machine talk
    with pytest.raises(doc_convert.NotADocx):
        build_document({"doc_path": old, "groups": [{"title": "", "images": []}]})
    assert "although" not in doc_convert.explain("doc", "report.doc")


def test_copy_gets_a_free_name_next_to_the_original(tmp_path):
    src = tmp_path / "Report (1).docx"
    src.write_bytes(b"x")
    assert doc_convert.converted_path(src) == tmp_path / "Report (1) (converted).docx"
    (tmp_path / "Report (1) (converted).docx").write_bytes(b"x")
    assert doc_convert.converted_path(src) == tmp_path / "Report (1) (converted 2).docx"


def test_without_a_converter_it_says_so(tmp_path, monkeypatch):
    monkeypatch.setattr(doc_convert, "converters", lambda: [])
    with pytest.raises(RuntimeError, match="Neither Microsoft Word nor LibreOffice"):
        doc_convert.convert_to_docx(old_doc_named_docx(tmp_path / "old.docx"))


@pytest.mark.skipif(os.name == "nt", reason="the stand-in converter is a shell script")
def test_conversion_through_libreoffice_keeps_the_original(tmp_path, monkeypatch):
    """With a stand-in for LibreOffice: the command it is given, where the
    copy lands, and that the original stays as it was."""
    template = real_docx(tmp_path / "template.docx")
    fake = tmp_path / "soffice"
    fake.write_text(
        "#!/bin/sh\n"
        'echo "$@" > "%s"\n'
        'while [ "$1" != "--outdir" ]; do shift; done\n'
        'cp "%s" "$2/source.docx"\n' % (tmp_path / "args.txt", template))
    fake.chmod(fake.stat().st_mode | stat.S_IEXEC)
    monkeypatch.setattr(doc_convert, "find_soffice", lambda: str(fake))
    monkeypatch.setattr(doc_convert, "word_is_installed", lambda: False)

    old = old_doc_named_docx(tmp_path / "Inspection (1).docx")
    before = open(old, "rb").read()
    new = doc_convert.convert_to_docx(old)
    assert new == str(tmp_path / "Inspection (1) (converted).docx")
    assert doc_convert.sniff(new) == "docx" and read_page_setup(new)["page_w"] > 0
    assert open(old, "rb").read() == before                      # the original is untouched
    args = (tmp_path / "args.txt").read_text()
    assert "--headless" in args and "--convert-to docx" in args and args.strip().endswith("source.doc")

    fake.write_text("#!/bin/sh\nexit 0\n")                       # a converter that makes nothing
    with pytest.raises(RuntimeError):
        doc_convert.convert_to_docx(old)
    assert not (tmp_path / "Inspection (1) (converted 2).docx").exists()

