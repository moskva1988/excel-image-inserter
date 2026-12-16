# Image Manager

**Prepare photos, then put them into an Excel sheet or a Word report — with a preview that shows the real file.**

[![Build](https://github.com/moskva1988/excel-image-inserter/actions/workflows/build.yml/badge.svg)](https://github.com/moskva1988/excel-image-inserter/actions/workflows/build.yml)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS-lightgrey.svg)](https://github.com/moskva1988/excel-image-inserter/releases)

Image Manager is a desktop program for people who fill reports with photos:
inspection reports, catalogues, photo logs. It works without Excel or Word
installed, without macros and without an internet connection. It was called
*Excel Image Inserter* before version 2.

The work goes from left to right through three tabs. The list of photos is
one for all of them.

| Tab | What it does |
|---|---|
| **Photos** | Resize, crop, set file and EXIF dates, erase a date printed on the picture and stamp a new one, add a picture watermark. |
| **Insert into Excel** | Lay the photos out in a sheet of a new or an existing workbook. |
| **Insert into Word** | Put the photos into a new document or into your own report: into table cells, or under a line of text. |

---

## Photos

- **Resize**: by the long side, by percent, or to an exact width and height.
- **Crop**: 1:1, 4:3, 3:2, 16:9, 3:4, 2:3, 9:16, or your own ratio.
- **Dates**: set the Created and Modified time of the file, and the EXIF
  `DateTimeOriginal` of JPEG and TIFF photos. The Created time can be set on
  Windows only.
- **Erase a printed date**: the program finds the dates printed on a picture
  and marks each with a dashed frame. A cross on the frame keeps that place
  untouched; you can also mark a place yourself. The marked places are filled
  in from their surroundings.
- **Date stamp**: 13 formats, colour, font, size, seven positions, opacity,
  margin, shadow or outline.
- **Picture watermark**: a PNG with transparency, with size, opacity, position
  and margin.
- **Preview**: the result, the original, and a loupe, before anything is saved.
- The originals are not changed unless you choose *Overwrite originals*.

## Insert into Excel

- The preview shows **the real sheet to scale**: its column widths, row
  heights and what is already in the cells.
- Drag photos on the preview to move them and to change their order.
- Number of columns, the starting cell, the photo size, gaps.
- Optional groups of photos, with a heading for each group and a table of
  contents.
- A new workbook, or a sheet of an existing `.xlsx` file — an existing sheet
  or a new one.

## Insert into Word

- The preview shows **the pages of the real document**, with the photos in
  place, before the file is saved.
- **Drop a photo on a table cell** and it goes into that cell.
- **Drop photos on a line of text** and a table for them is made under that
  line, with as many cells as there are photos.
- Photos not placed by hand are laid out on new pages at the end.
- Captions, numbering through the whole document, photo size, columns,
  lines around the cells.
- Drag a photo onto another to exchange them; a right click takes a photo out.
- Works with `.docx`. An old `.doc` file is recognised by its content, even
  when its name ends in `.docx`, and the program says what to do. When
  Microsoft Word (Windows) or LibreOffice is installed it offers to convert a
  copy. The original file is never changed.

The pages are drawn by [rdocx](https://pypi.org/project/rdocx/), not by Word
itself, so a page may differ from Word in small details such as line breaks.

---

## Download

No Python is needed.

1. Open the [Releases page](https://github.com/moskva1988/excel-image-inserter/releases).
2. Take the file for your system:
   - **Windows**: `ImageManager.exe` — one file, nothing to install. The first
     start takes several seconds.
   - **macOS**: `Image-Manager-macOS.zip` — unzip it and move
     `Image Manager.app` to Applications.
3. The programs are not signed. On Windows, SmartScreen may ask: *More info →
   Run anyway*. On macOS: right-click the app → *Open* → *Open*.

## Run from source

Python 3.10 or newer.

```bash
git clone https://github.com/moskva1988/excel-image-inserter.git
cd excel-image-inserter
python3 -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate
pip install -r requirements.txt
python main.py
```

| Package | Purpose |
|---|---|
| PyQt5, PyQt-Fluent-Widgets | The window, light and dark themes |
| Pillow, piexif | Photos and their EXIF dates |
| numpy, opencv-contrib-python-headless | Finding and erasing printed dates |
| openpyxl | Excel files |
| python-docx | Word files |
| rdocx | Drawing the pages of a Word document for the preview |
| segno | The QR code in the Support window |
| pywin32 (Windows only) | The Created time of a file; conversion through Microsoft Word |

## Tests

```bash
pip install -r requirements-dev.txt
python -m pytest -q
```

## Build

[`.github/workflows/build.yml`](.github/workflows/build.yml) runs the tests and
builds `ImageManager.exe` and `Image Manager.app` with PyInstaller. Each built
program then checks itself (`--self-check`): it erases a patch on a picture,
writes an Excel file and a Word file, draws a page and opens its main window
without showing it, so a module lost in packaging is seen at once.

- *Run workflow* on a branch: the programs are kept as artifacts of the run.
  Nothing is published.
- A tag `v*`: the same, and the programs are attached to a GitHub release.

## Project structure

```
main.py                    Entry point
app/
  selfcheck.py             The check a packaged build runs on itself
  core/
    library.py             The list of photos shared by the tabs
    imaging.py             Resize, crop, dates, stamps, watermarks
    stamp_eraser.py        Finding and erasing printed dates
    batch_processor.py     Saving processed photos
    sheet_view.py          Reading a sheet for the Excel preview
    sheet_layout.py        Where photos go on a sheet
    excel_writer.py        Writing the workbook
    doc_layout.py          Where photos go in a document
    word_writer.py         Building and writing the document
    doc_render.py          Pages, cells and paragraphs of a drawn document
    doc_convert.py         Recognising and converting old .doc files
    support_offer.py       When the Support reminder may be shown
  ui/
    main_window.py         Header, tabs, theme
    photos_tab.py          Photos
    excel_tab.py           Insert into Excel
    grid_preview.py        The sheet preview
    word_tab.py            Insert into Word
    page_preview.py        The page preview
    support.py             The Support window and reminder
tests/
```

---

## Support the project

Image Manager is free. The **Support** button in the header opens a window
with a link and a QR code. The program reminds about it rarely: the first time
after 50 photos, then not more often than once in two weeks, and not more
often than once a month after the Support window was opened. It never needs
the internet and sends nothing anywhere.

See also [DONATE.md](DONATE.md).

## License

MIT — see [LICENSE](LICENSE).

## Author

**Ilya Moskvin** — GitHub [@moskva1988](https://github.com/moskva1988)
