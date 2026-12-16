"""What is already on a worksheet, read for the on-screen preview.

Not a full Excel renderer: cell text, fonts, fills, borders, merged cells,
column widths, row heights and pictures. Charts and conditional formatting
are not read; formulas show the value Excel saved last.
"""

from __future__ import annotations

import io
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import date, datetime, time

import openpyxl
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import column_index_from_string
from PIL import Image

from app.core.sheet_layout import DEFAULT_COL_PX, DEFAULT_ROW_PX, chars_to_px, points_to_px

EMU_PER_PX = 9525
MAX_ROWS, MAX_COLS = 1500, 80        # beyond this a sheet is not a photo report
THUMB = 480

_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
# cell styles number the theme colours in this order
_THEME_ORDER = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3",
                "accent4", "accent5", "accent6", "hlink", "folHlink"]
_OFFICE_THEME = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31",
                 "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"]


@dataclass
class CellView:
    row: int
    col: int
    text: str = ""
    bold: bool = False
    italic: bool = False
    underline: bool = False
    size: float = 11.0                      # points
    color: tuple | None = None              # font colour, None = the default
    fill: tuple | None = None
    align: str = "left"                     # "left" | "center" | "right"
    borders: tuple = (False, False, False, False)   # left, top, right, bottom


@dataclass
class PictureView:
    col: int                                # anchor cell
    row: int
    x_off: float                            # px from its corner
    y_off: float
    w: float | None                         # px; None: runs to the ``to`` cell
    h: float | None
    to: tuple | None                        # (col, row, x_off, y_off) of the far corner
    image: Image.Image | None               # small copy for the screen
    index: int = -1                         # which of the sheet's pictures it is, in the file's order


@dataclass
class SheetSnapshot:
    name: str
    default_col_px: float = DEFAULT_COL_PX
    default_row_px: float = DEFAULT_ROW_PX
    col_px_custom: dict[int, float] = field(default_factory=dict)   # hidden = 0
    row_px_custom: dict[int, float] = field(default_factory=dict)
    row_px_set: dict[int, float] = field(default_factory=dict)      # as set, even if hidden
    cells: list[CellView] = field(default_factory=list)
    merges: list[tuple] = field(default_factory=list)   # (min_row, min_col, max_row, max_col)
    pictures: list[PictureView] = field(default_factory=list)
    max_row: int = 1
    max_col: int = 1
    truncated: bool = False

    def col_px(self, col: int) -> float:
        return self.col_px_custom.get(col, self.default_col_px)

    def row_px(self, row: int) -> float:
        return self.row_px_custom.get(row, self.default_row_px)

    def row_px_as_set(self, row: int) -> float:
        """Row height the way the writer reads it (a hidden row keeps its height)."""
        return self.row_px_set.get(row, self.default_row_px)


# ── Colours ───────────────────────────────────────────────────────────────────
def _hex(value: str) -> tuple | None:
    value = value[-6:]
    try:
        return int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16)
    except ValueError:
        return None


def _theme_colours(workbook) -> list[tuple]:
    colours = [_hex(c) for c in _OFFICE_THEME]
    raw = getattr(workbook, "loaded_theme", None)
    if not raw:
        return colours
    try:
        scheme = ET.fromstring(raw).find(f".//{_A}clrScheme")
        for i, name in enumerate(_THEME_ORDER):
            node = scheme.find(f"{_A}{name}")
            if node is None or len(node) == 0:
                continue
            value = node[0].get("lastClr") or node[0].get("val")
            if value and _hex(value):
                colours[i] = _hex(value)
    except Exception:
        pass
    return colours


def _colour(color, theme) -> tuple | None:
    if color is None:
        return None
    try:
        kind = color.type
        if kind == "rgb":
            value = color.rgb
            if not isinstance(value, str) or value in ("00000000",):
                return None
            return _hex(value)
        if kind == "indexed":
            index = color.indexed
            if index is None or index >= len(COLOR_INDEX):
                return None            # 64 / 65: the system's own colours
            return _hex(COLOR_INDEX[index])
        if kind == "theme":
            base = theme[color.theme]
            tint = color.tint or 0.0
            if tint < 0:
                return tuple(int(c * (1 + tint)) for c in base)
            return tuple(int(c + (255 - c) * tint) for c in base)
    except Exception:
        return None
    return None


# ── Values ────────────────────────────────────────────────────────────────────
def _text(cell) -> str:
    value = cell.value
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y" if value.time() == time(0) else "%d.%m.%Y %H:%M")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, time):
        return value.strftime("%H:%M")
    if isinstance(value, float):
        if "%" in (cell.number_format or ""):
            return f"{value * 100:.10g}%"
        return f"{value:.10g}"
    if isinstance(value, int) and "%" in (cell.number_format or ""):
        return f"{value * 100}%"
    return str(value)


def _align(cell) -> str:
    horizontal = cell.alignment.horizontal if cell.alignment else None
    if horizontal in ("center", "centerContinuous"):
        return "center"
    if horizontal == "right":
        return "right"
    if horizontal in (None, "general") and isinstance(cell.value, (int, float)) \
            and not isinstance(cell.value, bool):
        return "right"                 # numbers sit on the right unless told otherwise
    return "left"


def _picture(img) -> PictureView | None:
    anchor = img.anchor
    start = getattr(anchor, "_from", None)
    if isinstance(anchor, str):        # added in this session by cell name
        letters = "".join(c for c in anchor if c.isalpha())
        col, row = column_index_from_string(letters), int(anchor[len(letters):])
        x_off = y_off = 0.0
        w, h, to = float(img.width), float(img.height), None
    elif start is not None:
        col, row = start.col + 1, start.row + 1
        x_off, y_off = start.colOff / EMU_PER_PX, start.rowOff / EMU_PER_PX
        ext = getattr(anchor, "ext", None)
        end = getattr(anchor, "to", None)
        if ext is not None:
            w, h, to = ext.width / EMU_PER_PX, ext.height / EMU_PER_PX, None
        elif end is not None:
            w = h = None
            to = (end.col + 1, end.row + 1, end.colOff / EMU_PER_PX, end.rowOff / EMU_PER_PX)
        else:
            w, h, to = float(img.width), float(img.height), None
    else:                              # absolute position on the sheet
        pos, ext = getattr(anchor, "pos", None), getattr(anchor, "ext", None)
        if pos is None or ext is None:
            return None
        col = row = 1
        x_off, y_off = pos.x / EMU_PER_PX, pos.y / EMU_PER_PX
        w, h, to = ext.width / EMU_PER_PX, ext.height / EMU_PER_PX, None
    small = None
    try:
        small = Image.open(io.BytesIO(img._data()))
        small.thumbnail((THUMB, THUMB))
        small = small.convert("RGBA" if "A" in small.mode or "transparency" in small.info else "RGB")
    except Exception:
        small = None                   # an image format Pillow can't read: a frame is drawn
    return PictureView(col, row, x_off, y_off, w, h, to, small)


def load_snapshot(path, sheet_name: str) -> SheetSnapshot:
    """Read one sheet of a workbook. Raises if the file can't be opened or the
    sheet does not exist."""
    workbook = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = workbook[sheet_name]
        theme = _theme_colours(workbook)
        snap = SheetSnapshot(name=sheet_name)

        fmt = ws.sheet_format
        if fmt is not None and fmt.defaultRowHeight:
            snap.default_row_px = points_to_px(fmt.defaultRowHeight)
        if fmt is not None and fmt.defaultColWidth:
            snap.default_col_px = chars_to_px(fmt.defaultColWidth)

        for letter, dim in ws.column_dimensions.items():
            first = dim.min or column_index_from_string(letter)
            last = dim.max or first
            for col in range(first, min(last, MAX_COLS) + 1):
                if dim.hidden:
                    snap.col_px_custom[col] = 0.0
                elif dim.width is not None and dim.customWidth:
                    snap.col_px_custom[col] = chars_to_px(dim.width)
        for row, dim in ws.row_dimensions.items():
            if dim.height is not None:
                snap.row_px_set[row] = points_to_px(dim.height)
            if dim.hidden:
                snap.row_px_custom[row] = 0.0
            elif dim.height is not None:
                snap.row_px_custom[row] = points_to_px(dim.height)

        snap.max_row, snap.max_col = ws.max_row or 1, ws.max_column or 1
        snap.truncated = snap.max_row > MAX_ROWS or snap.max_col > MAX_COLS
        for row in ws.iter_rows(min_row=1, max_row=min(snap.max_row, MAX_ROWS),
                                max_col=min(snap.max_col, MAX_COLS)):
            for cell in row:
                if cell.value is None and not cell.has_style:
                    continue
                if type(cell).__name__ == "MergedCell":
                    continue
                fill = None
                if cell.fill is not None and cell.fill.fill_type == "solid":
                    fill = _colour(cell.fill.fgColor, theme)
                border = cell.border
                sides = tuple(bool(side is not None and side.style)
                              for side in (border.left, border.top, border.right, border.bottom)) \
                    if border is not None else (False,) * 4
                text = _text(cell)
                if not text and fill is None and not any(sides):
                    continue
                font = cell.font
                snap.cells.append(CellView(
                    row=cell.row, col=cell.column, text=text,
                    bold=bool(font.b), italic=bool(font.i), underline=bool(font.u),
                    size=float(font.sz or 11), color=_colour(font.color, theme),
                    fill=fill, align=_align(cell), borders=sides))

        for rng in ws.merged_cells.ranges:
            snap.merges.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))
        for index, img in enumerate(getattr(ws, "_images", [])):
            view = _picture(img)
            if view is not None:
                view.index = index
                snap.pictures.append(view)
                snap.max_row = max(snap.max_row, view.row)
                snap.max_col = max(snap.max_col, view.col)
        return snap
    finally:
        workbook.close()


def take_out_pictures(path, sheet_name: str, numbers, folder) -> dict:
    """Save pictures of a sheet as files in ``folder``: {number: file}, the
    numbers being PictureView.index. The workbook is not changed."""
    import os
    workbook = openpyxl.load_workbook(path)
    try:
        images = getattr(workbook[sheet_name], "_images", [])
        os.makedirs(folder, exist_ok=True)
        out = {}
        for k in numbers:
            if not (0 <= k < len(images)):
                continue
            data = images[k]._data()
            ending = "." + (getattr(images[k], "format", None) or "png").lower().replace("jpeg", "jpg")
            target = os.path.join(folder, f"{sheet_name} photo-{k + 1:02d}{ending}")
            n = 2
            while os.path.exists(target) and open(target, "rb").read() != data:
                target = os.path.join(folder, f"{sheet_name} photo-{k + 1:02d} ({n}){ending}")
                n += 1
            if not os.path.exists(target):
                with open(target, "wb") as fh:
                    fh.write(data)
            out[k] = target
        return out
    finally:
        workbook.close()
