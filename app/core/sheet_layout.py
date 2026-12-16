"""Where everything goes on the worksheet.

One plan serves both the Excel writer and the on-screen preview, so the
preview shows the sheet exactly as the file will be laid out.

Rows and columns are 1-based; pixel sizes are Excel's 96-dpi pixels.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field

from openpyxl.utils import column_index_from_string, get_column_letter

from app.core.models import CM_TO_PX_96

DEFAULT_COL_PX = 8.43 * 7 + 5        # Excel's default column width
DEFAULT_ROW_PX = 15 * 4 / 3          # ... and default row height (15 pt)
HEADER_ROW_PT = 22
POINTS_PER_CM = 28.35


def chars_to_px(chars: float) -> float:
    return chars * 7 + 5


def px_to_chars(px: float) -> float:
    return max(0.0, (px - 5) / 7)


def points_to_px(points: float) -> float:
    return points * 4 / 3


def _offsets(sizes: list[float], gap: float) -> list[float]:
    """Start of each item in a run of items separated by ``gap``."""
    if len(set(sizes)) <= 1:        # equal sizes: exact multiples, no rounding drift
        return [i * (sizes[0] + gap) for i in range(len(sizes) + 1)] if sizes else [0.0]
    out = [0.0]
    for size in sizes:
        out.append(out[-1] + size + gap)
    return out


class Axis:
    """Positions along the columns or the rows of a sheet: a default size plus
    the entries that differ from it. Indexes are 1-based."""

    def __init__(self, default: float, custom: dict[int, float] | None = None):
        self.default = default
        self.custom = dict(custom or {})
        self._sorted = sorted(self.custom)
        self._extra = []                # running sum of (size - default) up to each entry
        total = 0.0
        for index in self._sorted:
            total += self.custom[index] - default
            self._extra.append(total)

    def size(self, index: int) -> float:
        return self.custom.get(index, self.default)

    def offset(self, index: int) -> float:
        """Distance from the sheet's edge to the start of ``index``."""
        from bisect import bisect_left
        k = bisect_left(self._sorted, index)
        return (index - 1) * self.default + (self._extra[k - 1] if k else 0.0)

    def index_at(self, position: float) -> int:
        """The row or column that contains ``position``."""
        if position <= 0:
            return 1
        low, high = 1, max(2, int(position / max(self.default, 1e-6)) + len(self._sorted) + 2)
        while self.offset(high) <= position:        # custom sizes can be smaller than default
            high *= 2
        while low < high:                           # last index whose start is <= position
            mid = (low + high + 1) // 2
            if self.offset(mid) <= position:
                low = mid
            else:
                high = mid - 1
        return low


@dataclass
class Placement:
    path: str
    index: int              # 1-based order of the photo on the sheet
    col: int                # anchor cell
    row: int
    x_off: float            # px from the anchor cell's top-left corner
    y_off: float
    w: float                # shown size, px
    h: float
    in_cell: bool


@dataclass
class TextCell:
    col: int
    row: int
    text: str
    kind: str               # "toc_title" | "toc_link" | "header"
    link_row: int | None = None


@dataclass
class SheetPlan:
    start_col: int
    start_row: int
    images: list[Placement] = field(default_factory=list)
    texts: list[TextCell] = field(default_factory=list)
    row_heights_pt: dict[int, float] = field(default_factory=dict)
    col_widths_chars: dict[int, float] = field(default_factory=dict)
    hidden_rows: tuple[int, int] | None = None      # collapsed contents rows (first, last)
    toc_entries: list[tuple[str, str]] = field(default_factory=list)   # (title, header cell)
    end_row: int = 1                                 # first free row after the layout

    # ── Geometry for drawing ──────────────────────────────────────────────
    def col_px(self, col: int) -> float:
        chars = self.col_widths_chars.get(col)
        return chars_to_px(chars) if chars is not None else DEFAULT_COL_PX

    def row_px(self, row: int) -> float:
        if self.hidden_rows and self.hidden_rows[0] <= row <= self.hidden_rows[1]:
            return 0.0
        points = self.row_heights_pt.get(row)
        return points_to_px(points) if points is not None else DEFAULT_ROW_PX

    def col_left(self, col: int) -> float:
        """Left edge of a column, px from the start column's left edge."""
        return sum(self.col_px(c) for c in range(self.start_col, col))

    def row_top(self, row: int) -> float:
        """Top edge of a row, px from the start row's top edge."""
        return sum(self.row_px(r) for r in range(self.start_row, row))

    def image_rect(self, p: Placement) -> tuple[float, float, float, float]:
        return self.col_left(p.col) + p.x_off, self.row_top(p.row) + p.y_off, p.w, p.h

    def axes(self, snapshot=None) -> tuple[Axis, Axis]:
        """(columns, rows) of the whole sheet with this plan applied: what the
        sheet already has (``snapshot``), then the sizes the plan sets."""
        cols = dict(snapshot.col_px_custom) if snapshot is not None else {}
        rows = dict(snapshot.row_px_custom) if snapshot is not None else {}
        cols.update({c: chars_to_px(chars) for c, chars in self.col_widths_chars.items()})
        rows.update({r: points_to_px(points) for r, points in self.row_heights_pt.items()})
        if self.hidden_rows:
            rows.update({r: 0.0 for r in range(self.hidden_rows[0], self.hidden_rows[1] + 1)})
        return (Axis(snapshot.default_col_px if snapshot is not None else DEFAULT_COL_PX, cols),
                Axis(snapshot.default_row_px if snapshot is not None else DEFAULT_ROW_PX, rows))

    def extent(self) -> tuple[float, float]:
        """Size of the laid-out area, px from the start cell's corner."""
        w = h = 0.0
        for p in self.images:
            x, y, pw, ph = self.image_rect(p)
            w, h = max(w, x + pw), max(h, y + ph)
        return w, max(h, self.row_top(self.end_row))


def display_size_cm(p: dict, img_w: int, img_h: int) -> tuple[float, float]:
    """Shown size of one photo for the Display settings."""
    w_cm, h_cm = p["display_w_cm"], p["display_h_cm"]
    mode = p.get("display_mode", 1)
    by_width = p.get("anchor_axis", "W") == "W"
    if mode == 0:                           # per image: its own proportions
        aw, ah = img_w, img_h
    elif mode == 1:                         # fixed ratio
        aw, ah = p.get("fixed_aspect", (4, 3))
    else:                                   # manual: both as given
        return w_cm, h_cm
    if aw > 0 and ah > 0:
        if by_width:
            h_cm = w_cm * (ah / aw)
        else:
            w_cm = h_cm * (aw / ah)
    return w_cm, h_cm


def plan_sheet(p: dict, image_size, row_height_px=None) -> SheetPlan:
    """Lay the photo groups out from the start cell.

    ``image_size(path)`` gives the pixel size of a photo as it is inserted
    (after crop). ``row_height_px(row)`` gives the height of existing sheet
    rows; default-height rows are assumed when it is omitted.
    """
    row_height_px = row_height_px or (lambda _row: DEFAULT_ROW_PX)
    start_col = column_index_from_string(p["start_col"])
    cols = max(1, int(p["grid_cols"]))
    use_groups = bool(p.get("use_groups"))
    in_cell = p["placement"] == "in_cell"
    gap_h = p.get("gap_h_cm", 0.5) * CM_TO_PX_96
    gap_v = p.get("gap_v_cm", 0.5) * CM_TO_PX_96
    groups = p["groups"]

    plan = SheetPlan(start_col=start_col, start_row=p["start_row"])
    current_row = p["start_row"]
    letter = get_column_letter(start_col)

    toc_start = None
    if use_groups and p.get("create_toc"):
        plan.texts.append(TextCell(start_col, current_row, "▸ Contents", "toc_title"))
        current_row += 1
        toc_start = current_row
        current_row += len(groups) + 1          # one row per group, then a blank row

    header_rows = []
    index = 0
    for group in groups:
        if use_groups:
            plan.texts.append(TextCell(start_col, current_row, group["title"], "header"))
            plan.row_heights_pt[current_row] = HEADER_ROW_PT
            plan.toc_entries.append((group["title"], f"{letter}{current_row}"))
            header_rows.append(current_row)
            current_row += 1

        sizes = []
        for path in group["images"]:
            iw, ih = image_size(path)
            w_cm, h_cm = display_size_cm(p, iw, ih)
            sizes.append((path, w_cm, h_cm))
        image_rows = math.ceil(len(sizes) / cols)

        if in_cell:
            for i, (path, w_cm, h_cm) in enumerate(sizes):
                col, row = start_col + i % cols, current_row + i // cols
                # A cell must hold the largest photo of its column / row.
                plan.col_widths_chars[col] = max(plan.col_widths_chars.get(col, 0),
                                                 px_to_chars(w_cm * CM_TO_PX_96))
                plan.row_heights_pt[row] = max(plan.row_heights_pt.get(row, 0), h_cm * POINTS_PER_CM)
                index += 1
                plan.images.append(Placement(path, index, col, row, 0.0, 0.0,
                                             w_cm * CM_TO_PX_96, h_cm * CM_TO_PX_96, True))
            current_row += image_rows
        else:
            # Photos float over the cells: each row of photos is as tall as its
            # tallest photo, and each photo starts where the previous one ends.
            rows = [sizes[r * cols:(r + 1) * cols] for r in range(image_rows)]
            tops = _offsets([max(h for _p, _w, h in row) * CM_TO_PX_96 for row in rows], gap_v)
            for row_items, y in zip(rows, tops):
                lefts = _offsets([w * CM_TO_PX_96 for _p, w, _h in row_items], gap_h)
                for (path, w_cm, h_cm), x in zip(row_items, lefts):
                    index += 1
                    plan.images.append(Placement(path, index, start_col, current_row, x, y,
                                                 w_cm * CM_TO_PX_96, h_cm * CM_TO_PX_96, False))
            y = tops[-1]            # total height the photos take, gaps included
            # Skip the sheet rows the photos cover, plus one.
            covered, consumed = 0.0, 1
            while covered < y:
                covered += row_height_px(current_row + consumed - 1)
                consumed += 1
            current_row += consumed

        if use_groups:
            current_row += 1

    if toc_start is not None and header_rows:
        for i, (group, header_row) in enumerate(zip(groups, header_rows)):
            plan.texts.append(TextCell(start_col, toc_start + i, f"    {group['title']}",
                                       "toc_link", link_row=header_row))
        plan.hidden_rows = (toc_start, toc_start + len(groups) - 1)

    plan.end_row = current_row
    return plan
