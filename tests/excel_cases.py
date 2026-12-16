"""Shared by the Excel layout tests: sample photos, insert settings and a
plain-data dump of what ended up in a workbook."""

import openpyxl
from PIL import Image

SIZES = [(1600, 1200), (1200, 1600), (1920, 1080), (1000, 1000), (800, 600), (1500, 2000), (640, 480)]


def make_photos(folder):
    folder.mkdir(parents=True, exist_ok=True)
    paths = []
    for i, size in enumerate(SIZES):
        p = folder / f"p{i + 1}.jpg"
        Image.new("RGB", size, (40 + i * 25, 90, 140)).save(p, quality=80)
        paths.append(str(p))
    return paths


BASE = {
    "excel_path": None, "sheet_new": True, "sheet_name": "Photos", "insert_after_name": None,
    "resize_px_w": 1200, "resize_px_h": None,
    "display_w_cm": 6.0, "display_h_cm": 4.5, "display_mode": 1, "anchor_axis": "W",
    "fixed_aspect": (4, 3), "crop_ratio": None, "grid_cols": 2,
    "start_col": "A", "start_row": 1, "placement": "over",
    "gap_h_cm": 0.5, "gap_v_cm": 0.5, "create_toc": False, "use_groups": False,
}

CASES = {
    "over_fixed_flat": {},
    "over_per_image_groups_toc": {
        "display_mode": 0, "grid_cols": 3, "start_col": "C", "start_row": 5,
        "use_groups": True, "create_toc": True},
    "in_cell_fixed_groups": {
        "placement": "in_cell", "fixed_aspect": (16, 9), "crop_ratio": (16, 9),
        "start_col": "B", "start_row": 31, "use_groups": True},
    "in_cell_manual_flat": {
        "placement": "in_cell", "display_mode": 2, "display_w_cm": 5.0, "display_h_cm": 4.0,
        "grid_cols": 3, "resize_px_w": None, "resize_px_h": 600},
    "over_manual_groups_toc_a31": {
        "display_mode": 2, "display_w_cm": 4.0, "display_h_cm": 4.0, "crop_ratio": (1, 1),
        "gap_h_cm": 0.2, "gap_v_cm": 1.0, "start_row": 31, "use_groups": True, "create_toc": True},
    "over_fixed_anchor_h_one_col": {
        "anchor_axis": "H", "display_h_cm": 3.0, "fixed_aspect": (3, 2), "grid_cols": 1},
    "over_per_image_anchor_h": {"display_mode": 0, "anchor_axis": "H", "display_h_cm": 5.0},
}


def params_for(name, paths, save_path):
    p = dict(BASE, **CASES[name])
    if p["use_groups"]:
        p["groups"] = [{"title": "Main deck", "images": paths[:4]},
                       {"title": "Engine room", "images": paths[4:]}]
    else:
        p["groups"] = [{"title": "All images", "images": list(paths)}]
    p["save_path"] = str(save_path)
    return p


def dump_sheet(path, sheet="Photos"):
    """Everything about the layout that a user would see, as plain data."""
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet]
    images = []
    for img in ws._images:
        a = img.anchor
        images.append([a._from.col, a._from.row, a._from.colOff, a._from.rowOff,
                       a.ext.width, a.ext.height])
    cells = {c.coordinate: [c.value, bool(c.font.bold), c.hyperlink.location if c.hyperlink else None]
             for row in ws.iter_rows() for c in row if c.value is not None}
    rows = {str(i): [d.height, bool(d.hidden), d.outlineLevel]
            for i, d in sorted(ws.row_dimensions.items())
            if d.height is not None or d.hidden or d.outlineLevel}
    cols = {k: round(d.width, 4) for k, d in sorted(ws.column_dimensions.items()) if d.customWidth}
    return {"sheets": wb.sheetnames, "images": images, "cells": cells, "rows": rows, "cols": cols}
