import os
from io import BytesIO
from pathlib import Path

from PyQt5.QtCore import QThread, pyqtSignal
from PIL import Image as PILImage
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.styles import Font as XLFont, Alignment as XLAlignment, Border, Side, PatternFill

from app.core import imaging
from app.core.sheet_layout import plan_sheet


# ── Worker thread ──────────────────────────────────────────────────────────────
class InsertWorker(QThread):
    progress = pyqtSignal(int)
    finished = pyqtSignal(str)
    status = pyqtSignal(str)

    def __init__(self, params):
        super().__init__()
        self.p = params

    def run(self):
        try:
            self._do_insert()
            self.finished.emit("")
        except Exception as e:
            self.finished.emit(str(e))

    @staticmethod
    def _col_width_px(ws, col_idx):
        letter = get_column_letter(col_idx)
        w = ws.column_dimensions[letter].width
        if w is None:
            w = 8.43
        return w * 7 + 5

    @staticmethod
    def _row_height_px(ws, row_idx):
        h = ws.row_dimensions[row_idx].height
        if h is None:
            h = 15
        return h * 4 / 3

    def _plan_and_prepare(self, ws):
        """Process every photo once and plan the sheet from the results.
        Returns (plan, {path: JPEG buffer})."""
        p = self.p
        total = sum(len(g["images"]) for g in p["groups"])
        buffers = {}

        def image_size(path):
            self.status.emit(f"Processing {len(buffers) + 1}/{total}: {Path(path).name}")
            # Same loader as the Photos section: upright pixels.
            img, _info = imaging.open_image(path)
            if img.mode == "RGBA":      # the sheet gets a JPEG — flatten on white
                flat = PILImage.new("RGB", img.size, (255, 255, 255))
                flat.paste(img, mask=img.getchannel("A"))
                img = flat
            img = imaging.crop_center(img, p["crop_ratio"])
            img = imaging.fit_within(img, p["resize_px_w"], p["resize_px_h"])
            buf = BytesIO()
            img.save(buf, format="JPEG", quality=90)
            buf.seek(0)
            buffers[path] = buf
            self.progress.emit(int(len(buffers) / total * 100))
            return img.size

        plan = plan_sheet(p, image_size, lambda row: self._row_height_px(ws, row))
        return plan, buffers

    def _do_insert(self):
        p = self.p
        if p["excel_path"] and os.path.exists(p["excel_path"]):
            wb = openpyxl.load_workbook(p["excel_path"])
        else:
            wb = openpyxl.Workbook()
            # Remove default "Sheet" if creating new
            if "Sheet" in wb.sheetnames and p.get("sheet_name") != "Sheet":
                del wb["Sheet"]

        # Create or get the target sheet
        sheet_name = p["sheet_name"]
        if p["sheet_new"]:
            ws = wb.create_sheet(title=sheet_name)
            # Move sheet to requested position
            insert_after_name = p.get("insert_after_name", None)
            if insert_after_name and insert_after_name in wb.sheetnames:
                target_idx = wb.sheetnames.index(insert_after_name) + 1
                current_idx = len(wb.sheetnames) - 1
                wb.move_sheet(ws, offset=target_idx - current_idx)
        else:
            ws = wb[sheet_name]
            # pictures of the sheet that are to go (PictureView.index: their order in the file)
            for index in sorted(set(p.get("remove_images") or ()), reverse=True):
                if 0 <= index < len(ws._images):
                    del ws._images[index]
            if p.get("only_remove"):                # nothing to put in: the sheet without them
                save_path = p["save_path"] or p["excel_path"]
                self.status.emit(f"Saving {save_path}...")
                wb.save(save_path)
                return

        sheet_plan, buffers = self._plan_and_prepare(ws)
        col_letter = get_column_letter(sheet_plan.start_col)

        for text in sheet_plan.texts:
            cell = ws[f"{get_column_letter(text.col)}{text.row}"]
            cell.value = text.text
            if text.kind == "toc_title":
                cell.font = XLFont(bold=True, size=11, color="1F4E79")
            elif text.kind == "header":
                cell.font = XLFont(bold=True, size=12)
                cell.alignment = XLAlignment(vertical="center")
            elif text.kind == "toc_link":
                cell.font = XLFont(size=10, color="0563C1", underline="single")
                cell.hyperlink = f"#'{sheet_name}'!{col_letter}{text.link_row}"
        for row, points in sheet_plan.row_heights_pt.items():
            ws.row_dimensions[row].height = points
        for col, chars in sheet_plan.col_widths_chars.items():
            ws.column_dimensions[get_column_letter(col)].width = chars
        if sheet_plan.hidden_rows:      # the contents list starts collapsed
            ws.row_dimensions.group(*sheet_plan.hidden_rows, hidden=True, outline_level=1)

        for place in sheet_plan.images:
            xl_img = XLImage(buffers[place.path])
            xl_img.width = place.w
            xl_img.height = place.h
            if place.in_cell:
                ws.add_image(xl_img, f"{get_column_letter(place.col)}{place.row}")
            else:
                # The position is kept as an offset from the anchor cell, so the
                # sheet's own column widths and row heights don't shift it.
                marker = AnchorMarker(
                    col=place.col - 1, colOff=pixels_to_EMU(place.x_off),
                    row=place.row - 1, rowOff=pixels_to_EMU(place.y_off),
                )
                xl_img.anchor = OneCellAnchor(
                    _from=marker,
                    ext=XDRPositiveSize2D(cx=pixels_to_EMU(place.w), cy=pixels_to_EMU(place.h)),
                )
                ws.add_image(xl_img)

        toc_entries = [(title, sheet_name, cell) for title, cell in sheet_plan.toc_entries]

        # ── TOC sheet ─────────────────────────────────────────────────────
        if p.get("create_toc", False) and toc_entries:
            toc_name = "Contents"
            thin_border = Border(
                left=Side(style="thin", color="D0D0D0"),
                right=Side(style="thin", color="D0D0D0"),
                top=Side(style="thin", color="D0D0D0"),
                bottom=Side(style="thin", color="D0D0D0"),
            )
            header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
            sheet_fill = PatternFill(start_color="E8F0FE", end_color="E8F0FE", fill_type="solid")

            toc_existed = toc_name in wb.sheetnames
            if toc_existed:
                toc_ws = wb[toc_name]
            else:
                toc_ws = wb.create_sheet(title=toc_name, index=0)

            # Collect existing TOC entries from other sheets (by scanning TOC rows)
            existing_sections = []  # [(sheet_name, [(title, cell_ref)])]
            if toc_existed:
                r = 2
                max_r = toc_ws.max_row
                while r <= max_r:
                    cell_val = toc_ws[f"A{r}"].value
                    if cell_val and str(cell_val).startswith("▸"):
                        sec_name = str(cell_val)[2:].strip()
                        sec_entries = []
                        r += 1
                        while r <= max_r:
                            b_val = toc_ws[f"B{r}"].value
                            if not b_val:
                                r += 1
                                break
                            a_val = toc_ws[f"A{r}"].value
                            if a_val and str(a_val).startswith("▸"):
                                break
                            link = toc_ws[f"B{r}"].hyperlink
                            href = link.target if link else f"#'{sec_name}'!A1"
                            sec_entries.append((str(b_val), sec_name, href))
                            r += 1
                        existing_sections.append((sec_name, sec_entries))
                    else:
                        r += 1

            # Replace or add the current sheet's section
            new_section = (sheet_name, [(t, sn, f"#'{sn}'!{cr}") for t, sn, cr in toc_entries])
            replaced = False
            for i, (sn, _) in enumerate(existing_sections):
                if sn == sheet_name:
                    existing_sections[i] = new_section
                    replaced = True
                    break
            if not replaced:
                existing_sections.append(new_section)

            # Sort sections by workbook sheet order
            sheet_order = {name: idx for idx, name in enumerate(wb.sheetnames)}
            existing_sections.sort(key=lambda s: sheet_order.get(s[0], 999))

            # Clear and rewrite entire TOC
            for row in toc_ws.iter_rows(min_row=1, max_row=toc_ws.max_row, max_col=3):
                for cell in row:
                    cell.value = None
                    cell.font = XLFont()
                    cell.fill = PatternFill()
                    cell.border = Border()
                    cell.hyperlink = None
                    cell.alignment = XLAlignment()

            # Header
            toc_ws["A1"] = "Contents"
            toc_ws["A1"].font = XLFont(bold=True, size=16, color="FFFFFF")
            toc_ws["A1"].fill = header_fill
            toc_ws["A1"].alignment = XLAlignment(vertical="center")
            toc_ws["B1"].fill = header_fill
            toc_ws["C1"].fill = header_fill
            toc_ws.row_dimensions[1].height = 32
            toc_ws.column_dimensions["A"].width = 6
            toc_ws.column_dimensions["B"].width = 40
            toc_ws.column_dimensions["C"].width = 15

            toc_row = 3
            for sec_name, sec_entries in existing_sections:
                toc_ws[f"A{toc_row}"] = f"▸ {sec_name}"
                toc_ws[f"A{toc_row}"].font = XLFont(bold=True, size=11, color="1F4E79")
                toc_ws[f"A{toc_row}"].fill = sheet_fill
                toc_ws[f"B{toc_row}"].fill = sheet_fill
                toc_ws[f"C{toc_row}"].fill = sheet_fill
                toc_ws[f"A{toc_row}"].hyperlink = f"#'{sec_name}'!A1"
                toc_ws[f"A{toc_row}"].border = thin_border
                toc_ws[f"B{toc_row}"].border = thin_border
                toc_ws.row_dimensions[toc_row].height = 22
                toc_row += 1
                for title, sn, href in sec_entries:
                    toc_ws[f"B{toc_row}"] = title
                    toc_ws[f"B{toc_row}"].font = XLFont(size=10, color="0563C1", underline="single")
                    toc_ws[f"B{toc_row}"].hyperlink = href
                    toc_ws[f"B{toc_row}"].border = thin_border
                    toc_ws[f"A{toc_row}"].border = thin_border
                    toc_row += 1
                toc_row += 1  # blank row between sections

        save_path = p["save_path"] or p["excel_path"]
        self.status.emit(f"Saving {save_path}...")
        wb.save(save_path)
