"""
letterhead_lib.py
------------------
Generic, reusable logic: insert a letterhead image at the top of ANY Excel
worksheet (not tied to one specific invoice template), while:

  - preserving every formula (relative references are translated correctly)
  - preserving every merged cell range
  - preserving row heights
  - auto-detecting the table's width (from actual column widths) so the
    image is sized to match, instead of a hardcoded number
  - auto-detecting any existing outer box border and extending it up
    around the new letterhead (if the sheet doesn't have one, this step
    is simply skipped — nothing breaks)
  - fitting the sheet to a single page width on export
  - exporting a PDF via LibreOffice

This is deployable behind a simple UI (see app.py) so anyone can upload
their own Excel + letterhead image and get back a finished PDF.
"""

import os
import re
import shutil
import subprocess
from dataclasses import dataclass

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
from openpyxl.styles import Border, Side
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from PIL import Image as PILImage

EMU_PER_PT = 12700
COORD_RE = re.compile(r'^([A-Z]+)(\d+)$')


@dataclass
class LetterheadOptions:
    image_width_fraction: float = 0.78   # letterhead width as a fraction of table width
    extend_border: bool = True           # try to extend an existing outer box border
    fit_to_one_page: bool = True
    paper_size: str = "A4"               # "A4" or "Letter"


def _col_width_to_pt(width_chars: float) -> float:
    """Approximate Excel column width (characters) -> points, Calibri 11 default."""
    MDW = 7
    px = int(((256 * width_chars + int(128 / MDW)) / 256) * MDW)
    return px * 0.75  # 96dpi px -> pt


def _table_width_pt(ws) -> tuple[float, int, int]:
    """Returns (width_in_points, min_col_idx, max_col_idx) for the used range."""
    min_col = ws.min_column or 1
    max_col = ws.max_column or 1
    default_w = ws.sheet_format.defaultColWidth or 8.43
    total = 0.0
    for c in range(min_col, max_col + 1):
        letter = get_column_letter(c)
        dim = ws.column_dimensions.get(letter)
        w = dim.width if dim and dim.width else default_w
        total += _col_width_to_pt(w)
    return total, min_col, max_col


def _detect_border_style(ws, min_col, max_col):
    """Look at the current top-left / top-right cells for a box border to replicate."""
    min_row = ws.min_row or 1
    left_cell = ws.cell(row=min_row, column=min_col)
    right_cell = ws.cell(row=min_row, column=max_col)
    left_style = left_cell.border.left.style if left_cell.border and left_cell.border.left else None
    right_style = right_cell.border.right.style if right_cell.border and right_cell.border.right else None
    top_style = left_cell.border.top.style if left_cell.border and left_cell.border.top else None
    # Prefer whichever side actually has a style; default to 'medium' if any hint of a border exists
    style = left_style or right_style or top_style
    return style  # None if no border box detected


def add_letterhead(
    input_xlsx: str,
    letterhead_image: str,
    output_xlsx: str,
    sheet_name: str | None = None,
    options: LetterheadOptions = LetterheadOptions(),
) -> str:
    """
    Adds the given letterhead image to the top of the given worksheet and
    saves a new workbook. Returns the output path.
    """
    wb = load_workbook(input_xlsx)
    ws = wb[sheet_name] if sheet_name else wb.active

    if ws._images:
        wb.save(output_xlsx)
        return output_xlsx  # already has an image; don't double up

    table_width_pt, min_col, max_col = _table_width_pt(ws)
    border_style = _detect_border_style(ws, min_col, max_col) if options.extend_border else None

    # Work out how many rows we need to reserve, based on the image's own
    # aspect ratio and the average row height already used in the sheet.
    pil_im = PILImage.open(letterhead_image)
    src_w, src_h = pil_im.size
    aspect = src_h / src_w

    img_width_pt = table_width_pt * options.image_width_fraction
    img_height_pt = img_width_pt * aspect

    heights = [d.height for d in ws.row_dimensions.values() if d.height]
    avg_row_height = (sum(heights) / len(heights)) if heights else 15.0
    n_rows = max(1, int(img_height_pt / avg_row_height) + 1)

    # ---- capture state that insert_rows() does not fix automatically ----
    formulas = {}
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith('='):
                formulas[cell.coordinate] = cell.value

    old_merges = list(ws.merged_cells.ranges)
    old_row_heights = {r: d.height for r, d in ws.row_dimensions.items() if d.height is not None}

    for mc in old_merges:
        ws.unmerge_cells(str(mc))

    ws.insert_rows(1, amount=n_rows)

    for coord, formula in formulas.items():
        m = COORD_RE.match(coord)
        col_str, row_num = m.group(1), int(m.group(2))
        new_coord = f'{col_str}{row_num + n_rows}'
        translated = Translator(formula, origin=coord).translate_formula(new_coord)
        ws[new_coord] = translated

    for mc in old_merges:
        c1, r1, c2, r2 = mc.bounds
        ws.merge_cells(f'{get_column_letter(c1)}{r1+n_rows}:{get_column_letter(c2)}{r2+n_rows}')

    for r in sorted(old_row_heights.keys(), reverse=True):
        ws.row_dimensions[r + n_rows].height = old_row_heights[r]

    for r in range(1, n_rows + 1):
        ws.row_dimensions[r].height = avg_row_height

    # ---- extend an existing outer border, if one was detected ----
    if border_style:
        side = Side(style=border_style)
        for r in range(1, n_rows + 1):
            lc = ws.cell(row=r, column=min_col)
            rc = ws.cell(row=r, column=max_col)
            lc.border = Border(left=side, right=lc.border.right, top=lc.border.top, bottom=lc.border.bottom)
            rc.border = Border(left=rc.border.left, right=side, top=rc.border.top, bottom=rc.border.bottom)
        for c in range(min_col, max_col + 1):
            cell = ws.cell(row=1, column=c)
            cell.border = Border(left=cell.border.left, right=cell.border.right, top=side, bottom=cell.border.bottom)

    # ---- page setup ----
    if options.fit_to_one_page:
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_setup.paperSize = ws.PAPERSIZE_A4 if options.paper_size == "A4" else ws.PAPERSIZE_LETTER
        ws.page_setup.orientation = 'portrait'

    # ---- insert the image, centered, native aspect ratio preserved ----
    width_emu = int(img_width_pt * EMU_PER_PT)
    height_emu = int(img_height_pt * EMU_PER_PT)
    offset_pt = (table_width_pt - img_width_pt) / 2
    offset_emu = int(max(offset_pt, 0) * EMU_PER_PT)

    img = XLImage(letterhead_image)
    img.width = img_width_pt * (96 / 72)
    img.height = img_height_pt * (96 / 72)
    marker = AnchorMarker(col=min_col - 1, colOff=offset_emu, row=0, rowOff=0)
    img.anchor = OneCellAnchor(_from=marker, ext=XDRPositiveSize2D(cx=width_emu, cy=height_emu))
    ws.add_image(img)

    wb.save(output_xlsx)
    return output_xlsx


def convert_to_pdf(xlsx_path: str, outdir: str) -> str:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice not found on this server (needed to export PDF).")
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", outdir, xlsx_path], check=True)
    base = os.path.splitext(os.path.basename(xlsx_path))[0]
    return os.path.join(outdir, f"{base}.pdf")
