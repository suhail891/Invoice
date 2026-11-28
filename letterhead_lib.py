"""
letterhead_lib.py
------------------
Insert a letterhead image at the top of any Excel worksheet, preserving
formulas, merged cells and row heights, then export a PDF via LibreOffice.
"""

import math
import os
import re
import shutil
import subprocess
from dataclasses import dataclass

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.styles import Border, Side
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from PIL import Image as PILImage

EMU_PER_PT = 12700
COORD_RE = re.compile(r'^([A-Z]+)(\d+)$')


@dataclass
class LetterheadOptions:
    image_width_fraction: float = 1.0
    height_mm: float | None = None       # exact letterhead height in mm (None = derive from image proportion)
    height_multiplier: float = 1.0       # only used when height_mm is None (1.0 = keep image proportion)
    extend_border: bool = True
    fit_to_one_page: bool = True
    paper_size: str = "A4"  # "A4" or "Letter"


def _col_width_to_pt(width_chars: float) -> float:
    MDW = 7
    px = int(((256 * width_chars + int(128 / MDW)) / 256) * MDW)
    return px * 0.75


def _col_width(ws, c: int) -> float:
    default_w = ws.sheet_format.defaultColWidth or 8.43
    for d in ws.column_dimensions.values():
        if d.min and d.max and d.min <= c <= d.max and d.width:
            return d.width
    return default_w


def _table_width_pt(ws):
    min_col = ws.min_column or 1
    max_col = ws.max_column or 1
    total = 0.0
    for c in range(min_col, max_col + 1):
        total += _col_width_to_pt(_col_width(ws, c))
    return total, min_col, max_col


def _detect_border_style(ws, min_col, max_col):
    min_row = ws.min_row or 1
    left_cell = ws.cell(row=min_row, column=min_col)
    right_cell = ws.cell(row=min_row, column=max_col)
    left_style = left_cell.border.left.style if left_cell.border and left_cell.border.left else None
    right_style = right_cell.border.right.style if right_cell.border and right_cell.border.right else None
    top_style = left_cell.border.top.style if left_cell.border and left_cell.border.top else None
    return left_style or right_style or top_style


def prepare_image(src: str, dst: str, max_px: int = 1600) -> str:
    """Shrink + convert to RGB PNG so huge/CMYK/alpha images can't crash LibreOffice."""
    im = PILImage.open(src)
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = PILImage.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[-1])
        im = bg
    else:
        im = im.convert("RGB")
    if im.width > max_px:
        ratio = max_px / im.width
        im = im.resize((max_px, max(1, int(im.height * ratio))), PILImage.LANCZOS)
    im.save(dst, "PNG", optimize=True)
    return dst


def _has_border(cell) -> bool:
    b = cell.border
    return bool(b and any(getattr(b, side) is not None and getattr(b, side).style
                          for side in ("left", "right", "top", "bottom")))


def _contiguous_extent(used: set, max_gap: int) -> int:
    """Last index of the main block: stop when the gap to the next used index exceeds max_gap."""
    last = None
    for v in sorted(used):
        if last is None or v - last <= max_gap:
            last = v
        else:
            break
    return last or 1


def _trim_empty_extent(ws, row_gap: int = 40, col_gap: int = 4):
    """
    Real-world invoices often have a stray value/format far away (e.g. a date in
    column XFD, or styling down to row 1,000,000). That made the table look
    16,384 columns wide and the letterhead gigantic, which crashed the server.
    Keep only the main contiguous block of content (value, border or merge) and
    drop stray cells far outside it.
    Returns (last_row, last_col) of the real content.
    """
    rows, cols = set(), set()
    for (r, c), cell in ws._cells.items():
        if cell.value is not None or _has_border(cell):
            rows.add(r)
            cols.add(c)
    for mc in ws.merged_cells.ranges:
        rows.update((mc.min_row, mc.max_row))
        cols.update((mc.min_col, mc.max_col))
    if not rows:
        return 1, 1

    last_row = _contiguous_extent(rows, row_gap)
    last_col = _contiguous_extent(cols, col_gap)

    for key in [k for k in ws._cells if k[0] > last_row or k[1] > last_col]:
        del ws._cells[key]
    for r in [r for r in ws.row_dimensions if r > last_row]:
        del ws.row_dimensions[r]
    for letter in [l for l in ws.column_dimensions
                   if column_index_from_string(l) > last_col]:
        del ws.column_dimensions[letter]
    return last_row, last_col


def _is_white(color) -> bool:
    if color is None:
        return False
    try:
        if color.type == "rgb":
            return str(color.rgb).upper() in ("FFFFFFFF", "00FFFFFF", "FFFFFF")
        if color.type == "theme":
            return color.theme == 0 and not color.tint
    except Exception:
        pass
    return False


def _leading_blank_rows(ws, max_rows: int = 3):
    """
    Many templates start with a thin 'helper' row that looks empty (no values, or
    only white-font helper text). Left alone, that row shows up as an unwanted gap
    between the letterhead and the invoice. Returns (count, total_height_pt) of
    those leading rows so the letterhead can cover them.
    """
    count, total = 0, 0.0
    start = ws.min_row or 1
    for r in range(start, start + max_rows):
        visible = False
        for (rr, c), cell in ws._cells.items():
            if rr == r and cell.value is not None and not _is_white(cell.font.color if cell.font else None):
                visible = True
                break
        if visible:
            break
        h = ws.row_dimensions[r].height if r in ws.row_dimensions else None
        total += h if h else 15.0
        count += 1
    return count, total


def add_letterhead(
    input_xlsx: str,
    letterhead_image: str,
    output_xlsx: str,
    sheet_name: str | None = None,
    options: LetterheadOptions = LetterheadOptions(),
) -> str:
    letterhead_image = prepare_image(letterhead_image, output_xlsx + ".lh.png")
    wb = load_workbook(input_xlsx)
    ws = wb[sheet_name] if sheet_name else wb.active

    if ws._images:
        wb.save(output_xlsx)
        return output_xlsx

    last_row, last_col = _trim_empty_extent(ws)

    table_width_pt, min_col, max_col = _table_width_pt(ws)
    border_style = _detect_border_style(ws, min_col, max_col) if options.extend_border else None

    pil_im = PILImage.open(letterhead_image)
    src_w, src_h = pil_im.size
    aspect = src_h / src_w

    img_width_pt = table_width_pt * options.image_width_fraction
    if options.height_mm:
        img_height_pt = options.height_mm * 72 / 25.4
    else:
        img_height_pt = img_width_pt * aspect * options.height_multiplier

    heights = [d.height for d in ws.row_dimensions.values() if d.height]
    avg_row_height = (sum(heights) / len(heights)) if heights else 15.0
    full_width = options.image_width_fraction >= 0.99
    lead_rows, lead_pt = _leading_blank_rows(ws) if full_width else (0, 0.0)
    if full_width:
        # the letterhead also covers the template's empty first row(s), so reserve less
        reserved_pt = max(img_height_pt - lead_pt, 1.0)
        n_rows = min(120, max(1, math.ceil(reserved_pt / avg_row_height)))
    else:
        n_rows = min(120, max(1, int(img_height_pt / avg_row_height) + 1))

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

    for r in list(ws.row_dimensions.keys()):
        ws.row_dimensions[r].height = None
    for r, h in old_row_heights.items():
        ws.row_dimensions[r + n_rows].height = h

    for r in range(1, n_rows + 1):
        ws.row_dimensions[r].height = avg_row_height
    if full_width:
        # make the reserved rows add up to exactly the image height (no gap, no stretch)
        last_h = reserved_pt - (n_rows - 1) * avg_row_height
        ws.row_dimensions[n_rows].height = max(last_h, 1.0)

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

    if options.fit_to_one_page:
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1   # keep the whole invoice (incl. taller letterhead) on one page
        ws.page_setup.paperSize = ws.PAPERSIZE_A4 if options.paper_size == "A4" else ws.PAPERSIZE_LETTER
        ws.page_setup.orientation = 'portrait'

    width_emu = int(img_width_pt * EMU_PER_PT)
    height_emu = int(img_height_pt * EMU_PER_PT)
    offset_pt = (table_width_pt - img_width_pt) / 2
    offset_emu = int(max(offset_pt, 0) * EMU_PER_PT)

    img = XLImage(letterhead_image)
    img.width = img_width_pt * (96 / 72)
    img.height = img_height_pt * (96 / 72)
    if full_width:
        # cover exactly: from the left edge of the first column / top of row 1
        # to the right edge of the last column / bottom of the last reserved row
        img.anchor = TwoCellAnchor(
            editAs="oneCell",
            _from=AnchorMarker(col=min_col - 1, colOff=0, row=0, rowOff=0),
            to=AnchorMarker(col=max_col, colOff=0, row=n_rows + lead_rows, rowOff=0),
        )
    else:
        marker = AnchorMarker(col=min_col - 1, colOff=offset_emu, row=0, rowOff=0)
        img.anchor = OneCellAnchor(_from=marker, ext=XDRPositiveSize2D(cx=width_emu, cy=height_emu))
    ws.add_image(img)

    wb.save(output_xlsx)
    return output_xlsx


def convert_to_pdf(xlsx_path: str, outdir: str) -> str:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice not found on this server (needed to export PDF).")

    base = os.path.splitext(os.path.basename(xlsx_path))[0]
    pdf_path = os.path.join(outdir, f"{base}.pdf")
    last = None
    for attempt in (1, 2):
        profile_dir = os.path.join(outdir, f"lo_profile_{attempt}")
        try:
            result = subprocess.run(
                [
                    soffice, "--headless", "--invisible", "--norestore", "--nolockcheck",
                    "--nodefault", "--nofirststartwizard",
                    f"-env:UserInstallation=file://{profile_dir}",
                    "--convert-to", "pdf:calc_pdf_Export",
                    "--outdir", outdir,
                    xlsx_path,
                ],
                capture_output=True, text=True, timeout=180,
                env={**os.environ, "HOME": outdir, "SAL_USE_VCLPLUGIN": "svp"},
            )
        except subprocess.TimeoutExpired:
            last = f"attempt {attempt}: LibreOffice timed out (180s)"
            continue
        if os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0:
            return pdf_path
        last = (f"attempt {attempt}: returncode={result.returncode}\n"
                f"stdout: {result.stdout}\nstderr: {result.stderr}")
    raise RuntimeError("PDF conversion failed.\n" + str(last))
