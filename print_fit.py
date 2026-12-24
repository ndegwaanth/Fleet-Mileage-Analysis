"""Print-layout helper: every sheet fits ONE page wide (all columns together, filling the width) and
runs over as many pages tall as needed, so the text stays large enough to read.

Run AFTER style_workbook(...), because styling changes widths, row heights and the print area.

- Columns are tightened to their content, so the sheet is narrower and prints at a bigger scale.
- Wide sheets: "fit all columns on one page" (Excel only shrinks, so no column can spill), pages
  continue downward, and the title rows repeat at the top of every page.
- Narrow sheets are scaled UP to fill the page width.
"""
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

PAPER_W_IN, PAPER_H_IN = 8.27, 11.69   # A4 portrait
MARGIN_LR = 0.25                        # left/right margin, inches
SAFETY = 0.985
MAX_SCALE_UP = 200                      # never print larger than 200%
SPACER_MAX_WIDTH = 3.0                  # skinny spacer columns are left alone
PAD_CHARS = 4.5                         # breathing room added to the longest value in a column
MIN_COL_WIDTH = 6.0
AUTOFIT_SKIP = ('Overview',)            # card/dashboard layouts: keep their designed widths
ID_HEADERS = {'A/C', 'AC', 'CODE', 'ROUTE_NO', 'ROUTE NO', 'CUSTOMER CODE'}   # identifiers: no thousands separator


def _fix_id_columns(ws):
    """Customer/route codes are identifiers, not quantities: show 2218, never 2,218."""
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 12)):
        for head in row:
            if isinstance(head.value, str) and head.value.strip().upper() in ID_HEADERS:
                for (cell,) in ws.iter_rows(min_row=head.row + 1, min_col=head.column, max_col=head.column):
                    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        cell.number_format = '0'


def _col_widths(ws):
    widths = {}
    for dim in ws.column_dimensions.values():
        if dim.min is None or dim.max is None:
            continue
        for i in range(dim.min, dim.max + 1):
            widths[i] = 0 if dim.hidden else (dim.width or 8.43)
    return {i: widths.get(i, 8.43) for i in range(1, ws.max_column + 1)}


def _width_px(widths):
    return sum(int(w * 7 + 5) for w in widths.values() if w)


def _text_len(cell):
    v = cell.value
    if v is None:
        return 0
    if isinstance(v, float) and v == int(v):
        v = int(v)
    s = (f"{v:,}" if cell.number_format != '0' else str(v)) if isinstance(v, (int, float)) else str(v)
    # Capitals and digits are wider than lower-case letters, so weight them up to avoid clipping.
    longest_line = max((sum(1.25 if ch.isupper() else 1.0 for ch in x) for x in s.split("\n")), default=0) if s else 0
    size = (cell.font.sz or 10) if cell.font else 10
    bold = 1.2 if (cell.font and cell.font.b) else 1.0
    return longest_line * bold * (size / 10.0)


def _tighten_columns(ws, widths):
    """Shrink each column to its longest value (never widen). Merged cells are ignored."""
    merged = set()
    for rng in ws.merged_cells.ranges:
        for row in ws.iter_rows(min_row=rng.min_row, max_row=rng.max_row,
                                min_col=rng.min_col, max_col=rng.max_col):
            for c in row:
                merged.add(c.coordinate)
    for i, w in widths.items():
        if not w or w <= SPACER_MAX_WIDTH:
            continue
        longest = 0.0
        for (cell,) in ws.iter_rows(min_col=i, max_col=i):
            if cell.coordinate in merged:
                continue
            n = _text_len(cell)
            if cell.alignment is not None and cell.alignment.wrap_text and isinstance(cell.value, str):
                n = max((len(word) for word in cell.value.split()), default=0)
            longest = max(longest, n)
        new_w = max(MIN_COL_WIDTH, min(w, longest + PAD_CHARS))
        letter = get_column_letter(i)
        dim = ws.column_dimensions[letter]
        dim.width = round(new_w, 2)
        dim.min = dim.max = i
        widths[i] = new_w


def fit_print_to_page(path):
    wb = openpyxl.load_workbook(path)
    for ws in wb.worksheets:
        _fix_id_columns(ws)
        widths = _col_widths(ws)
        if not widths or _width_px(widths) == 0:
            continue
        if ws.title not in AUTOFIT_SKIP:
            _tighten_columns(ws, widths)
        content_w = _width_px(widths)

        # Landscape unless the sheet is narrow enough to fill a portrait page
        portrait = content_w <= (PAPER_W_IN - 2 * MARGIN_LR) * 96
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
        page_w_in = PAPER_W_IN if portrait else PAPER_H_IN

        ws.page_margins.left = ws.page_margins.right = MARGIN_LR
        ws.page_margins.header = ws.page_margins.footer = 0.2
        if not ws.page_margins.top or ws.page_margins.top > 0.5:
            ws.page_margins.top = ws.page_margins.bottom = 0.5

        ws.print_area = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
        ws.print_options.horizontalCentered = True
        ws._print_cols = None   # all columns are on one page wide, repeated title columns are pointless
        ws.sheet_properties.pageSetUpPr = ws.sheet_properties.pageSetUpPr or PageSetupProperties()

        scale_w = (page_w_in - 2 * MARGIN_LR) * 96 * SAFETY / content_w
        if scale_w >= 1.0:
            # Narrow sheet: scale UP (Excel's fit-to-page never enlarges).
            ws.sheet_properties.pageSetUpPr.fitToPage = False
            ws.page_setup.scale = int(min(scale_w, MAX_SCALE_UP / 100) * 100)
            ws.page_setup.fitToWidth = None
            ws.page_setup.fitToHeight = None
        else:
            # All columns on one page wide; as many pages tall as needed (title rows repeat).
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0
            ws.page_setup.scale = None
        print(f"  {ws.title}: ~{int(min(scale_w, MAX_SCALE_UP / 100) * 100)}% print size, "
              f"{'portrait' if portrait else 'landscape'}")
    wb.save(path)
    print(f"Print layout fixed: {path}")
