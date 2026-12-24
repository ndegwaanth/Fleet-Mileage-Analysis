"""Styled, KPI overview for the monthly returns / sales workbooks.

Used by mehul_all_brands_returns_summary.ipynb, hansa_report_return_sales_generator.ipynb
and gideon_return.ipynb. It follows the look of Advance_report_format.ipynb:
navy banner, KPI tiles, styled tables, heat-mapped products, RETURN % data bars
and an Overview sheet with a clickable sheet index and a KPI monitor.
"""

import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.properties import PageSetupProperties

FONT = 'Arial'
PAL = dict(
    navy='14213D', navy_mid='23375F', gold='F2B134', teal='0F766E', teal_soft='DDF3F0',
    crimson='B3263E', crimson_soft='FBE7EA', indigo='4C51A0', indigo_soft='E7E8F7',
    ink='1F2937', muted='44506A', line='C9D3E0', vline='DDE4EE', grid='B4BFCE', zebra='F2F5FA',
    white='FFFFFF', tile='EEF3F9', spacer='E4EAF3', heat='F6B3AD', sky='C9D6E8',
    good_fg='137333', good_bg='DFF5E3', warn_fg='8A5A00', warn_bg='FFF0C2',
    bad_fg='B42318', bad_bg='FDE1DE',
)
TAB_COLORS = ['0F766E', '4C51A0', 'C2410C', '2F6F4F', '8A3F7D', '1D5FA6', 'A16207', '9F1239']

RISK_HIGH = 0.10
RISK_WATCH = 0.05
INT_FMT = '#,##0;#,##0;0'
PCT_FMT = '0.0%'
HDR_ROW, FIRST_ROW = 7, 8          # after the 6 title / KPI rows are inserted

TEXT_KEYS = {'NAME', 'CUSTOMER', 'CUSTOMERS', 'ROUTE', 'CATEGORY', 'CODE', 'BRAND', 'A/C',
             'DATE', 'MONTH', 'ROUTE NAME', 'ROUTE_NO', 'SALES_REP', 'TYPE',
             'ADDRESS(LOCATION)'}

RET_CANDIDATES = ['TOTAL_400G_RETURNS', 'TOTAL_RETURNS', 'TOTAL_ROUTE', 'TOTAL']
SOLD_CANDIDATES = ['TOTAL_400G_SALES', 'TOTAL_SALES']


def fill(colour):
    return PatternFill(fill_type='solid', fgColor=colour)


def font(size=10, bold=False, colour=None, italic=False, underline=None):
    return Font(name=FONT, size=size, bold=bold, color=colour or PAL['ink'], italic=italic, underline=underline)


def side(style='thin', colour=None):
    return Side(style=style, color=colour or PAL['line'])


def quote_sheet(name):
    return "'" + name.replace("'", "''") + "'"


def sheet_link(cell, target, text, **kw):
    cell.value = text
    cell.hyperlink = Hyperlink(ref='', location=quote_sheet(target) + '!A1', display=text)
    cell.font = font(underline='single', **kw)


def up(h):
    return str(h).strip().upper() if h is not None else ''


def pick(cols, candidates):
    by_up = {up(c): c for c in cols if c is not None}
    for c in candidates:
        if c.upper() in by_up:
            return by_up[c.upper()]
    return None


def pick_idx(header, candidates):
    u = [up(h) for h in header]
    for c in candidates:
        if c.upper() in u:
            return u.index(c.upper())
    return None


def col_letter_map(header):
    return {up(h): get_column_letter(i) for i, h in enumerate(header, start=1) if h is not None}


def kpi_tile(ws, row, c1, c2, label, value, number_format, accent=None, size=15):
    lab, val = ws.cell(row, c1, label), ws.cell(row + 1, c1, value)
    lab.font = font(9, True, PAL['muted'])
    val.font = font(size + 2, True, accent or PAL['navy'])
    val.number_format = number_format
    for cell in (lab, val):
        cell.fill = fill(PAL['tile'])
        cell.alignment = Alignment(horizontal='center', vertical='center', shrink_to_fit=True, wrap_text=(cell is lab))
        cell.border = Border(left=side('thick', PAL['white']), right=side('thick', PAL['white']),
                             top=side('thin', PAL['line']) if cell is lab else None,
                             bottom=side('medium', accent or PAL['gold']) if cell is val else None)
    if c1 < c2:
        ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
        ws.merge_cells(start_row=row + 1, start_column=c1, end_row=row + 1, end_column=c2)
    return f'{get_column_letter(c1)}{row + 1}'


def banner(ws, ncols, title, subtitle):
    last = max(ncols, 8)
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 20
    for ci in range(1, last + 1):
        ws.cell(1, ci).fill = fill(PAL['navy'])
        c2 = ws.cell(2, ci)
        c2.fill = fill(PAL['navy_mid'])
        c2.border = Border(bottom=side('medium', PAL['gold']))
    ws['A1'] = title
    ws['A1'].font = font(18, True, PAL['white'])
    ws['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(1, last - 3))
    link_col = max(2, last - 2)
    sheet_link(ws.cell(1, link_col), 'Overview', '←  Back to Overview', size=9, bold=True, colour=PAL['white'])
    ws.cell(1, link_col).alignment = Alignment(horizontal='right', vertical='center')
    ws.merge_cells(start_row=1, start_column=link_col, end_row=1, end_column=last)
    ws['A2'] = subtitle
    ws['A2'].font = font(9, True, PAL['sky'])
    ws['A2'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last)


def page_setup(ws, last_col, last_row, title_rows='1:7', title_cols=None):
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    # Fit every column on a single page width (height flows onto extra pages).
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_setup.scale = None
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = title_rows
    if title_cols:
        ws.print_title_cols = title_cols
    else:
        ws.print_title_cols = None
    ws.print_area = f'A1:{get_column_letter(last_col)}{last_row}'
    ws.page_margins.left = ws.page_margins.right = 0.25
    ws.page_margins.top = ws.page_margins.bottom = 0.3
    ws.page_margins.header = ws.page_margins.footer = 0.2
    ws.print_options.horizontalCentered = True
    ws.print_options.verticalCentered = False
    ws.print_options.gridLines = False
    ws.oddFooter.left.text, ws.oddFooter.left.size = '&A', 9
    ws.oddFooter.center.text, ws.oddFooter.center.size = 'Page &P of &N', 9
    ws.oddFooter.right.text, ws.oddFooter.right.size = 'Generated &D', 9


def display_header(h):
    """Short header label: FRESH -> F, EXPIRED/EXP -> E (keep TOTAL_* names)."""
    if not isinstance(h, str):
        return h
    u = up(h)
    if u.startswith('TOTAL'):
        return h
    if u == 'FRESH':
        return 'F'
    if u in ('EXPIRED', 'EXP'):
        return 'E'
    if u.endswith('_FRESH'):
        return h[:-6] + '_F'
    if u.endswith('_EXP'):
        return h[:-4] + '_E'
    return h


def is_pct_header(h):
    h = up(h)
    return h.startswith('PCT') or 'RETURN %' in h or h.endswith('(%)')


def is_total_header(h):
    h = up(h)
    return h.startswith('TOTAL') or h in ('FRESH', 'EXP')


def _name_value(header, row):
    for k in ('NAME', 'CUSTOMER', 'CUSTOMERS', 'BRAND'):
        idx = pick_idx(header, [k])
        if idx is not None:
            v = row[idx]
            return str(v).strip().upper() if isinstance(v, str) else ''
    return ''


def style_sheet(ws, sheet_title, subtitle, tab_color, period_label):
    """Style one data sheet in place. Returns KPI coordinates for the Overview."""
    header = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    ncols = len(header)
    old_max_row = ws.max_row
    old_rows = [[ws.cell(r, c).value for c in range(1, ncols + 1)] for r in range(2, old_max_row + 1)]

    ws.insert_rows(1, 6)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.sheet_properties.tabColor = tab_color
    banner(ws, ncols, sheet_title, subtitle)

    letters = col_letter_map(header)
    last_data_row = FIRST_ROW + len(old_rows) - 1 if old_rows else FIRST_ROW
    first_data = FIRST_ROW

    def col_range(name):
        L = letters[up(name)]
        return L, f'{L}{first_data}:{L}{last_data_row}'

    cols_set = set(letters)
    ret_col = pick(cols_set, RET_CANDIDATES)
    sold_col = pick(cols_set, SOLD_CANDIDATES)
    bread_book = 'BREAD' in up(sheet_title)
    fresh_col = pick(cols_set, ['TOTAL_FRE', 'FRESH'])
    exp_col = pick(cols_set, ['TOTAL_EXP', 'EXP'])
    pct_cols = [c for c in header if c and (is_pct_header(c) or up(c) == 'PCT')]
    id_cols = [c for c in header if c and up(c) in TEXT_KEYS]
    product_cols = [c for c in header if c and c not in id_cols and not is_pct_header(c) and not is_total_header(c)]

    # ---------- KPI tiles (row 4 labels, row 5 values) ----------
    tiles = []
    if any(up(c) in ('NAME', 'CUSTOMER', 'CUSTOMERS', 'CODE', 'BRAND') for c in header):
        lab = 'OUTLETS' if any(up(c) in ('NAME', 'CUSTOMER', 'CUSTOMERS') for c in header) else 'BRANDS'
        tiles.append((lab, len(old_rows), INT_FMT, None, 'count'))
    if ret_col:
        ri = header.index(ret_col)
        lab = 'RETURNED 400G' if (bread_book or '400G' in up(ret_col)) else 'RETURNED (PCS)'
        if up(ret_col) == 'TOTAL':
            lab = 'TOTAL'
        tiles.append((lab, float(sum(v or 0 for v in (r[ri] for r in old_rows))), INT_FMT, PAL['crimson'], 'ret'))
    if sold_col:
        si = header.index(sold_col)
        tiles.append(('SOLD 400G' if (bread_book or '400G' in up(sold_col)) else 'SOLD (PCS)',
                      float(sum(v or 0 for v in (r[si] for r in old_rows))), INT_FMT, PAL['teal'], 'sold'))
        if ret_col:
            ri = header.index(ret_col)
            ret_sum = sum(v or 0 for v in (r[ri] for r in old_rows))
            sold_sum = sum(v or 0 for v in (r[si] for r in old_rows))
            tiles.append(('RETURN %', ret_sum / (sold_sum or 1), PCT_FMT, PAL['crimson'], 'pct'))
    if fresh_col:
        fi = header.index(fresh_col)
        tiles.append(('F', float(sum(v or 0 for v in (r[fi] for r in old_rows))), INT_FMT, PAL['teal'], 'fresh'))
    if exp_col:
        ei = header.index(exp_col)
        tiles.append(('E', float(sum(v or 0 for v in (r[ei] for r in old_rows))), INT_FMT, PAL['warn_fg'], 'exp'))

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 16
    ws.row_dimensions[5].height = 28
    ws.row_dimensions[6].height = 8
    kpi_coords = {}
    if tiles:
        span = max(2, min(4, ncols // max(1, len(tiles))))
        c = 1
        for lab, val, nf, accent, key in tiles:
            c2 = min(ncols, c + span - 1)
            if c2 < c:
                c2 = c
            coord = kpi_tile(ws, 4, c, c2, lab, val, nf, accent=accent)
            kpi_coords[key] = coord
            c = c2 + 1
            if c > ncols:
                break

    # ---------- header row ----------
    ws.row_dimensions[HDR_ROW].height = 32
    disp_header = [display_header(h) for h in header]
    for ci, h in enumerate(header, start=1):
        cell = ws.cell(HDR_ROW, ci, disp_header[ci - 1])
        cell.font = font(9, True, PAL['white'])
        cell.fill = fill(PAL['crimson'] if (h in product_cols) else PAL['teal'] if is_total_header(h) else
                         PAL['indigo'] if is_pct_header(h) else PAL['navy'])
        cell.alignment = Alignment(horizontal='left' if h in id_cols else 'center', vertical='center', wrap_text=True, indent=1 if h in id_cols else 0)
        cell.border = Border(bottom=side('medium', PAL['gold']), left=side('thin', PAL['white']), right=side('thin', PAL['white']))

    # ---------- data rows ----------
    pct_text_cols = set()
    for j, h in enumerate(header, start=1):
        sample = next((r[j - 1] for r in old_rows if r[j - 1] not in (None, '')), None)
        if isinstance(sample, str) and sample.strip().endswith('%'):
            pct_text_cols.add(h)

    total_row_idxs = set()
    for i, row in enumerate(old_rows):
        r = first_data + i
        name_val = _name_value(header, row)
        near_end = i >= len(old_rows) - 2
        is_total = near_end and name_val.startswith('TOTAL')
        if is_total:
            total_row_idxs.add(i)
        ws.row_dimensions[r].height = 20
        base = fill(PAL['teal_soft']) if is_total else (fill(PAL['zebra']) if i % 2 else fill(PAL['white']))
        for j, h in enumerate(header, start=1):
            c = ws.cell(r, j, row[j - 1])
            c.fill = base
            c.border = Border(bottom=side('thin', PAL['line']),
                              left=side('thin', PAL['grid']) if j == 1 or h in product_cols else side('hair', PAL['vline']),
                              right=side('hair', PAL['vline']),
                              top=side('thin', PAL['teal']) if is_total else None)
            is_text = h in id_cols or h in pct_text_cols
            c.font = font(10, True if is_total else False,
                          PAL['navy'] if h in id_cols else PAL['ink'])
            c.alignment = Alignment(horizontal='left' if is_text else 'center', vertical='center',
                                    indent=1 if is_text and h in id_cols else 0, shrink_to_fit=False)
            if isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
                if h in pct_cols:
                    c.number_format = PCT_FMT
                else:
                    c.number_format = INT_FMT
                    c.value = int(c.value) if float(c.value).is_integer() else c.value
            elif h in pct_text_cols and c.value is not None:
                c.font = font(10, True, PAL['ink'])

    # ---------- widths, filter, freeze, conditional formatting ----------
    for j, h in enumerate(header, start=1):
        label = disp_header[j - 1]
        sample_len = 0
        for r in old_rows:
            v = r[j - 1]
            if v is not None:
                sample_len = max(sample_len, len(str(v)))
        width = 9 if h in pct_cols or h in pct_text_cols else 13
        if h in id_cols:
            width = max(12, min(52, (len(str(label)) + 4), sample_len + 3))
            if up(h) in ('NAME', 'CUSTOMER', 'CUSTOMERS'):
                width = max(26, min(52, sample_len + 2))
            elif up(h) in ('ROUTE', 'ROUTE NAME', 'CATEGORY'):
                width = max(14, min(30, sample_len + 2))
        else:
            width = max(width, min(18, len(str(label)) + 2))
        ws.column_dimensions[get_column_letter(j)].width = width
    last_col = ncols
    last_id = 0
    for j, h in enumerate(header, start=1):
        if h in id_cols:
            last_id = j
    title_cols = f'A:{get_column_letter(last_id)}' if (last_col > 12 and last_id) else None
    ws.freeze_panes = f'A{FIRST_ROW}'
    if old_rows:
        ws.auto_filter.ref = f'A{HDR_ROW}:{get_column_letter(last_col)}{last_data_row}'
    for h in pct_cols:
        L, rng = col_range(h)
        if h in pct_text_cols:
            continue
        ws.conditional_formatting.add(rng, DataBarRule(start_type='num', start_value=0, end_type='num', end_value=max(RISK_HIGH * 2, 0.2), color='F2A0A8', showValue=True))
        ws.conditional_formatting.add(rng, CellIsRule(operator='greaterThanOrEqual', formula=['RISK_HIGH'], font=Font(name=FONT, bold=True, color=PAL['bad_fg']), stopIfTrue=True))
        ws.conditional_formatting.add(rng, CellIsRule(operator='greaterThanOrEqual', formula=['RISK_WATCH'], font=Font(name=FONT, bold=True, color=PAL['warn_fg'])))
    for h in product_cols:
        L, rng = col_range(h)
        ws.conditional_formatting.add(rng, ColorScaleRule(start_type='min', start_color='FFFFFF', end_type='max', end_color=PAL['heat']))
    for h in (ret_col, fresh_col, exp_col):
        if h:
            L, rng = col_range(h)
            ws.conditional_formatting.add(rng, DataBarRule(start_type='num', start_value=0, end_type='max', color='F2A0A8', showValue=True))
    page_setup(ws, last_col, last_data_row, title_cols=title_cols)

    sum_last = first_data + len(old_rows) - 1 if old_rows else first_data
    if total_row_idxs:
        sum_last = max(first_data, first_data + min(total_row_idxs) - 1)
    kpi_coords['ret_col'] = ret_col
    kpi_coords['sold_col'] = sold_col
    kpi_coords['rows'] = len(old_rows)
    kpi_coords['header'] = header
    kpi_coords['sum_last_row'] = sum_last
    return kpi_coords


def inspect_styled_sheet(ws):
    """Read back the KPI coordinates of an already-styled data sheet."""
    header = [ws.cell(HDR_ROW, c).value for c in range(1, ws.max_column + 1)]
    while header and header[-1] is None:
        header.pop()
    old_rows = []
    for r in range(FIRST_ROW, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, len(header) + 1)]
        if all(v is None for v in vals):
            continue
        old_rows.append(vals)
    cols_set = {up(h) for h in header if h is not None}
    ret_col = pick(cols_set, RET_CANDIDATES)
    sold_col = pick(cols_set, SOLD_CANDIDATES)
    total_row_idxs = set()
    for i, row in enumerate(old_rows):
        name_val = _name_value(header, row)
        if i >= len(old_rows) - 2 and name_val.startswith('TOTAL'):
            total_row_idxs.add(i)
    last_data_row = FIRST_ROW + len(old_rows) - 1 if old_rows else FIRST_ROW
    sum_last = last_data_row
    if total_row_idxs:
        sum_last = max(FIRST_ROW, FIRST_ROW + min(total_row_idxs) - 1)
    kpi = {'ret_col': ret_col, 'sold_col': sold_col, 'rows': len(old_rows), 'header': header,
           'sum_last_row': sum_last}
    for c in range(1, ws.max_column + 1):
        lab = ws.cell(4, c).value
        if lab is None:
            continue
        coord = ws.cell(5, c).coordinate
        L = up(lab)
        if L.startswith('OUTLETS') or L.startswith('BRANDS'):
            kpi['count'] = coord
        elif L.startswith('RETURNED') or L == 'TOTAL':
            kpi['ret'] = coord
        elif L.startswith('SOLD'):
            kpi['sold'] = coord
        elif L == 'RETURN %':
            kpi['pct'] = coord
        elif L.startswith('FRESH') or L == 'F':
            kpi['fresh'] = coord
        elif L.startswith('EXPIRED') or L == 'E':
            kpi['exp'] = coord
    return kpi


def build_overview(wb, sheet_info, title, subtitle, key_sheet, period_label, profile=None, extra=None, path=None):
    ws = wb.create_sheet('Overview', 0)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = PAL['gold']
    widths = {'A': 2, 'B': 5, 'C': 28, 'D': 42, 'E': 12, 'F': 14, 'G': 14, 'H': 12, 'I': 12, 'J': 12, 'K': 2}
    for letter, w in widths.items():
        ws.column_dimensions[letter].width = w
    last_col = 10
    for r, (h, colour) in enumerate([(42, PAL['navy']), (22, PAL['navy_mid'])], start=1):
        ws.row_dimensions[r].height = h
        for ci in range(1, last_col + 1):
            ws.cell(r, ci).fill = fill(colour)
        ws.cell(r, 1).border = Border(bottom=side('medium', PAL['gold'])) if r == 2 else None
    ws['B1'] = title
    ws['B1'].font = font(22, True, PAL['white'])
    ws['B1'].alignment = Alignment(vertical='center')
    ws['B2'] = f"{subtitle}   |   Generated {datetime.datetime.now():%d %b %Y, %H:%M}"
    ws['B2'].font = font(9, True, PAL['sky'])
    ws['B2'].alignment = Alignment(vertical='center')
    ws.merge_cells('B1:J1')
    ws.merge_cells('B2:J2')
    ws.row_dimensions[3].height = 12

    def section(row, text, colour=PAL['teal']):
        ws.cell(row, 2, text).font = font(10, True, PAL['navy'])
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=last_col)
        ws.row_dimensions[row].height = 22
        for ci in range(2, last_col + 1):
            ws.cell(row, ci).border = Border(bottom=side('medium', colour))

    # ---- workbook totals (from the key sheet values) ----
    info = sheet_info[key_sheet]
    hdr = info['kpi']['header']
    section(4, f'WORKBOOK TOTALS  ·  {key_sheet}')

    def sheet_sum(col_name):
        if not col_name or up(col_name) not in {up(h) for h in hdr if h is not None}:
            return None
        real = next(h for h in hdr if h is not None and up(h) == up(col_name))
        L = get_column_letter(hdr.index(real) + 1)
        end = int(info['kpi'].get('sum_last_row', info.get('last_row', FIRST_ROW)))
        return f'=SUM({quote_sheet(key_sheet)}!{L}{FIRST_ROW}:{L}{end})'

    ret_col = info['kpi'].get('ret_col')
    sold_col = info['kpi'].get('sold_col')
    hdr_names = {up(h) for h in hdr if h is not None}
    fresh_col = 'TOTAL_FRE' if 'TOTAL_FRE' in hdr_names else ('FRESH' if 'FRESH' in hdr_names else None)
    exp_col = 'TOTAL_EXP' if 'TOTAL_EXP' in hdr_names else ('EXP' if 'EXP' in hdr_names else None)
    bread_book = 'BREAD' in up(title)
    tiles = [('ROWS', info['kpi'].get('rows', 0), INT_FMT, None)]
    if ret_col:
        tiles.append(('RETURNED' + (' 400G' if (bread_book or '400G' in up(ret_col)) else ''), sheet_sum(ret_col), INT_FMT, PAL['crimson']))
    if sold_col:
        tiles.append(('SOLD' + (' 400G' if (bread_book or '400G' in up(sold_col)) else ''), sheet_sum(sold_col), INT_FMT, PAL['teal']))
        if ret_col:
            rc = info['kpi'].get('ret')
            sc = info['kpi'].get('sold')
            if rc and sc:
                tiles.append(('RETURN %', f'=IFERROR({quote_sheet(key_sheet)}!{rc}/{quote_sheet(key_sheet)}!{sc},0)', PCT_FMT, PAL['crimson']))
    if fresh_col:
        tiles.append(('F', sheet_sum(fresh_col), INT_FMT, PAL['teal']))
    if exp_col:
        tiles.append(('E', sheet_sum(exp_col), INT_FMT, PAL['warn_fg']))
    ws.row_dimensions[5].height, ws.row_dimensions[6].height = 16, 30
    n = len(tiles)
    spans = []
    c = 2
    for k in range(n):
        left = n - k
        width = max(1, (last_col - 1 - c + 1) // left)
        c2 = min(last_col, c + width - 1)
        spans.append((c, c2))
        c = c2 + 1
    for (lab, val, nf, accent), (c1, c2) in zip(tiles, spans):
        kpi_tile(ws, 5, c1, c2, lab, val, nf, accent=accent)
    ws.row_dimensions[7].height = 6

    # ---- sheet index ----
    section(9, 'SHEET INDEX  ·  click a sheet name to jump to it')
    ws.row_dimensions[10].height = 30
    headers = ['#', 'SHEET', 'SHEET CONTENT', 'ROWS', 'RETURNED', 'SOLD', 'RETURN %']
    for ci, text in enumerate(headers, start=2):
        c = ws.cell(10, ci, text)
        c.font = font(9, True, PAL['white'])
        c.fill = fill(PAL['navy'] if ci <= 4 else PAL['indigo'])
        c.alignment = Alignment(horizontal='left' if ci in (3, 4) else 'center', vertical='center', wrap_text=True, indent=1 if ci in (3, 4) else 0)
        c.border = Border(bottom=side('medium', PAL['gold']), left=side('thin', PAL['white']), right=side('thin', PAL['white']))
    first = 11
    for idx, (name, info) in enumerate(sheet_info.items()):
        r = first + idx
        ws.row_dimensions[r].height = 25
        bg = fill(PAL['zebra']) if idx % 2 else fill(PAL['white'])
        for ci in range(2, 9):
            c = ws.cell(r, ci)
            c.fill, c.alignment = bg, Alignment(horizontal='center', vertical='center')
            c.border = Border(top=side('thin', PAL['line']), bottom=side('thin', PAL['line']), left=side('hair', PAL['grid']), right=side('hair', PAL['grid']))
        ws.cell(r, 2, idx + 1).font = font(10, colour=PAL['muted'])
        sheet_link(ws.cell(r, 3), name, name, size=10, bold=True, colour=PAL['teal'])
        ws.cell(r, 3).alignment = Alignment(horizontal='left', vertical='center', indent=1)
        desc = 'All months combined' if 'All Months' in name or name == 'Total_All_Months' else (
            'One route per row' if 'Route' in name else 'One brand per row' if 'Brand' in name else
            'Day-level detail' if 'Datewise' in name else f'Month: {name.replace("_Summary", "")}')
        ws.cell(r, 4, desc).font = font(9, colour=PAL['ink'])
        ws.cell(r, 4).alignment = Alignment(horizontal='left', vertical='center', indent=1, shrink_to_fit=True)
        k = info['kpi']
        ws.cell(r, 5, k.get('rows', 0)).number_format = INT_FMT
        ws.cell(r, 5).font = font(10)
        if k.get('ret'):
            ws.cell(r, 6, f"={quote_sheet(name)}!{k['ret']}").number_format = INT_FMT
            ws.cell(r, 6).font = font(11, True, PAL['crimson'])
        else:
            ws.cell(r, 6, 0).number_format = INT_FMT
        if k.get('sold') and k.get('ret'):
            ws.cell(r, 7, f"={quote_sheet(name)}!{k['sold']}").number_format = INT_FMT
            ws.cell(r, 7).font = font(11, True, PAL['teal'])
            ws.cell(r, 8, f"=IFERROR(F{r}/G{r},0)").number_format = PCT_FMT
            ws.cell(r, 8).font = font(11, True)
    last = first + len(sheet_info) - 1
    if last >= first:
        ws.conditional_formatting.add(f'H{first}:H{last}', CellIsRule(operator='greaterThanOrEqual', formula=['RISK_HIGH'], font=Font(name=FONT, bold=True, color=PAL['bad_fg']), fill=PatternFill(start_color=PAL['bad_bg'], end_color=PAL['bad_bg'], fill_type='solid')))
        ws.conditional_formatting.add(f'H{first}:H{last}', CellIsRule(operator='greaterThanOrEqual', formula=[str(RISK_WATCH)], font=Font(name=FONT, bold=True, color=PAL['warn_fg']), fill=PatternFill(start_color=PAL['warn_bg'], end_color=PAL['warn_bg'], fill_type='solid')))

    # ---- KPI monitor (profile) or generic top 10 ----
    if profile:
        import report_kpis
        end_row = report_kpis.add_monitor(wb, path, ws, last + 2, profile, sheet_info, key_sheet, title, subtitle, extra)
    else:
        end_row = _top10_block(wb, ws, last + 2, sheet_info, key_sheet, hdr, ret_col, sold_col)

    # ---- notes ----
    n0 = end_row + 2
    section(n0, 'HOW TO READ THIS REPORT')
    notes = [
        ('●', PAL['crimson'], 'Each sheet is one table. Row 1 is the banner, rows 4-5 are the sheet KPIs, row 7 is the header and data starts on row 8.'),
        ('●', PAL['teal'], 'Headers stay visible while you scroll and carry filter buttons. Use “← Back to Overview” on any sheet to return here.'),
        ('●', PAL['indigo'], 'Heat colours compare outlets within the same product column. RETURN % data bars are capped so one extreme outlet does not flatten the rest.'),
        ('●', PAL['warn_fg'], 'RETURN % thresholds: HIGH at or above 10%, WATCH at or above 5%.'),
    ]
    if profile:
        notes.append(('●', PAL['navy'], 'The KPI MONITOR above shows the headline numbers, top lists and trends for this workbook. Full lists stay in the sheets named in the SHEET INDEX.'))
    if 'Datewise' in wb.sheetnames:
        notes.append(('●', PAL['indigo'], 'The Datewise sheet keeps day-level detail; the month sheets and All Months Total are one row per customer.'))
    if any(up(h) in ('F', 'E') or up(h).endswith('_F') for h in (sheet_info[key_sheet]['kpi'].get('header') or [])):
        notes.append(('●', PAL['teal'], 'F = fresh returns, E = expired returns.'))
    for i, (icon, colour, text) in enumerate(notes, start=1):
        r = n0 + i
        ws.row_dimensions[r].height = 19
        ws.cell(r, 2, icon).font = font(11, True, colour)
        ws.cell(r, 2).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(r, 3, text).font = font(9)
        ws.cell(r, 3).alignment = Alignment(vertical='center')
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=last_col)
    page_setup(ws, last_col, n0 + len(notes), title_rows='1:2')
    return ws


def _top10_block(wb, ws, r0, sheet_info, key_sheet, hdr, ret_col, sold_col):
    """Generic top-10 table of the key sheet (used when no profile is given)."""
    info = sheet_info[key_sheet]

    def section(row, text, colour=PAL['teal']):
        ws.cell(row, 2, text).font = font(10, True, PAL['navy'])
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=10)
        ws.row_dimensions[row].height = 22
        for ci in range(2, 11):
            ws.cell(row, ci).border = Border(bottom=side('medium', colour))

    section(r0, 'TOP 10 OUTLETS BY RETURNS  ·  snapshot of the key sheet')
    hdr_r = r0 + 1
    ws.row_dimensions[hdr_r].height = 24
    show_sold = bool(sold_col)
    for ci, text in zip((2, 3, 4, 5, 6, 7), ('#', 'CUSTOMER', 'ROUTE', 'RETURNED', 'SOLD', 'RETURN %')):
        if ci in (6, 7) and not show_sold:
            continue
        c = ws.cell(hdr_r, ci, text)
        c.font, c.fill = font(9, True, PAL['white']), fill(PAL['crimson'])
        c.alignment = Alignment(horizontal='left' if ci in (3, 4) else 'center', vertical='center', indent=1 if ci in (3, 4) else 0)
        c.border = Border(bottom=side('medium', PAL['gold']), left=side('thin', PAL['white']), right=side('thin', PAL['white']))
    keys = {up(h): h for h in hdr if h is not None}
    name_col = next((keys[k] for k in ('NAME', 'CUSTOMER', 'CUSTOMERS', 'BRAND') if k in keys), None)
    route_col = next((keys[k] for k in ('ROUTE', 'ROUTE NAME') if k in keys), None)

    def val(sheet, row, col_name):
        return wb[sheet].cell(row, hdr.index(col_name) + 1).value

    if ret_col and name_col:
        data = []
        for r in range(FIRST_ROW, info.get('last_row', FIRST_ROW) + 1):
            ret = val(key_sheet, r, ret_col)
            if isinstance(ret, (int, float)) and ret > 0:
                nm = val(key_sheet, r, name_col)
                rt = val(key_sheet, r, route_col) if route_col else ''
                sold = val(key_sheet, r, sold_col) if sold_col else None
                data.append((ret, float(sold) if sold else 0, str(nm or ''), str(rt or '')))
        data.sort(key=lambda x: (-x[0], -x[1]))
        for n_i, (ret, sold, nm, rt) in enumerate(data[:10]):
            r = hdr_r + 1 + n_i
            ws.row_dimensions[r].height = 20
            bg = fill(PAL['zebra']) if n_i % 2 else fill(PAL['white'])
            for ci in range(2, 8):
                c = ws.cell(r, ci)
                c.fill, c.alignment = bg, Alignment(horizontal='center', vertical='center')
                c.border = Border(bottom=side('thin', PAL['line']), left=side('hair', PAL['vline']), right=side('hair', PAL['vline']))
            ws.cell(r, 2, n_i + 1).font = font(11, True, PAL['navy'])
            ws.cell(r, 3, nm).font = font(10, True)
            ws.cell(r, 3).alignment = Alignment(horizontal='left', vertical='center', indent=1, shrink_to_fit=True)
            ws.cell(r, 4, rt).font = font(9, colour=PAL['muted'])
            ws.cell(r, 4).alignment = Alignment(horizontal='left', vertical='center', indent=1, shrink_to_fit=True)
            ws.cell(r, 5, ret).number_format = INT_FMT
            ws.cell(r, 5).font = font(11, True, PAL['crimson'])
            if show_sold:
                ws.cell(r, 6, sold).number_format = INT_FMT
                ws.cell(r, 6).font = font(11, True, PAL['teal'])
                ws.cell(r, 7, (ret / sold) if sold else 0).number_format = PCT_FMT
                ws.cell(r, 7).font = font(11, True)
        end_row = hdr_r + min(10, len(data))
        if data:
            ws.conditional_formatting.add(f'E{hdr_r + 1}:E{end_row}', ColorScaleRule(start_type='min', start_color='FFFFFF', end_type='max', end_color=PAL['heat']))
            if show_sold:
                ws.conditional_formatting.add(f'G{hdr_r + 1}:G{end_row}', CellIsRule(operator='greaterThanOrEqual', formula=['RISK_HIGH'], font=Font(name=FONT, bold=True, color=PAL['bad_fg'])))
                ws.conditional_formatting.add(f'G{hdr_r + 1}:G{end_row}', CellIsRule(operator='greaterThanOrEqual', formula=[str(RISK_WATCH)], font=Font(name=FONT, bold=True, color=PAL['warn_fg'])))
    else:
        end_row = hdr_r
    return end_row


def style_workbook(path, title, subtitle, key_sheet=None, profile=None, extra=None):
    """Open an existing workbook, style every data sheet and add an Overview sheet."""
    wb = load_workbook(path)
    data_sheets = [s for s in wb.sheetnames if s != 'Overview']
    sheet_info = {}
    period_label = subtitle
    for idx, name in enumerate(data_sheets):
        ws = wb[name]
        kpi = style_sheet(ws, f'{title}  ·  {name}', f'{subtitle}   ·   {name}', TAB_COLORS[idx % len(TAB_COLORS)], period_label)
        kpi['first'] = FIRST_ROW
        kpi['last_row'] = ws.max_row
        sheet_info[name] = {'kpi': kpi, 'last_row': ws.max_row}
    if key_sheet is None or key_sheet not in data_sheets:
        key_sheet = next((s for s in data_sheets if 'All Months' in s or s == 'Total_All_Months'), data_sheets[0])
    build_overview(wb, sheet_info, title, subtitle, key_sheet, period_label, profile=profile, extra=extra, path=path)
    wb.active = 0
    for s in wb.worksheets:
        s.sheet_view.tabSelected = (s.title == 'Overview')
    wb.save(path)
    print(f'Styled: {path}')
    return path


def _is_styled(ws):
    try:
        rgb = ws['A1'].fill.fgColor.rgb
        return ws.max_row >= 7 and isinstance(rgb, str) and rgb.upper().endswith(PAL['navy'])
    except Exception:
        return False


def refresh_workbook(path, title, subtitle, key_sheet=None, profile=None, extra=None):
    """Re-apply the full style (data sheets and Overview) to an existing workbook.

    Works on raw sheets (header on row 1) and on already styled sheets
    (6 banner / KPI rows inserted)."""
    wb = load_workbook(path)
    if 'Overview' in wb.sheetnames:
        del wb['Overview']
    data_sheets = list(wb.sheetnames)
    sheet_info = {}
    for idx, name in enumerate(data_sheets):
        ws = wb[name]
        if _is_styled(ws):
            for rng in list(ws.merged_cells.ranges):
                ws.unmerge_cells(str(rng))
            ws.delete_rows(1, 6)
            ws.conditional_formatting = ConditionalFormattingList()
        ws.auto_filter.ref = None
        ws.freeze_panes = None
        ws.print_area = None
        ws.print_title_rows = None
        ws.print_title_cols = None
        kpi = style_sheet(ws, f'{title}  ·  {name}', f'{subtitle}   ·   {name}',
                          TAB_COLORS[idx % len(TAB_COLORS)], subtitle)
        kpi['first'] = FIRST_ROW
        kpi['last_row'] = ws.max_row
        sheet_info[name] = {'kpi': kpi, 'last_row': ws.max_row}
    if key_sheet is None or key_sheet not in data_sheets:
        key_sheet = next((s for s in data_sheets if 'All Months' in s or s == 'Total_All_Months'), data_sheets[0])
    build_overview(wb, sheet_info, title, subtitle, key_sheet, subtitle, profile=profile, extra=extra, path=path)
    wb.active = 0
    for s in wb.worksheets:
        s.sheet_view.tabSelected = (s.title == 'Overview')
    wb.save(path)
    print(f'Refreshed: {path}')
    return path


def restyle_workbook(path, title, subtitle, key_sheet=None, profile=None, extra=None):
    """Rebuild only the Overview sheet of an already-styled workbook."""
    wb = load_workbook(path)
    if 'Overview' in wb.sheetnames:
        del wb['Overview']
    data_sheets = list(wb.sheetnames)
    sheet_info = {}
    for name in data_sheets:
        ws = wb[name]
        kpi = inspect_styled_sheet(ws)
        kpi['first'] = FIRST_ROW
        kpi['last_row'] = ws.max_row
        sheet_info[name] = {'kpi': kpi, 'last_row': ws.max_row}
    if key_sheet is None or key_sheet not in data_sheets:
        key_sheet = next((s for s in data_sheets if 'All Months' in s or s == 'Total_All_Months'), data_sheets[0])
    build_overview(wb, sheet_info, title, subtitle, key_sheet, subtitle, profile=profile, extra=extra, path=path)
    wb.active = 0
    for s in wb.worksheets:
        s.sheet_view.tabSelected = (s.title == 'Overview')
    wb.save(path)
    print(f'Restyled: {path}')
    return path
