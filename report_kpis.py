"""KPI monitor blocks for the Overview sheet of the returns / sales workbooks.

Each profile (mehul, hansa, gideon) adds a set of KPI tiles, top lists and
trend tables to the Overview. All numbers are calculated from the styled
workbook sheets, so a re-run of the notebook always matches the data.
"""

import datetime
import math
import os

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

import report_style as R

LAST_COL = 10
TOP_N = 10


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
def _num(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.replace(',', '').replace('%', '').strip())
        except Exception:
            return 0.0
    return 0.0


def _int(v):
    return int(round(_num(v)))


def _rate(num, den):
    return (num / den) if den else 0.0


def _uheader(header):
    return [R.up(h) for h in header]


def _idx(header, name, default=None):
    u = _uheader(header)
    if name.upper() in u:
        return u.index(name.upper())
    return default


def _pick_idx(header, candidates):
    return R.pick_idx(header, candidates)


def _header_row(ws):
    """Header row: 7 for a styled sheet, the top row for a raw sheet."""
    keys = {'A/C', 'NAME', 'CUSTOMER', 'ROUTE', 'ROUTE NAME'}
    for r in (R.HDR_ROW, 2, 1, 3):
        vals = [R.up(ws.cell(r, c).value) for c in range(1, min(ws.max_column, 12) + 1)]
        if any(v in keys for v in vals):
            return r
    return R.HDR_ROW


def read_table(ws, header_row=None):
    """Read a data sheet (header on row 7 or the top row, total rows skipped)."""
    header_row = header_row or _header_row(ws)
    ncols = ws.max_column
    header = [ws.cell(header_row, c).value for c in range(1, ncols + 1)]
    while header and header[-1] is None:
        header.pop()
    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, len(header) + 1)]
        if all(v is None or v == '' for v in vals):
            continue
        texts = [str(v).strip().upper() for v in vals if isinstance(v, str)]
        if any(t.startswith('TOTAL') for t in texts[:2]):
            continue
        rows.append(vals)
    return header, rows


def _section(ws, row, text):
    ws.cell(row, 2, text).font = R.font(10, True, R.PAL['navy'])
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=LAST_COL)
    ws.row_dimensions[row].height = 22
    for ci in range(2, LAST_COL + 1):
        ws.cell(row, ci).border = Border(bottom=R.side('medium', R.PAL['teal']))


def _note(ws, row, text):
    c = ws.cell(row, 2, text)
    c.font = R.font(8, italic=True, colour=R.PAL['muted'])
    c.alignment = Alignment(vertical='center', wrap_text=True)
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=LAST_COL)
    ws.row_dimensions[row].height = 16
    return row + 1


def _tiles(ws, row, items):
    ws.row_dimensions[row].height = 16
    ws.row_dimensions[row + 1].height = 30
    n = len(items)
    c = 2
    for k, (lab, val, nf, accent) in enumerate(items):
        left = n - k
        width = max(1, (LAST_COL - 1 - c + 1) // left)
        c2 = min(LAST_COL, c + width - 1)
        R.kpi_tile(ws, row, c, c2, lab, val, nf, accent=accent)
        c = c2 + 1
    ws.row_dimensions[row + 2].height = 6
    return row + 3


def _table(ws, row, title, headers, rows, merge_name=False, pct=(), highlight=True):
    """Write one titled table across columns B..J."""
    _section(ws, row, title)
    row += 1

    def cstart(i):
        if merge_name:
            return 2 if i == 0 else (3 if i == 1 else i + 3)
        return i + 2

    def cend(i):
        if merge_name and i == 1:
            return 4
        return cstart(i)

    ws.row_dimensions[row].height = 26
    for i, h in enumerate(headers):
        c1, c2 = cstart(i), cend(i)
        cell = ws.cell(row, c1, h)
        cell.font = R.font(9, True, R.PAL['white'])
        cell.fill = R.fill(R.PAL['indigo'] if i in pct else R.PAL['navy'])
        cell.alignment = Alignment(horizontal='left' if i in (1, 2) else 'center', vertical='center',
                                   wrap_text=True, indent=1 if i in (1, 2) else 0)
        cell.border = Border(bottom=R.side('medium', R.PAL['gold']),
                             left=R.side('thin', R.PAL['white']), right=R.side('thin', R.PAL['white']))
        if c2 > c1:
            for cc in range(c1 + 1, c2 + 1):
                k = ws.cell(row, cc)
                k.fill = R.fill(R.PAL['indigo'] if i in pct else R.PAL['navy'])
                k.border = Border(bottom=R.side('medium', R.PAL['gold']),
                                  left=R.side('thin', R.PAL['white']), right=R.side('thin', R.PAL['white']))
            ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)

    data_start = row + 1
    for ri, rvals in enumerate(rows):
        r = row + 1 + ri
        ws.row_dimensions[r].height = 20
        bg = R.fill(R.PAL['zebra']) if ri % 2 else R.fill(R.PAL['white'])
        for i, v in enumerate(rvals):
            c1, c2 = cstart(i), cend(i)
            cell = ws.cell(r, c1)
            cell.value = v
            cell.fill = bg
            cell.border = Border(top=R.side('thin', R.PAL['line']), bottom=R.side('thin', R.PAL['line']),
                                 left=R.side('hair', R.PAL['grid']), right=R.side('hair', R.PAL['grid']))
            row_border = Border(top=R.side('thin', R.PAL['line']), bottom=R.side('thin', R.PAL['line']),
                                left=R.side('hair', R.PAL['grid']), right=R.side('hair', R.PAL['grid']))
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                cell.number_format = R.PCT_FMT if i in pct else R.INT_FMT
                cell.font = R.font(10, True, R.PAL['bad_fg'] if i in pct and v >= R.RISK_HIGH else R.PAL['ink'])
                cell.alignment = Alignment(horizontal='center', vertical='center', shrink_to_fit=True)
                if i not in pct and float(v).is_integer():
                    cell.value = int(v)
            else:
                cell.font = R.font(10, True, R.PAL['navy']) if i == 1 else R.font(10, False, R.PAL['muted'] if i == 2 else R.PAL['ink'])
                cell.alignment = Alignment(horizontal='left' if i in (1, 2) else 'center', vertical='center',
                                           indent=1 if i in (1, 2) else 0, shrink_to_fit=True)
            if c2 > c1:
                for cc in range(c1 + 1, c2 + 1):
                    k = ws.cell(r, cc)
                    k.fill = bg
                    k.border = row_border
                ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    end = row + len(rows)
    if highlight and rows and pct:
        for i in pct:
            L = get_column_letter(cstart(i))
            rng = f'{L}{data_start}:{L}{end}'
            ws.conditional_formatting.add(rng, CellIsRule(
                operator='greaterThanOrEqual', formula=[str(R.RISK_HIGH)],
                font=Font(name=R.FONT, bold=True, color=R.PAL['bad_fg']),
                fill=PatternFill(start_color=R.PAL['bad_bg'], end_color=R.PAL['bad_bg'], fill_type='solid')))
            ws.conditional_formatting.add(rng, CellIsRule(
                operator='greaterThanOrEqual', formula=[str(R.RISK_WATCH)],
                font=Font(name=R.FONT, bold=True, color=R.PAL['warn_fg']),
                fill=PatternFill(start_color=R.PAL['warn_bg'], end_color=R.PAL['warn_bg'], fill_type='solid')))
    return end + 2


def _products_between(header, name_idx, route_idx=None):
    """Product columns sit between the last meta column and the first TOTAL/PCT column."""
    up = _uheader(header)
    total_idx = [i for i, h in enumerate(up) if h.startswith('TOTAL') or h.startswith('PCT')]
    end = min(total_idx) if total_idx else len(header)
    start = max(i for i in (name_idx or 0, route_idx if route_idx is not None else 0)) + 1
    meta = set(R.TEXT_KEYS)
    return [(i, header[i]) for i in range(start, end)
            if up[i] and up[i] not in meta]


# --------------------------------------------------------------------------
# MEHUL — returns by brand, customer and route
# --------------------------------------------------------------------------
def monitor_mehul(wb, path, ws, row, info, key, title, subtitle, extra):
    key = 'Total_All_Months' if 'Total_All_Months' in wb.sheetnames else key
    hdr, rows = read_table(wb[key])
    i_name = _idx(hdr, 'NAME')
    i_route = _idx(hdr, 'ROUTE')
    i_fre = _idx(hdr, 'TOTAL_FRE')
    i_exp = _idx(hdr, 'TOTAL_EXP')
    i_tot = _idx(hdr, 'TOTAL_ROUTE')
    if i_tot is None:
        i_tot = _idx(hdr, 'TOTAL')

    total_ret = sum(_num(r[i_tot]) for r in rows)
    fresh = sum(_num(r[i_fre]) for r in rows)
    expired = sum(_num(r[i_exp]) for r in rows)
    zero_cust = sum(1 for r in rows if _num(r[i_tot]) == 0)

    # routes from Route_Summary (or grouped from the customer sheet)
    route_rows = []
    if 'Route_Summary' in wb.sheetnames:
        rh, rr = read_table(wb['Route_Summary'])
        rn, rc = _idx(rh, 'ROUTE'), _idx(rh, 'CATEGORY')
        rf, re_, rt = _idx(rh, 'TOTAL_FRE'), _idx(rh, 'TOTAL_EXP'), _idx(rh, 'TOTAL_ROUTE')
        for r in rr:
            route_rows.append((str(r[rn] or '(blank route)'), str(r[rc] or '—'),
                               _num(r[rt]), _num(r[rf]), _num(r[re_])))
    else:
        agg = {}
        for r in rows:
            k = str(r[i_route] or '(blank route)')
            a = agg.setdefault(k, [0.0, 0.0, 0.0])
            a[0] += _num(r[i_tot]); a[1] += _num(r[i_fre]); a[2] += _num(r[i_exp])
        route_rows = [(k, '—', v[0], v[1], v[2]) for k, v in agg.items()]
    zero_routes = sum(1 for x in route_rows if x[2] == 0)

    _section(ws, row, 'KPI MONITOR  ·  ' + title)
    row += 1
    row = _tiles(ws, row, [
        ('TOTAL RETURNS', _int(total_ret), R.INT_FMT, R.PAL['crimson']),
        ('F RETURNS', _int(fresh), R.INT_FMT, R.PAL['teal']),
        ('E RETURNS', _int(expired), R.INT_FMT, R.PAL['warn_fg']),
        ('E-RETURN SHARE', _rate(expired, total_ret), R.PCT_FMT, R.PAL['indigo']),
        ('ZERO-RETURN CUSTOMERS', zero_cust, R.INT_FMT, R.PAL['muted']),
        ('ZERO-RETURN ROUTES', zero_routes, R.INT_FMT, R.PAL['muted']),
    ])
    row = _note(ws, row, f'F = fresh returns, E = expired returns. E-return share = expired returns ÷ all returns. Zero-return count: {zero_cust} of {len(rows)} customers and {zero_routes} of {len(route_rows)} routes had no returns in the period.')

    # ---- returns by brand + brand expired-return share ----
    if 'Brand_Summary' in wb.sheetnames:
        bh, br = read_table(wb['Brand_Summary'])
        ib = _idx(bh, 'BRAND')
        ibf = _pick_idx(bh, ['F', 'FRESH', 'TOTAL_FRE'])
        ibe = _pick_idx(bh, ['E', 'EXP', 'EXPIRED', 'TOTAL_EXP'])
        ibt = _idx(bh, 'TOTAL')
        brands = [(str(r[ib]), _num(r[ibf]), _num(r[ibe]), _num(r[ibt])) for r in br if r[ib]]
    else:
        up_hdr = _uheader(hdr)
        seen = []
        for i, h in enumerate(up_hdr):
            if h.endswith('_FRESH') and (i + 1 < len(up_hdr) and up_hdr[i + 1] == h[:-6] + '_EXP'):
                seen.append((h[:-6], '_FRESH', '_EXP'))
            elif h.endswith('_F') and (i + 1 < len(up_hdr) and up_hdr[i + 1] == h[:-2] + '_E'):
                seen.append((h[:-2], '_F', '_E'))
        brands = []
        for b, sfx_f, sfx_e in seen:
            f = sum(_num(r[_idx(hdr, b + sfx_f)]) for r in rows)
            e = sum(_num(r[_idx(hdr, b + sfx_e)]) for r in rows)
            brands.append((b.title(), f, e, f + e))
    brands.sort(key=lambda x: -x[3])
    trows = []
    for k, (b, f, e, t) in enumerate(brands, 1):
        trows.append([k, b, _int(f), _int(e), _int(t), _rate(e, t)])
    allf = sum(b[1] for b in brands); alle = sum(b[2] for b in brands); allt = sum(b[3] for b in brands)
    trows.append(['', 'ALL BRANDS', _int(allf), _int(alle), _int(allt), _rate(alle, allt)])
    row = _table(ws, row, 'RETURNS BY BRAND  ·  E share = expired units ÷ brand total returns (F = fresh, E = expired)',
                 ['#', 'BRAND', 'F', 'E', 'TOTAL RETURNS', 'E SHARE'], trows,
                 merge_name=True, pct={5})

    # ---- top return routes ----
    top = sorted(route_rows, key=lambda x: (-x[2], -x[3]))[:TOP_N]
    trows = [[k, rt, cat, _int(t), _int(f), _int(e), _rate(t, total_ret)]
             for k, (rt, cat, t, f, e) in enumerate(top, 1)]
    row = _table(ws, row, f'TOP RETURN ROUTES  ·  highest {TOP_N} routes by returned units (of {len(route_rows)} routes)',
                 ['#', 'ROUTE', 'CATEGORY', 'RETURNS', 'F', 'E', 'SHARE OF TOTAL'], trows, pct={6})

    # ---- top return customers ----
    cust = [(str(r[i_name] or '(blank)'), str(r[i_route] or '—'),
             _num(r[i_tot]), _num(r[i_fre]), _num(r[i_exp])) for r in rows]
    top = sorted(cust, key=lambda x: (-x[2], -x[3]))[:TOP_N]
    trows = [[k, nm, rt, _int(t), _int(f), _int(e), _rate(e, t)]
             for k, (nm, rt, t, f, e) in enumerate(top, 1)]
    row = _table(ws, row, f'TOP RETURN CUSTOMERS  ·  highest {TOP_N} customers by returned units (of {len(rows)} customers)',
                 ['#', 'CUSTOMER', 'ROUTE', 'RETURNS', 'F', 'E', 'E SHARE'], trows, pct={6})

    # ---- monthly change in returns ----
    month_sheets = [s for s in wb.sheetnames if s.endswith('_Summary')]
    if not month_sheets:
        month_sheets = [s for s in wb.sheetnames if s not in ('Overview', 'Total_All_Months', 'Route_Summary', 'Brand_Summary')]
    trows = []
    prev = None
    for k, s in enumerate(month_sheets, 1):
        mh, mr = read_table(wb[s])
        it = _idx(mh, 'TOTAL_ROUTE') if _idx(mh, 'TOTAL_ROUTE') is not None else _idx(mh, 'TOTAL')
        val = sum(_num(x[it]) for x in mr)
        change = None if prev is None else val - prev
        pctc = None if prev in (None, 0) else (val - prev) / prev
        trows.append([k, s.replace('_Summary', ''), _int(val),
                      '' if change is None else _int(change),
                      '' if pctc is None else pctc])
        prev = val
    row = _table(ws, row, 'MONTHLY CHANGE IN RETURNS  ·  percentage change from the previous month',
                 ['#', 'MONTH', 'RETURNS', 'CHANGE VS PREV', 'CHANGE %'], trows, merge_name=True, pct={4})
    return row


# --------------------------------------------------------------------------
# HANSA — bread and snacks sales & returns
# --------------------------------------------------------------------------
def monitor_hansa(wb, path, ws, row, info, key, title, subtitle, extra):
    extra = extra or {}
    bread = 'BREAD' in str(title).upper()
    unit = '400G' if bread else 'PCS'
    factors = {'200G': 0.5, '800G': 2.0, '600G': 1.5} if bread else {}

    def factor(p):
        return factors.get(str(p).strip().upper(), 1.0)

    key = 'All Months Total' if 'All Months Total' in wb.sheetnames else key
    hdr, rows = read_table(wb[key])
    i_name = _idx(hdr, 'NAME')
    i_ac = _idx(hdr, 'A/C')
    i_ret = _pick_idx(hdr, ['TOTAL_400G_RETURNS', 'TOTAL_RETURNS'])
    i_sales = _pick_idx(hdr, ['TOTAL_400G_SALES', 'TOTAL_SALES'])
    meta_idxs = [i for i in (i_name, _idx(hdr, 'CATEGORY'), _idx(hdr, 'ROUTE NAME')) if i is not None]
    prods = _products_between(hdr, max(meta_idxs) if meta_idxs else i_name)

    def p_sum(r, pidx, converted=True):
        return sum(_num(r[i]) * (factor(name) if converted else 1.0) for i, name in prods)

    total_sales = sum(_num(r[i_sales]) for r in rows)
    total_ret = sum(_num(r[i_ret]) for r in rows)
    n_cust = len(rows)
    no_sales = [(str(r[i_name] or ''), str(r[i_ac] or ''), _num(r[i_ret]))
                for r in rows if _num(r[i_ret]) > 0 and _num(r[i_sales]) <= 0]
    no_sales.sort(key=lambda x: -x[2])

    cov = extra.get('coverage') or {}
    cov_pct = _rate(cov.get('matched', 0), cov.get('total', 0)) if cov.get('total') else 0.0

    _section(ws, row, f'KPI MONITOR  ·  {title}')
    row += 1
    if bread:
        tile_items = [
            ('TOTAL 400G SALES', _int(total_sales), R.INT_FMT, R.PAL['teal']),
            ('TOTAL 400G RETURNS', _int(total_ret), R.INT_FMT, R.PAL['crimson']),
            ('RETURN RATE (400G)', _rate(total_ret, total_sales), R.PCT_FMT, R.PAL['indigo']),
            ('CUSTOMERS', n_cust, R.INT_FMT, None),
            ('RETURNS WITH NO SALES', len(no_sales), R.INT_FMT, R.PAL['warn_fg']),
            ('MATCHING COVERAGE', cov_pct, R.PCT_FMT, R.PAL['navy']),
        ]
    else:
        tile_items = [
            ('TOTAL SALES (PCS)', _int(total_sales), R.INT_FMT, R.PAL['teal']),
            ('TOTAL RETURNS (PCS)', _int(total_ret), R.INT_FMT, R.PAL['crimson']),
            ('RETURN RATE', _rate(total_ret, total_sales), R.PCT_FMT, R.PAL['indigo']),
            ('CUSTOMERS', n_cust, R.INT_FMT, None),
            ('RETURNS WITH NO SALES', len(no_sales), R.INT_FMT, R.PAL['warn_fg']),
            ('MATCHING COVERAGE', cov_pct, R.PCT_FMT, R.PAL['navy']),
        ]
    row = _tiles(ws, row, tile_items)
    note_bits = ['Return rate = 400g-equivalent returns ÷ 400g-equivalent sales.'] if bread else ['Return rate = returned pieces ÷ sold pieces.']
    if bread:
        note_bits.append('400g-equivalent: 200G x 0.5, 600G x 1.5, 800G x 2.0.')
    if cov.get('total'):
        miss = ', '.join(cov.get('missing') or []) or 'none'
        note_bits.append(f"Sales-to-returns matching coverage: {cov.get('matched', 0)} of {cov.get('total')} return product columns matched to sales data (missing: {miss}).")
    row = _note(ws, row, '  '.join(note_bits))

    # ---- product level returns ----
    ret_by_prod = {name: sum(_num(r[i]) * factor(name) for r in rows) for i, name in prods}
    total_prod_ret = sum(ret_by_prod.values()) or 1.0
    prod_sales = extra.get('product_sales') or {}

    # return rate by product (needs product sales from the sales file)
    if prod_sales:
        rate_rows = []
        for _, name in prods:
            ret = ret_by_prod.get(name, 0.0)
            sal = _num(prod_sales.get(name, 0.0))
            rate_rows.append((name, ret, sal, _rate(ret, sal)))
        rate_rows.sort(key=lambda x: (-x[3], -x[1]))
        trows = [[k, nm, _int(r), _int(s), rt] for k, (nm, r, s, rt) in enumerate(rate_rows, 1)]
        row = _table(ws, row, 'RETURN RATE BY PRODUCT  ·  returns ÷ sales for each product, highest first',
                     ['#', 'PRODUCT', 'RETURNS', 'SALES', 'RETURN RATE'], trows, merge_name=True, pct={4})

    # top returned products
    top_prod = sorted(ret_by_prod.items(), key=lambda x: -x[1])
    trows = [[k, nm, _int(v), _rate(v, total_prod_ret)] for k, (nm, v) in enumerate(top_prod, 1)]
    row = _table(ws, row, 'TOP RETURNED PRODUCTS  ·  products ranked by return quantity',
                 ['#', 'PRODUCT', 'RETURNS', 'SHARE OF RETURNS'], trows, merge_name=True, pct={3})

    # customers with returns but no matched sales
    trows = [[k, nm, ac, _int(v)] for k, (nm, ac, v) in enumerate(no_sales[:TOP_N], 1)]
    if trows:
        row = _table(ws, row, f'CUSTOMERS WITH RETURNS BUT NO MATCHED SALES  ·  {len(no_sales)} customer(s), top {min(TOP_N, len(no_sales))} by returns',
                     ['#', 'CUSTOMER', 'A/C', 'RETURNS'], trows)
    else:
        row = _note(ws, row, 'CUSTOMERS WITH RETURNS BUT NO MATCHED SALES: none found.')
        row += 1

    # return rate by customer
    cust_rate = []
    for r in rows:
        sal = _num(r[i_sales])
        ret = _num(r[i_ret])
        if sal > 0 and ret > 0:
            cust_rate.append((str(r[i_name] or ''), str(r[i_ac] or ''), ret, sal, ret / sal))
    cust_rate.sort(key=lambda x: (-x[4], -x[2]))
    trows = [[k, nm, ac, _int(r), _int(s), rt] for k, (nm, ac, r, s, rt) in enumerate(cust_rate[:TOP_N], 1)]
    row = _table(ws, row, f'RETURN RATE BY CUSTOMER  ·  highest {TOP_N} customers with sales and returns',
                 ['#', 'CUSTOMER', 'A/C', 'RETURNS', 'SALES', 'RETURN RATE'], trows, pct={5})

    # monthly sales and returns trend
    month_sheets = [s for s in wb.sheetnames if s not in ('Overview', 'All Months Total') and not s.startswith('Datewise')]
    trows = []
    for k, s in enumerate(month_sheets, 1):
        mh, mr = read_table(wb[s])
        is_ = _pick_idx(mh, ['TOTAL_400G_SALES', 'TOTAL_SALES'])
        ir_ = _pick_idx(mh, ['TOTAL_400G_RETURNS', 'TOTAL_RETURNS'])
        sv = sum(_num(x[is_]) for x in mr) if is_ is not None else 0.0
        rv = sum(_num(x[ir_]) for x in mr) if ir_ is not None else 0.0
        trows.append([k, s, _int(sv), _int(rv), _rate(rv, sv)])
    row = _table(ws, row, 'MONTHLY SALES AND RETURNS TREND  ·  compare totals month to month',
                 ['#', 'MONTH', 'SALES', 'RETURNS', 'RETURN RATE'], trows, merge_name=True, pct={4})

    # daily return spikes (Datewise sheet)
    if 'Datewise (All Months)' in wb.sheetnames:
        dh, dr = read_table(wb['Datewise (All Months)'])
        idt = _idx(dh, 'DATE')
        ir_ = _pick_idx(dh, ['TOTAL_400G_RETURNS', 'TOTAL_RETURNS'])
        is_ = _pick_idx(dh, ['TOTAL_400G_SALES', 'TOTAL_SALES'])
        daily = {}
        for r in dr:
            d = r[idt]
            if isinstance(d, (datetime.datetime, datetime.date)):
                k = d.strftime('%d %b %Y')
            else:
                k = str(d or '')
            a = daily.setdefault(k, [0.0, 0.0])
            a[0] += _num(r[ir_]); a[1] += _num(r[is_])
        vals = [v[0] for v in daily.values()]
        if vals:
            mean = sum(vals) / len(vals)
            var = sum((v - mean) ** 2 for v in vals) / len(vals)
            std = math.sqrt(var)
            spikes = [k for k, v in daily.items() if std > 0 and v[0] > mean + 2 * std]
            top_days = sorted(daily.items(), key=lambda x: -x[1][0])[:5]
            trows = [[k, d, _int(v[0]), _int(v[1]), _rate(v[0], v[1])] for k, (d, v) in enumerate(top_days, 1)]
            row = _table(ws, row, 'DAILY RETURN SPIKES  ·  top 5 days by return quantity',
                         ['#', 'DATE', 'RETURNS', 'SALES', 'RETURN RATE'], trows, merge_name=True, pct={4})
            row = _note(ws, row, f'Daily average returns: {mean:,.0f}. Spike days (above average + 2 standard deviations): {len(spikes)}.')
    return row


# --------------------------------------------------------------------------
# GIDEON — bread and snacks sales & returns
# --------------------------------------------------------------------------
def _gideon_sibling(path):
    if not path:
        return None
    cand = None
    if '_Sales_' in path:
        cand = path.replace('_Sales_', '_Returns_')
    elif '_Returns_' in path:
        cand = path.replace('_Returns_', '_Sales_')
    if cand and os.path.exists(cand) and not os.path.basename(cand).startswith('~$'):
        try:
            return load_workbook(cand, data_only=True), cand
        except Exception:
            return None
    return None


def monitor_gideon(wb, path, ws, row, info, key, title, subtitle, extra):
    bread = 'BREAD' in str(title).upper()
    unit = '400G' if bread else 'PCS'
    key = 'All Months Total' if 'All Months Total' in wb.sheetnames else key
    hdr, rows = read_table(wb[key])
    up_hdr = _uheader(hdr)
    own_has_sales = ('TOTAL_400G_SALES' in up_hdr) or ('TOTAL_SALES' in up_hdr)

    sib = _gideon_sibling(path)
    if own_has_sales:
        s_book, s_hdr, s_rows = wb, hdr, rows
        if sib and key in sib[0].sheetnames:
            r_book, r_hdr, r_rows = sib[0], *read_table(sib[0][key])
        else:
            r_book, r_hdr, r_rows = wb, hdr, rows
    else:
        r_book, r_hdr, r_rows = wb, hdr, rows
        if sib and key in sib[0].sheetnames:
            s_book, s_hdr, s_rows = sib[0], *read_table(sib[0][key])
        else:
            s_book, s_hdr, s_rows = None, None, None

    def col(header, cands):
        return _pick_idx(header, cands) if header else None

    si_s = col(s_hdr, ['TOTAL_400G_SALES', 'TOTAL_SALES'])
    si_r = col(s_hdr, ['TOTAL_400G_RETURNS', 'TOTAL_RETURNS'])
    ri_r = col(r_hdr, ['TOTAL_400G_RETURNS', 'TOTAL_RETURNS'])
    ri_s = col(r_hdr, ['TOTAL_400G_SALES', 'TOTAL_SALES'])
    ni_s = _idx(s_hdr, 'NAME') if s_hdr else None
    nr_s = _idx(s_hdr, 'ROUTE NAME') if s_hdr else None
    ni_r = _idx(r_hdr, 'NAME') if r_hdr else None
    nr_r = _idx(r_hdr, 'ROUTE NAME') if r_hdr else None

    s_prods = _products_between(s_hdr, ni_s, nr_s) if s_hdr else []
    r_prods = _products_between(r_hdr, ni_r, nr_r) if r_hdr else []

    total_sales = sum(_num(r[si_s]) for r in s_rows) if (s_rows is not None and si_s is not None) else None
    total_ret = sum(_num(r[ri_r]) for r in r_rows) if (r_rows is not None and ri_r is not None) else None
    if total_ret is None and s_rows is not None and si_r is not None:
        total_ret = sum(_num(r[si_r]) for r in s_rows)
    total_ret = total_ret or 0.0

    prods_sales = {str(name).strip().upper(): sum(_num(r[i]) for r in s_rows) for i, name in s_prods} if s_rows is not None else {}
    prods_ret = {str(name).strip().upper(): sum(_num(r[i]) for r in r_rows) for i, name in r_prods} if r_rows is not None else {}
    prod_names = [name for _, name in r_prods] or [name for _, name in s_prods]

    month_sheets = [s for s in (s_book.sheetnames if s_book is not None else wb.sheetnames)
                    if s not in ('Overview', 'All Months Total')]
    n_months = len(month_sheets)
    n_cust = len(s_rows) if s_rows is not None else len(r_rows)

    _section(ws, row, f'KPI MONITOR  ·  {title}')
    row += 1
    if own_has_sales:
        items = [
            (f'TOTAL SALES ({unit})', _int(total_sales), R.INT_FMT, R.PAL['teal']),
            (f'TOTAL RETURNS ({unit})', _int(total_ret), R.INT_FMT, R.PAL['crimson']),
            ('RETURN RATE', _rate(total_ret, total_sales), R.PCT_FMT, R.PAL['indigo']),
            ('CUSTOMERS', n_cust, R.INT_FMT, None),
            ('PRODUCTS', len(prod_names), R.INT_FMT, None),
            ('MONTHS', n_months, R.INT_FMT, None),
        ]
    else:
        items = [
            (f'TOTAL RETURNS ({unit})', _int(total_ret), R.INT_FMT, R.PAL['crimson']),
            ('CUSTOMERS WITH RETURNS', sum(1 for r in r_rows if _num(r[ri_r]) > 0) if r_rows is not None and ri_r is not None else 0, R.INT_FMT, None),
            ('PRODUCTS', len(prod_names), R.INT_FMT, None),
            ('MONTHS', n_months, R.INT_FMT, None),
            ('RETURN RATE', _rate(total_ret, total_sales) if total_sales else 0, R.PCT_FMT, R.PAL['indigo']),
        ]
    row = _tiles(ws, row, items)
    unit_note = 'Bread is in 400g-equivalent units' if bread else 'Snacks are in pieces'
    row = _note(ws, row, f'{unit_note}. Return rate = returns ÷ sales. ' +
                ('All KPIs use this workbook.' if own_has_sales else
                 ('Sales figures come from the matching sales workbook in the same folder.' if s_hdr else 'Sales workbook not found, so sales and return-rate KPIs are not shown.')))

    # ---- sales by product ----
    if prods_sales:
        tot = sum(prods_sales.values()) or 1.0
        ordered = sorted(prods_sales.items(), key=lambda x: -x[1])
        trows = [[k, nm, _int(v), _rate(v, tot)] for k, (nm, v) in enumerate(ordered, 1)]
        row = _table(ws, row, f'SALES BY PRODUCT  ·  volume per bread/snack product ({unit})',
                     ['#', 'PRODUCT', 'SALES', 'SHARE OF SALES'], trows, merge_name=True, pct={3})

    # ---- returns by product ----
    if prods_ret:
        tot = sum(prods_ret.values()) or 1.0
        ordered = sorted(prods_ret.items(), key=lambda x: -x[1])
        trows = [[k, nm, _int(v), _rate(v, tot)] for k, (nm, v) in enumerate(ordered, 1)]
        row = _table(ws, row, 'RETURNS BY PRODUCT  ·  products that generate the most returns',
                     ['#', 'PRODUCT', 'RETURNS', 'SHARE OF RETURNS'], trows, merge_name=True, pct={3})

    # ---- product-level return rate ----
    if prods_sales and prods_ret:
        rate_rows = []
        for nm in prod_names:
            rval = prods_ret.get(str(nm).strip().upper(), 0.0)
            sval = prods_sales.get(str(nm).strip().upper(), 0.0)
            rate_rows.append((nm, sval, rval, _rate(rval, sval)))
        rate_rows.sort(key=lambda x: (-x[3], -x[2]))
        trows = [[k, nm, _int(s), _int(r), rt] for k, (nm, s, r, rt) in enumerate(rate_rows, 1)]
        row = _table(ws, row, 'PRODUCT-LEVEL RETURN RATE  ·  returns ÷ sales for each product, highest first',
                     ['#', 'PRODUCT', 'SALES', 'RETURNS', 'RETURN RATE'], trows, merge_name=True, pct={4})

    # ---- monthly sales and returns trend ----
    trows = []
    prev_rate = None
    for k, m in enumerate(month_sheets, 1):
        sv = rv = None
        if s_book is not None and m in s_book.sheetnames:
            mh, mr = read_table(s_book[m])
            is_ = _pick_idx(mh, ['TOTAL_400G_SALES', 'TOTAL_SALES'])
            ir_ = _pick_idx(mh, ['TOTAL_400G_RETURNS', 'TOTAL_RETURNS'])
            sv = sum(_num(x[is_]) for x in mr) if is_ is not None else None
            rv = sum(_num(x[ir_]) for x in mr) if ir_ is not None else None
        if rv is None and m in wb.sheetnames:
            mh, mr = read_table(wb[m])
            is_ = _pick_idx(mh, ['TOTAL_400G_SALES', 'TOTAL_SALES'])
            ir_ = _pick_idx(mh, ['TOTAL_400G_RETURNS', 'TOTAL_RETURNS'])
            if sv is None and is_ is not None:
                sv = sum(_num(x[is_]) for x in mr)
            if ir_ is not None:
                rv = sum(_num(x[ir_]) for x in mr)
        rv = rv or 0.0
        rt = _rate(rv, sv) if sv is not None else None
        if rt is not None and prev_rate is not None:
            change = rt - prev_rate
        else:
            change = ''
        trows.append([k, m, '' if sv is None else _int(sv), _int(rv), '' if rt is None else rt, change])
        if rt is not None:
            prev_rate = rt
    if trows:
        row = _table(ws, row, 'MONTHLY SALES AND RETURNS TREND  ·  month by month, with return-rate change versus the previous month',
                     ['#', 'MONTH', 'SALES', 'RETURNS', 'RETURN RATE', 'RATE CHANGE VS PREV'],
                     trows, merge_name=True, pct={4, 5})

    # ---- customer level ----
    if s_rows is not None and si_s is not None:
        cust = []
        for r in s_rows:
            nm = str(r[ni_s] or '(blank)') if ni_s is not None else ''
            rt_name = str(r[nr_s] or '—') if nr_s is not None else '—'
            sal = _num(r[si_s])
            ret = _num(r[si_r]) if si_r is not None else 0.0
            cust.append((nm, rt_name, sal, ret))
    elif r_rows is not None and ri_r is not None:
        cust = [(str(r[ni_r] or '(blank)') if ni_r is not None else '',
                 str(r[nr_r] or '—') if nr_r is not None else '—', None, _num(r[ri_r])) for r in r_rows]
    else:
        cust = []

    if cust and cust[0][2] is not None:
        tot_s = sum(c[2] for c in cust) or 1.0
        top = sorted(cust, key=lambda x: -x[2])[:TOP_N]
        trows = [[k, nm, rt, _int(s), _rate(s, tot_s)] for k, (nm, rt, s, r) in enumerate(top, 1)]
        row = _table(ws, row, f'TOP CUSTOMERS BY SALES  ·  highest {TOP_N} customers by sales volume',
                     ['#', 'CUSTOMER', 'ROUTE', 'SALES', 'SHARE OF SALES'], trows, pct={4})

    if cust:
        tot_r = sum(c[3] for c in cust) or 1.0
        top = sorted(cust, key=lambda x: -x[3])[:TOP_N]
        trows = [[k, nm, rt, _int(r), _rate(r, tot_r)] for k, (nm, rt, s, r) in enumerate(top, 1)]
        row = _table(ws, row, f'TOP CUSTOMERS BY RETURNS  ·  highest {TOP_N} customers by returned volume',
                     ['#', 'CUSTOMER', 'ROUTE', 'RETURNS', 'SHARE OF RETURNS'], trows, pct={4})

    if cust and cust[0][2] is not None:
        cr = [(nm, rt, s, r, r / s) for nm, rt, s, r in cust if s > 0 and r > 0]
        cr.sort(key=lambda x: (-x[4], -x[3]))
        trows = [[k, nm, rt, _int(s), _int(r), rate] for k, (nm, rt, s, r, rate) in enumerate(cr[:TOP_N], 1)]
        row = _table(ws, row, f'CUSTOMER-LEVEL RETURN RATE  ·  highest {TOP_N} customers with sales and returns',
                     ['#', 'CUSTOMER', 'ROUTE', 'SALES', 'RETURNS', 'RETURN RATE'], trows, pct={5})
    return row


# --------------------------------------------------------------------------
# entry point
# --------------------------------------------------------------------------
def add_monitor(wb, path, ws, row, profile, info, key, title, subtitle, extra=None):
    profile = str(profile).lower()
    if profile == 'mehul':
        return monitor_mehul(wb, path, ws, row, info, key, 'RETURNS BY BRAND, CUSTOMER AND ROUTE', subtitle, extra)
    if profile == 'hansa':
        return monitor_hansa(wb, path, ws, row, info, key, title, subtitle, extra)
    if profile == 'gideon':
        return monitor_gideon(wb, path, ws, row, info, key, title, subtitle, extra)
    return row
