"""
NSR Template filler.

Takes the *_output.xlsx files produced by processor.py (one dispatch, one
order-booking) plus the blank/previous "NSR Template.xlsx" dashboard, and
writes the month-to-date and yesterday numbers into the template's input
cells. Formulas, targets, totals and formatting in the template are left
alone -- Excel recalculates them when the file is opened.

Order Booking side of the template  <- OB output file only
Dispatch side of the template       <- Despatch output file only
"""

import calendar
import io
import re
import zipfile

import numpy as np
import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.formula import ArrayFormula

# Value written for a category with no rows. The template's weighted-NSR
# formulas divide by these quantities, so a real 0 would give #DIV/0!.
EMPTY = 0.01

# Template category label (as it appears in column A / I) -> Special Category
# value(s) in the output file.
CATEGORY_MAP = {
    'Special 1.1': ['Special 1.1'],
    'Special 1.2': ['Special 1.2'],
    'Special 2.1': ['Special 2.1'],
    'Special 2.2': ['Special 2.2'],
    'Special 3.0': ['Special 2.3'],
    'Commodity': ['commodity'],
    'GP Prime (Domestic)': ['GP'],
    'GC Prime': ['GC'],
    'CRCA SPECIAL- 1.2': ['CRCA', 'CRCA Special 1.2'],
    'CRFH': ['CRFH'],
    'Own Plant Consumption': ['Own plant'],
    'Prime Surplus': ['prime surplus'],
    'NCO': ['NCO'],
    'ARISING': ['arising'],
}

# Rows of each block in the template, keyed by the category label.
TONS_ROWS = {
    'Special 1.1': 13, 'Special 1.2': 14, 'Special 2.1': 15, 'Special 2.2': 16,
    'Special 3.0': 18, 'Commodity': 20, 'GP Prime (Domestic)': 23, 'GC Prime': 24,
    'CRCA SPECIAL- 1.2': 26, 'CRFH': 27, 'Own Plant Consumption': 30,
    'Prime Surplus': 31, 'NCO': 32, 'ARISING': 33,
}
NSR_ROWS = {
    'Special 1.1': 46, 'Special 1.2': 47, 'Special 2.1': 48, 'Special 2.2': 49,
    'Special 3.0': 51, 'Commodity': 53, 'GP Prime (Domestic)': 56, 'GC Prime': 57,
    'CRCA SPECIAL- 1.2': 59, 'CRFH': 60, 'Own Plant Consumption': 63,
    'Prime Surplus': 64, 'NCO': 65, 'ARISING': 66,
}

# Column letters per side: (label col, tons todate, tons yesterday,
# nsr yesterday, nsr mtd, zone actual col)
SIDES = {
    'booking': dict(label='A', todate='D', yday='E', nsr_yday='D', nsr_mtd='E', zone='G'),
    'dispatch': dict(label='I', todate='L', yday='M', nsr_yday='K', nsr_mtd='L', zone='I'),
}

# Fallback region names for zones the template doesn't list yet (used only
# when the OB file's DESCRIPTION column isn't available).
ZONE_NAMES = {
    100: 'PLANT', 201: 'MUMBAI', 202: 'AHMEDABAD', 203: 'PUNE', 204: 'INDORE',
    205: 'NAGPUR', 206: 'AURANGABAD', 207: 'RAIPUR (CHHATISGARH)',
    208: 'RANCHI (JHARKHAND)', 301: 'DELHI', 304: 'JAIPUR', 401: 'HYDERABAD',
    402: 'CHENNAI', 403: 'BANGALORE', 404: 'COCHIN', 501: 'KOLKATA',
}


def _norm(label):
    return re.sub(r'\s+', ' ', str(label or '')).strip().lower()


def _read_output(data):
    df = pd.read_excel(io.BytesIO(data), sheet_name='Data')
    if 'Special Category' not in df.columns:
        raise ValueError('This does not look like a processed *_output.xlsx file '
                         '(no "Special Category" column).')
    if 'Inv.Date' in df.columns:
        kind, date_col = 'dispatch', 'Inv.Date'
    elif 'Ord. Date' in df.columns:
        kind, date_col = 'booking', 'Ord. Date'
    else:
        raise ValueError('Could not tell if this is a dispatch or booking output '
                         '(no Inv.Date / Ord. Date column).')
    df[date_col] = pd.to_datetime(df[date_col], errors='coerce')
    df['Sales Group'] = pd.to_numeric(df['Sales Group'], errors='coerce')
    return kind, date_col, df


def _stats(df, categories):
    part = df[df['Special Category'].isin(categories)]
    qty = part['Quantity'].sum()
    value = part['Value'].sum()
    if not qty:
        return EMPTY, EMPTY
    return float(qty), float(value / qty)


def _check_label(ws, col, row, expected):
    found = ws[f'{col}{row}'].value
    if _norm(found) != _norm(expected):
        raise ValueError(f'Template layout changed: expected "{expected}" in '
                         f'{col}{row} but found "{found}".')


def _fill_side(ws, side, df, date_col):
    cols = SIDES[side]
    latest = df[date_col].max()
    yday = df[df[date_col] == latest]

    for label, cats in CATEGORY_MAP.items():
        r = TONS_ROWS[label]
        _check_label(ws, cols['label'], r, label)
        ws[f"{cols['todate']}{r}"] = _stats(df, cats)[0]
        ws[f"{cols['yday']}{r}"] = _stats(yday, cats)[0]

        r = NSR_ROWS[label]
        _check_label(ws, cols['label'], r, label)
        ws[f"{cols['nsr_mtd']}{r}"] = _stats(df, cats)[1]
        ws[f"{cols['nsr_yday']}{r}"] = _stats(yday, cats)[1]

    return latest


def _find_zone_table(ws):
    for row in ws.iter_rows(min_col=4, max_col=4):
        c = row[0]
        if _norm(c.value) == 'zone':
            first = c.row + 3          # ZONE header spans 3 rows (99:101)
            r = first
            while _norm(ws[f'E{r}'].value) != 'total':
                r += 1
                if r > first + 200:
                    raise ValueError('Zone table has no "Total" row.')
            return first, r
    raise ValueError('Could not find the ZONE table in the template.')


def _copy_style(src, dst):
    dst._style = src._style
    dst.number_format = src.number_format


def _fill_zones(ws, zone_qty, zone_names):
    first, total_row = _find_zone_table(ws)

    # Existing rows: zone -> (region, target F, dispatch target H)
    existing = {}
    for r in range(first, total_row):
        z = ws[f'D{r}'].value
        if z is None:
            continue
        existing[int(z)] = (ws[f'E{r}'].value, ws[f'F{r}'].value, ws[f'H{r}'].value)

    new_zones = set()
    for side_qty in zone_qty.values():
        new_zones |= {z for z in side_qty if z not in existing and z != 100}
    zones = sorted(set(existing) | new_zones)

    # Style template: first data row. Clear the old block + total row first.
    style_row = {col: ws[f'{col}{first}'] for col in 'DEFGHI'}
    styles = {col: (c._style, c.number_format) for col, c in style_row.items()}
    total_styles = {col: (ws[f'{col}{total_row}']._style, ws[f'{col}{total_row}'].number_format)
                    for col in 'DEFGHI'}
    for r in range(first, total_row + 1):
        for col in 'DEFGHI':
            ws[f'{col}{r}'].value = None

    for i, z in enumerate(zones):
        r = first + i
        for col in 'DEFGHI':
            ws[f'{col}{r}']._style, ws[f'{col}{r}'].number_format = styles[col]
        region, target, disp_target = existing.get(
            z, (zone_names.get(z) or ZONE_NAMES.get(z, ''), 0, None))
        ws[f'D{r}'] = z
        ws[f'E{r}'] = region
        ws[f'F{r}'] = target
        # Dispatch target is normally '=F<row>'; re-point it to the (possibly
        # moved) row. A hardcoded target (e.g. 5800 for Hyderabad) is kept.
        if (z not in existing and disp_target is None) or str(disp_target).startswith('=F'):
            disp_target = f'=F{r}'
        ws[f'H{r}'] = disp_target
        for side, col in (('booking', 'G'), ('dispatch', 'I')):
            if side in zone_qty:
                ws[f'{col}{r}'] = float(zone_qty[side].get(z, 0)) or None

    last = first + len(zones) - 1
    t = last + 1
    for col in 'DEFGHI':
        ws[f'{col}{t}']._style, ws[f'{col}{t}'].number_format = total_styles[col]
    ws[f'E{t}'] = 'Total'
    ws[f'F{t}'] = f'=SUM(F{first}:F{last})'
    ws[f'G{t}'] = f'=SUM(G{first}:G{last})'
    ws[f'H{t}'] = f'=F{t}'
    ws[f'I{t}'] = f'=SUM(I{first}:I{last})'
    return sorted(new_zones)


_REF = re.compile(r'\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?')


def _compute_formulas(ws):
    """Evaluate every formula in the sheet (the template only uses SUM,
    SUMPRODUCT, ROUND and + - * /). Returns {coordinate: number}.

    openpyxl saves formulas without results, and Excel's Protected View
    (which every browser download opens in) doesn't recalculate -- so without
    these cached results all total/deviation cells would show up blank.
    """
    formulas = {}
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, ArrayFormula):
                formulas[c.coordinate] = v.text
            elif isinstance(v, str) and v.startswith('='):
                formulas[c.coordinate] = v
    cache = {}

    def cell(coord):
        if coord in cache:
            return cache[coord]
        cache[coord] = 0.0          # guards against a circular reference
        if coord in formulas:
            result = evaluate(formulas[coord])
        else:
            v = ws[coord].value
            result = float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0
        cache[coord] = result
        return result

    def rng(a, b):
        min_col, min_row, max_col, max_row = range_boundaries(f'{a}:{b}')
        return np.array([[cell(f'{get_column_letter(col)}{r}')
                          for col in range(min_col, max_col + 1)]
                         for r in range(min_row, max_row + 1)], dtype=float)

    def to_py(match):
        c1, r1, c2, r2 = match.groups()
        if c2:
            return f'_rng("{c1}{r1}","{c2}{r2}")'
        return f'_cell("{c1}{r1}")'

    env = {
        '_cell': cell, '_rng': rng,
        'SUM': lambda *a: float(sum(np.nansum(x) for x in a)),
        'SUMPRODUCT': lambda *a: float(np.nansum(np.prod(np.broadcast_arrays(*a), axis=0))),
        'ROUND': lambda x, n=0: round(float(x), int(n)),
    }

    def evaluate(text):
        expr = _REF.sub(to_py, text.lstrip('='))
        with np.errstate(divide='ignore', invalid='ignore'):
            try:
                val = eval(expr, {'__builtins__': {}}, env)
            except ZeroDivisionError:
                return float('nan')
        val = float(np.asarray(val).sum()) if np.ndim(val) else float(val)
        return val

    return {coord: cell(coord) for coord in formulas}


def _write_cached_values(xlsx_bytes, values):
    """Put the computed results into the saved file's <v/> slots."""
    zin = zipfile.ZipFile(io.BytesIO(xlsx_bytes))
    out = io.BytesIO()
    pattern = re.compile(r'<c r="([A-Z]+\d+)"([^>]*)>(<f[^>]*>.*?</f>|<f[^>]*/>)(?:<v\s*/>|<v></v>)?(</c>)', re.S)

    def fill(m):
        v = values.get(m.group(1))
        if v is None or not np.isfinite(v):
            return m.group(0)
        attrs = re.sub(r'\s+t="[^"]*"', '', m.group(2))
        return f'<c r="{m.group(1)}"{attrs}>{m.group(3)}<v>{v!r}</v></c>'

    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith('xl/worksheets/sheet'):
                data = pattern.sub(fill, data.decode('utf-8')).encode('utf-8')
            zout.writestr(item, data)
    return out.getvalue()


def fill_template(template_bytes, output_files):
    """output_files: list of bytes (one or two *_output.xlsx files)."""
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
    ws = wb.worksheets[0]

    parsed = {}
    for data in output_files:
        kind, date_col, df = _read_output(data)
        if kind in parsed:
            raise ValueError(f'Two {kind} files were uploaded - need one dispatch '
                             f'and one order-booking output.')
        parsed[kind] = (date_col, df)

    zone_names = {}
    if 'booking' in parsed and 'DESCRIPTION' in parsed['booking'][1].columns:
        bdf = parsed['booking'][1].dropna(subset=['Sales Group', 'DESCRIPTION'])
        zone_names = bdf.groupby('Sales Group')['DESCRIPTION'].agg(
            lambda s: s.value_counts().index[0]).to_dict()
        zone_names = {int(k): v for k, v in zone_names.items()}

    latest = {}
    zone_qty = {}
    for kind, (date_col, df) in parsed.items():
        latest[kind] = _fill_side(ws, kind, df, date_col)
        gcgp = df[df['Special Category'].isin(['GC', 'GP'])].dropna(subset=['Sales Group'])
        zone_qty[kind] = {int(k): v for k, v in
                          gcgp.groupby('Sales Group')['Quantity'].sum().items()}

    # Booking "Total" of own plant / surplus / NCO / arising was a hardcoded 0.
    if 'booking' in parsed:
        ws['D34'] = '=D30+D31+D32+D33'

    # Header: month title, days in month, report day.
    ref = latest.get('dispatch', latest.get('booking'))
    if pd.notna(ref):
        month_name = calendar.month_name[ref.month].upper()
        ws['A1'] = re.sub(r'MONTH OF\s+\w+\s+\d{4}', f'MONTH OF {month_name} {ref.year}',
                          str(ws['A1'].value or ''))
    for kind, col in (('booking', 'F'), ('dispatch', 'I')):
        d = latest.get(kind)
        if d is not None and pd.notna(d):
            ws[f'{col}7'] = calendar.monthrange(d.year, d.month)[1]
            ws[f'{col}9'] = d.day

    added = _fill_zones(ws, zone_qty, zone_names)

    wb.calculation.fullCalcOnLoad = True
    values = _compute_formulas(ws)
    out = io.BytesIO()
    wb.save(out)
    result = _write_cached_values(out.getvalue(), values)

    summary = {k: str(v.date()) for k, v in latest.items() if pd.notna(v)}
    summary['added_zones'] = added
    return result, summary
