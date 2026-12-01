#!/usr/bin/env python3
"""Add a new patient to the tracker's Projections sheet (Potential new starts section).

AJ 11/5: every new patient that comes in with a graft size goes into projections, whatever its category
(Pending included), from the run that adds the patient: a Chi West `newpatient` tap, the Patients app's
"+ New patient", a new patient AJ mentions, or a repo inbox/new-patients file. A new patient with no size
stays out until a size is given. Upside only, like every potential new start, unless AJ gives a downside
(--down-size/--down-price). Skip it if the patient already has a row (same account + initials) anywhere
on the sheet.

    python3 -I tools/proj_newstart.py MASTER.xlsx --acct "Advocate Good Samaritan Hospital" --prov "Dr. Ayesh" \
        --ini Z.G. --product GRAFIX --size 16mm --freq Biweekly --start 2026-11-19 --status pending --note "..." \
        [--price 425.5] [--units 1] [--down-size S --down-price P] [--stock-status Starting]

--start is the first visit (YYYY-MM-DD); with no date the row counts 0 visits until one is set.
--freq is Weekly, Biweekly or Once. --price defaults to the account's price for that size from the sheet's
"Downside lookups" table, then from other rows on the sheet; the script stops if it finds none.

For an Alexian Brothers Wound Center patient it also adds a row to the Stock sheet's "Patients using the WCC
stock" list (the Alexian WCC shelf and its reorder math): status Pending for a pending patient, Starting for an
approved one with a first visit (so its weekly use counts toward the next order), Approved without one
(--stock-status overrides).

It fills the first blank row of its section (rows are left blank when a new start moves to the Weekly / biweekly
table) and, when none is free, inserts a row at the end of the section, re-points every formula in the workbook that refers to rows
below it, widens the section's sums, SUMIFs, formatting and dropdowns to take the new row, and copies the
row formulas from the nearest filled row. Recalculate the Excel afterwards (the xlsx skill's recalc.py), then build as
usual.
"""
import argparse
import datetime as dt
import re
import sys

import openpyxl
from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.formula.translate import Translator

SHEET = 'Projections'
REF = re.compile(r'^(\$?)([A-Z]{1,3})(\$?)(\d+)$')
PRODUCT = {'GRAFIX': 'Grafix PL Prime', 'GRAFIX PRIME': 'Grafix PL Prime', 'GRAFIX PL': 'Grafix PL Prime',
           'OASIS WOUND': 'OASIS Wound Matrix', 'OASIS WOUND MATRIX': 'OASIS Wound Matrix', 'OASIS ULTRA': 'OASIS Ultra',
           'OASIS BURN': 'OASIS Burn Matrix', 'OASIS BURN MATRIX': 'OASIS Burn Matrix', 'STRAVIX': 'Stravix PL'}


def norm_size(s):
    s = str(s or '').strip()
    if re.fullmatch(r'16\s*mm', s, re.I):
        return '16mm disc'
    m = re.fullmatch(r'(\d+(?:\.\d+)?)\s*[xX×]\s*(\d+(?:\.\d+)?)', s)
    return f'{m[1]} x {m[2]}' if m else s


def find_row(ws, pred):
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and pred(v.strip()):
            return r
    return None


def shift_ref(ref, at, n, grow_from):
    """One range/cell reference without a sheet name. Rows >= at move down n; a range that starts inside the
    section (grow_from up to the insert point) and ends inside it grows to the section's new last row, so the
    total and the per-account SUMIFs take the new rows (some of those ranges stopped short of the last row)."""
    parts = ref.split(':')
    m = [REF.match(p) for p in parts]
    if not all(m):
        return ref
    rows = [int(x[4]) for x in m]
    new = [r + n if r >= at else r for r in rows]
    if len(rows) == 2 and grow_from <= rows[0] < at and rows[0] < rows[1] < at:
        new[1] = at - 1 + n
    return ':'.join(f'{x[1]}{x[2]}{x[3]}{r}' for x, r in zip(m, new))


def shift_formula(f, at, n, grow_from, same_sheet, sheet=SHEET):
    tok = Tokenizer(f)
    changed = False
    for t in tok.items:
        if t.type != Token.OPERAND or t.subtype != Token.RANGE:
            continue
        v = t.value
        if '!' in v:
            sh, ref = v.rsplit('!', 1)
            if sh.strip("'") != sheet:
                continue
            nv = sh + '!' + shift_ref(ref, at, n, grow_from)
        elif same_sheet:
            nv = shift_ref(v, at, n, grow_from)
        else:
            continue
        if nv != v:
            t.value, changed = nv, True
    return tok.render() if changed else f


def insert_rows(wb, at, n, grow_from, sheet=SHEET):
    ws = wb[sheet]
    for other in wb.worksheets:
        for row in other.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith('='):
                    c.value = shift_formula(c.value, at, n, grow_from, other is ws, sheet)
    from openpyxl.formatting.formatting import ConditionalFormattingList
    old_cf, ws.conditional_formatting = ws.conditional_formatting, ConditionalFormattingList()
    for cf in old_cf:
        rng = ' '.join(shift_ref(str(cr), at, n, grow_from) for cr in cf.sqref.ranges)
        for rule in cf.rules:
            ws.conditional_formatting.add(rng, rule)
    heights = {r: d.height for r, d in ws.row_dimensions.items() if r >= at and d.height}
    ws.insert_rows(at, n)
    for r in sorted(heights, reverse=True):
        ws.row_dimensions[r + n].height = heights[r]
        ws.row_dimensions[r].height = None
    for dv in ws.data_validations.dataValidation:
        dv.sqref = openpyxl.worksheet.cell_range.MultiCellRange(
            ' '.join(shift_ref(str(cr), at, n, grow_from) for cr in dv.sqref.ranges))
    assert not any(m.max_row >= at for m in ws.merged_cells.ranges), 'merged cells below the insert point'


def price_for(ws, acct, size, lookup_rows):
    for r in lookup_rows:
        if ws.cell(r, 1).value == acct and ws.cell(r, 2).value == size and isinstance(ws.cell(r, 3).value, (int, float)):
            return ws.cell(r, 3).value
    for r in range(40, ws.max_row + 1):  # any patient row at the same account and size
        if ws.cell(r, 1).value == acct and ws.cell(r, 5).value == size and isinstance(ws.cell(r, 11).value, (int, float)):
            return ws.cell(r, 11).value
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('xlsx')
    for k in ('acct', 'prov', 'ini', 'product', 'size', 'freq', 'start', 'note', 'down_size', 'status', 'stock_status'):
        ap.add_argument('--' + k.replace('_', '-'), default='')
    ap.add_argument('--price', type=float)
    ap.add_argument('--down-price', type=float)
    ap.add_argument('--units', type=float, default=1)
    a = ap.parse_args()
    if not (a.acct and a.ini and a.size):
        sys.exit('--acct, --ini and --size are required (no size: the patient stays out of projections)')
    wb = openpyxl.load_workbook(a.xlsx)
    ws = wb[SHEET]
    ini = a.ini if '.' in a.ini else '.'.join(a.ini.upper()) + '.'
    for r in range(40, ws.max_row + 1):
        if ws.cell(r, 1).value == a.acct and str(ws.cell(r, 3).value or '').replace('.', '') == ini.replace('.', ''):
            sys.exit(f'{ini} at {a.acct} already has a row ({SHEET} row {r}); nothing added')
    t = find_row(ws, lambda v: v.startswith('Potential new starts ('))
    total = find_row(ws, lambda v: v == 'Potential new starts')
    assert t and total and total > t + 2, 'Potential new starts section not found'
    size = norm_size(a.size)
    lk = find_row(ws, lambda v: v == 'Downside lookups')
    price = a.price if a.price is not None else price_for(ws, a.acct, size, range(lk + 2, lk + 40) if lk else [])
    if price is None:
        sys.exit(f'no price on the sheet for {size} at {a.acct}: pass --price')
    # Rows are left blank when a new start moves to the Weekly / biweekly table (AJ 11/30): reuse the first blank
    # row, and only insert one when the section is full. Formulas and styles come from the nearest filled row.
    isf = lambda r: isinstance(ws.cell(r, 9).value, str) and ws.cell(r, 9).value.startswith('=IF(G')
    filled = [r for r in range(t + 2, total) if ws.cell(r, 1).value not in (None, '') and isf(r)]
    assert filled, 'no filled row in Potential new starts to copy the formulas from'
    blank = [r for r in range(t + 2, total) if all(ws.cell(r, c).value in (None, '') for c in range(1, 18))]
    if blank:
        at = blank[0]
    else:
        at = total
        insert_rows(wb, at, 1, t + 2)
    prev = min(filled, key=lambda r: (abs(r - at), r))
    for col in range(1, 18):
        src = ws.cell(prev, col)
        dst = ws.cell(at, col)
        dst._style = src._style
        dst.value = None
    f = lambda col: Translator(ws.cell(prev, col).value, f'{ws.cell(prev, col).column_letter}{prev}').translate_formula(
        f'{ws.cell(at, col).column_letter}{at}')
    start = dt.datetime.fromisoformat(a.start) if a.start else None
    prod = PRODUCT.get(a.product.strip().upper(), a.product.strip() or 'Grafix PL Prime')
    vals = {1: a.acct, 2: a.prov, 3: ini, 4: prod, 5: size, 6: a.freq or 'Weekly', 7: start, 8: 0,
            9: f(9), 10: a.units, 11: price, 12: f(12), 14: 0, 17: a.note}
    if a.down_size and a.down_price is not None:
        vals.update({13: norm_size(a.down_size), 15: a.down_price,
                     16: f'=IF(O{at}="",0,MAX(0,I{at}*J{at}-N{at})*O{at})'})
    else:
        # AJ 11/30: with no downside size given, the downside is the same size starting two weeks later
        vis = vals[9][len(f'=IF(G{at}="",0,'):-1].replace(f'G{at}', f'(G{at}+14)') if str(vals[9]).startswith(f'=IF(G{at}="",0,') else None
        vals[16] = f'=IF(OR(G{at}="",K{at}=""),0,MAX(0,({vis})*J{at}-N{at})*K{at})' if vis else 0
    for col, v in vals.items():
        ws.cell(at, col).value = v
    print(f'{SHEET} row {at}: {ini} {a.acct} {prod} {size} {a.freq} from {a.start or "TBD"} at ${price:,.2f} '
          f'({"downside " + norm_size(a.down_size) if a.down_size else "upside only"})')
    if a.acct == 'Alexian Brothers Wound Center' and 'Stock' in wb.sheetnames:
        stock_row(wb, a, ini, prod, size)
    wb.save(a.xlsx)
    print('saved; recalc before building')


def stock_row(wb, a, ini, prod, size):
    """The Alexian WCC shelf's patient list (Stock sheet, "Patients using the WCC stock")."""
    ws = wb['Stock']
    t = find_row(ws, lambda v: v == 'Patients using the WCC stock')
    end = find_row(ws, lambda v: v.startswith('OASIS boxes on the shelf'))
    if not (t and end and end > t + 2):
        print('Stock: patient list not found; add the patient there by hand')
        return
    for r in range(t + 2, end):
        if str(ws.cell(r, 4).value or '').replace('.', '') == ini.replace('.', '') and ws.cell(r, 7).value != 'Done':
            print(f'Stock row {r}: {ini} already listed; nothing added')
            return
    prev = end - 1
    while prev > t + 2 and ws.cell(prev, 1).value in (None, ''):
        prev -= 1
    at = prev + 1
    if at == end:  # no blank row left in the list: insert one
        insert_rows(wb, at, 1, t + 2, 'Stock')
    for col in range(1, 10):
        ws.cell(at, col)._style = ws.cell(prev, col)._style
    st = a.stock_status or {'pending': 'Pending', 'approved': 'Starting' if a.start else 'Approved',
                            'active': 'Active'}.get(a.status.lower(), 'Pending')
    h = ws.cell(prev, 8).value
    vals = {1: prod if prod in ('Grafix PL Prime', 'OASIS Wound Matrix', 'OASIS Burn Matrix') else prod, 2: size, 3: a.prov, 4: ini,
            5: a.freq or 'Weekly', 6: a.units, 7: st,
            8: Translator(h, f'H{prev}').translate_formula(f'H{at}') if isinstance(h, str) and h.startswith('=') else 0,
            9: a.note}
    for col, v in vals.items():
        ws.cell(at, col).value = v
    print(f'Stock row {at}: {ini} {prod} {size} {a.freq} {st}')


if __name__ == '__main__':
    main()
