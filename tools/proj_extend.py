#!/usr/bin/env python3
"""Add empty rows to the Projections tab's Weekly / biweekly patients table (AJ 11/30: never overwrite a
done patient's row to make room; add rows and keep every row's history).

    python3 -I tools/proj_extend.py MASTER.xlsx 10

The rows go in after the table's last row (the row above "Projected Grafix ..."). Everything below moves
down, and every formula in the workbook that points at the Projections tab is re-pointed: refs below the
table shift, and ranges that end on the table's last row grow to the new last row (the table totals, the
account table's SUMIFs, the dropdown). The new rows are left completely empty, with the last row's
styles: an empty row is skipped by the app build, a half-filled one would end the table. Fill a new row
from a row of the same kind (Alexian WCC rows carry the cap of 8 in the Visits formula): copy that row's
formulas in I and L:P with the row number changed. Recalculate afterwards.
"""
import re
import sys
from copy import copy

import openpyxl
from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import MultiCellRange
from openpyxl.worksheet.formula import ArrayFormula

SHEET = 'Projections'


def main(xlsx, add):
    add = int(add)
    wb = openpyxl.load_workbook(xlsx)
    ws = wb[SHEET]
    top = next((r for r in range(1, ws.max_row + 1)
                if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.startswith('Weekly / biweekly patients')), None)
    tot = next((r for r in range((top or 0) + 1, ws.max_row + 1)
                if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.startswith('Projected Grafix')), None)
    if not top or not tot:
        sys.exit('Projections: table or its total row not found')
    last, new_last = tot - 1, tot - 1 + add
    if ws.merged_cells.ranges and any(m.max_row > last for m in ws.merged_cells.ranges):
        sys.exit('Projections has merged cells below the table; move them by hand first')
    if any(True for _ in ws.conditional_formatting) or ws._charts:
        sys.exit('Projections has conditional formats or charts; this script does not move those')
    ref_re = re.compile(r"^(?:(?P<sheet>'[^']+'|[A-Za-z0-9_]+)!)?(?P<ref>.+)$")
    cell_re = re.compile(r'^(\$?)([A-Z]{1,3})(\$?)(\d+)$')

    def shift(ref):
        parts = ref.split(':')
        if len(parts) > 2:
            return ref
        out = []
        for i, p in enumerate(parts):
            m = cell_re.match(p)
            if not m:
                return ref
            row = int(m.group(4))
            if row > last:
                row += add
            elif len(parts) == 2 and i == 1 and row == last:
                row = new_last
            out.append(f'{m.group(1)}{m.group(2)}{m.group(3)}{row}')
        return ':'.join(out)

    def transform(f, cur):
        tok = Tokenizer(f)
        if '=' + ''.join(t.value for t in tok.items) != f:
            raise ValueError('formula did not round-trip: ' + f[:80])
        changed = False
        for t in tok.items:
            if t.type == Token.OPERAND and t.subtype == Token.RANGE:
                m = ref_re.match(t.value)
                sh, ref = m.group('sheet'), m.group('ref')
                if (sh.strip("'") if sh else cur) != SHEET:
                    continue
                new = shift(ref)
                if new != ref:
                    t.value, changed = (sh + '!' if sh else '') + new, True
        return '=' + ''.join(t.value for t in tok.items), changed

    ncol = ws.max_column
    heights = {r: ws.row_dimensions[r].height for r in range(last + 1, ws.max_row + 1)}
    ws.move_range(f'A{last + 1}:{get_column_letter(ncol)}{ws.max_row}', rows=add, cols=0, translate=False)
    for r in sorted(heights, reverse=True):
        ws.row_dimensions[r + add].height = heights[r]
    for r in range(last + 1, new_last + 1):
        ws.row_dimensions[r].height = ws.row_dimensions[last].height
    n = 0
    for sh in wb.worksheets:
        for row in sh.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, ArrayFormula):
                    new, ch = transform(v.text, sh.title)
                    if ch:
                        c.value, n = ArrayFormula(ref=v.ref, text=new), n + 1
                elif isinstance(v, str) and v.startswith('='):
                    new, ch = transform(v, sh.title)
                    if ch:
                        c.value, n = new, n + 1
    grow = lambda rng: re.sub(rf'(\$?[A-Z]+\$?){last}\b', lambda m: f'{m.group(1)}{new_last}', rng)
    for dv in ws.data_validations.dataValidation:
        dv.sqref = MultiCellRange(grow(str(dv.sqref)))
    for r in range(last + 1, new_last + 1):
        for col in range(1, ncol + 1):
            s, d = ws.cell(last, col), ws.cell(r, col)
            d.value = None
            d.font, d.alignment, d.border = copy(s.font), copy(s.alignment), copy(s.border)
            d.number_format, d.fill, d.protection = s.number_format, copy(s.fill), copy(s.protection)
    wb.save(xlsx)
    print(f'{SHEET}: patient rows {top + 2}-{last} -> {top + 2}-{new_last} ({add} empty rows at {last + 1}-{new_last}); '
          f'total row now {tot + add}; {n} formulas re-pointed. Recalculate next.')


if __name__ == '__main__':
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
