#!/usr/bin/env python3
"""Keep the master tracker's hidden Pieces tab in step with the month tabs: one row per graft sold.

    python3 -I tools/pieces.py MASTER.xlsx [--dry]

The month tabs hold one row per case, and a case can mix sizes ("5 x 5 (x1), 16mm disc (x2)") or GRAFIX and STRAVIX. The
Analytics tables "By product line" and "Graft size mix" and the Projections line "incl. current Stravix" need the grafts
one by one, so they read the Pieces tab. It used to be typed by hand and was not filled completely from November on (found
12/29/26: STRAVIX read $146,036.70 when the month tabs held about $45,000 more). Now every refresh runs this before the
recalculation (tools/cw_refresh.py).

A case (tab, date, initials, location) whose pieces already add up to its rows, in the same sizes, is left as it is. Any
other case's pieces are written again from its rows: the grafts from the size text, the price from the row (shared
equally when it is one size, else from that account's own prices, which must add up to the row to the cent), the lot / SN by
the size its serial starts with. Pieces with no case left are removed. A row without a price (stock already sold to the
clinic) and OASIS and VERSAJET rows have no pieces. A row it cannot split prints a CHECK line and is left out, and then
Analytics says so beside the tables. It changes the Pieces tab only (and one Analytics count rule, once), never a month tab.
"""
import collections
import copy
import datetime as dt
import re
import sys

import openpyxl

SN = {'16': '16mm disc', '15': '1.5 x 2', '23': '2 x 3', '33': '3 x 3', '34': '3 x 4', '55': '5 x 5', '22': '2 x 2', '24': '2 x 4', '36': '3 x 6'}
TISSUE = re.compile(r'(Grafix|Stravix)', re.I)


def day(v):
    return v.date().isoformat() if isinstance(v, dt.datetime) else v.isoformat() if isinstance(v, dt.date) else str(v or '')


def split_list(v):
    return [x.strip() for x in re.split(r'[,;\n]', str(v if v is not None else '')) if x.strip()]


def lots_of(lot, sn, joined):
    """[LOT_SN] of a row's own grafts; none when its lots and serials can't be paired."""
    got = re.findall(r'[A-Z]{2,4}-\d{5,7}_\d{4,6}', joined) if isinstance(joined, str) and not joined.startswith('=') else []
    a, b = split_list(lot), split_list(sn)
    if len(got) > max(len(a), len(b)):        # every piece of the case typed into the Lot/SN column
        return got
    if a and len(a) in (1, len(b)):
        return [f'{x}_{y}' for x, y in zip(a * len(b) if len(a) == 1 else a, b)]
    return got


def parts_of(product, size):
    """[(product, size, count or None)] from a row's Product and Size text."""
    prods = [p.strip() for p in product.split('+')]
    out, cur = [], prods[0]
    for bit in re.split(r'\s*[,+]\s*', size):
        m = re.fullmatch(r'(?:(Grafix|Stravix)\s+)?(16mm disc|\d(?:\.\d)? x \d)(?:\s*\((?:x(\d+)|[a-z ]+)\))?', bit.strip())
        if not m:
            return None
        if m.group(1):
            cur = next((p for p in prods if p.lower().startswith(m.group(1).lower())), None)
            if not cur:
                return None
        out.append((cur, m.group(2), int(m.group(3)) if m.group(3) else None))
    return out


def month_rows(wb):
    for name in wb.sheetnames:
        ws = wb[name]
        if str(ws['A6'].value or '').strip() != 'Application Log' or str(ws['A7'].value or '').strip() != 'Application Date':
            continue
        H = {str(c.value).strip(): c.column for q in (7, 8) for c in ws[q] if isinstance(c.value, str) and not c.value.startswith('=')}
        for r in range(9, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if isinstance(a, str) and re.search(r'number of graft cases|^TOTAL$', a.strip()):
                break
            g = lambda k: ws.cell(r, H[k]).value
            prod = str(g('Product') or '').strip()
            if TISSUE.match(prod):
                yield {'tab': name, 'row': r, 'date': a, 'ini': g('Initials') or None, 'loc': g('Location'), 'sur': g('Surgeon'), 'prod': prod,
                       'size': str(g('Size (cm)') or '').strip(), 'price': g('Price'), 'po': g('PO Number'),
                       'lots': lots_of(g('Lot'), g('Unit (SN)'), getattr(g('Lot/SN'), 'text', g('Lot/SN')))}


def fix_not_recorded(wb):
    """Analytics, By surgeon, "Not recorded": LibreOffice counts these conditions short (49 where 55 rows have
    no surgeon, found 1/1/27), so each row is tested by itself. Done once; True when it changed."""
    ws = wb['Analytics']
    for r in range(1, ws.max_row + 1):
        f = ws.cell(r, 3).value
        if str(ws.cell(r, 1).value or '').startswith('Not recorded') and isinstance(f, str):
            new = re.sub(r'COUNTIFS\(([^(),]+),"",([^(),]+),"<>",([^(),]+),"<>OASIS\*",\3,"<>"\)',
                         r'SUMPRODUCT((\1="")*(\2<>"")*(\3<>"")*(LEFT(\3,5)<>"OASIS"))', f)
            ws.cell(r, 3).value = new
            return new != f
    return False


def main(path, dry=False):
    wb = openpyxl.load_workbook(path)
    ws = wb['Pieces']
    want = ['Tab', 'Date', 'Initials', 'Location', 'Surgeon', 'Product', 'Size', 'Lot/SN', 'Unit price', 'PO']
    if [c.value for c in ws[1]][:10] != want:
        sys.exit('STOP: the Pieces tab has other columns than expected')
    key = lambda tab, d, ini, loc: (tab, day(d), ini or '', loc or '')
    rows, old, order = collections.OrderedDict(), collections.defaultdict(list), []
    for c in month_rows(wb):
        if c['price'] in (None, '', 0):
            continue
        if not isinstance(c['price'], (int, float)):
            print(f"CHECK {c['tab']} row {c['row']}: the price is not a number")
            continue
        rows.setdefault(key(c['tab'], c['date'], c['ini'], c['loc']), []).append(c)
    for r in range(2, ws.max_row + 1):
        v = [ws.cell(r, k).value for k in range(1, 11)]
        if v[0]:
            k = key(*v[:4])
            order += [k] if k not in old else []
            old[k].append(v)
    # the account's own price for a size: what its single-size rows and its pieces on file say, the most frequent first
    seen = collections.defaultdict(collections.Counter)
    for k, vs in old.items():
        for v in vs:
            seen[v[3], v[5], v[6]][round(float(v[8] or 0), 2)] += 1
    for cs in rows.values():
        for c in cs:
            p = parts_of(c['prod'], c['size'])
            if p and len(p) == 1 and not p[0][2] and len(c['lots']) < 2:
                seen[c['loc'], p[0][0], p[0][1]][round(c['price'], 2)] += 1

    def make(c):
        p = parts_of(c['prod'], c['size'])
        if not p:
            return f"size text not understood: {c['prod']} / {c['size']}"
        if len(p) == 1:
            n = p[0][2] or len(c['lots']) or 1
            one = round(c['price'] / n, 2)
            usual = seen[c['loc'], p[0][0], p[0][1]]
            if n == 1 and usual and one not in usual:      # one size, no count in the text: the price says how many
                n = next((k for k in range(2, 21) if round(one / k, 2) in usual), 1)
            units = [(p[0][0], p[0][1], round(c['price'] / n, 2))] * n
        else:
            units = []
            for prod, size, n in p:
                usual = seen[c['loc'], prod, size].most_common(1)
                if not usual:
                    return f'no {prod} {size} price on file for this account'
                units += [(prod, size, usual[0][0])] * (n or 1)
        if abs(sum(u[2] for u in units) - c['price']) > .01:
            return f"the grafts add to {sum(u[2] for u in units):,.2f}, the row says {c['price']:,.2f}"
        left, out = list(c['lots']), []
        for prod, size, price in units:
            lot = next((x for x in left if SN.get(x.split('_')[1][:2]) == size), None)
            if lot:
                left.remove(lot)
            out.append([c['tab'], c['date'], c['ini'], c['loc'], c['sur'], prod, size, lot, price, c['po']])
        return out

    new, made, kept, bad = {}, [], 0, 0
    for k, cs in rows.items():
        ps = [parts_of(c['prod'], c['size']) or [] for c in cs]
        same = abs(sum(c['price'] for c in cs) - sum(v[8] or 0 for v in old.get(k, []))) < .01 and \
            {x[:2] for p in ps for x in p} == {(v[5], v[6]) for v in old.get(k, [])}
        if same:
            new[k] = old[k]
            kept += 1
            continue
        new[k] = []
        for c in cs:
            got = make(c)
            if isinstance(got, str):
                bad += 1
                print(f"CHECK {c['tab']} row {c['row']} ({c['ini'] or 'no initials'}, {c['loc']}): {got}")
            else:
                new[k] += got
        made.append(k)
    gone = [k for k in order if k not in rows]
    for k in gone:
        print(f"REMOVED {k[0]} {k[1]} {k[2] or 'no initials'} {k[3]}: {len(old[k])} piece(s), no such case on the tab")
    lines = [v for k in order if k in new for v in new[k]] + [v for k in rows if k not in old for v in new[k]]
    lines.sort(key=lambda v: wb.sheetnames.index(v[0]))             # stable: the order inside a tab stays
    print(f"PIECES {len(lines)} grafts, ${sum(v[8] or 0 for v in lines):,.2f}: {kept} cases kept, {len(made)} written from their rows, {len(gone)} removed, {bad} to check")
    if len(lines) > 1990:
        sys.exit('STOP: more pieces than the Analytics formulas read (row 2000)')
    fixed = fix_not_recorded(wb)
    if fixed:
        print('FIXED Analytics, By surgeon, Not recorded: the count rule')
    if dry or not (made or gone or fixed):
        return
    if not (made or gone):
        wb.save(path)
        return
    fmt = [(c.number_format, copy.copy(c.font), copy.copy(c.alignment), copy.copy(c.border)) for c in ws[2][:10]]
    top = ws.max_row
    for i, v in enumerate(lines, 2):
        for j, x in enumerate(v, 1):
            cell = ws.cell(i, j)
            cell.value = x
            cell.number_format, cell.font, cell.alignment, cell.border = fmt[j - 1]
    for r in range(len(lines) + 2, top + 1):
        for j in range(1, 11):
            ws.cell(r, j).value = None
    wb.save(path)


if __name__ == '__main__':
    a = [x for x in sys.argv[1:] if x != '--dry']
    if len(a) != 1:
        sys.exit(__doc__)
    main(a[0], '--dry' in sys.argv)
