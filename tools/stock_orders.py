"""Stock on order lands the day after the order (AJ 12/4).

AJ 12/4: "When an order is placed, assume that the grafts are delivered the following day and count them into
inventory." So an order is "on order" only on the day it is placed; from the next day its units are on the shelf,
until a shelf count dated on or after that day says otherwise (the count wins).

Usage:  python3 -I tools/stock_orders.py MASTER.xlsx [--today=YYYY-MM-DD] [--dry]
Run it in step 4 of the refresh, before the recalc. It prints one line per order and saves the workbook when it
changed anything (recalc afterwards). What it does in each place the tracker keeps stock:

1. Unit shelves, one row per unit (St Alexius Stock, Good Sam OR Stock, GlenOaks OR Stock, Elmhurst OR Stock,
   Alexian Ambulatory Stock): a row whose Status starts "Incoming" and names its order date ("ordered 11/21") becomes
   "On shelf" from the day after. Lot and SN stay "TBD" until a count or a case sheet gives them, Counted is cleared
   (it was not counted) and the last column says "Assumed delivered m/d ...". A case that uses a unit that is not on
   the list takes the place of one TBD row of that size. An Incoming row with no order date is printed as NO DATE
   and left alone: give it one.
   The count wins: when the tab has a count (the newest Counted date of its On shelf rows) on or after the delivery
   day, the row was not on that count, so it stays Incoming and is printed as CHECK for AJ.

2. Alexian WCC (Stock tab): nothing to do here. Column U is the quantity on order and column V its order date;
   the tab's own formulas (column W, "Delivered (assumed)") move U into On hand the day after V. This script only
   prints those orders, and flags a U with no date in V.

3. Typed counts (Projections: the clinic stock table's "Units in stock (now)" and the OASIS table's "On hand" when
   it is a typed number): a row whose note starts "On order: N ... ordered m/d" gets N added to its count from the
   day after, and the note then starts "Delivered m/d (assumed): N ...". Write the note that way when an order is
   filed on the day it is placed; an order filed a day or more later is simply added to the count when it is filed.

Never changes a sale, a price or a patient. Stock is not sales.
"""
import copy
import datetime as dt
import re
import sys

UNIT_TABS = ['St Alexius Stock', 'Good Sam OR Stock', 'GlenOaks OR Stock', 'Elmhurst OR Stock', 'Alexian Ambulatory Stock', 'Suburban Stock']
RULE = 'AJ 12/4: on the shelf the day after the order'


def order_date(text, today):
    """The order date in 'ordered 11/21' / 'ordered 11/21/26' / 'ordered 2026-11-21', or None."""
    t = str(text or '')
    m = re.search(r'ordered\s+(\d{4})-(\d{2})-(\d{2})', t, re.I)
    if m:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.search(r'ordered\s+(?:[A-Z][a-z]{2}\s+)?(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?', t, re.I)
    if not m:
        return None
    y = int(m.group(3)) if m.group(3) else today.year
    y += 2000 if y < 100 else 0
    try:
        d = dt.date(y, int(m.group(1)), int(m.group(2)))
    except ValueError:
        return None
    if not m.group(3) and d > today + dt.timedelta(days=31):      # "ordered 12/30" read in January
        d = d.replace(year=y - 1)
    return d


def delivered(text, today):
    """True when the order named in the text has landed (the day after the order, AJ 12/4)."""
    d = order_date(text, today)
    return bool(d) and d + dt.timedelta(days=1) <= today


def md(d):
    return f'{d.month}/{d.day}'


def as_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


def unit_tabs(wb, today, out):
    changed = 0
    for name in UNIT_TABS:
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        hdr = {str(ws.cell(4, c).value).strip(): c for c in range(1, ws.max_column + 1) if ws.cell(4, c).value not in (None, '')}
        if 'Status' not in hdr:
            continue
        cs, cl, cn, cc = hdr['Status'], hdr.get('Lot'), hdr.get('SN'), hdr.get('Counted')
        cnote = hdr.get('Source') or hdr.get('Note')
        if not cnote:                                    # a tab with no note column yet gets one, so the build can read it
            cnote = max(hdr.values()) + 1
            ws.cell(4, cnote).value = 'Note'
            ws.cell(4, cnote)._style = copy.copy(ws.cell(4, cnote - 1)._style)
        rows = []
        for r in range(5, ws.max_row + 1):
            if ws.cell(r, 1).value in (None, ''):
                break
            rows.append(r)
        counted = max((as_date(ws.cell(r, cc).value) for r in rows
                       if cc and str(ws.cell(r, cs).value or '').strip() == 'On shelf' and as_date(ws.cell(r, cc).value)), default=None)
        for r in rows:
            st = str(ws.cell(r, cs).value or '')
            if not st.lower().startswith('incoming'):
                continue
            what = f"{name}: {ws.cell(r, 1).value} {ws.cell(r, 2).value} (row {r})"
            note = str(ws.cell(r, cnote).value or '')
            od = order_date(st, today) or order_date(note, today)
            if not od:
                out.append(f'NO DATE  {what}: "{st}" has no order date; add "ordered m/d" to its Status')
                continue
            land = od + dt.timedelta(days=1)
            if land > today:
                out.append(f'ON ORDER {what}: ordered {md(od)}, on the shelf from {md(land)}')
                continue
            if counted and counted >= land:
                out.append(f'CHECK    {what}: ordered {md(od)} but not on the {md(counted)} count; left Incoming, ask AJ')
                continue
            ws.cell(r, cs).value = 'On shelf'
            for c in (cl, cn):
                if c and ws.cell(r, c).value in (None, ''):
                    ws.cell(r, c).value = 'TBD'
            if cc:
                ws.cell(r, cc).value = None
            ws.cell(r, cnote).value = (f'Assumed delivered {md(land)}: ordered {md(od)} ({RULE}). Lot/SN at the next count or case sheet. '
                                       f'Was "{st}"' + (f' | {note}' if note else ''))
            out.append(f'LANDED   {what}: ordered {md(od)}, counted on the shelf from {md(land)}')
            changed += 1
    return changed


def alexian_tab(wb, today, out):
    if 'Stock' not in wb.sheetnames:
        return
    ws = wb['Stock']
    hr = next((r for r in range(1, 40) if ws.cell(r, 1).value == 'Product' and ws.cell(r, 5).value == 'On hand'), None)
    if not hr:
        return
    hdr = {str(ws.cell(hr, c).value or '').strip(): c for c in range(1, ws.max_column + 1)}
    cu, cv = hdr.get('On order'), hdr.get('Ordered')
    if not cu:
        return
    for r in range(hr + 1, hr + 40):
        a = ws.cell(r, 1).value
        if a in (None, '') or str(a).strip().endswith('total'):
            break
        n = ws.cell(r, cu).value
        if not isinstance(n, (int, float)) or n <= 0:
            continue
        what = f'Alexian WCC: {a} {ws.cell(r, 2).value}'
        od = as_date(ws.cell(r, cv).value) if cv else None
        if not od:
            out.append(f'NO DATE  {what}: {n:g} on order with no order date in the Ordered column')
        elif od + dt.timedelta(days=1) <= today:
            out.append(f'LANDED   {what}: {n:g} ordered {md(od)}, in On hand since {md(od + dt.timedelta(days=1))} (list the lot at the next count, then clear On order / Ordered)')
        else:
            out.append(f'ON ORDER {what}: {n:g} ordered {md(od)}, on the shelf from {md(od + dt.timedelta(days=1))}')


def typed_counts(wb, today, out):
    if 'Projections' not in wb.sheetnames:
        return 0
    ws = wb['Projections']
    changed = 0
    for r in range(1, ws.max_row + 1):
        heads = {str(ws.cell(r, c).value or '').strip(): c for c in range(1, 20)}
        col = heads.get('Units in stock (now)') or (heads.get('On hand') if 'Sheets / box' in heads else None)
        cnote = heads.get('Note') or heads.get('Basis')
        if not (col and cnote and heads.get('Account')):
            continue
        rr = r + 1
        while ws.cell(rr, 1).value not in (None, '') and ws.cell(rr, 4).value not in (None, ''):
            note = str(ws.cell(rr, cnote).value or '')
            m = re.match(r'\s*On order:\s*(\d+)', note)
            cur = ws.cell(rr, col).value
            if m:
                what = f'{ws.cell(rr, 1).value}: {ws.cell(rr, 4).value} {ws.cell(rr, 5).value} (Projections row {rr})'
                n = int(m.group(1))
                od = order_date(note.split('|')[0], today)
                if not od:
                    out.append(f'NO DATE  {what}: "On order: {n}" has no "ordered m/d"')
                elif not isinstance(cur, (int, float)):
                    out.append(f'CHECK    {what}: the count is a formula, add the {n} by hand')
                elif od + dt.timedelta(days=1) <= today:
                    land = od + dt.timedelta(days=1)
                    ws.cell(rr, col).value = cur + n
                    ws.cell(rr, cnote).value = re.sub(r'^\s*On order:\s*', f'Delivered {md(land)} (assumed, {RULE}), count {cur:g} -> {cur + n:g}: ', note, count=1)
                    out.append(f'LANDED   {what}: {n} ordered {md(od)}, count {cur:g} -> {cur + n:g}')
                    changed += 1
                else:
                    out.append(f'ON ORDER {what}: {n} ordered {md(od)}, counted from {md(od + dt.timedelta(days=1))}')
            rr += 1
    return changed


def main():
    import openpyxl
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    opts = dict((a[2:].split('=', 1) + [''])[:2] for a in sys.argv[1:] if a.startswith('--'))
    if len(args) != 1:
        sys.exit(__doc__)
    if opts.get('today'):
        today = dt.date.fromisoformat(opts['today'])
    else:
        try:
            from zoneinfo import ZoneInfo
            today = dt.datetime.now(ZoneInfo('America/Chicago')).date()
        except Exception:
            today = dt.date.today()
    wb = openpyxl.load_workbook(args[0])
    out = []
    changed = unit_tabs(wb, today, out)
    alexian_tab(wb, today, out)
    changed += typed_counts(wb, today, out)
    print(f'STOCK ORDERS as of {today.isoformat()}: ' + ('none on file' if not out else f'{len(out)} line(s)'))
    for line in out:
        print('  ' + line)
    if changed and 'dry' not in opts:
        wb.save(args[0])
        print(f'saved {changed} change(s): recalc the workbook now')


if __name__ == '__main__':
    main()
