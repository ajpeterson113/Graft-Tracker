#!/usr/bin/env python3
"""The tracker as records, and the Excel as something made from them (AJ 12/29: "I want to have Claude store the data
instead of having to house it in excel and update the excel file every time").

The records are plain JSON documents, one file each, in a STORE folder (and, after the switch, the same documents in Chi
West's db under the same collection names):

    trk_cases/<id>          one case: a row of a month tab (every column by its heading, the color flags, the case sheet link)
    trk_tables/<table>      the rows of one table: projection patients, clinic stock, new starts, each shelf, prices ...
    trk_entries/<tab>       what is typed outside the tables, by cell: targets, period dates, SFDC year to date, headings, notes
    trk_rules/<tab>         the rules: every calculation, once for a table's column and by cell elsewhere
    trk_form/form-N         the blank form (formats, widths, charts), no figures and no patients

    python3 -I tools/tracker_store.py split BOOK.xlsx STORE
        first time: turns the whole tracker into records
    python3 -I tools/tracker_store.py build STORE BOOK.xlsx [--today YYYY-MM-DD]
        makes the tracker Excel from the records, every calculation worked out by tools/tracker_math.py (no LibreOffice).
        All the older scripts read that file as they always did; it is a working copy and is thrown away.
    python3 -I tools/tracker_store.py save STORE BOOK.xlsx [--by "who"] [--dry]
        after filing in that working copy: writes only the records that changed, prints each change (was, now) and keeps them
        in STORE/trk_log. A row that left the tracker is kept as a record marked `gone`; nothing is deleted.
    python3 -I tools/tracker_store.py same A.xlsx B.xlsx
        compares two books cell by cell: entries, rules, results, formats, colors, links, widths, charts, lists. Exit 2 if any differ.

Dates are written "@2026-12-31" so they can't be mistaken for text. In a rule, {0} is the row it stands on and {-1} the one above.
Initials only, as in the tracker. STORE never goes in the repo.
"""
import base64
import collections
import datetime as dt
import difflib
import io
import json
import os
import re
import sys
import zipfile
from xml.sax.saxutils import escape

import openpyxl
from openpyxl.styles import Color, PatternFill
from openpyxl.utils import column_index_from_string as colnum, get_column_letter as letter
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.hyperlink import Hyperlink

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import graft_app  # noqa: E402
import tracker_math  # noqa: E402

COLLS = ('trk_cases', 'trk_tables', 'trk_entries', 'trk_rules', 'trk_form')
PIECE = 180_000


def stop(m):
    sys.exit('STOP: ' + m)


# ------------------------------------------------------------ values and rules as text
def enc(v):
    if isinstance(v, dt.datetime):
        return '@' + (v.date().isoformat() if v.time() == dt.time() else v.isoformat())
    if isinstance(v, dt.date):
        return '@' + v.isoformat()
    if isinstance(v, str):
        return '@' + v if v.startswith('@') else v
    if v is None or isinstance(v, (int, float, bool)):
        return v
    stop(f'a value it cannot store: {v!r}')


def dec(v):
    if isinstance(v, str) and v.startswith('@'):
        if v.startswith('@@'):
            return v[1:]
        return dt.datetime.fromisoformat(v[1:])
    return v


REF = re.compile(r'''("(?:[^"]|"")*"|'(?:[^']|'')+'!)|(\$?[A-Z]{1,3})(\d+)(?![\d(\w!])''')


def shift_out(f, r):
    """A1 rule -> the same rule for any row: a row number with no $ becomes its distance from row r."""
    if '{' in f:
        stop('a rule with { in it')
    return REF.sub(lambda m: m.group(1) if m.group(1) else f'{m.group(2)}{{{int(m.group(3)) - r}}}', f)


def shift_in(p, r):
    return re.sub(r'\{(-?\d+)\}', lambda m: str(r + int(m.group(1))), p)


def flag_out(f):
    """A flag color; the background part only when the file has an odd one."""
    b = f.bgColor
    return f.fgColor.rgb + ('' if b.type == 'rgb' and b.rgb == '00000000' else f'/{b.type}:{b.value}')


def flag_in(x):
    fg, _, b = x.partition('/')
    t, _, v = b.partition(':')
    return PatternFill('solid', fgColor=fg, **({'bgColor': Color(**{t: v if t == 'rgb' else int(v)})} if b else {}))


def rule_of(c):
    v = c.value
    if isinstance(v, ArrayFormula):
        return v.text, True
    return (v, False) if isinstance(v, str) and v.startswith('=') else (None, False)


# ------------------------------------------------------------ where the tables are
def slug(s):
    return re.sub(r'[^a-z0-9]+', '-', str(s).lower()).strip('-')


PROJ = (('Weekly / biweekly', 'patients'), ('WCC stock on hand', 'clinic-stock'), ('Stravix', 'stravix'), ('Upcoming Stravix', 'stravix-upcoming'),
        ('Downside lookups', 'downside-prices'), ('Potential new starts (', 'new-starts'), ('OASIS patients (re-orders', 'oasis-patients'),
        ('OASIS reorders (estimated', 'oasis-reorders'))


def heads(ws, r, r2=None):
    out, seen = {}, set()
    for c in range(1, ws.max_column + 1):
        h = next((str(x).strip() for x in (ws.cell(r, c).value, ws.cell(r2, c).value if r2 else None)
                  if isinstance(x, str) and x.strip() and not x.startswith('=')), '')
        h = h or 'col ' + letter(c)
        out[c] = h if h not in seen else f'{h} ({letter(c)})'
        seen.add(h)
    if r2:  # a month tab: the lower heading wins where both rows have one ("Purchase Orders" over "Received")
        seen = set()
        for c in out:
            lo = ws.cell(r2, c).value
            h = str(lo).strip() if isinstance(lo, str) and lo.strip() else out[c]
            out[c] = h if h not in seen else f'{h} ({letter(c)})'
            seen.add(h)
    return out


def tables(wb):
    """[{name, sheet, first, last, heads, rows}] : rows are the ones that hold a record."""
    out = []

    def add(name, ws, hdr, last, is_row, hdr2=None):
        first = (hdr2 or hdr) + 1
        rows = [r for r in range(first, last + 1) if is_row(ws.cell(r, 1).value, r)]
        out.append({'name': name, 'sheet': ws.title, 'first': first, 'last': last, 'heads': heads(ws, hdr, hdr2), 'rows': rows})

    filled = lambda v: isinstance(v, (int, float)) or isinstance(v, str) and v.strip() and not v.startswith('=')
    for m in graft_app.month_sheets(wb):
        ws = wb[m]
        end = next(r for r in range(9, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str)
                   and re.search(r'number of graft ca|^TOTAL$|^Legend$', ws.cell(r, 1).value))
        add(m, ws, 7, end - 1, lambda v, r: isinstance(v, (dt.datetime, dt.date)), 8)
    ws = wb['Projections']
    starts = sorted((r, n) for n, key in ((n, k) for k, n in PROJ) for r in range(1, ws.max_row + 1)
                    if isinstance(ws.cell(r, 1).value, str) and (ws.cell(r, 1).value == key if key == 'Stravix' else ws.cell(r, 1).value.startswith(key)
                                                                 or key == 'WCC stock on hand' and key in ws.cell(r, 1).value))
    accounts = set(graft_app.ACCT_SHORT) | {'Alexian Brothers - Ambulatory'}
    hr = next(r for r in range(20, 40) if ws.cell(r, 1).value == 'Account')
    r = hr + 1
    while filled(ws.cell(r, 1).value) and not str(ws.cell(r, 1).value).startswith('Total'):
        accounts.add(str(ws.cell(r, 1).value).strip())
        r += 1
    add('accounts', ws, hr, r - 1, lambda v, r: filled(v))
    for i, (r, n) in enumerate(starts):
        last = (starts[i + 1][0] if i + 1 < len(starts) else ws.max_row + 1) - 1
        h = next((x for x in range(r, min(r + 4, last) + 1) if ws.cell(x, 1).value == 'Account'), None)
        if n == 'stravix-upcoming' and h is None:  # shares the heading above it
            h = next(t for t in range(r, 0, -1) if ws.cell(t, 1).value == 'Account')
            t = {'name': n, 'sheet': ws.title, 'first': r + 1, 'last': last, 'heads': heads(ws, h)}
            t['rows'] = [x for x in range(r + 1, last + 1) if str(ws.cell(x, 1).value or '').strip() in accounts]
            out.append(t)
            continue
        if h is None:
            continue
        add(n, ws, h, last, lambda v, r: str(v or '').strip() in accounts)
    for ws in wb.worksheets:
        if ws.title in ('Stock',) or ws.title.endswith(' Stock'):
            hs = [r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == 'Product']
            for i, h in enumerate(hs):
                sec = next((ws.cell(x, 1).value for x in range(h - 1, max(0, h - 3), -1) if filled(ws.cell(x, 1).value)), 'units')
                end = h + 1
                blank = 0
                while end <= ws.max_row and not (i + 1 < len(hs) and end >= hs[i + 1] - 1):
                    v = ws.cell(end, 1).value
                    if isinstance(v, str) and re.match(r'(Summary|Targets|Grafix boxes|OASIS boxes|Patients using|Pulls|.* total$)', v.strip()):
                        break
                    end += 1
                name = slug(ws.title) + '-' + {0: 'sizes', 1: 'patients', 2: 'oasis-boxes', 3: 'units'}.get(i, str(i)) if ws.title == 'Stock' else slug(ws.title)
                add(name, ws, h, end - 1, lambda v, r, ws=ws: filled(v) and ws.cell(r, 2).value not in (None, ''))
        if ws.title == 'Pieces':
            add('grafts', ws, 1, ws.max_row, lambda v, r: filled(v))
        if ws.title == 'Transfers':
            h = next(r for r in range(1, 10) if ws.cell(r, 1).value == 'Date')
            add('transfers', ws, h, ws.max_row, lambda v, r: v is not None)
        if ws.title == 'Prices':
            hs = [r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == 'Product' and filled(ws.cell(r, 2).value)]
            for i, h in enumerate(hs):
                last = (hs[i + 1] - 2 if i + 1 < len(hs) else ws.max_row)
                add('prices-' + slug(re.split(r'[,(]', str(ws.cell(h - 1, 1).value))[0])[:40], ws, h, last,
                    lambda v, r, ws=ws: any(ws.cell(r, c).value is not None for c in range(2, 8)))
    names = [t['name'] for t in out]
    if len(set(names)) != len(names):
        stop(f'two tables with one name: {[n for n in names if names.count(n) > 1]}')
    cover = collections.Counter((t['sheet'], r) for t in out for r in t['rows'])
    if cover and max(cover.values()) > 1:
        stop('a row in two tables')
    return out



# ------------------------------------------------------------ workbook -> records
def read(wb):
    """{collection: {id: doc}} of everything but the form. Case ids are given by give_ids()."""
    out = {c: {} for c in COLLS}
    ts = tables(wb)
    inrow = {(t['sheet'], r): t for t in ts for r in t['rows']}
    span = {}
    for t in ts:
        for r in range(t['first'], t['last'] + 1):
            span[(t['sheet'], r)] = t
    rules = {ws.title: {'cells': {}, 'tables': {}} for ws in wb.worksheets}
    for t in ts:
        ws = wb[t['sheet']]
        std = {}
        for c, h in t['heads'].items():
            got = collections.Counter()
            where = {}
            for r in range(t['first'], t['last'] + 1):
                f, arr = rule_of(ws.cell(r, c))
                if f:
                    p = (shift_out(f, r), arr)
                    got[p] += 1
                    where[r] = p
            if got:
                (p, arr), n = got.most_common(1)[0]
                if n > 1 or len(t['rows']) == 1:
                    std[c] = (p, arr, [r for r in where if r not in t['rows']] , where)
        t['std'] = std
        rules[t['sheet']]['tables'][t['name']] = {
            'first': t['first'], 'last': t['last'],
            'cols': {t['heads'][c]: dict({'f': p}, **({'array': True} if arr else {}), **({'spare': spans([r for r in sp if w[r] == (p, arr)])}))
                     for c, (p, arr, sp, w) in std.items()}}
        rows = []
        for r in t['rows']:
            rec = {'row': r, 'v': {}}
            for c, h in t['heads'].items():
                cell = ws.cell(r, c)
                f, arr = rule_of(cell)
                if f:
                    p = (shift_out(f, r), arr)
                    if c not in std or std[c][:2] != p:
                        rec.setdefault('f', {})[h] = p[0] if not arr else {'array': p[0]}
                else:
                    if cell.value is not None:
                        rec['v'][h] = enc(cell.value)
                    elif c in std:
                        rec['v'][h] = None
                if t['sheet'] in graft_app.MONTHS and cell.fill.fill_type == 'solid':
                    rec.setdefault('fill', {})[h] = flag_out(cell.fill)
                if cell.hyperlink:
                    hl = cell.hyperlink
                    rec.setdefault('link', {})[h] = '#'.join(x for x in (hl.target, hl.location) if x)
            rows.append(rec)
        if t['sheet'] in graft_app.MONTHS:
            for rec in rows:
                out['trk_cases'][f"{t['name']}!{rec['row']}"] = dict(tab=t['name'], **rec)
        else:
            out['trk_tables'][t['name']] = {'sheet': t['sheet'], 'rows': rows}
    for ws in wb.worksheets:
        ent = {}
        for row in ws.iter_rows():
            for c in row:
                if (ws.title, c.row) in inrow and c.column in inrow[(ws.title, c.row)]['heads']:
                    continue
                f, arr = rule_of(c)
                if f:
                    t = span.get((ws.title, c.row))
                    if t and c.column in t['std'] and t['std'][c.column][:2] == (shift_out(f, c.row), arr):
                        continue
                    rules[ws.title]['cells'][c.coordinate] = f if not arr else {'array': f, 'ref': c.value.ref}
                elif c.value is not None:
                    ent[c.coordinate] = enc(c.value)
                if c.hyperlink:
                    ent['link ' + c.coordinate] = '#'.join(x for x in (c.hyperlink.target, c.hyperlink.location) if x)
        out['trk_entries'][slug(ws.title)] = {'sheet': ws.title, 'cells': ent}
    out['trk_rules'] = {slug(s): dict(sheet=s, **r) for s, r in rules.items() if r['cells'] or r['tables']}
    return out, ts


def spans(rows):
    out = []
    for r in sorted(rows):
        if out and out[-1][1] == r - 1:
            out[-1][1] = r
        else:
            out.append([r, r])
    return ','.join(f'{a}-{b}' if a != b else str(a) for a, b in out)


def unspans(s):
    for p in filter(None, s.split(',')):
        a, _, b = p.partition('-')
        yield from range(int(a), int(b or a) + 1)


def blank(path, ts):
    """The form: the book with every value, rule, flag color and link taken out."""
    wb = openpyxl.load_workbook(path)
    for ws in wb.worksheets:
        month = next((t for t in ts if t['sheet'] == ws.title and ws.title in graft_app.MONTHS), None)
        for row in ws.iter_rows():
            for c in row:
                if type(c).__name__ == 'MergedCell':
                    continue
                if month and c.row in month['rows'] and c.fill.fill_type == 'solid':
                    c.fill = PatternFill()
                c.value = None
                c.hyperlink = None
        ws._hyperlinks = []
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


# ------------------------------------------------------------ records -> workbook
def link(c, u):
    a, _, b = u.partition('#')
    c.hyperlink = Hyperlink(ref=c.coordinate, target=a or None, location=b or None)
    if a:
        c.hyperlink.target = a


def place(recs, first, last, std_rows):
    """Row of every record: its own, or the next free one when two want the same (two sessions added a case at once)."""
    used, late = {}, []
    for k, r in sorted(recs, key=lambda x: (x[1].get('row') or 10 ** 6, x[1].get('added') or '', x[0])):
        n = r.get('row')
        if n and first <= n <= last and n not in used:
            used[n] = (k, r)
        else:
            late.append((k, r))
    for k, r in late:
        n = next((x for x in range(first, last + 1) if x not in used and x in std_rows), None)
        if n is None:
            stop(f'no free row left for {k}: add rows first (graft_app.py extend / proj_extend.py on the working copy, then save)')
        used[n] = (k, r)
    return used


def form_bytes(docs):
    return b''.join(base64.b64decode(docs['trk_form'][k]['b64']) for k in sorted(docs['trk_form'], key=lambda x: int(x.split('-')[1])))


def make(docs):
    wb = openpyxl.load_workbook(io.BytesIO(form_bytes(docs)))
    for d in docs['trk_entries'].values():
        ws = wb[d['sheet']]
        for k, v in d['cells'].items():
            if k.startswith('link '):
                link(ws[k[5:]], v)
            else:
                ws[k].value = dec(v)
    sheet_rules = {d['sheet']: d for d in docs['trk_rules'].values()}
    for s, d in sheet_rules.items():
        ws = wb[s]
        for k, f in d['cells'].items():
            ws[k].value = f if isinstance(f, str) else ArrayFormula(f['ref'], f['array'])
    for s, d in sheet_rules.items():
        for name, t in d['tables'].items():
            ws = wb[s]
            month = name if name in graft_app.MONTHS else None
            if month:
                recs = [(k, r) for k, r in docs['trk_cases'].items() if r['tab'] == name and not r.get('gone')]
            else:
                recs = [(f'{name}#{i}', r) for i, r in enumerate(docs['trk_tables'][name]['rows']) if not r.get('gone')]
            h1 = heads_for(wb, s, name, t)
            col = {h: c for c, h in h1.items()}
            free = set()
            for h, x in t['cols'].items():
                for r in unspans(x['spare']):
                    free.add(r)
                    setf(ws, r, col[h], x)
            for r, (k, rec) in place(recs, t['first'], t['last'], free).items():
                for h, x in t['cols'].items():
                    if h not in rec['v'] and h not in rec.get('f', {}):
                        setf(ws, r, col[h], x)
                for h, c in col.items():
                    if h in rec['v']:
                        ws.cell(r, c).value = dec(rec['v'][h])
                    elif h in rec.get('f', {}):
                        f = rec['f'][h]
                        setf(ws, r, c, {'f': f} if isinstance(f, str) else {'f': f['array'], 'array': True})
                extra = set(rec['v']) - set(col)
                if extra:
                    stop(f'{k}: the tab has no column {sorted(extra)}')
                for h, rgb in rec.get('fill', {}).items():
                    ws.cell(r, col[h]).fill = flag_in(rgb)
                for h, u in rec.get('link', {}).items():
                    link(ws.cell(r, col[h]), u)
    return wb


def setf(ws, r, c, x):
    f = shift_in(x['f'], r)
    ws.cell(r, c).value = ArrayFormula(f'{letter(c)}{r}', f) if x.get('array') else f


def heads_for(wb, s, name, t):
    ws = wb[s]
    if name in graft_app.MONTHS:
        return heads(ws, 7, 8)
    r = t['first'] - 1
    if name == 'stravix-upcoming':
        r = next(x for x in range(r, 0, -1) if ws.cell(x, 1).value == 'Account')
    return heads(ws, r)


def work_out(wb, today, path):
    """Saves wb with every calculated value in it (a file openpyxl writes carries the rules only)."""
    got = tracker_math.solve(wb, today)
    wb.calculation.fullCalcOnLoad = True
    b = io.BytesIO()
    wb.save(b)
    zin = zipfile.ZipFile(b)
    rel = dict(re.findall(r'<Relationship [^>]*?Target="/?(?:xl/)?([^"]+)"[^>]*?Id="([^"]+)"', zin.read('xl/_rels/workbook.xml.rels').decode()))
    rel = {v: k for k, v in rel.items()}
    parts = {}
    for m in re.finditer(r'<sheet [^>]*>', zin.read('xl/workbook.xml').decode()):
        n = re.search(r'name="([^"]*)"', m.group(0)).group(1).replace('&amp;', '&').replace('&apos;', "'")
        parts['xl/' + rel[re.search(r'r:id="([^"]*)"', m.group(0)).group(1)]] = n
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for it in zin.infolist():
            data = zin.read(it.filename)
            vals = got.get(parts.get(it.filename))
            if vals:
                left = [len(vals)]

                def one(m):
                    v = vals[m.group(1)]
                    left[0] -= 1
                    t, x = 'n', v
                    if isinstance(v, tracker_math.Err):
                        t, x = 'e', v.code
                    elif isinstance(v, bool):
                        t, x = 'b', int(v)
                    elif isinstance(v, str):
                        t, x = 'str', escape(v)
                    elif isinstance(v, float):
                        x = repr(int(v)) if v.is_integer() and abs(v) < 1e15 else repr(v)
                    a = re.sub(r'\st="[^"]*"', '', m.group(2))
                    return f'<c r="{m.group(1)}"{a}' + (f' t="{t}"' if t != 'n' else '') + f'>{m.group(3)}<v>{x}</v></c>'
                data = re.sub(r'<c r="([A-Z]+\d+)"([^>]*)>(<f[ >].*?</f>)<v\s*(?:/>|></v>)</c>', one, data.decode(), flags=re.S).encode()
                if left[0]:
                    stop(f'{left[0]} calculated cells of {parts[it.filename]} did not get their value')
            z.writestr(it, data)


# ------------------------------------------------------------ the store on disk
def load(store):
    docs = {}
    for c in COLLS:
        d = os.path.join(store, c)
        docs[c] = {f[:-5]: json.load(open(os.path.join(d, f), encoding='utf-8')) for f in sorted(os.listdir(d)) if f.endswith('.json')} if os.path.isdir(d) else {}
    if not docs['trk_form']:
        stop(f'{store} holds no tracker records')
    return docs


def write(store, coll, k, doc):
    os.makedirs(os.path.join(store, coll), exist_ok=True)
    b = json.dumps(doc, ensure_ascii=False, separators=(',', ':'), sort_keys=coll != 'trk_cases')
    if len(b.encode()) > 250_000:
        stop(f'{coll}/{k} is {len(b.encode()):,} bytes, over what one document can hold: split that table')
    json.dump(doc, open(os.path.join(store, coll, k + '.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)


def new_id(rec, used):
    v = rec['v']
    key = lambda s: re.sub(r'[^a-z0-9]+', '', str(s or '').lower())
    acct = graft_app.short(graft_app.canon(str(v.get('Location') or '')))
    base = '-'.join(x for x in (str(v.get('Application Date') or '')[1:11], key(acct)[:16], key(v.get('Initials')), key(v.get('Product'))[:7]) if x)
    k, n = base, 2
    while k in used:
        k, n = f'{base}-{n}', n + 1
    used.add(k)
    return k


def form_docs(blob):
    s = [blob[i:i + PIECE] for i in range(0, len(blob), PIECE)]
    return {f'form-{i}': {'b64': base64.b64encode(x).decode()} for i, x in enumerate(s)}


def cmd_split(book, store):
    if os.path.isdir(store) and os.listdir(store):
        stop(f'{store} is not empty')
    docs, ts = read(openpyxl.load_workbook(book))
    used, cases = set(), {}
    for rec in docs['trk_cases'].values():
        cases[new_id(rec, used)] = rec
    docs['trk_cases'] = cases
    docs['trk_form'] = form_docs(blank(book, ts))
    for c in COLLS:
        for k, d in docs[c].items():
            write(store, c, k, d)
    print(', '.join(f'{len(docs[c])} {c}' for c in COLLS))


def match(old, new):
    """Which old record each new row is: the same content first, then the same row, then the closest. {new index: old key}"""
    got, left = {}, dict(old)
    body = lambda r: json.dumps([r['v'], r.get('f'), r.get('fill'), r.get('link')], sort_keys=True)
    by = collections.defaultdict(list)
    for k, r in old.items():
        by[body(r)].append(k)
    for i, r in enumerate(new):
        ks = by.get(body(r), [])
        k = next((k for k in ks if k in left and old[k].get('row') == r['row']), next((k for k in ks if k in left), None))
        if k:
            got[i] = k
            del left[k]
    who = lambda r: [r['v'].get(h) for h in ('Application Date', 'Initials', 'Location', 'Account', 'Product', 'Size', 'Lot', 'SN', 'Date', 'Patient', 'SKU')]
    like = lambda a, b: sum(x == y for x, y in zip(who(a), who(b)) if x is not None or y is not None) / max(1, sum(x is not None or y is not None for x, y in zip(who(a), who(b))))
    for i, r in enumerate(new):
        if i not in got:
            k = next((k for k, o in left.items() if o.get('row') == r['row'] and like(o, r) >= 0.5), None)
            if k:
                got[i] = k
                del left[k]
    for i, r in enumerate(new):
        if i not in got and left:
            k = max(left, key=lambda k: like(left[k], r))
            if like(left[k], r) >= 0.75:
                got[i] = k
                del left[k]
    return got, left


def delta(a, b, p=''):
    if isinstance(a, dict) and isinstance(b, dict):
        for k in list(a) + [k for k in b if k not in a]:
            yield from delta(a.get(k), b.get(k), f'{p}.{k}' if p else str(k))
    elif a != b:
        yield p, a, b


def cmd_save(store, book, by, dry):
    docs = load(store)
    wb = openpyxl.load_workbook(book)
    new, ts = read(wb)
    log, changed = [], []
    now = dt.datetime.now(dt.timezone.utc).isoformat(timespec='seconds').replace('+00:00', 'Z')

    def note(where, a, b):
        for p, x, y in delta(a or {}, b or {}):
            log.append({'rec': where, 'field': re.sub(r'^v\.', '', p), 'was': x, 'now': y})

    # cases: ids stay with the case, whatever row or tab it moves to
    live = {k: r for k, r in docs['trk_cases'].items() if not r.get('gone')}
    rows = list(new['trk_cases'].values())
    got, left, used = {}, dict(live), set(docs['trk_cases'])
    for tab in dict.fromkeys([r['tab'] for r in rows]):
        idx = [i for i, r in enumerate(rows) if r['tab'] == tab]
        g, _ = match({k: r for k, r in left.items() if r['tab'] == tab}, [rows[i] for i in idx])
        for j, k in g.items():
            got[idx[j]] = k
            left.pop(k)
    rest = [i for i in range(len(rows)) if i not in got]
    g, left = match(left, [rows[i] for i in rest])  # moved to another tab (a period close)
    got.update({rest[j]: k for j, k in g.items()})
    for i, r in enumerate(rows):
        k = got.get(i)
        if k is None:
            k = new_id(r, used)
            r = dict(r, added=now)
            note('case ' + k, {}, {'new': r['tab'] + ' row ' + str(r['row']), **{h: v for h, v in r['v'].items() if v is not None}})
            changed.append(('trk_cases', k, r))
            continue
        old = docs['trk_cases'][k]
        keep = {x: old[x] for x in ('added',) if x in old}
        r = dict(r, **keep)
        if r != old:
            note('case ' + k, old, r)
            changed.append(('trk_cases', k, r))
    for k in left:
        note('case ' + k, {}, {'gone': now})
        changed.append(('trk_cases', k, dict(docs['trk_cases'][k], gone=now)))
    for c in ('trk_tables', 'trk_entries', 'trk_rules'):
        for k in dict.fromkeys(list(docs[c]) + list(new[c])):
            a, b = docs[c].get(k), new[c].get(k)
            if b is None:
                stop(f'{c}/{k} is no longer in the book: a whole table or tab went missing')
            if c == 'trk_tables' and a:
                was = {str(i): r for i, r in enumerate(a['rows']) if not r.get('gone')}
                g, lost = match(was, b['rows'])
                for j, r in enumerate(b['rows']):
                    if j in g:
                        note(f"{k} {who_is(r)}", was[g[j]], r)
                    else:
                        note(f"{k} {who_is(r)}", {}, dict({'new': f"row {r['row']}"}, **r['v']))
                for x in lost:
                    note(f"{k} {who_is(was[x])}", {}, {'gone': now})
                b['rows'] += [r for r in a['rows'] if r.get('gone')] + [dict(was[x], gone=now) for x in lost]
            if a != b:
                if c != 'trk_tables':
                    note(f"{'rules' if c == 'trk_rules' else 'typed'} {b['sheet']}", a, b)
                changed.append((c, k, b))
    form = form_docs(blank(book, ts))
    probe = dict(docs, **{c: {} for c in COLLS})
    for c in COLLS[:4]:
        probe[c] = dict(docs[c])
    for c, k, d in changed:
        probe[c][k] = d
    probe['trk_form'] = docs['trk_form']
    tabs = openpyxl.load_workbook(io.BytesIO(form_bytes(docs)), read_only=True).sheetnames
    bad = compare(wb, make(probe)) if tabs == wb.sheetnames else ['a tab came or went']
    if bad:  # a format, a width or a layout changed: the form goes too
        probe['trk_form'] = form
        bad = compare(wb, make(probe))
        if bad:
            print('\n'.join(bad[:30]))
            stop(f'{len(bad)} cells would not come back the same from the records. Nothing was saved.')
        changed += [('trk_form', k, d) for k, d in form.items()]
        log.append({'rec': 'form', 'field': 'layout', 'was': None, 'now': 'changed'})
    for x in log[:200]:
        print(f"{x['rec']}: {x['field']}: {json.dumps(x['was'], ensure_ascii=False)[:120]} -> {json.dumps(x['now'], ensure_ascii=False)[:120]}")
    print(f'{len(changed)} records changed, {len(log)} changes' + (' (nothing written)' if dry else ''))
    if dry or not changed:
        return changed
    # the log first, in parts that each fit one document
    stamp, parts, size = re.sub(r'[^0-9TZ]', '', now), [[]], 0
    for x in log:
        n = len(json.dumps(x, ensure_ascii=False).encode())
        if size + n > 200_000:
            parts.append([])
            size = 0
        parts[-1].append(x)
        size += n
    changed += [('trk_log', stamp + (f'-{i + 1}' if i else ''), {'at': now, 'by': by or '', 'changes': x}) for i, x in enumerate(parts)]
    for c, k, d in changed:
        write(store, c, k, d)
    json.dump([{'op': 'set', 'collection': c, 'doc_id': k, 'file_path': os.path.abspath(os.path.join(store, c, k + '.json'))} for c, k, _ in changed],
              open(os.path.join(store, 'writes.json'), 'w'), indent=1)
    return changed


def who_is(r):
    v = r['v']
    return ' '.join(str(v[h]).lstrip('@') for h in ('Account', 'Initials', 'Patient', 'Product', 'Size', 'Suggested size', 'Lot', 'SN', 'SKU') if v.get(h) is not None) or f"row {r['row']}"


# ------------------------------------------------------------ two books, cell by cell
def compare(a, b):
    """Every difference between two open workbooks (rules and entries; formats, links, sizes, charts, lists)."""
    bad = []
    if a.sheetnames != b.sheetnames:
        return [f'tabs: {a.sheetnames} / {b.sheetnames}']
    memo = {}

    def look(c, wb):
        k = (id(wb), tuple(c._style or ()))
        if k not in memo:
            memo[k] = (repr(c.font), repr(c.fill), repr(c.border), repr(c.alignment).replace('=False', '=None'), c.number_format)
        return memo[k]
    for s in a.sheetnames:
        x, y = a[s], b[s]
        for r in range(1, max(x.max_row, y.max_row) + 1):
            for c in range(1, max(x.max_column, y.max_column) + 1):
                p, q = x.cell(r, c), y.cell(r, c)
                if (rule_of(p)[0] or p.value, rule_of(p)[1]) != (rule_of(q)[0] or q.value, rule_of(q)[1]) or type(p.value) is not type(q.value):
                    bad.append(f'{s}!{p.coordinate}: {p.value!r} / {q.value!r}')
                if look(p, a) != look(q, b):
                    bad.append(f'{s}!{p.coordinate}: format')
                u, v = ('#'.join(z for z in (h.target, h.location) if z) if h else '' for h in (getattr(p, 'hyperlink', None), getattr(q, 'hyperlink', None)))
                if u != v:
                    bad.append(f'{s}!{p.coordinate}: link {u} / {v}')
        for what, f in (('row heights', lambda w: {k: (d.height, d.hidden) for k, d in w.row_dimensions.items() if d.height or d.hidden}),
                        ('column widths', lambda w: {k: (d.width, d.hidden) for k, d in w.column_dimensions.items()}),
                        ('merged cells', lambda w: sorted(map(str, w.merged_cells.ranges))), ('charts', lambda w: [type(k).__name__ for k in w._charts]),
                        ('lists', lambda w: sorted((str(d.sqref), d.formula1) for d in w.data_validations.dataValidation)),
                        ('color rules', lambda w: sorted(str(k.sqref) + repr([r.formula for r in k.rules]) for k in w.conditional_formatting)),
                        ('shown', lambda w: w.sheet_state), ('freeze', lambda w: w.freeze_panes), ('filter', lambda w: w.auto_filter.ref)):
            if f(x) != f(y):
                bad.append(f'{s}: {what}: {str(f(x))[:150]} / {str(f(y))[:150]}')
    return bad


def main():
    a = [x for x in sys.argv[1:] if not x.startswith('--')]
    o = {k: (v or True) for k, _, v in (x[2:].partition('=') for x in sys.argv[1:] if x.startswith('--'))}
    today = o.get('today') or dt.datetime.now(__import__('zoneinfo').ZoneInfo('America/Chicago')).date().isoformat()
    if a[:1] == ['split'] and len(a) == 3:
        cmd_split(a[1], a[2])
    elif a[:1] == ['build'] and len(a) == 3:
        wb = make(load(a[1]))
        work_out(wb, today, a[2])
        print(f'{a[2]}: made from the records, worked out for {today}')
    elif a[:1] == ['save'] and len(a) == 3:
        cmd_save(a[1], a[2], o.get('by'), o.get('dry'))
    elif a[:1] == ['same'] and len(a) == 3:
        x = compare(openpyxl.load_workbook(a[1]), openpyxl.load_workbook(a[2]))
        v, w = openpyxl.load_workbook(a[1], data_only=True), openpyxl.load_workbook(a[2], data_only=True)
        for s in v.sheetnames if v.sheetnames == w.sheetnames else []:
            for row in v[s].iter_rows():
                for c in row:
                    if not tracker_math.same(c.value, w[s][c.coordinate].value):
                        x.append(f'{s}!{c.coordinate}: shows {c.value!r} / {w[s][c.coordinate].value!r}')
        print('\n'.join(x[:200]))
        print('SAME' if not x else f'{len(x)} differences')
        sys.exit(2 if x else 0)
    else:
        sys.exit(__doc__)


if __name__ == '__main__':
    main()
