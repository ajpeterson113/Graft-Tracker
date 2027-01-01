#!/usr/bin/env python3
"""The tracker's math without Excel or LibreOffice (AJ 12/29: "I want to have Claude store the data instead of having to
house it in excel").

It works out every calculated figure of the tracker (month totals, commission, projections, stock, Analytics) from the
stored entries and the tracker's own rules, for any given day. The rules are the same ones the Sunday Excel carries as
working formulas, so the file AJ keeps and the numbers in Chi West can't follow two different sets of rules.

    python3 -I tools/tracker_math.py BOOK.xlsx [--today YYYY-MM-DD]
        works the book out and compares every calculated cell with the values saved in it. Give the day the book was last
        recalculated; without it, today (Chicago) is used.
        Exit 0 all equal, 2 when any differ (each one is printed).

In a script: `Book(wb, today).value(sheet, 'K143')`, or `solve(wb, today)` for {sheet: {cell: value}} of every formula.
A function or an operator it does not know stops it (Unknown), never a guess.
"""
import datetime as dt
import math
import re
import sys
from decimal import Decimal, ROUND_HALF_UP

from openpyxl.utils import column_index_from_string as colnum, get_column_letter as letter
from openpyxl.utils.datetime import from_excel, to_excel


class Unknown(Exception):
    pass


class Err(Exception):
    """An Excel error value (#N/A, #VALUE!, #DIV/0!)."""
    def __init__(self, code):
        super().__init__(code)
        self.code = code

    def __eq__(self, o):
        return isinstance(o, Err) and o.code == self.code

    def __hash__(self):
        return hash(self.code)


TOK = re.compile(r'''\s*(?:
    (?P<str>"(?:[^"]|"")*") |
    (?P<num>\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+) |
    (?P<ref>(?:'(?:[^']|'')+'!|[A-Za-z_][\w.]*!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?(?![\w(])) |
    (?P<fn>[A-Za-z_][\w.]*)\( |
    (?P<word>TRUE|FALSE)\b |
    (?P<op><>|<=|>=|[-+*/^&=<>(),%])
)''', re.X)


def tokens(s):
    i, out = 0, []
    while i < len(s):
        if not s[i:].strip():
            break
        m = TOK.match(s, i)
        if not m:
            raise Unknown(f'cannot read {s[i:i + 30]!r} in {s[:80]!r}')
        k = m.lastgroup
        out.append((k, m.group(k)))
        i = m.end()
    return out


class Parser:
    LEVELS = (('=', '<>', '<', '>', '<=', '>='), ('&',), ('+', '-'), ('*', '/'), ('^',))

    def __init__(self, s):
        self.t, self.i = tokens(s), 0
        self.tree = self.level(0)
        if self.i != len(self.t):
            raise Unknown(f'left over {self.t[self.i:][:4]} in {s[:80]!r}')

    def peek(self):
        return self.t[self.i] if self.i < len(self.t) else (None, None)

    def level(self, n):
        if n == len(self.LEVELS):
            return self.unary()
        a = self.level(n + 1)
        while self.peek()[0] == 'op' and self.peek()[1] in self.LEVELS[n]:
            o = self.t[self.i][1]
            self.i += 1
            a = ('op', o, a, self.level(n + 1))
        return a

    def unary(self):
        k, v = self.peek()
        if k == 'op' and v in '+-':
            self.i += 1
            a = self.unary()
            return ('neg', a) if v == '-' else a
        a = self.atom()
        while self.peek() == ('op', '%'):
            self.i += 1
            a = ('op', '/', a, ('val', 100))
        return a

    def atom(self):
        k, v = self.peek()
        self.i += 1
        if k == 'str':
            return ('val', v[1:-1].replace('""', '"'))
        if k == 'num':
            return ('val', float(v) if '.' in v or 'e' in v.lower() else int(v))
        if k == 'word':
            return ('val', v == 'TRUE')
        if k == 'ref':
            sh, _, rng = v.rpartition('!')
            sh = sh.strip("'").replace("''", "'") if sh else None
            a, _, b = rng.replace('$', '').partition(':')
            p = lambda x: (int(re.sub(r'\D', '', x)), colnum(re.sub(r'\d', '', x)))
            (r1, c1), (r2, c2) = p(a), p(b or a)
            return ('ref', sh, r1, c1, r2, c2, bool(b))
        if k == 'fn':
            name, args = v.upper().replace('_XLFN.', ''), []
            if self.peek() == ('op', ')'):
                self.i += 1
                return ('fn', name, args)
            while True:
                args.append(('val', None) if self.peek()[1] in (',', ')') and self.peek()[0] == 'op' else self.level(0))
                kk, vv = self.peek()
                self.i += 1
                if (kk, vv) == ('op', ')'):
                    return ('fn', name, args)
                if (kk, vv) != ('op', ','):
                    raise Unknown('argument list')
        if (k, v) == ('op', '('):
            a = self.level(0)
            if self.peek() != ('op', ')'):
                raise Unknown('missing )')
            self.i += 1
            return a
        raise Unknown(f'unexpected {v!r}')


class Grid(list):
    """A range or an array result: a list of rows."""


def number(v):
    if isinstance(v, Err):
        raise v
    if v is None:
        return 0
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, (int, float)):
        return v
    try:
        return float(v)
    except ValueError:
        raise Err('#VALUE!')


def text(v):
    if isinstance(v, Err):
        raise v
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isinstance(v, (int, float)):
        if float(v).is_integer():
            return str(int(v))
        return repr(float(f'{v:.15g}'))
    return v


def truth(v):
    if isinstance(v, Err):
        raise v
    if isinstance(v, str):
        raise Err('#VALUE!')
    return bool(v)


def rank(v):
    return 2 if isinstance(v, bool) else 1 if isinstance(v, str) else 0


def close(a, b):
    return a == b or abs(a - b) <= 1e-14 * max(abs(a), abs(b))


def compare(o, a, b):
    for x in (a, b):
        if isinstance(x, Err):
            raise x
    if a is None:
        a = '' if isinstance(b, str) else 0
    if b is None:
        b = '' if isinstance(a, str) else 0
    if rank(a) != rank(b):
        a, b = rank(a), rank(b)
    elif isinstance(a, str):
        a, b = a.lower(), b.lower()
    elif close(a, b):
        b = a
    return {'=': a == b, '<>': a != b, '<': a < b, '>': a > b, '<=': a <= b, '>=': a >= b}[o]


def binary(o, a, b):
    if o in ('=', '<>', '<', '>', '<=', '>='):
        return compare(o, a, b)
    if o == '&':
        return text(a) + text(b)
    a, b = number(a), number(b)
    if o in '+-':
        r = a + b if o == '+' else a - b
        # a difference that is only binary noise is 0, as in a spreadsheet
        return 0 if r and abs(r) < 1e-15 * max(abs(a), abs(b)) * 4 else r
    if o == '*':
        return a * b
    if o == '/':
        if b == 0:
            raise Err('#DIV/0!')
        return a / b
    return a ** b


def lift(f, *args):
    """f on single values, or cell by cell when an argument is a range."""
    grids = [a for a in args if isinstance(a, Grid)]
    if not grids:
        return f(*args)
    h, w = max(len(g) for g in grids), max(len(g[0]) for g in grids)

    def at(a, r, c):
        if not isinstance(a, Grid):
            return a
        r, c = 0 if len(a) == 1 else r, 0 if len(a[0]) == 1 else c
        return a[r][c] if r < len(a) and c < len(a[0]) else Err('#N/A')

    def one(r, c):
        try:
            return f(*(at(a, r, c) for a in args))
        except Err as e:
            return e
    return Grid([[one(r, c) for c in range(w)] for r in range(h)])


def flat(a):
    return [v for row in a for v in row] if isinstance(a, Grid) else [a]


def criterion(c):
    """The test a SUMIF / COUNTIFS criterion stands for."""
    if isinstance(c, Err):
        raise c
    o, v = '=', c
    if isinstance(c, str):
        m = re.match(r'(<>|<=|>=|=|<|>)(.*)$', c, re.S)
        o, v = (m.group(1), m.group(2)) if m else ('=', c)
        try:
            v = float(v)
        except ValueError:
            pass
        if v == '':
            if o == '<>':
                return lambda x: x is not None and x != ''
            return lambda x: x is None or x == ''
    if v is None:
        v = 0
    if isinstance(v, str):
        if o in ('=', '<>'):
            pat = re.sub(r'\\\*', '.*', re.sub(r'\\\?', '.', re.escape(v)))
            rx = re.compile(pat + r'\Z', re.I | re.S)
            hit = lambda x: isinstance(x, str) and bool(rx.match(x))
            return hit if o == '=' else (lambda x: not hit(x))
        return lambda x: isinstance(x, str) and compare(o, x, v)
    num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)
    if o == '<>':
        return lambda x: not (num(x) and close(x, v))
    return lambda x: num(x) and compare(o, x, v)


def half_up(x, n):
    return float(Decimal(f'{x:.15g}').quantize(Decimal(1).scaleb(-int(n)), rounding=ROUND_HALF_UP))


def fmt(v, f):
    v = number(v)
    if re.fullmatch(r'm/d(/yy(yy)?)?', f.lower()):
        d = from_excel(v)
        return f'{d.month}/{d.day}' + (f'/{d.year}' if f.lower().endswith('yyyy') else f'/{d:%y}' if f.lower().endswith('yy') else '')
    m = re.fullmatch(r'(\$?)(#,##0|0)(\.0+)?(%?)', f)
    if not m:
        raise Unknown(f'number format {f!r}')
    n = len(m.group(3) or '.') - 1
    x = half_up(v * (100 if m.group(4) else 1), n)
    s = f'{abs(x):,.{n}f}' if ',' in m.group(2) else f'{abs(x):.{n}f}'
    return ('-' if x < 0 else '') + m.group(1) + s + m.group(4)


TREES = {}


class Book:
    def __init__(self, wb, today):
        self.today = int(to_excel(dt.datetime.combine(dt.date.fromisoformat(today), dt.time()) if isinstance(today, str) else today))
        self.raw, self.size = {}, {}
        for ws in wb.worksheets:
            d, mr = {}, 0
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if v is None:
                        continue
                    arr = hasattr(v, 'text')
                    if arr:
                        v = v.text
                    if isinstance(v, (dt.datetime, dt.date)):
                        v = to_excel(v)
                        v = int(v) if float(v).is_integer() else v
                    d[(c.row, c.column)] = (v, arr) if isinstance(v, str) and v.startswith('=') else v
                    mr = max(mr, c.row)
            self.raw[ws.title], self.size[ws.title] = d, mr
        self.done, self.busy, self.grids = {}, set(), {}

    def formulas(self):
        return [(s, r, c) for s, d in self.raw.items() for (r, c), v in d.items() if isinstance(v, tuple)]

    def value(self, sheet, cell):
        m = re.fullmatch(r'([A-Z]+)(\d+)', cell)
        v = self.cell(sheet, int(m.group(2)), colnum(m.group(1)))
        return v

    def cell(self, s, r, c):
        v = self.raw[s].get((r, c))
        if not isinstance(v, tuple):
            return v
        k = (s, r, c)
        if k in self.done:
            return self.done[k]
        if k in self.busy:
            raise Unknown(f'{s}!{letter(c)}{r} depends on itself')
        self.busy.add(k)
        src, arr = v
        try:
            tree = TREES.get(src) or TREES.setdefault(src, Parser(src[1:]).tree)
            out = self.ev(tree, k, arr)
            if isinstance(out, Grid):
                out = out[0][0] if arr or len(out) * len(out[0]) == 1 else self.cross(out, k)
            if isinstance(out, Err):
                pass
            elif out is None:
                out = 0
        except Err as e:
            out = e
        except Unknown as e:
            raise Unknown(f'{s}!{letter(c)}{r}: {e}') from None
        self.busy.discard(k)
        self.done[k] = out
        return out

    def cross(self, g, k):
        raise Unknown('a range where one value is expected')

    def grid(self, t, k):
        _, sh, r1, c1, r2, c2, _ = t
        sh = sh or k[0]
        if sh not in self.raw:
            raise Err('#REF!')
        key = (sh, r1, c1, r2, c2)
        if key not in self.grids:
            self.grids[key] = Grid([[self.cell(sh, r, c) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)])
        return self.grids[key]

    def ev(self, t, k, arr):
        kind = t[0]
        if kind == 'val':
            return t[1]
        if kind == 'ref':
            if not t[6]:
                sh = t[1] or k[0]
                if sh not in self.raw:
                    raise Err('#REF!')
                return self.cell(sh, t[2], t[3])
            return self.grid(t, k)
        if kind == 'neg':
            return lift(lambda x: -number(x), self.ev(t[1], k, arr))
        if kind == 'op':
            a, b = self.ev(t[2], k, arr), self.ev(t[3], k, arr)
            if not arr and (isinstance(a, Grid) or isinstance(b, Grid)):
                return self.cross(a, k)
            return lift(lambda x, y: binary(t[1], x, y), a, b)
        return self.call(t[1], t[2], k, arr)

    def one(self, t, k):
        v = self.ev(t, k, False)
        if isinstance(v, Grid):
            return self.cross(v, k)
        if isinstance(v, Err):
            raise v
        return v

    def nums(self, args, k, arr):
        """SUM / MAX / MIN / AVERAGE: numbers in ranges, text there is passed over; a typed argument must be a number."""
        out = []
        for t in args:
            v = self.ev(t, k, arr)
            if isinstance(v, Grid) or t[0] == 'ref':
                for x in flat(v):
                    if isinstance(x, Err):
                        raise x
                    if isinstance(x, (int, float)) and not isinstance(x, bool):
                        out.append(x)
            else:
                out.append(number(v))
        return out

    def matching(self, pairs, k):
        keep = None
        for rng, crit in pairs:
            test = criterion(self.one(crit, k))
            col = flat(self.ev(rng, k, True))
            if keep is None:
                keep = range(len(col))
            keep = [i for i in keep if i < len(col) and test(col[i])]
        return keep

    def call(self, f, a, k, arr):
        ev = lambda i: self.ev(a[i], k, arr)
        if f == 'IF':
            c = ev(0)
            if isinstance(c, Grid):
                if not arr:
                    return self.cross(c, k)
                yes, no = ev(1), ev(2) if len(a) > 2 else False
                return lift(lambda x, y, n: y if truth(x) else n, c, yes, no)
            return ev(1) if truth(c) else ev(2) if len(a) > 2 else False
        if f == 'IFERROR':
            try:
                v = ev(0)
                if not isinstance(v, Err):
                    return v
            except Err:
                pass
            return ev(1)
        if f in ('AND', 'OR'):
            vs = []
            for t in a:
                v = self.ev(t, k, arr)
                if isinstance(v, Grid):
                    vs += [truth(x) for x in flat(v) if x is not None and not isinstance(x, str)]
                else:
                    vs.append(truth(v))
            return all(vs) if f == 'AND' else any(vs)
        if f == 'TRUE':
            return True
        if f == 'FALSE':
            return False
        if f == 'TODAY':
            return self.today
        if f == 'ROW':
            return k[1] if not a else a[0][2]
        if f == 'SUM':
            return math.fsum(self.nums(a, k, arr))
        if f in ('MAX', 'MIN'):
            v = self.nums(a, k, arr)
            return (max if f == 'MAX' else min)(v) if v else 0
        if f == 'AVERAGE':
            v = self.nums(a, k, arr)
            if not v:
                raise Err('#DIV/0!')
            return math.fsum(v) / len(v)
        if f == 'COUNTA':
            return sum(x is not None for t in a for x in flat(self.ev(t, k, True)))
        if f in ('COUNTIF', 'COUNTIFS'):
            return len(self.matching([(a[i], a[i + 1]) for i in range(0, len(a), 2)], k))
        if f in ('SUMIF', 'SUMIFS', 'MINIFS'):
            if f == 'SUMIF':
                src, pairs = a[2] if len(a) > 2 else a[0], [(a[0], a[1])]
            else:
                src, pairs = a[0], [(a[i], a[i + 1]) for i in range(1, len(a), 2)]
            col = flat(self.ev(src, k, True))
            got = []
            for i in self.matching(pairs, k):
                x = col[i] if i < len(col) else None
                if isinstance(x, Err):
                    raise x
                if isinstance(x, (int, float)) and not isinstance(x, bool):
                    got.append(x)
            return (min(got) if got else 0) if f == 'MINIFS' else math.fsum(got)
        if f == 'SUMPRODUCT':
            cols = [self.ev(t, k, True) for t in a]
            for g in cols:
                for x in flat(g):
                    if isinstance(x, Err):
                        raise x
            if len(cols) == 1:
                return math.fsum(number(x) if not isinstance(x, str) else 0 for x in flat(cols[0]))
            cols = [flat(g) for g in cols]
            if len({len(c) for c in cols}) != 1:
                raise Err('#VALUE!')
            return math.fsum(math.prod(0 if isinstance(x, str) else number(x) for x in row) for row in zip(*cols))
        if f == 'N':
            return lift(lambda x: number(x) if not isinstance(x, str) else 0, ev(0))
        if f == 'MATCH':
            x, col = self.one(a[0], k), flat(self.ev(a[1], k, True))
            if len(a) < 3 or self.one(a[2], k) != 0:
                raise Unknown('MATCH without an exact match')
            if x is None:
                x = 0
            test = criterion(x if not isinstance(x, str) else '=' + x) if x != '' else (lambda v: v == '')
            for i, v in enumerate(col):
                if test(v):
                    return i + 1
            raise Err('#N/A')
        if f == 'INDEX':
            g, r = self.ev(a[0], k, True), int(number(self.one(a[1], k)))
            c = int(number(self.one(a[2], k))) if len(a) > 2 else 1
            if len(a) == 2 and len(g) == 1:
                r, c = 1, r
            if r < 1 or c < 1 or r > len(g) or c > len(g[0]):
                raise Err('#REF!')
            return g[r - 1][c - 1]
        if f == 'VLOOKUP':
            x, g, c = self.one(a[0], k), self.ev(a[1], k, True), int(number(self.one(a[2], k)))
            if len(a) < 4 or truth(self.one(a[3], k)):
                raise Unknown('VLOOKUP without an exact match')
            for row in g:
                if row[0] is not None and x is not None and compare('=', row[0], x):
                    return row[c - 1]
            raise Err('#N/A')
        if f == 'TEXTJOIN':
            sep, skip, got = text(self.one(a[0], k)), truth(self.one(a[1], k)), []
            for t in a[2:]:
                got += [text(x) for x in flat(self.ev(t, k, arr))]
            return sep.join(x for x in got if x or not skip)
        one = lambda i: self.one(a[i], k)
        if f == 'LEFT':
            return lift(lambda s, n: text(s)[:int(number(n))], ev(0), ev(1) if len(a) > 1 else 1)
        if f == 'MID':
            i, n = int(number(one(1))), int(number(one(2)))
            if i < 1 or n < 0:
                raise Err('#VALUE!')
            return text(one(0))[i - 1:i - 1 + n]
        if f == 'FIND':
            i = text(one(1)).find(text(one(0)), int(number(one(2))) - 1 if len(a) > 2 else 0)
            if i < 0:
                raise Err('#VALUE!')
            return i + 1
        if f == 'VALUE':
            return number(one(0))
        if f == 'TEXT':
            return fmt(one(0), text(one(1)))
        if f == 'ABS':
            return abs(number(one(0)))
        if f == 'INT':
            x = number(one(0))
            return math.floor(x + 1e-12 * max(1, abs(x)) if abs(x - round(x)) < 1e-12 * max(1, abs(x)) else x)
        if f in ('ROUND', 'ROUNDUP'):
            x, n = number(one(0)), int(number(one(1)))
            if f == 'ROUND':
                return half_up(x, n)
            y = float(f'{abs(x) * 10 ** n:.14g}')
            return math.copysign(math.ceil(y) / 10 ** n, x) if y else 0
        if f == 'MONTH':
            return from_excel(number(one(0))).month
        if f == 'DATE':
            y, m, d = (int(number(one(i))) for i in range(3))
            y, m = y + (m - 1) // 12, (m - 1) % 12 + 1
            return int(to_excel(dt.datetime(y, m, 1))) + d - 1
        if f == 'WEEKDAY':
            n = from_excel(number(one(0))).weekday()
            kind = int(number(one(1))) if len(a) > 1 else 1
            if kind not in (1, 2):
                raise Unknown('WEEKDAY kind')
            return n + 1 if kind == 2 else (n + 1) % 7 + 1
        raise Unknown(f'function {f}')


def solve(wb, today):
    sys.setrecursionlimit(20000)
    b, out = Book(wb, today), {}
    for s, r, c in b.formulas():
        out.setdefault(s, {})[f'{letter(c)}{r}'] = b.cell(s, r, c)
    return out


def plain(v):
    if isinstance(v, Err):
        return v.code
    if isinstance(v, (dt.datetime, dt.date)):
        v = to_excel(v)
    if isinstance(v, dt.time):
        v = 0
    if isinstance(v, dt.timedelta):
        v = v.total_seconds() / 86400
    if isinstance(v, bool):
        return int(v)
    if v is None:
        return ''
    return v


def same(a, b):
    a, b = plain(a), plain(b)
    if isinstance(a, str) or isinstance(b, str):
        return a == b
    return abs(a - b) <= 1e-9 * max(1, abs(a), abs(b))


def check(wb_f, wb_v, today):
    """[(sheet, cell, worked out, saved)] of every calculated cell that differs, and how many there are."""
    got, bad, n = solve(wb_f, today), [], 0
    for s, d in got.items():
        for cell, v in d.items():
            n += 1
            w = wb_v[s][cell].value
            if not same(v, w):
                bad.append((s, cell, plain(v), plain(w)))
    return bad, n


def main():
    import openpyxl
    args = [x for x in sys.argv[1:] if not x.startswith('--')]
    today = next((x.split('=', 1)[1] for x in sys.argv if x.startswith('--today=')), None)
    if '--today' in sys.argv:
        today = args.pop()
    if len(args) != 1:
        sys.exit(__doc__)
    today = today or dt.datetime.now(__import__('zoneinfo').ZoneInfo('America/Chicago')).date().isoformat()
    bad, n = check(openpyxl.load_workbook(args[0]), openpyxl.load_workbook(args[0], data_only=True), today)
    for s, c, a, b in bad[:60]:
        print(f'DIFF {s}!{c}: worked out {a!r}, saved {b!r}')
    print(f'{n} calculated cells on {today}: ' + ('all equal' if not bad else f'{len(bad)} differ'))
    sys.exit(2 if bad else 0)


if __name__ == '__main__':
    main()
