#!/usr/bin/env python3
"""The size logged on a graft is the patient's size from then on (AJ 12/3).

AJ: "When a new size is logged in an application, the patient is assumed this size for the following application."
So when the newest grafted visit on a patient's record used a different size than the record's `size`, the record's
`size` becomes the size used, and with it the next visit, the patient list, the shelf lists and the projections.

    python3 -I tools/size_carry.py CW            # CW/patients/*.json: an export of Chi West's `patients`
    python3 -I tools/size_carry.py CW --json OUT.json

Prints one line per patient whose record is behind its last graft ("SIZE CARRY: <id> <initials> was -> now, <date>")
and, with --json, writes [{id, size, sizeAt, was, date}] for the pinned updates to Chi West `patients`
({size, sizeAt}). Prints "SIZE CARRY: none" when every record matches.

What it leaves alone, and lists as "SIZE CHECK" for AJ instead:
  - a visit that used more than one size ("3x7 (3 sheets) + 3x3.5 (1 sheet)"), or a patient whose size is a mix;
  - OR cases (one-time, no next application).
A size AJ sets himself after the last graft wins until the next graft: the routing of an `edit` or `status` tap that
changes `size` sets `sizeAt` to the day of the tap, and a graft on or before `sizeAt` does not move the size back.
`tools/chiwest_sync.py` uses `carry()` on every build as a safety net, so the app never shows the old size; the record
itself is still written in the same run (never leave the record behind the page).
"""
import glob, json, os, re, sys

WORDS = re.compile(r'\b(grafix|stravix|oasis|pl|prime|burn|wound|ultra|matrix|tri-?layer|disc|meshed|fenestrated|cm)\b', re.I)
QTY = re.compile(r'\(\s*x?\s*\d+\s*(x|sheets?|pieces?|per visit|sheets? per visit)?\s*\)|\bx\s*\d+\b|^\s*\d+\s*x\s+', re.I)


def norm(s):
    """'Oasis burn 3x7' -> '3x7', '3 x 3.5' -> '3x3.5', '3x6 (x5)' -> '3x6', '(2) 16mm' -> '16mm'."""
    s = QTY.sub(' ', str(s or ''))
    s = WORDS.sub(' ', s)
    return re.sub(r'\s+', '', s).lower()


def mixed(s):
    return bool(re.search(r'\+|,|\band\b|\bor\b', str(s or ''), re.I))


def last_graft(log):
    g = [e for e in (log or []) if e.get('grafted') and e.get('date')]
    return max(g, key=lambda e: e['date']) if g else None


def carry(rec):
    """(new size, visit date) when the record's size is behind its last graft, else None.
    ('?', date) when the last graft cannot be carried on its own (a mix of sizes)."""
    if (rec.get('status') or '') == 'or':
        return None
    e = last_graft(rec.get('log'))
    if not e or not str(e.get('size') or '').strip():
        return None
    if str(rec.get('sizeAt') or '') >= e['date']:
        return None  # AJ set the size himself on or after that graft's day (HOWTO: a graft on or before sizeAt never moves the size back)
    used, cur = str(e['size']).strip(), str(rec.get('size') or '').strip()
    if mixed(used) or mixed(cur):
        return ('?', e['date']) if norm(used) != norm(cur) else None
    if not norm(used) or norm(used) == norm(cur):
        return None
    new = norm(used)
    q = e.get('qty')
    if isinstance(q, (int, float)) and q > 1:
        new += f' (x{int(q)})'
    return (new, e['date'])


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    cw = sys.argv[1]
    out = sys.argv[sys.argv.index('--json') + 1] if '--json' in sys.argv else None
    ups, n = [], 0
    for f in sorted(glob.glob(os.path.join(cw, 'patients', '*.json'))):
        d = json.load(open(f))
        d = d.get('data', d)
        pid = d.get('id') or os.path.basename(f)[:-5]
        c = carry(d)
        if not c:
            continue
        ini = '.'.join(re.sub(r'[^A-Za-z]', '', str(d.get('initials') or '?')).upper()) + '.'
        if c[0] == '?':
            print(f"SIZE CHECK: {pid} {ini} ({d.get('account')}): the visit on {c[1]} used a mix of sizes; size left as {d.get('size')!r}, ask AJ")
            continue
        n += 1
        print(f"SIZE CARRY: {pid} {ini} ({d.get('account')}, {d.get('status')}): {d.get('size') or '(none)'} -> {c[0]}, grafted {c[1]}")
        ups.append({'id': pid, 'size': c[0], 'sizeAt': c[1], 'was': d.get('size') or '', 'date': c[1]})
    if not n:
        print('SIZE CARRY: none')
    if out:
        json.dump(ups, open(out, 'w'), indent=1)


if __name__ == '__main__':
    main()
