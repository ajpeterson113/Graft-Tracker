#!/usr/bin/env python3
"""Chi West's patients data file is kept in two parts (AJ 12/15: "Yes" to splitting the file instead of trimming it).

A Chi West document holds 256 KiB. `data/patients` (patient list, visits, application log, day notes, events) had
reached about 98% of that, and AJ wants nothing deleted or shortened to make room. So the sync writes it as two docs:

    data/patients    everything the schedule needs: every open patient, every visit, his events, and the log and day
                     notes of the open patients
    data/patients2   the patients archive: patients already in a closed status (done, denied) with their log entries
                     and day notes

Nothing is dropped and nothing is changed: `join(main, archive)` gives back exactly the one document the sync built,
the same patients in the same order with every field. Chi West joins the two when it loads (`joinPts()` in the page),
so history, search and every list look the same; assoc_view.py and build_site.py read both through `load()`.

How a row finds its place again: the archive carries, beside each list, the position every row had in the whole
list (`pi` for patients, `li` for log, `ni` for notes); putting the rows back at those positions, in order, rebuilds
the list. Both docs carry the same `split` stamp (it changes whenever the positions do). If the stamps differ (one doc
read a moment before the other was written), the rows are added at the end, less any the main doc already has.

Which rows move (never a status change, only where a row is stored):
  1. a patient whose status is done or denied, and the log and day-note rows of an account + initials where every
     patient with those initials is closed;
  2. only when the main doc is still over SOFT bytes: the day notes of open patients, then their oldest log entries,
     until it fits. The page shows them exactly the same.
The script stops when either doc would still be over HARD bytes.

Usage:
    python3 -I tools/patients_join.py CW/data OUT.json              join an export's two docs into one file
    python3 -I tools/patients_join.py --check WHOLE.json CW/data    compare a whole doc with the two parts, field by field
"""
import hashlib, json, os, re, sys

CLOSED = ('done', 'denied')
SOFT = 205000     # the main doc is kept under this (about 78% of the limit), so it has room to grow
HARD = 250000     # a doc over this is refused by Chi West (256 KiB = 262,144)
SECTIONS = (('patients', 'pi'), ('log', 'li'), ('notes', 'ni'))


def _size(d):
    return len(json.dumps(d, separators=(',', ':')).encode()) + 40  # + the synced stamp


def _key(acct, ini):
    return str(acct or '') + '|' + re.sub(r'[^A-Z]', '', str(ini or '').upper())


def split(whole, soft=SOFT, hard=HARD):
    """(main, archive, report) for one whole data/patients doc. The whole doc is not changed."""
    pts = whole.get('patients') or []
    closed_keys, open_keys = set(), set()
    for p in pts:
        (closed_keys if p.get('status') in CLOSED else open_keys).add(_key(p.get('acct'), p.get('ini')))
    gone = closed_keys - open_keys  # account + initials where every patient is closed
    take = {'patients': [i for i, p in enumerate(pts) if p.get('status') in CLOSED],
            'log': [i for i, e in enumerate(whole.get('log') or []) if _key(e.get('acct'), e.get('ini')) in gone],
            'notes': [i for i, e in enumerate(whole.get('notes') or []) if _key(e.get('acct'), e.get('ini')) in gone]}
    report = {'closed': len(take['patients']), 'log': len(take['log']), 'notes': len(take['notes']), 'extra': []}

    def parts():
        main = {k: v for k, v in whole.items() if k not in ('split', 'parts')}
        arch = {}
        for sec, ix in SECTIONS:
            rows = whole.get(sec) or []
            t = set(take[sec])
            main[sec] = [r for i, r in enumerate(rows) if i not in t]
            arch[sec] = [rows[i] for i in sorted(t)]
            arch[ix] = sorted(t)
        stamp = hashlib.md5(json.dumps([[arch[ix], len(whole.get(sec) or [])] for sec, ix in SECTIONS]).encode()).hexdigest()[:10]
        main['split'] = arch['split'] = stamp
        main['parts'] = ['patients2']
        return main, arch

    main, arch = parts()
    if _size(main) > soft:  # still tight: day notes of open patients next
        n = len(whole.get('notes') or [])
        if n > len(take['notes']):
            report['extra'].append(f"{n - len(take['notes'])} day notes of open patients")
            take['notes'] = list(range(n))
            main, arch = parts()
    if _size(main) > soft:  # then the oldest log entries, as many as it takes
        log = whole.get('log') or []
        rest = sorted((i for i in range(len(log)) if i not in set(take['log'])), key=lambda i: str(log[i].get('date') or ''))
        moved = 0
        while rest and _size(main) > soft:
            step = rest[:max(1, len(rest) // 8)]
            rest = rest[len(step):]
            take['log'] = take['log'] + step
            moved += len(step)
            main, arch = parts()
        report['extra'].append(f'{moved} older log entries of open patients')
    report['main'], report['archive'] = _size(main), _size(arch)
    for name, d in (('data/patients', main), ('data/patients2', arch)):
        if _size(d) > hard:
            raise SystemExit(f'STOP: {name} would be {_size(d):,} bytes, over the {hard:,} limit even after the split. '
                             'Nothing was written. Tell AJ; do not trim anything.')
    return main, arch, report


def join(main, arch):
    """The whole doc from its two parts. Without an archive the main doc is returned as it is."""
    if not arch:
        return main
    out = {k: v for k, v in main.items() if k not in ('split', 'parts')}
    exact = main.get('split') is not None and main.get('split') == arch.get('split')
    for sec, ix in SECTIONS:
        rows = list(main.get(sec) or [])
        add, pos = arch.get(sec) or [], arch.get(ix) or []
        if exact and len(pos) == len(add):
            for i, r in sorted(zip(pos, add), key=lambda x: x[0]):
                rows.insert(min(i, len(rows)), r)
        else:  # the two docs are from different writes: add what the main doc does not already have
            if sec == 'patients':
                have = {p.get('id') for p in rows}
                rows += [r for r in add if r.get('id') not in have]
            else:
                have = {json.dumps(r, sort_keys=True) for r in rows}
                rows += [r for r in add if json.dumps(r, sort_keys=True) not in have]
        out[sec] = rows
    return out


def _doc(path):
    d = json.load(open(path))
    return d.get('data', d) if isinstance(d, dict) and isinstance(d.get('data'), dict) and 'patients' not in d else d


def load(path):
    """Chi West's patients data as one doc. `path` is data/patients.json (the archive is patients2.json beside it) or
    the data folder. Stops when the main doc says it is split and the archive is not there: never build a page or a
    list from half the patients."""
    if os.path.isdir(path):
        path = os.path.join(path, 'patients.json')
    main = _doc(path)
    if not main.get('split'):
        return main
    side = os.path.join(os.path.dirname(os.path.abspath(path)), 'patients2.json')
    if not os.path.isfile(side):
        raise SystemExit(f'STOP: {path} is the main part of a split patients file and {side} (data/patients2, the patients '
                         'archive) is not beside it. Export the whole `data` collection, both docs.')
    return join(main, _doc(side))


def differences(a, b):
    """Field-by-field differences between two whole docs (`synced` left out)."""
    bad = []
    for k in sorted(set(a) | set(b)):
        if k in ('synced', 'split', 'parts') or a.get(k) == b.get(k):
            continue
        x, y = a.get(k), b.get(k)
        if isinstance(x, list) and isinstance(y, list):
            if len(x) != len(y):
                bad.append(f'{k}: {len(x)} rows against {len(y)}')
            for i, (r, s) in enumerate(zip(x, y)):
                if r != s:
                    f = sorted(f for f in set(r) | set(s) if r.get(f) != s.get(f)) if isinstance(r, dict) and isinstance(s, dict) else []
                    bad.append(f"{k}[{i}] {(r.get('id') or r.get('ini') or '') if isinstance(r, dict) else ''}: differs in {', '.join(f) or 'value'}")
        else:
            bad.append(f'{k}: differs')
    return bad


def main_cli():
    a = sys.argv[1:]
    if len(a) == 3 and a[0] == '--check':
        whole, got = _doc(a[1]), load(a[2])
        bad = differences(whole, got)
        for b in bad[:40]:
            print('JOIN DIFFERS: ' + b)
        if bad:
            sys.exit(2)
        fields = sum(len(r) for sec, _ in SECTIONS for r in whole.get(sec) or []) + sum(len(r) for r in whole.get('visits') or [])
        print(f"JOIN OK: {len(whole.get('patients') or [])} patients, {len(whole.get('visits') or [])} visits, "
              f"{len(whole.get('log') or [])} log entries, {len(whole.get('notes') or [])} day notes, "
              f"{len(whole.get('events') or [])} events; all {fields:,} fields equal, same order")
    elif len(a) == 2:
        json.dump(load(a[0]), open(a[1], 'w'), separators=(',', ':'))
        print(a[1])
    else:
        sys.exit(__doc__)


if __name__ == '__main__':
    main_cli()
