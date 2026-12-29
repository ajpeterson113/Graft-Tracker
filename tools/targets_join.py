#!/usr/bin/env python3
"""Chi West's targets data is kept in two docs (AJ 12/29: "And yes split targets data"), like the patients file.

A Chi West document holds 256 KiB and `data/targets` had reached about 94% of that. Nothing is deleted or shortened to
make room; the sync writes it as two docs:

    data/targets    every target, with everything a list, a filter or a search needs (name, tier, area, practice,
                    office, phone, NPI, stage, follow-up, claims counts, flags), and the route plans
    data/targets2   the longer details of the same targets, by target id: {split, by: {<id>: {field: value}}}
                    (DETAIL below: office list with weekdays, touch history, why a target, notes)

No target is only in the second doc, so a reader that needs just the basics (the Monday web refresh, research on tap)
finds every target in data/targets. `join(main, more)` gives back exactly the one doc the sync built. Chi West joins
the two when they load (`joinTgts()` in the page); assoc_view.py reads both through `load()`.

When the main doc is still over SOFT bytes the fields in MORE move too, one at a time, until it fits. The script stops
when either doc would be over HARD bytes; the answer is then a third doc, never a trim.

Usage:
    python3 -I tools/targets_join.py CW/data OUT.json              join an export's two docs into one file
    python3 -I tools/targets_join.py --check WHOLE.json CW/data    compare a whole doc with the two parts, field by field
"""
import hashlib, json, os, sys

DETAIL = ('locs', 'locNote', 'hist', 'angle', 'onote', 'notes')
MORE = ('fit', 'obj', 'emailFmt', 'lunch', 'where', 'using', 'role', 'hospFull')
SOFT = 205000
HARD = 250000  # a doc over this is refused by Chi West (256 KiB = 262,144)


def _size(d):
    return len(json.dumps(d, separators=(',', ':')).encode()) + 40  # + the synced stamp


def _stamp(by):
    return hashlib.md5(json.dumps(by, sort_keys=True).encode()).hexdigest()[:10]


def split(whole, soft=SOFT, hard=HARD):
    """(main, more, report) for one whole data/targets doc. The whole doc is not changed."""
    rows = whole.get('targets') or []
    ids = [t.get('id') for t in rows]
    if not all(ids) or len(set(ids)) != len(ids):
        raise SystemExit('STOP: a target has no id, or two targets share one, so the targets file cannot be split. Nothing was written.')
    fields, extra = list(DETAIL), []

    def parts():
        by = {t['id']: {k: t[k] for k in fields if k in t} for t in rows}
        by = {i: d for i, d in by.items() if d}
        main = {k: v for k, v in whole.items() if k not in ('split', 'parts')}
        main['targets'] = [{k: v for k, v in t.items() if k not in fields} for t in rows]
        main['split'] = _stamp(by)
        main['parts'] = ['targets2']
        return main, {'by': by, 'split': main['split']}

    main, more = parts()
    for k in MORE:
        if _size(main) <= soft:
            break
        fields.append(k)
        extra.append(k)
        main, more = parts()
    for name, d in (('data/targets', main), ('data/targets2', more)):
        if _size(d) > hard:
            raise SystemExit(f'STOP: {name} would be {_size(d):,} bytes, over the {hard:,} limit even after the split. '
                             'Nothing was written. Tell AJ; do not trim anything.')
    return main, more, {'main': _size(main), 'more': _size(more), 'extra': extra}


def join(main, more):
    """The whole doc from its two parts. A main doc that is not split is returned as it is."""
    if not main.get('split'):
        return main
    by = (more or {}).get('by') or {}
    out = {k: v for k, v in main.items() if k not in ('split', 'parts')}
    out['targets'] = [dict(t, **(by.get(t.get('id')) or {})) for t in main.get('targets') or []]
    return out


def _doc(path):
    d = json.load(open(path))
    return d['data'] if isinstance(d.get('data'), dict) and 'targets' not in d and 'by' not in d else d


def load(path):
    """Chi West's targets data as one doc. `path` is data/targets.json (targets2.json is read from the same folder) or
    the data folder. Stops when the second part is missing or from another write: never build a page from half of it."""
    if os.path.isdir(path):
        path = os.path.join(path, 'targets.json')
    main = _doc(path)
    if not main.get('split'):
        return main
    side = os.path.join(os.path.dirname(os.path.abspath(path)), 'targets2.json')
    if not os.path.isfile(side):
        raise SystemExit(f'STOP: {path} is the first part of the targets data and {side} (data/targets2) is not beside it. '
                         'Export the whole `data` collection, both docs.')
    more = _doc(side)
    if more.get('split') != main['split'] or _stamp(more.get('by') or {}) != main['split']:
        raise SystemExit('STOP: data/targets and data/targets2 are from different writes. Export the whole `data` collection again.')
    return join(main, more)


def differences(a, b):
    """Field-by-field differences between two whole docs (`synced` left out)."""
    bad = [f'{k}: differs' for k in sorted(set(a) | set(b)) if k not in ('synced', 'split', 'parts', 'targets') and a.get(k) != b.get(k)]
    x, y = a.get('targets') or [], b.get('targets') or []
    if len(x) != len(y):
        bad.append(f'targets: {len(x)} rows against {len(y)}')
    for i, (r, s) in enumerate(zip(x, y)):
        f = sorted(k for k in set(r) | set(s) if (k in r) != (k in s) or r.get(k) != s.get(k))
        if f:
            bad.append(f"targets[{i}] {r.get('id')}: differs in {', '.join(f)}")
    return bad


def main_cli():
    a = sys.argv[1:]
    if len(a) == 3 and a[0] == '--check':
        whole, got = _doc(a[1]), load(a[2])
        bad = differences(whole, got)
        for b in bad[:40]:
            print('TARGETS JOIN DIFFERS: ' + b)
        if bad:
            sys.exit(2)
        rows = whole.get('targets') or []
        print(f"TARGETS JOIN OK: {len(rows)} targets, {len(whole.get('plans') or {})} plans; all {sum(len(r) for r in rows):,} fields equal, same order")
    elif len(a) == 2 and not a[0].startswith('--'):
        json.dump(load(a[0]), open(a[1], 'w'), separators=(',', ':'))
        print(a[1])
    else:
        sys.exit(__doc__)


if __name__ == '__main__':
    main_cli()
