#!/usr/bin/env python3
"""Check what Chi West filed by itself against what the sync filed (AJ 12/4: filed in app).

    python3 -I tools/inapp_check.py CW OUT [--json inapp_check.json]

CW   the Chi West export (CW/uploads/*.json), taken before the filing
OUT  the tracker build after the filing (OUT/months/*.json, from `graft_app.py build`)

Chi West reads a PO, case sheet or sticker photo when AJ uploads it and files the reading into what the app shows
at once, marked "Filed in app, not yet confirmed". What it showed is on the upload doc as `inapp`:
{how: newcase | po | sheet | stickers, caseId, po, lots, rows: [{date, acct, ini, product, size, qty, price, po,
lots, status}]}. The sync still reads the photo itself and files it by the rules; the app's reading is never the
source. This script then compares the two and prints one line per upload:

  INAPP OK <id>          the tracker says what the app showed
  INAPP FIX <id>: ...    they differ: what the app showed and what was filed. Every FIX line goes to AJ in the
                         reply (he was looking at the app's version), never silently.
  INAPP OPEN <id>: ...   nothing on the tracker matches yet (the upload was not filed in this run): it stays "new"
                         and the app keeps showing its own row. List it for AJ.

With --json it writes {upload id: {"ok": true|false, "at": now, "fix": text}} for the uploads that were filed:
add each as `inappCheck` to that upload's status update in the step-6 batch, so Chi West lists the corrections
under To file > Corrected at the sync. It changes nothing itself. Exit code 0 always: a FIX is a report, the
tracker (checked by tools/reconcile.py) is what gets published.
"""
import datetime
import json
import os
import re
import sys


def load_dir(path):
    out = {}
    if os.path.isdir(path):
        for f in sorted(os.listdir(path)):
            if f.endswith('.json'):
                d = json.load(open(os.path.join(path, f), encoding='utf-8'))
                out[f[:-5]] = d.get('data', d) if isinstance(d.get('data'), dict) and 'kind' not in d else d
    return out


def npo(v):
    return re.sub(r'[^A-Z0-9]', '', str(v or '').upper())


def nsz(v):
    return re.sub(r'\(x\d+\)|cm|disc|\s', '', str(v or '').lower()).replace('×', 'x')


def fam(v):
    v = str(v or '').upper()
    return 'GRAFIX' if v.startswith('GRAFIX') else 'STRAVIX' if v.startswith('STRAVIX') else 'OASIS' if v.startswith('OASIS') else v


def money(n):
    return '${:,.2f}'.format(n).replace('.00', '')


def status_of(c):
    s = c.get('status') or ''
    if s:
        return s
    sub = c.get('submitted') or ''
    return 'insfdc' if sub == 'In SFDC' else 'submitted' if sub == 'Yes' else ''


def sizes(rows):
    """{(family, size): units} over tracker rows or in-app rows; a combined size 'a (x2), b (x1)' is split."""
    out = {}
    for r in rows:
        f = fam(r.get('prod') or r.get('product'))
        parts = [p.strip() for p in str(r.get('sz') or r.get('size') or '').split(',') if p.strip()]
        for p in parts:
            m = re.search(r'\(x(\d+)\)', p)
            n = int(m.group(1)) if m else (int(r.get('qty') or 1) if len(parts) == 1 else 1)
            out[(f, nsz(p))] = out.get((f, nsz(p)), 0) + n
    return out


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--json')]
    jpath = next((sys.argv[i + 1] for i, a in enumerate(sys.argv) if a == '--json' and i + 1 < len(sys.argv)), None)
    if jpath and jpath in args:
        args.remove(jpath)
    if len(args) != 2:
        sys.exit(__doc__)
    cw, out = args
    cases = []
    for doc in load_dir(os.path.join(out, 'months')).values():
        cases += doc.get('cases', [])
    if not cases:
        sys.exit('STOP: no cases in ' + os.path.join(out, 'months'))
    by_id = {c.get('id'): c for c in cases if c.get('id')}
    now = datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds').replace('+00:00', 'Z')
    res, n = {}, 0
    for uid, u in load_dir(os.path.join(cw, 'uploads')).items():
        ia = u.get('inapp')
        if not isinstance(ia, dict) or ia.get('off') or u.get('status') != 'new':
            continue
        n += 1
        how, fixes, found = ia.get('how'), [], True
        rows = ia.get('rows') or []
        if how == 'newcase':
            po = npo(rows[0].get('po')) if rows else ''
            if po:
                mine = [c for c in cases if npo(c.get('po')) == po]
            else:
                r0 = rows[0] if rows else {}
                ini = re.sub(r'[^A-Z]', '', str(r0.get('ini') or '').upper())
                mine = [c for c in cases if c.get('date') == r0.get('date') and ini and
                        re.sub(r'[^A-Z]', '', str(c.get('ini') or '').upper()) == ini]
            if not mine:
                found = False
            else:
                a, b = round(sum(float(r.get('price') or 0) for r in rows), 2), round(sum(float(c.get('price') or 0) for c in mine), 2)
                if abs(a - b) > 0.005:
                    fixes.append(f'amount: the app showed {money(a)}, filed as {money(b)}')
                if sizes(rows) != sizes(mine):
                    show = lambda d: ', '.join(f'{k[0]} {k[1]} x{v}' for k, v in sorted(d.items()))
                    fixes.append(f'product: the app showed {show(sizes(rows))}, filed as {show(sizes(mine))}')
                accts = {c.get('acct') for c in mine}
                if rows and rows[0].get('acct') and rows[0]['acct'] not in accts and not any(
                        (c.get('short') or '') == rows[0]['acct'] for c in mine):
                    fixes.append(f"account: the app showed {rows[0]['acct']}, filed under {', '.join(sorted(x for x in accts if x))}")
                sa, sb = {r.get('status') for r in rows}, {status_of(c) for c in mine}
                if sa != sb and not (sa <= {'submitted'} and sb <= {'submitted', 'insfdc'}):
                    fixes.append(f"status: the app showed {', '.join(sorted(x or '?' for x in sa))}, filed as {', '.join(sorted(x or '?' for x in sb))}")
                if len({c.get('period') for c in mine}) == 1 and rows and rows[0].get('date') and mine[0].get('date') != rows[0]['date'] and po:
                    fixes.append(f"date: the app showed {rows[0]['date']}, filed on {mine[0].get('date')}")
        else:
            cid = str(ia.get('caseId') or '')
            c = by_id.get(cid)
            if how == 'po':
                hit = [x for x in cases if npo(x.get('po')) == npo(ia.get('po'))]
                if not hit:
                    found = False
                elif c is not None and c not in hit:
                    x = hit[0]
                    fixes.append(f"PO {ia.get('po')}: the app put it on {c.get('ini') or ''} {c.get('date')}, filed on {x.get('ini') or x.get('short') or ''} {x.get('date')}")
            else:
                lots = [str(l) for l in (ia.get('lots') or [])]
                if c is None:
                    hit = [x for x in cases if lots and any(l in (x.get('lots') or []) for l in lots)]
                    if hit:
                        c = hit[0]
                    else:
                        found = False if lots else found
                        if not lots:
                            found = False
                if c is not None:
                    missing = [l for l in lots if l not in (c.get('lots') or [])]
                    if missing:
                        fixes.append(f"lot / SN: the app read {', '.join(lots) or 'none'}, filed as {', '.join(c.get('lots') or []) or 'none'}")
                    if ia.get('po') and npo(c.get('po')) != npo(ia.get('po')):
                        fixes.append(f"PO: the app read {ia.get('po')} off the sheet, the row has {c.get('po') or 'no PO'}")
        if not found:
            print(f'INAPP OPEN {uid}: {how}, nothing on the tracker matches it yet; it stays "new" and Chi West keeps showing its own row')
            continue
        if fixes:
            print(f'INAPP FIX {uid}: ' + '; '.join(fixes))
        else:
            print(f'INAPP OK {uid}')
        res[uid] = {'ok': not fixes, 'at': now, 'fix': '; '.join(fixes)}
    if not n:
        print('INAPP: nothing was filed in app')
    if jpath:
        json.dump(res, open(jpath, 'w'), indent=1)


if __name__ == '__main__':
    main()
