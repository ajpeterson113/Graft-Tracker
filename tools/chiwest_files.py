#!/usr/bin/env python3
"""Chi West's case sheet image map (AJ 11/5: every case and PO in Chi West opens its real case sheet).

Cases carry their file names (cases[].files[].f). The page opens each image from Chi West's own asset store through
the db doc data/files {files: {name: {id: Chi West asset id}}}. Since 12/2/2026 the images are uploaded straight to
Chi West: the tracker build lists new ones in OUT/upload.txt, they are uploaded with Artifact publish (url = Chi West,
asset true, file_paths) and recorded with `graft_app.py assets-add`, which keeps OUT/meta/assets.json
{files: {name: asset id}}. This script turns that list into the data/files doc.

    python3 -I tools/chiwest_files.py OUT/meta/assets.json CW/data/files.json OUT_CW/files.json

Prints "changed" or "unchanged". When changed, ArtifactData set Chi West data/files from OUT_CW/files.json, pinned to
the version of CW/data/files.json. A case sheet that is re-made under the same name (a PO added to its banner) has to
be uploaded again and recorded with assets-add, or Chi West keeps showing the old image.

The PO's own file (AJ 12/30: "going forward add the file or photo to the case", "Don't add past ones"): with

    --uploads CW/uploads [--status OUT/status.json] [--cases OUT_CW/data/cases.json] [--was CW/data/cases.json]

the doc also gets `po` {PO number, letters and digits only: [{id, t: pdf | img, pg: [picture of each PDF page], a: account}]} from
every PO upload received since SINCE. The page's PO file button looks a case's PO number up there, so a file follows its PO:
it opens from every row on that PO, and from the case as soon as the PO is matched to it. An older PO is never added.
--status  what this run marks filed (graft_app.py mark), so a PO filed in this run is in the same write
--cases   the case list about to be written, --was the one Chi West shows now: used for the PO FILE CHECK lines, which go in
          the reply to AJ or get fixed in the run (a file with no PO number, on no row, or a new PO that came without its file)
"""
import argparse
import datetime as dt
import glob
import json
import os
import re

SINCE = dt.datetime(2026, 12, 31, 1, 7, 58, tzinfo=dt.timezone.utc)   # AJ's message; POs that came in before it stay as they are
OWN_NUMBERS = ('Romano Orthopaedics - Lombard',)   # Claude fills these PO numbers in itself (AJ 12/29), so no file comes with them

IMG = ('.jpg', '.jpeg', '.png')


def load(p):
    if not p or not os.path.exists(p):
        return {}
    d = json.load(open(p))
    return d.get('data', d) if isinstance(d.get('data'), dict) else d


def po_key(s):
    """the page's pofKey(): letters and digits only, without a leading PO"""
    return re.sub(r'^PO(?=\d)', '', re.sub(r'[^A-Z0-9]', '', str(s or '').upper()))


def when(s):
    try:
        t = dt.datetime.fromisoformat(str(s).replace('Z', '+00:00'))
        return t if t.tzinfo else t.replace(tzinfo=dt.timezone.utc)
    except ValueError:
        return None


def po_files(folder, status, cases, was):
    """({PO number: [file, ...]}, [lines to check])"""
    ups = {os.path.basename(p)[:-5]: load(p) for p in sorted(glob.glob(os.path.join(folder, '*.json')))}
    for w in (json.load(open(status)) if status and os.path.exists(status) else []):
        if w.get('collection') == 'uploads' and w.get('doc_id') in ups:
            ups[w['doc_id']] = dict(ups[w['doc_id']], **(w.get('data') or {}))
    rows = {}
    for c in cases:
        if c.get('po'):
            rows.setdefault(po_key(c['po']), []).append(c)
    out, check = {}, []
    for uid, u in sorted(ups.items(), key=lambda x: (str(x[1].get('uploaded') or ''), x[0])):
        t = when(u.get('uploaded'))
        if u.get('kind') != 'po' or u.get('dup') or u.get('status') == 'undone':
            continue
        if not t or t < SINCE:
            continue
        filed, case = u.get('status') == 'filed', u.get('case') or {}
        nums = u.get('po') or case.get('po') or (u.get('read') or {}).get('po') or ''
        nums = [k for k in map(po_key, nums if isinstance(nums, list) else re.split(r'[,;]', str(nums))) if k]
        fresh = filed and (when(u.get('filedAt')) or t) > dt.datetime.now(dt.timezone.utc) - dt.timedelta(hours=36)   # said for a day, not forever
        name = f"{uid} ({', '.join(nums) or 'no PO number'})"
        if not u.get('asset'):
            if fresh:
                check.append(f'{name}: filed without its PDF or photo')
            continue
        f = {'id': u['asset'], 't': 'pdf' if u.get('type') == 'application/pdf' else 'img'}
        if f['t'] == 'pdf':
            if u.get('pages'):
                f['pg'] = u['pages']
            else:
                check.append(f'{name}: the PDF has no page pictures yet (tools/po_file.py), so it opens as a PDF only')
        if not nums and filed:
            check.append(f'{name}: filed, but the upload has no PO number, so its file is on no case (set `po` on it)')
        for k in nums:
            hit = rows.get(k, [])
            accts = sorted({c['acct'] for c in hit})
            if case.get('acct') in accts:
                accts = [case['acct']]
            if fresh and not hit:
                check.append(f'{name}: no case in the app has PO {k}, so its file shows on none')
            if len(accts) > 1:
                check.append(f"{name}: PO {k} is at more than one account ({', '.join(accts)}); file it with its case")
                continue
            g = dict(f, **({'a': accts[0]} if accts else {}))
            if g not in out.setdefault(k, []):
                out[k].append(g)
    if was is not None:
        old = {c['id']: po_key(c.get('po')) for c in was}
        seen = {po_key(c.get('po')) for c in was}
        new = sorted({(c['po'], c['acct']) for c in cases if c.get('po') and po_key(c['po']) not in seen
                      and old.get(c['id']) != po_key(c['po']) and c['acct'] not in OWN_NUMBERS})
        for po, acct in new:
            if po_key(po) not in out:
                check.append(f'PO {po} ({acct}) is new on the tracker and its PDF or photo is not on file')
    return out, check


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('assets')
    ap.add_argument('live')
    ap.add_argument('out')
    for o in ('--uploads', '--status', '--cases', '--was'):
        ap.add_argument(o)
    a = ap.parse_args()
    assets = load(a.assets).get('files') or {}
    doc = load(a.live) or {}
    old = doc.get('files') or {}
    files = {}
    for name, aid in sorted(assets.items()):
        if not name.lower().endswith(IMG):
            continue
        prev = old.get(name) or {}
        files[name] = prev if prev.get('id') == aid else {'id': aid}
    out = {'files': files, 'about': 'Case sheet / transport log images in Chi West\'s own asset store, keyed by file name as '
                                    'months cases[].files[].f (from meta/assets), and the PO files by PO number (tools/chiwest_files.py)',
           'updated': dt.datetime.now(dt.timezone(dt.timedelta(hours=-6))).isoformat(timespec='seconds')}
    old_po, po, check = doc.get('po') or {}, doc.get('po') or {}, []
    if a.uploads:
        po, check = po_files(a.uploads, a.status, load(a.cases).get('cases') or [], load(a.was).get('cases') if a.was else None)
    if po:
        out['po'] = po
    json.dump(out, open(a.out, 'w'))
    gone = sorted(set(old) - set(files))
    print(('unchanged' if files == old and po == old_po else 'changed') + f': {len(files)} image(s) mapped, PO files on {len(po)} PO(s)' +
          (f'; dropped {len(gone)}: {", ".join(gone[:8])}' if gone else ''))
    for k in sorted(set(old_po) - set(po)):
        check.append(f'PO {k} had a file and has none now')
    for line in check:
        print('PO FILE CHECK ' + line)


if __name__ == '__main__':
    main()
