#!/usr/bin/env python3
"""The week both trackers run side by side (1/4 to 1/10/27): the Excel still counts, the records have to match it.

    python3 -I tools/side_by_side.py WORK

tools/cw_refresh.py runs it after every full build. WORK/MASTER.xlsx is the recalculated tracker and WORK/OUT what was built
from it. This files the same changes into the tracker records (tools/tracker_store.py), makes a tracker from the records with
the math of tools/tracker_math.py, builds the app's documents from that one and compares both: every cell of the two books and
every field Chi West gets. It changes nothing in Chi West, in MASTER.xlsx or in OUT, and it never stops a refresh.

The records are kept as tracker-live/records.zip in the Project files, one line per run in tracker-live/side-by-side.json.
Prints SIDE BY SIDE OK, or SIDE BY SIDE DIFF with each difference; tell AJ nothing about an OK, put a DIFF in the reply.
"""
import datetime as dt
import json
import os
import shutil
import subprocess
import sys
import zipfile
from zoneinfo import ZoneInfo

T = os.path.dirname(os.path.abspath(__file__))
LIVE = os.environ.get('CW_LIVE') or '/mnt/project-files/tracker-live'
ENV = dict(os.environ, TZ='America/Chicago')
SKIP = {'updated', 'bytes'}     # when and how big a file is, not what it says


def run(script, *args, ok=(0,)):
    r = subprocess.run([sys.executable, '-I', os.path.join(T, script), *args], env=ENV, capture_output=True, text=True)
    if r.returncode not in ok:
        raise RuntimeError(f'{script} {args[0]}: {(r.stdout + r.stderr)[-700:]}')
    return r.stdout


def fields(a, b, path, bad, n):
    if isinstance(a, dict) and isinstance(b, dict):
        for k in list(a) + [k for k in b if k not in a]:
            if k not in SKIP:
                fields(a.get(k), b.get(k), f'{path} {k}', bad, n)
    elif isinstance(a, list) and isinstance(b, list) and len(a) == len(b):
        for i, (x, y) in enumerate(zip(a, b)):
            fields(x, y, f'{path} {i + 1}', bad, n)
    else:
        n[0] += 1
        num = all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in (a, b))
        if abs(a - b) > 1e-6 if num else a != b:
            bad.append(f'{path}: Excel {str(a)[:80]} / records {str(b)[:80]}')


def main(work):
    w, now = os.path.abspath(work), dt.datetime.now(ZoneInfo('America/Chicago'))
    master, out, rec, book, out2 = (os.path.join(w, x) for x in ('MASTER.xlsx', 'OUT', 'RECORDS', 'FROM-RECORDS.xlsx', 'OUT_RECORDS'))
    kept, log = os.path.join(LIVE, 'records.zip'), os.path.join(LIVE, 'side-by-side.json')
    for d in (rec, out2):
        shutil.rmtree(d, ignore_errors=True)
    if os.path.exists(kept):
        with zipfile.ZipFile(kept) as z:
            z.extractall(rec)
        did = run('tracker_store.py', 'save', rec, master, '--by=side by side').strip().splitlines()[-1]
    else:
        did = run('tracker_store.py', 'split', master, rec).strip().splitlines()[-1]
    snap = json.load(open(os.path.join(out, 'meta', 'snap.json'), encoding='utf-8'))
    run('tracker_store.py', 'build', rec, book, f"--today={snap['today']}")
    same = run('tracker_store.py', 'same', master, book, ok=(0, 2)).strip().splitlines()
    bad = ['cell ' + x for x in same[:-1]]
    args = [a for a in (os.path.join(w, 'case-sheets'),) if os.path.isdir(a)] or [os.path.join(w, 'no-case-sheets')]
    run('graft_app.py', 'build', book, args[0], out2, f"--prev={os.path.join(w, 'DB')}", f"--name={snap['file']['name']}", f"--today={snap['today']}")
    n = [0]
    for c in ('meta', 'months'):
        have = {f for d in (out, out2) for f in os.listdir(os.path.join(d, c)) if f.endswith('.json')}
        for f in sorted(have):
            p = [os.path.join(d, c, f) for d in (out, out2)]
            if not all(map(os.path.exists, p)):
                bad.append(f'{c}/{f} is on one side only')
                continue
            fields(*(json.load(open(x, encoding='utf-8')) for x in p), f'{c}/{f[:-5]}', bad, n)
    z = kept + '.new'
    os.makedirs(LIVE, exist_ok=True)
    with zipfile.ZipFile(z, 'w', zipfile.ZIP_DEFLATED) as f:
        for d, _, names in os.walk(rec):
            for x in names:
                if d != rec:
                    f.write(os.path.join(d, x), os.path.relpath(os.path.join(d, x), rec))
    os.replace(z, kept)
    past = json.load(open(log, encoding='utf-8')) if os.path.exists(log) else []
    past.append({'at': now.isoformat(timespec='seconds'), 'today': snap['today'], 'records': did, 'fields': n[0], 'differences': len(bad), 'list': bad[:40]})
    json.dump(past, open(log, 'w', encoding='utf-8'), indent=1, ensure_ascii=False)
    for x in bad[:40]:
        print('SIDE BY SIDE DIFF ' + x)
    print(f'SIDE BY SIDE {"OK" if not bad else str(len(bad)) + " DIFFERENCES"}: every cell of the tracker and {n[0]:,} fields of the app compared; {did}')


if __name__ == '__main__':
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    try:
        main(sys.argv[1])
    except Exception as e:     # the Excel still counts: a failure here is told, and never holds up a refresh
        print(f'SIDE BY SIDE DID NOT RUN: {type(e).__name__}: {str(e)[:900]}')
