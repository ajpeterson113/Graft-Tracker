#!/usr/bin/env python3
"""AJ's weekly copy of the master tracker, checked against Chi West before it is sent (Sundays 8:30 AM, AJ 12/29/26).

    python3 -I tools/weekly_export.py WORK

WORK/CW holds Chi West's `data`, WORK/DB its `meta`, `months` and `files` (db_list as_file, then tools/cw_db.py unpack). It
writes the tracker Chi West holds to "Project files/tracker/weekly/Graft Tracker BIOT Chicago West <date>.xlsx", every tab
and formula as it is, recalculated on Chicago time, builds the app's numbers again from that file and compares them with
what Chi West shows. Nothing is written to Chi West or the repo.

Exit 0: EXPORT OK. Exit 2: the file is there, but each DIFF line is a figure that does not match: put them first in the message.
"""
import datetime as dt
import json
import os
import shutil
import subprocess
import sys
from zoneinfo import ZoneInfo

import openpyxl

T = os.path.dirname(os.path.abspath(__file__))
OUT = os.environ.get('CW_WEEKLY') or '/mnt/project-files/tracker/weekly'
ENV = dict(os.environ, TZ='America/Chicago')
load = lambda *p: json.load(open(os.path.join(*p), encoding='utf-8'))


def run(script, *args, ok=(0,)):
    r = subprocess.run([sys.executable, '-I', os.path.join(T, script), *args], env=ENV, capture_output=True, text=True)
    if r.returncode not in ok:
        sys.exit(f'STOP: {script} failed (exit {r.returncode}), no file to send.\n{(r.stdout + r.stderr)[-3000:]}')
    return r


def diff(a, b, path, out):
    if isinstance(a, dict) and isinstance(b, dict):
        for k in sorted(set(a) | set(b)):
            diff(a.get(k), b.get(k), f'{path} {k}'.strip(), out)
    elif isinstance(a, list) and isinstance(b, list) and len(a) == len(b):
        for i, (x, y) in enumerate(zip(a, b)):
            name = next((str(x[k]) for k in ('short', 'acct', 'tab', 'm', 'p', 'id') if isinstance(x, dict) and x.get(k)), str(i + 1))
            diff(x, y, f'{path} {name}', out)
    elif isinstance(a, (int, float)) and isinstance(b, (int, float)):
        if abs(a - b) > .005:
            out.append(f'DIFF {path}: the Excel has {a:,.2f}, Chi West has {b:,.2f}')
    elif (a or None) != (b or None):
        out.append(f'DIFF {path}: the Excel has {str(a)[:80]}, Chi West has {str(b)[:80]}')


def main(work):
    w = os.path.abspath(work)
    cw, db, tmp = os.path.join(w, 'CW'), os.path.join(w, 'DB'), os.path.join(w, 'EXPORT')
    shutil.rmtree(tmp, ignore_errors=True)
    os.makedirs(tmp)
    x = os.path.join(tmp, 'tracker.xlsx')
    run('graft_app.py', 'xlsx', os.path.join(db, 'files'), x)
    run('recalc.py', x)
    out, no = os.path.join(tmp, 'OUT'), os.path.join(tmp, 'no-case-sheets')
    run('graft_app.py', 'build', x, no, out, f'--prev={db}', '--name=export.xlsx')
    bad = []
    new, app = load(out, 'meta', 'snap.json'), load(cw, 'data', 'core.json')
    for k in ('sales', 'forecast', 'accounts', 'months', 'tabs'):
        diff(new.get(k), app.get(k), k, bad)
    diff({k: v for k, v in new['year'].items()}, app.get('year'), 'year', bad)
    f = ('date', 'ini', 'acct', 'product', 'size', 'lots', 'price', 'po', 'submitted', 'status')
    cases = lambda docs: {c['id']: {k: c.get(k) for k in f} for d in docs for c in d['cases']}
    months = [n for n in sorted(os.listdir(os.path.join(db, 'months'))) if n.endswith('.json')]
    built = [n for n in sorted(os.listdir(os.path.join(out, 'months'))) if n.endswith('.json')]
    live = cases(load(db, 'months', n) for n in months)
    diff(cases(load(out, 'months', n) for n in built), live, 'case', bad)
    for c in load(cw, 'data', 'cases.json')['cases']:          # what the app lists
        diff(live.get(c['id'], {}).get('price'), c.get('price'), f"case {c['id']} price", bad)
    r = run('reconcile.py', os.path.join(cw, 'data'), ok=(0, 2))
    bad += [s for s in r.stdout.splitlines() if 'FAILED' in s]
    wb = openpyxl.load_workbook(x, data_only=True)
    for row in wb['Analytics'].iter_rows():
        for c in row:
            if isinstance(c.value, str) and ('is missing $' in c.value or 'is off the month total' in c.value or 'missing a size' in c.value):
                bad.append(f'DIFF Analytics {c.coordinate}: {c.value}')
    day = dt.datetime.now(ZoneInfo('America/Chicago')).date().isoformat()
    os.makedirs(OUT, exist_ok=True)
    dest = os.path.join(OUT, f'Graft Tracker BIOT Chicago West {day}.xlsx')
    shutil.copyfile(x, dest)
    s = new['sales']
    booked = sum(c['price'] or 0 for d in (load(out, 'months', n) for n in built) for c in d['cases']
                 if d['tab'] == new['period']['tab'] and not str(c['product']).upper().startswith('VERSAJET'))
    print(f"FILE {dest}")
    print(f"{len(wb.sheetnames)} tabs, {len(live)} cases. {new['period']['id']} booked ${s['total']:,.2f} (rows add to ${booked:,.2f}), year to date in SFDC ${new['year']['sfdcYtd']:,.2f}")
    if abs(booked - s['total']) > .005:
        bad.append('DIFF booked: the rows and the tab total differ')
    print('\n'.join(bad) if bad else 'EXPORT OK: every figure and case in the file matches Chi West')
    return 2 if bad else 0


if __name__ == '__main__':
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    sys.exit(main(sys.argv[1]))
