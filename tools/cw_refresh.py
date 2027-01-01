#!/usr/bin/env python3
"""The mechanical half of a Chi West refresh in one command (tools/chiwest_HOWTO.md steps 4 to 7).

It runs the same scripts in the same order the HOWTO gives, on Chicago time, and stops at the first one that fails. It decides
nothing and sends nothing: reading photos, filing rows, applying taps to records and sending the calls stay with the session that
runs it. Nothing is written to GitHub or into the clone; the GitHub pages come after it (tools/github_pages.py).

    python3 -I tools/cw_refresh.py WORK --start
    python3 -I tools/cw_refresh.py WORK MASTER.xlsx [--routed ROUTED.json] [--to-order FILE] [--resume]
    python3 -I tools/cw_refresh.py WORK --light [--routed ROUTED.json] [--patient-list]

WORK      a folder holding CW and DB, unpacked by tools/cw_db.py (list `patients`, `events`, `outreach`, `todos` ... again after
          writing to them, so CW holds what Chi West holds). Everything built goes under WORK too.
--start   writes WORK/MASTER.xlsx, the master tracker as Chi West holds it (`files/xlsx*`), hands AJ's tracker taps and uploads
          to the build, and lists everything that is waiting
MASTER    WORK/MASTER.xlsx with this run's filing in it. It stops when Chi West's copy changed after --start.
--routed  the taps and uploads this run applied: a JSON list of "actions/<id>" / "uploads/<id>" strings, or
          {"op": "update", "collection", "doc_id", "data"} objects when a doc needs more than its status. They go out with the
          refreshed data, never before it (AJ 11/23). What `graft_app.py mark` recorded is added by itself.
--resume  after new case sheet images were uploaded and recorded with `graft_app.py assets-add`: carry on after the build
--light   nothing changed on the tracker: rebuild only data/* and the Schedule page from the build Chi West holds.
          --patient-list rebuilds the patient list Excel first (a patient record changed).

LIVE = /mnt/project-files/tracker-live (or $CW_LIVE): case-sheets/ holds the case sheets made since 12/29, laid over the repo's
case-sheets folder for the build; "Chi West Patient List.xlsx" is the newest patient list. `--keep` (after the calls were sent)
saves this run's patient list there and the dated tracker Excel in /mnt/project-files/tracker.

It ends with the db_write_files calls (WORK/calls/call-N.json, printed) and the Schedule page file.
Exit 3: images to upload first. Any other failure: nothing may be sent.
"""
import argparse
import datetime as dt
import json
import os
import shutil
import subprocess
import sys
import time

T = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(T)
LIVE = os.environ.get('CW_LIVE') or '/mnt/project-files/tracker-live'
ENV = dict(os.environ, TZ='America/Chicago', CW_LIVE=LIVE)


def run(what, script, *args, ok=(0,), show=True):
    t = time.time()
    r = subprocess.run([sys.executable, '-I', os.path.join(T, script), *args], env=ENV, capture_output=True, text=True, cwd=REPO)
    print(f'== {what} ({time.time() - t:.0f}s)')
    if r.returncode not in ok:
        print(r.stdout[-6000:] + r.stderr[-3000:])
        sys.exit(f'STOP: {what} failed (exit {r.returncode}). Send nothing.')
    if show and r.stdout.strip():
        print(r.stdout.strip())
    if r.stderr.strip():
        print(r.stderr.strip()[-1500:])
    return r.stdout


HEAD = ('<!doctype html><html><head><meta charset=utf8><meta name=viewport content="width=device-width,initial-scale=1,viewport-fit=cover">'
        '<style>:root{color-scheme:light;box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}'
        'html{scroll-padding-top:env(safe-area-inset-top,0px)}body{margin:0;padding:0;font:14px -apple-system,BlinkMacSystemFont,sans-serif;'
        'background:#fff;color:#000}img{max-width:100%}[hidden]:not([hidden=until-found i]){display:none!important}</style></head><body>\n')


def whole_page(path):
    """publish_files sends the file as it is, so the Schedule page needs its own doctype, viewport and safe-area lines
    (the older Artifact publish added them); without them the phone layout is lost."""
    html = open(path, encoding='utf-8').read()
    if not html.lstrip().lower().startswith('<!doctype'):
        open(path, 'w', encoding='utf-8').write(HEAD + html.rstrip('\n') + '\n</body></html>\n')


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument('work')
    p.add_argument('master', nargs='?')
    p.add_argument('--routed')
    p.add_argument('--to-order')
    p.add_argument('--resume', action='store_true')
    p.add_argument('--light', action='store_true')
    p.add_argument('--patient-list', action='store_true')
    p.add_argument('--start', action='store_true')
    p.add_argument('--keep', action='store_true')
    a = p.parse_args()
    if bool(a.master) + a.light + a.start + a.keep != 1:
        p.error('give one of: MASTER.xlsx, --light, --start, --keep')
    w = os.path.abspath(a.work)
    cw, db, out, ocw, calls = (os.path.join(w, x) for x in ('CW', 'DB', 'OUT', 'OUT_CW', 'calls'))
    for d in [os.path.join(cw, x) for x in ('data', 'actions', 'uploads', 'patients', 'events', 'outreach', 'custom', 'plans',
                                            'intel', 'todos')] + [os.path.join(db, x) for x in ('meta', 'months', 'files')]:
        if not os.path.isdir(d):
            sys.exit(f'STOP: {d} is missing: list that collection and unpack it (tools/cw_db.py)')
    today = dt.datetime.now(dt.timezone.utc).astimezone(__import__('zoneinfo').ZoneInfo('America/Chicago'))
    live_pl = os.path.join(LIVE, 'Chi West Patient List.xlsx')
    old_pl = live_pl if os.path.exists(live_pl) else os.path.join(REPO, 'Chi_West_Patient_List.xlsx')
    xver = json.load(open(os.path.join(db, 'versions.json'))).get('files/xlsx')
    base = os.path.join(w, 'master-base.json')

    if a.start:
        run('master tracker from Chi West', 'graft_app.py', 'xlsx', os.path.join(db, 'files'), os.path.join(w, 'MASTER.xlsx'))
        json.dump(xver, open(base, 'w'))
        run('tracker taps and uploads', 'cw_taps.py', cw, db)
        run('waiting', 'cw_db.py', 'new', cw)
        return
    if a.keep:
        os.makedirs(LIVE, exist_ok=True)
        done = []
        if os.path.exists(os.path.join(w, 'PL.xlsx')):
            shutil.copyfile(os.path.join(w, 'PL.xlsx'), live_pl)
            done.append(live_pl)
        if os.path.isdir(out):
            dated = f'/mnt/project-files/tracker/Graft Tracker BIOT Chicago West {today:%Y-%m-%d}.xlsx'
            shutil.copyfile(os.path.join(w, 'MASTER.xlsx'), dated)
            done.append(dated)
        print('kept: ' + (', '.join(done) or 'nothing new'))
        return
    shutil.rmtree(ocw, ignore_errors=True)
    lists, pl = [], old_pl

    if not a.light:
        m = os.path.abspath(a.master)
        if not os.path.exists(base) or json.load(open(base)) != xver:
            sys.exit('STOP: this Excel was not started from the tracker Chi West holds now. Save this run\'s edits, run --start '
                     'again and put them into the new MASTER.xlsx.')
        sheets = os.path.join(w, 'case-sheets')
        shutil.rmtree(sheets, ignore_errors=True)
        os.makedirs(sheets)
        for src in (os.path.join(REPO, 'case-sheets'), os.path.join(LIVE, 'case-sheets')):
            for f in os.listdir(src) if os.path.isdir(src) else []:
                t = os.path.join(sheets, f)
                if os.path.lexists(t):
                    os.remove(t)
                os.symlink(os.path.join(src, f), t)
        if not a.resume:
            run('stock orders', 'stock_orders.py', m)
            run('grafts one by one (Analytics by product and size)', 'pieces.py', m)
            run('recalculate', 'recalc.py', m)
            shutil.rmtree(out, ignore_errors=True)
            run('tracker build', 'graft_app.py', 'build', m, sheets, out, f'--prev={db}',
                f'--name=Graft_Tracker_BIOT_Chicago_West_{today:%Y-%m-%d}.xlsx')
        up = os.path.join(out, 'upload.txt')
        if os.path.exists(up) and open(up).read().strip():
            print('IMAGES TO UPLOAD FIRST (upload_asset on Chi West, then graft_app.py assets-add OUT name=id ..., then --resume):')
            print(open(up).read())
            sys.exit(3)
        run('Chi West files / meta / months', 'graft_app.py', 'writes', out, db, '--hold-status', show=False)
        run('records beside the Excel', 'side_by_side.py', w)
        lists.append(os.path.join(out, 'writes.json'))
        gt = out
    else:
        gt = db

    run('size follows the last graft', 'size_carry.py', cw, ok=(0, 1, 2))
    if not a.light or a.patient_list:
        pl = os.path.join(w, 'PL.xlsx')
        run('patient list', 'patient_list.py', cw, pl, *(['--to-order', a.to_order] if a.to_order else ['--prev', old_pl]))
    run('Chi West data + reconcile', 'chiwest_sync.py', '--gt', gt, '--todos', os.path.join(cw, 'todos'), '--patients', pl,
        '--pdb', cw, '--targets', os.path.join(REPO, 'Chi_West_Surgeon_Targets.xlsx'), '--outreach', os.path.join(cw, 'outreach'),
        '--plans', os.path.join(cw, 'plans'), '--cw', cw, ocw)
    extra = []
    fo = run('case sheet and PO file map', 'chiwest_files.py', os.path.join(gt, 'meta', 'assets.json'), os.path.join(cw, 'data', 'files.json'),
             os.path.join(ocw, 'files.json'), '--uploads', os.path.join(cw, 'uploads'), '--cases', os.path.join(ocw, 'data', 'cases.json'),
             '--was', os.path.join(cw, 'data', 'cases.json'), *(['--status', os.path.join(out, 'status.json')] if not a.light else []))
    if 'unchanged' not in fo:
        extra.append({'op': 'set', 'collection': 'data', 'doc_id': 'files', 'file_path': os.path.join(ocw, 'files.json')})
    lists.append(os.path.join(ocw, 'batches.json'))
    if not a.light:
        run('in-app filings', 'inapp_check.py', cw, out, '--json', os.path.join(w, 'inapp_check.json'))

    # the Schedule page is built from the data that is about to be written: the new docs, and the live ones that don't change
    snap = os.path.join(w, 'SCHED_DATA')
    shutil.rmtree(snap, ignore_errors=True)
    shutil.copytree(os.path.join(cw, 'data'), snap)
    for f in os.listdir(os.path.join(ocw, 'data')):
        shutil.copy(os.path.join(ocw, 'data', f), snap)
    sched = os.path.join(w, 'SCHED')
    os.makedirs(sched, exist_ok=True)
    page = os.path.join(sched, 'index.html')
    run('Schedule page', 'assoc_view.py', os.path.join(snap, 'patients.json'), page, '--targets', os.path.join(snap, 'targets.json'),
        '--research', os.path.join(snap, 'research.json'))
    whole_page(page)

    # status changes: what graft_app.py marked, plus the routed taps
    held = json.load(open(os.path.join(out, 'status.json'))) if not a.light else []
    have = {f"{x['collection']}/{x['doc_id']}" for x in held}
    now = dt.datetime.now(dt.timezone.utc).isoformat(timespec='seconds').replace('+00:00', 'Z')
    for r in json.load(open(a.routed)) if a.routed else []:
        if isinstance(r, str):
            coll, _, did = r.partition('/')
            r = {'op': 'update', 'collection': coll, 'doc_id': did,
                 'data': {'actions': {'status': 'applied', 'appliedAt': now}, 'uploads': {'status': 'filed', 'filedAt': now}}[coll]}
        key = f"{r['collection']}/{r['doc_id']}"
        if key in have:
            held = [x if f"{x['collection']}/{x['doc_id']}" != key else dict(x, data=dict(x['data'], **r['data'])) for x in held]
        else:
            held.append(r)
    for name, rows in (('extra', extra), ('status', held)):
        f = os.path.join(w, name + '.json')
        json.dump(rows, open(f, 'w'), indent=1)
        lists.append(f)
    run('calls', 'cw_db.py', 'payload', calls, cw, db, *lists)
    print('Schedule page to publish: ' + page)


if __name__ == '__main__':
    main()
