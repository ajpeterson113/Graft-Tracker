#!/usr/bin/env python3
"""The GitHub pages after a filing or a sync (AJ 12/29): "Chi West Sales & POs", and the old pages until AJ has closed P12.

    python3 -I tools/github_pages.py WORK INDEX.html [--repo REPO] [--keep DIR]

WORK        the run's folder (tools/cw_refresh.py): WORK/CW holds data, actions, uploads and patients, WORK/DB holds meta, months and
            files, all listed again and unpacked AFTER the run's writes, so the pages are built from what Chi West holds
INDEX.html  Chi West's live page (read_file, slug = Chi West, paths ["index.html"])
REPO        an up-to-date clone of main to write into (default: this one)

1. tools/sales_page/build.py writes Chi-West-Sales-POs.md, its pictures and any case sheet a row links to, after checking every number.
2. While tools/sales_page/old_pages.json says {"update": true}, the old pages (README.md, tracker/, patients/, view/home*) are rebuilt
   too by tools/site/build_site.py, with the tracker Excel, the patient list and the case sheets they link to.
   AJ 12/29: "don't retire the old GitHub page until I close p12". The day he says P12 is closed, set "update" to false there and put
   the "Stopped updating" note with the new link on the old pages.

Exit 0: commit what changed. Exit 2: a number did not match; nothing was written, the last good pages stay, tell AJ the printed lines.
"""
import argparse
import json
import os
import shutil
import subprocess
import sys

T = os.path.dirname(os.path.abspath(__file__))
LIVE = os.environ.get('CW_LIVE') or '/mnt/project-files/tracker-live'


def run(*a):
    r = subprocess.run([sys.executable, '-I', *a], env=dict(os.environ, TZ='America/Chicago'))
    if r.returncode:
        sys.exit(r.returncode)


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument('work')
    p.add_argument('page')
    p.add_argument('--repo', default=os.path.dirname(T))
    p.add_argument('--keep')
    a = p.parse_args()
    cw, db, repo = os.path.join(a.work, 'CW'), os.path.join(a.work, 'DB'), os.path.abspath(a.repo)
    old = json.load(open(os.path.join(T, 'sales_page', 'old_pages.json')))['update']
    need = [os.path.join(cw, x) for x in ('data', 'actions', 'uploads')]
    if old:
        need += [os.path.join(cw, 'patients')] + [os.path.join(db, x) for x in ('meta', 'months', 'files')]
    for d in need:
        if not os.path.isdir(d):
            sys.exit(f'STOP: {d} is missing: list that collection and unpack it (tools/cw_db.py)')
    run(os.path.join(T, 'sales_page', 'build.py'), '--page', a.page, '--cw', cw, '--repo', repo, *(['--keep', a.keep] if a.keep else []))
    if not old:
        print('old pages: stopped (tools/sales_page/old_pages.json)')
        return
    run(os.path.join(T, 'graft_app.py'), 'xlsx', os.path.join(db, 'files'), os.path.join(repo, 'Graft_Tracker_BIOT_Chicago_West.xlsx'))
    pl = os.path.join(LIVE, 'Chi West Patient List.xlsx')
    if os.path.exists(pl):
        shutil.copyfile(pl, os.path.join(repo, 'Chi_West_Patient_List.xlsx'))
    sheets = os.path.join(LIVE, 'case-sheets')
    for f in sorted(os.listdir(sheets)) if os.path.isdir(sheets) else []:
        shutil.copyfile(os.path.join(sheets, f), os.path.join(repo, 'case-sheets', f))
    run(os.path.join(T, 'site', 'build_site.py'), '--app', db, '--patients', cw, '--repo', repo)
    print('old pages: rebuilt (until AJ closes P12)')


if __name__ == '__main__':
    main()
