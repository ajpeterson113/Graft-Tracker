#!/usr/bin/env python3
"""Move Chi West's db between a project session's artifact tools and the folders the refresh scripts read.

A session in the project (a thread, a scheduled run) has the claude-artifacts db_* tools, not ArtifactData's out_dir and
batch. db_list with as_file true saves a collection as one text file, one JSON line per document; the scripts want
<folder>/<collection>/<doc id>.json. This does the two conversions, so nobody writes them by hand on every run.

    python3 -I tools/cw_db.py unpack CW data=FILE actions=FILE1 actions=FILE2 patients=FILE ...
        FILE is the path db_list printed. Give every page of a collection (follow nextCursor; `actions` has more than one).
        A collection's folder is replaced by what the files hold. Versions go to CW/versions.json ("collection/id").
        meta, months and files go into DB the same way: unpack DB meta=FILE months=FILE files=FILE
    python3 -I tools/cw_db.py new CW
        lists what is waiting: `actions` and `uploads` with status "new", oldest first (ids, kinds, no names), and the
        repo's inbox folders that are not in the Project files' tracker-live/inbox-filed.json yet
    python3 -I tools/cw_db.py payload WORK CW DB LIST.json [LIST.json ...]
        turns the write lists the scripts make (OUT/writes.json, OUT_CW/batches.json, OUT/status.json, or your own list of
        {op, collection, doc_id, file_path | data}) into calls for db_write_files: WORK/call-1.json, call-2.json ..., each the
        value of `files`, every existing doc pinned with the version in CW/versions.json or DB/versions.json. Send the calls
        in order. Lists are kept in the order given and data/core and the status changes stay last. A `delete` can't travel in
        db_write_files: it is printed for a db_write call.
"""
import json
import os
import re
import shutil
import sys

LIMIT, MAX_FILES = 900_000, 50


def stop(msg):
    sys.exit('STOP: ' + msg)


def rows(path):
    for n, line in enumerate(open(path, encoding='utf-8'), 1):
        line = line.strip()
        if not line.startswith('{'):
            continue
        d = json.loads(line)
        if 'id' not in d:
            continue
        if d.get('tooLarge') or not isinstance(d.get('data'), dict):
            stop(f'{path} line {n}: {d["id"]} came without its data (too large); read it with db_get as_file')
        yield d


def load(path, default):
    return json.load(open(path, encoding='utf-8')) if os.path.exists(path) else default


def unpack(root, pairs):
    vp = os.path.join(root, 'versions.json')
    vers, done = load(vp, {}), {}
    for pair in pairs:
        coll, _, path = pair.partition('=')
        if not re.fullmatch(r'[a-z0-9_]+', coll) or not os.path.exists(path):
            stop(f'expected collection=file, got {pair}')
        folder = os.path.join(root, coll)
        if coll not in done:
            shutil.rmtree(folder, ignore_errors=True)
            os.makedirs(folder)
            vers = {k: v for k, v in vers.items() if not k.startswith(coll + '/')}
            if coll == 'data':
                vers = {k: v for k, v in vers.items() if '/' in k}
            done[coll] = 0
        for d in rows(path):
            if '/' in d['id'] or d['id'].startswith('.'):
                stop(f'odd document id in {coll}: {d["id"]}')
            json.dump(d['data'], open(os.path.join(folder, d['id'] + '.json'), 'w', encoding='utf-8'))
            vers[f'{coll}/{d["id"]}'] = d['version']
            if coll == 'data':
                vers[d['id']] = d['version']  # chiwest_sync.py looks a data doc up by its bare id
            done[coll] += 1
    json.dump(vers, open(vp, 'w'), indent=0)
    for coll, n in done.items():
        print(f'{coll}: {n} documents' + ('  <-- exactly a full page: is there a nextCursor?' if n and n % 1000 == 0 else ''))


def new(root):
    n = 0
    for coll in ('actions', 'uploads'):
        folder = os.path.join(root, coll)
        if not os.path.isdir(folder):
            stop(f'{folder} is missing')
        docs = [(f[:-5], load(os.path.join(folder, f), {})) for f in os.listdir(folder)]
        docs = [(i, d) for i, d in docs if d.get('status') == 'new']
        for i, d in sorted(docs, key=lambda x: str(x[1].get('created') or x[1].get('uploaded') or '')):
            n += 1
            print(f"{coll}/{i}  {d.get('kind')}  {d.get('created') or d.get('uploaded') or ''}  "
                  f"{d.get('ini') or ''} {d.get('pid') or d.get('caseId') or d.get('target') or ''}".rstrip())
    live = os.environ.get('CW_LIVE') or '/mnt/project-files/tracker-live'
    filed = set(load(os.path.join(live, 'inbox-filed.json'), []))
    inbox = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'inbox')
    for sub in ('email', 'new-patients', 'associate-notes'):
        for x in sorted(os.listdir(os.path.join(inbox, sub))) if os.path.isdir(os.path.join(inbox, sub)) else []:
            if x != 'README.md' and f'{sub}/{x}' not in filed:
                n += 1
                print(f'inbox/{sub}/{x}')
    print(f'{n} waiting')


def payload(work, cw, db, lists):
    vers = dict(load(os.path.join(db, 'versions.json'), {}))
    vers.update(load(os.path.join(cw, 'versions.json'), {}))
    if not vers:
        stop('no versions.json: run unpack first')
    os.makedirs(work, exist_ok=True)
    for f in os.listdir(work):
        if re.fullmatch(r'(call-\d+|status-.*)\.json', f):
            os.remove(os.path.join(work, f))
    writes, deletes, seen = [], [], set()
    for path in lists:
        got = json.load(open(path, encoding='utf-8'))
        for w in [x for b in got for x in (b if isinstance(b, list) else [b])]:
            key = f"{w['collection']}/{w['doc_id']}"
            if key in seen:
                stop(f'{key} is written twice')
            seen.add(key)
            if w['op'] == 'delete':
                deletes.append({'op': 'delete', 'path': key, 'ifVersion': vers.get(key)})
                continue
            fp = w.get('file_path')
            if not fp:
                fp = os.path.abspath(os.path.join(work, 'status-' + key.replace('/', '-') + '.json'))
                json.dump(w['data'], open(fp, 'w', encoding='utf-8'))
            out = {'op': w['op'], 'path': key, 'file_path': os.path.abspath(fp)}
            if key in vers:
                out['ifVersion'] = vers[key]
            elif w['op'] == 'update' or w.get('if_version') not in (None, 'VERSION'):
                stop(f'{key}: no version on file, list its collection again')
            writes.append((out, os.path.getsize(fp), w['collection']))
    # tracker build first, then data (core last), then everything else (status changes) with or after the data
    rank = lambda c, p: 0 if c in ('files', 'meta', 'months') else 2 if p == 'data/core' else 1 if c == 'data' else 3
    writes.sort(key=lambda x: rank(x[2], x[0]['path']))
    calls, cur, size = [], [], 0
    pair = {'data/patients', 'data/patients2'}
    writes.sort(key=lambda x: (rank(x[2], x[0]['path']), x[0]['path'] not in pair))
    for i, (w, s, _) in enumerate(writes):
        need = s
        if w['path'] in pair and not any(x['path'] in pair for x in cur):
            need = sum(q for x, q, _ in writes if x['path'] in pair)  # the two patients docs never split
        if cur and (size + need > LIMIT or len(cur) >= MAX_FILES - (1 if w['path'] in pair else 0)):
            calls.append(cur)
            cur, size = [], 0
        cur.append(w)
        size += s
    if cur:
        calls.append(cur)
    for i, c in enumerate(calls, 1):
        p = os.path.join(work, f'call-{i}.json')
        json.dump(c, open(p, 'w'), indent=1)
        print(f'--- db_write_files call {i} of {len(calls)}: {len(c)} document(s), '
              f'{sum(os.path.getsize(x["file_path"]) for x in c):,} bytes ({p})')
        print(json.dumps(c))
    if deletes:
        print('--- db_write, after the calls above: ' + json.dumps(deletes))
    if not calls:
        print('nothing to write')


if __name__ == '__main__':
    a = sys.argv[1:]
    if len(a) >= 3 and a[0] == 'unpack':
        unpack(a[1], a[2:])
    elif len(a) == 2 and a[0] == 'new':
        new(a[1])
    elif len(a) >= 5 and a[0] == 'payload':
        payload(a[1], a[2], a[3], a[4:])
    else:
        sys.exit(__doc__)
