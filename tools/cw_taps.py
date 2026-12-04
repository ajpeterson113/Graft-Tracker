#!/usr/bin/env python3
"""Hand AJ's Chi West taps and uploads that touch the tracker to the tracker build (tools/graft_app.py).

    python3 -I tools/cw_taps.py CW DB

CW   Chi West db export: ArtifactData list with out_dir=CW for the collections `actions` and `uploads`
     (CW/actions/*.json, CW/uploads/*.json)
DB   the build's working folder: Chi West's `meta`, `months` and `files` collections exported with out_dir=DB.
     This script writes DB/actions/<id>.json and DB/uploads/<id>.json there, in the shape graft_app.py reads
     and with the SAME doc ids as Chi West, so the status changes graft_app.py prepares
     (`writes --hold-status` -> OUT/status.json) apply to the Chi West docs as they are.
     CW and DB must be different folders.

What goes across (until 12/2/2026 the Chi West sync copied these into the Graft Tracker app by hand):
- actions, status "new": `sfdc` {caseId, from, to} taps, and `note` taps that carry a caseId. Every other tap
  (patients, targets, to-dos) is applied in Chi West's own collections, see tools/chiwest_HOWTO.md.
- uploads: every doc with a file. kind stickers -> case_sheet, note -> other. `read`, `confirmed`, `mismatchOk`,
  `loc`, `orCase` are carried as they are. A caseId starting "q-" is a case AJ logged with a Grafted tap that is
  not on the tracker yet: caseId is left empty and the case details come from that tap. Uploads AJ removed as
  duplicates (`dup`) are left out. `inapp` (AJ 12/4: what Chi West filed by itself from the photo and is showing
  as "Filed in app, not yet confirmed") is carried too; a caseId starting "u-" is such a row, not on the tracker yet. Filed case sheet photos are passed too, so the build keeps showing them on
  their case until the repo has that case's sheet.
- an upload of kind note with no file becomes a note action.
"""
import json
import os
import sys


def load_dir(path):
    out = {}
    if os.path.isdir(path):
        for f in sorted(os.listdir(path)):
            if f.endswith('.json'):
                d = json.load(open(os.path.join(path, f), encoding='utf-8'))
                out[f[:-5].replace('@', '~')] = d.get('data', d) if isinstance(d.get('data'), dict) and 'kind' not in d else d
    return out


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    cw, db = sys.argv[1], sys.argv[2]
    if os.path.abspath(cw) == os.path.abspath(db):
        sys.exit('STOP: CW and DB must be different folders')
    if not os.path.isdir(os.path.join(db, 'months')):
        sys.exit('STOP: DB needs Chi West\'s months collection (DB/months/*.json)')
    cases = {}
    for doc in load_dir(os.path.join(db, 'months')).values():
        for c in doc.get('cases', []):
            cases[c['id']] = c
    acts, ups = load_dir(os.path.join(cw, 'actions')), load_dir(os.path.join(cw, 'uploads'))
    for sub in ('actions', 'uploads'):
        os.makedirs(os.path.join(db, sub), exist_ok=True)
        for f in os.listdir(os.path.join(db, sub)):
            if f.endswith('.json'):
                os.remove(os.path.join(db, sub, f))

    def ref(case_id, fallback):
        c = cases.get(case_id or '')
        if c:
            return {'acct': c['acct'], 'ini': c['ini'], 'date': c['date']}
        return {k: fallback.get(k) or '' for k in ('acct', 'ini', 'date')}

    n_act = n_up = 0
    for aid, a in acts.items():
        if a.get('status') != 'new' or a.get('kind') not in ('sfdc', 'note'):
            continue
        if a['kind'] == 'note' and not a.get('caseId'):
            continue  # a patient note: Chi West `patients`
        out = dict(ref(a.get('caseId'), a), kind=a['kind'], caseId=a.get('caseId') or '', status='new', at=a.get('created') or '')
        if a['kind'] == 'sfdc':
            out.update({'from': a.get('from') or '', 'to': a.get('to')})
        else:
            out['text'] = a.get('text') or ''
        json.dump(out, open(os.path.join(db, 'actions', aid + '.json'), 'w'), indent=1)
        n_act += 1
        print(f"TAP {aid}: {a['kind']} {out['caseId']} {out.get('to') or out.get('text', '')[:60]}")
    for uid, u in ups.items():
        if u.get('dup'):
            continue
        if not u.get('asset'):
            if u.get('status') == 'new' and (u.get('text') or u.get('note')):
                out = dict(ref(u.get('caseId'), u), kind='note', caseId=u.get('caseId') or '', status='new',
                           at=u.get('uploaded') or '', text=u.get('text') or u.get('note') or '')
                json.dump(out, open(os.path.join(db, 'actions', uid + '.json'), 'w'), indent=1)
                n_act += 1
                print(f'NOTE {uid}: {out["text"][:80]}')
            continue
        kind = {'stickers': 'case_sheet', 'note': 'other'}.get(u.get('kind'), u.get('kind') or 'other')
        cid, note = u.get('caseId') or '', u.get('note') or u.get('text') or ''
        if isinstance(u.get('case'), dict) and u['case'].get('date'):
            case = u['case']  # set when it was filed
        elif cid.startswith('u-'):
            case = {k: u.get(k) or '' for k in ('acct', 'ini', 'date')}
            cid = ''
        elif cid.startswith('q-'):
            g = acts.get(cid[2:]) or {}
            case = {'acct': g.get('acct') or u.get('acct') or '', 'ini': g.get('ini') or u.get('ini') or '', 'date': g.get('date') or u.get('date') or ''}
            note = (note + ' · ' if note else '') + f"AJ matched this in Chi West to the {case['date']} {case['ini']} case he logged there"
            cid = ''
        else:
            case = ref(cid, u)
        out = {'kind': kind, 'asset': u['asset'], 'name': u.get('name') or '', 'type': u.get('type') or '', 'size': u.get('size'),
               'uploaded': u.get('uploaded') or '', 'status': u.get('status') or 'new', 'caseId': cid, 'case': case, 'note': note}
        for k in ('read', 'confirmed', 'mismatchOk', 'loc', 'orCase', 'dupOk', 'filedAt', 'inapp', 'inappOff'):
            if k in u:
                out[k] = u[k]
        json.dump(out, open(os.path.join(db, 'uploads', uid + '.json'), 'w'), indent=1)
        if out['status'] == 'new':
            n_up += 1
            print(f"UPLOAD {uid}: {kind} {out['name']} asset {out['asset']}" + (f' on case {cid}' if cid else '') +
                  (' (AJ confirmed)' if out.get('confirmed') else '') +
                  (f" · FILED IN APP as {out['inapp'].get('how')} {out['inapp'].get('caseId')}: check it against the photo (tools/inapp_check.py)"
                   if isinstance(out.get('inapp'), dict) and not out['inapp'].get('off') else ''))
    print(f'{n_act} tracker tap(s) or note(s) and {n_up} upload(s) waiting -> graft_app.py apply / todo')


if __name__ == '__main__':
    main()
