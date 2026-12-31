#!/usr/bin/env python3
"""Build the Chi West app's data (db collection `data`) from Chi West's own collections and the tracker build.

    python3 -I tools/chiwest_sync.py --gt OUT --todos CW/todos --patients Chi_West_Patient_List.xlsx \
        --pdb CW --targets Chi_West_Surgeon_Targets.xlsx --outreach CW/outreach --plans CW/plans --cw CW OUT_CW

Since 12/2/2026 (AJ retired the Graft Tracker, Chi West Patients and Chi West Targets apps) everything below is
read from Chi West itself (https://claude.ai/artifact/HzjrjSVDB4oF6oAfWUuwDN): CW = one ArtifactData export of its
collections `data`, `patients`, `events`, `outreach`, `plans`, `intel` and `todos` into one folder (out_dir=CW).

--gt        the tracker build's OUT folder (graft_app.py build ... OUT), or an export of Chi West's `meta` and
            `months` collections: meta/snap.json, meta/forecast.json, meta/stock.json, months/*.json
--todos     Chi West `todos` collection export (default: todos/ under --gt)
--patients  the patient list Excel the refresh just built (initials, notes, visits, log, day notes)
--pdb       folder holding Chi West's `patients` and `events` collections (PDB/patients/*.json, PDB/events/*.json).
            Adds what the Excel leaves out: names, who covers each visit, next-visit location, verify flags,
            and AJ's events. Preferred when the export is allowed.
--overlay   when the export isn't allowed: a JSON file {"patients":[{id,name,cover,status,apps,next,nextTime,
            nextLoc,verify,fuVerify,ivrDate,paExp}], "events":[{id,title,kind,place,date,time,end,note}]} written from an
            inline ArtifactData list of the same collections.
--targets   Chi_West_Surgeon_Targets.xlsx from the repo
--outreach  Chi West `outreach` collection export (one json per target)
--plans     Chi West `plans` collection export
--intel     Chi West `intel/latest` doc (the Monday web refresh). Default: intel/latest.json next to the --outreach
            folder. Feeds `data/events` (Grow > Targets > Recent events).
--cw        Chi West db export (data/*.json with their versions); optional
OUT_CW    writes OUT_CW/data/<doc>.json and OUT_CW/batches.json, the ArtifactData batch(es) for the changed docs

The page reads `data/*`; AJ's taps there go to `actions` and `uploads`, which the refresh applies to the tracker
Excel and to Chi West's `patients` / `outreach` / `todos` collections, then marks "applied" / "filed" in the same
batch as the refreshed data (see tools/chiwest_HOWTO.md).
"""
import argparse, datetime as dt, glob, hashlib, json, os, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import target_offices  # office addresses and weekdays per target (AJ 12/9)
import openpyxl

SHORT = {
    'Alexian Brothers Wound Center': 'Alexian WCC', 'Alexian Ambulatory': 'Alexian Ambulatory',
    'Advocate Good Samaritan Hospital': 'Good Sam', 'Ascension Saint Alexius': 'St. Alexius',
    'Saint Joseph Hospital - Elgin': 'St. Joseph Elgin', 'Sherman': 'Sherman', 'Advocate Sherman Hospital': 'Sherman',
    'Central DuPage Foot and Ankle': 'Central DuPage F&A', 'Northwest Suburban Foot and Ankle Clinic': 'NW Suburban F&A',
    'Suburban Foot and Ankle Center': 'Suburban F&A', 'Romano Orthopaedics - Lombard': 'Romano Lombard',
    'Elmhurst Hospital': 'Elmhurst', 'UChicago Medicine AdventHealth GlenOaks': 'GlenOaks',
    'Ankle and Foot Surgery LLC': 'Ankle & Foot Surgery',
    'Alexian Brothers Medical Center': 'Alexian Main OR',  # the hospital's main OR, its own account (AJ 11/9)
    'Hoffman Estates Surgery Center': 'Hoffman Surgery Ctr',  # S+N acct 202505 (AJ 11/30)
    'Advocate Podiatry': 'Advocate Podiatry',  # Dr. Ayesh's office, its own account, not Good Sam (AJ 12/3)
    'InStep Podiatry': 'InStep Podiatry',  # Dr. Russo, Wheaton, S+N acct 256369 (AJ 12/30)
}
CANON_ACCT = {'Alexian Brothers - Ambulatory': 'Alexian Ambulatory', 'Advocate Sherman Hospital': 'Sherman'}
# target-list hospital (Contacts tab) -> account it belongs to in the tracker
HOSP_ACCT = {'Good Sam': 'Advocate Good Samaritan Hospital', 'St. Alexius / Alexian': 'Ascension Saint Alexius',
             'Elmhurst': 'Elmhurst Hospital', 'GlenOaks': 'UChicago Medicine AdventHealth GlenOaks',
             'Elgin': 'Saint Joseph Hospital - Elgin', 'Sherman': 'Sherman'}
STATUS = {'Current Patients': 'active', 'STRAVIX / OR Cases': 'or', 'Patients Done': 'done', 'On Hold': 'hold',
          'Pending IVRs': 'pending', 'Denied IVRs': 'denied', 'Potential New Starts (size = suggested)': 'approved',
          'Potential IVRs': 'potential'}


def slug(s):
    return re.sub(r'[^a-z0-9]+', '-', (s or '').lower()).strip('-')


def iso(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime('%Y-%m-%d')
    return ''


def cut(s, n):
    s = re.sub(r'\s+', ' ', str(s or '')).strip()
    return s if len(s) <= n else s[:n - 1].rstrip() + '…'


def hhmm(t):
    m = re.search(r'(\d{1,2}):(\d{2})\s*([AP]M)', str(t or ''), re.I)
    if not m:
        return ''
    h = int(m.group(1)) % 12 + (12 if m.group(3).upper() == 'PM' else 0)
    return f'{h:02d}:{m.group(2)}'


def next_appt(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return iso(v), ''
    m = re.search(r'(\d{1,2})/(\d{1,2})/(\d{2,4})', str(v or ''))
    if not m:
        return '', ''
    y = int(m.group(3)); y = y + 2000 if y < 100 else y
    return f'{y}-{int(m.group(1)):02d}-{int(m.group(2)):02d}', hhmm(v)


def load(path):
    return json.load(open(path)) if os.path.exists(path) else None


def loadall(d):
    out = {}
    for f in sorted(glob.glob(os.path.join(d, '*.json'))):
        out[os.path.basename(f)[:-5]] = json.load(open(f))
    return out


def rows(ws, start=2):
    hdr = [c.value for c in ws[start - 1]]
    for r in ws.iter_rows(min_row=start, values_only=True):
        if any(v not in (None, '') for v in r):
            yield dict(zip(hdr, r))


# ---------------------------------------------------------------- sources
def incoming_of(s):
    """Grafts on the way to a shelf: an OR shelf's Incoming units, or a restock already shipped to the Alexian WCC
    shelf (the Stock tab's On order column, carried in the size note as "On order: N ..."). AJ 11/6.
    AJ 12/4: an order is on the shelf the day after it is placed, so this is only what is still on the way today; the
    build says so itself for the Alexian WCC shelf (`incoming`, 0 once the order has landed), and the note is read only
    for a shelf whose build gives no number."""
    if s.get('incoming') is not None:
        return int(s['incoming'])
    m = re.match(r'\s*On order:\s*(\d+)', str(s.get('note') or ''))
    return int(m.group(1)) if m else 0


def arriving_of(s):
    m = re.search(r'arriving ([A-Z][a-z]{2} \d{1,2}/\d{1,2})', str(s.get('note') or ''))
    return m.group(1) if m else ''


def alerts_with_incoming(loc):
    """AJ 11/6: no reorder or low-stock alert for a size that already has stock on the way (expiry alerts stay)."""
    out = []
    for a in loc.get('alerts', []) or []:
        if a.get('level') != 'bad' and any(incoming_of(s) and str(a.get('title', '')).startswith(f"{s.get('product')} {s.get('size')}:")
                                           for s in loc.get('sizes', []) or []):
            continue
        out.append(dict(a))
    return out


def stock_users(stock, patients, today=None):
    """Who is on each size of a wound-care-center shelf (AJ 11/6), from Chi West's own patient list: Alexian WCC and
    Good Sam WCC. Each size gets `users` [{ini, status, freq, qty, next}]; a size with no use per week from the tracker
    (Good Sam WCC) gets it from its grafting patients' booked visits: `useWeeks` = whole grafts in this week and the next
    four (weekly patients every week, every-2-week patients every other week from their next visit), and use per week =
    next week's grafts (AJ 11/6: never a fraction of a graft)."""
    t = dt.date.fromisoformat(str(today or dt.date.today().isoformat())[:10])
    ws = t - dt.timedelta(days=t.weekday())
    shelf = {'alexian': 'Alexian Brothers Wound Center', 'goodsamwcc': 'Advocate Good Samaritan Hospital',
             'stjoeelgin': 'Saint Joseph Hospital - Elgin'}
    clinic = ('goodsamwcc', 'stjoeelgin')   # typed-count clinic shelves: next week's visits are checked against the shelf (AJ 12/4)
    fam = lambda p: ('OASIS Ultra' if re.search(r'ultra', p, re.I) else 'OASIS Burn' if re.search(r'burn', p, re.I) else
                     'OASIS Wound' if re.search(r'oasis', p, re.I) else 'Grafix' if re.search(r'grafix', p, re.I) else '')
    def parts(p):
        prod, out = fam(p.get('product') or ''), []
        for chunk in re.split(r'\s*\+\s*|,\s*|\band\b', str(p.get('size') or '')):
            lead = re.match(r'\s*(\d+)\s*x\s+(?=\d+(?:\.\d+)?\s*x|\d+\s*mm)', chunk, re.I)   # "2x 5x5" = two 5x5, not a 2x5
            if lead:
                chunk = chunk[lead.end():]
            m = re.search(r'(\d+(?:\.\d+)?\s*x\s*\d+(?:\.\d+)?|\d+\s*mm)', chunk, re.I)
            if not m:
                continue
            q = re.search(r'\((?:x\s*)?(\d+)(?:\s*sheets?)?\)|\b(\d+)x\s*(?=\d+\s*x)|^\s*\((\d+)\)', chunk, re.I)
            n = int(lead.group(1)) if lead else next((int(g) for g in (q.groups() if q else ()) if g), 1)
            f = fam(chunk) or prod
            out.append((f, re.sub(r'\s+', '', m.group(1).lower()), n))
        return out
    for loc in stock.get('locations', []):
        acct = shelf.get(loc.get('key'))
        if not acct:
            continue
        ppl = [p for p in patients.get('patients', []) if p.get('acct') == acct and p.get('status') in ('active', 'approved', 'pending')]
        for s in loc.get('sizes', []):
            sz = re.sub(r'\s+', '', str(s.get('size') or '').lower())
            users, weeks, who = [], [0] * 5, [[] for _ in range(5)]
            need, need_who = 0, []
            for p in ppl:
                for f, size, n in parts(p):
                    if f == s.get('product') and (sz == size or sz.startswith(size)):
                        step = 14 if re.search(r'2 weeks|biweekly', str(p.get('freq') or ''), re.I) else 7
                        users.append({'ini': p.get('ini'), 'status': p.get('status'), 'freq': p.get('freq') or '', 'qty': n, 'next': p.get('next') or ''})
                        try:
                            d = dt.date.fromisoformat(str(p.get('next'))[:10])
                        except ValueError:
                            continue
                        if p.get('status') in ('active', 'approved'):   # a booked visit next week needs stock (AJ 12/4)
                            dn = d
                            while dn < t:
                                dn += dt.timedelta(days=step)
                            if (dn - ws).days // 7 == 1:
                                need += n
                                need_who.append(f"{p.get('ini')}" + (f" x{n}" if n > 1 else ''))
                        if p.get('status') != 'active':
                            continue
                        while d < t:
                            d += dt.timedelta(days=step)
                        while (d - ws).days < 35:
                            weeks[(d - ws).days // 7] += n
                            who[(d - ws).days // 7].append(f"{p.get('ini')}" + (f" x{n}" if n > 1 else ''))
                            d += dt.timedelta(days=step)
            s['users'] = users
            s['useWeeks'] = weeks
            s['useWho'] = who
            if s.get('usePerWeek') in (None, '') and loc.get('key') in clinic:
                s['usePerWeek'] = weeks[1]
                s['patients'] = sum(1 for u in users if u['status'] == 'active')
            # AJ 12/4: "if we don't have stock for a patient the following week then notify me". Shelf stock is never
            # assigned to a patient: the whole shelf count of a size (an order counts from the day after it is placed)
            # against every booked visit on that size next week.
            if loc.get('key') in clinic and need and str(s.get('product') or '').startswith('Grafix'):
                have = int(s.get('onHand') or 0) + incoming_of(s)
                if need > have:
                    nw = ws + dt.timedelta(days=7)
                    loc.setdefault('alerts', []).append({'level': 'bad', 'title': f"{s.get('product')} {s.get('size')}: short next week",
                        'text': f"Week of {nw.month}/{nw.day}: {need} needed ({', '.join(need_who)}), {have} on the shelf. Order {need - have}."})
                    print(f"SHORT NEXT WEEK {loc.get('name')}: {s.get('product')} {s.get('size')} week of {nw.month}/{nw.day}: "
                          f"{need} needed ({', '.join(need_who)}), {have} on the shelf or ordered -> tell AJ")
        if loc.get('key') in clinic:   # a size a patient is booked for next week that the shelf does not list at all
            listed = {re.sub(r'\s+', '', str(s.get('size') or '').lower()) for s in loc.get('sizes', []) if str(s.get('product') or '').startswith('Grafix')}
            miss = {}
            for p in ppl:
                if p.get('status') not in ('active', 'approved'):
                    continue
                try:
                    d = dt.date.fromisoformat(str(p.get('next'))[:10])
                except ValueError:
                    continue
                step = 14 if re.search(r'2 weeks|biweekly', str(p.get('freq') or ''), re.I) else 7
                while d < t:
                    d += dt.timedelta(days=step)
                if (d - ws).days // 7 != 1:
                    continue
                for f, size, n in parts(p):
                    if f == 'Grafix' and not any(z == size or z.startswith(size) for z in listed):
                        miss.setdefault(size, []).append((p.get('ini'), n))
            nw = ws + dt.timedelta(days=7)
            for size, L in miss.items():
                need = sum(n for _, n in L)
                who = ', '.join(f"{i}" + (f" x{n}" if n > 1 else '') for i, n in L)
                loc.setdefault('alerts', []).append({'level': 'bad', 'title': f"Grafix {size}: short next week",
                    'text': f"Week of {nw.month}/{nw.day}: {need} needed ({who}), none on the shelf. Order {need}."})
                print(f"SHORT NEXT WEEK {loc.get('name')}: Grafix {size} week of {nw.month}/{nw.day}: {need} needed ({who}), none on the shelf -> tell AJ")
    return stock


def build_tracker(gt, todos_dir=None):
    snap = load(os.path.join(gt, 'meta', 'snap.json'))
    fc = load(os.path.join(gt, 'meta', 'forecast.json'))
    stock = load(os.path.join(gt, 'meta', 'stock.json'))
    months = sorted(loadall(os.path.join(gt, 'months')).values(), key=lambda m: m['ym'])
    todos = loadall(todos_dir or os.path.join(gt, 'todos'))
    if not snap or not months:
        sys.exit('STOP: --gt needs meta/snap.json and months/*.json')
    core = {k: snap.get(k) for k in ('updated', 'today', 'period', 'sales', 'forecast', 'accounts', 'year', 'months', 'periods', 'tabs', 'weekly')}
    # the tracker's period end (Projections B5) wins over the app's built-in calendar when a period closes early
    # (AJ 11/24: P11 ends Wed 11/25), so Chi West's pace line counts to the real last day
    P = core.get('period') or {}
    if P.get('end') and P.get('calendar'):
        P = dict(P, calendar=[[c[0], P.get('start') or c[1], P['end'], None] if c and c[0] == P.get('id') and c[2] != P['end'] else c
                              for c in P['calendar']])
        cal = [list(c) if c else c for c in P['calendar']]
        for i, c in enumerate(cal[:-1]):
            if c and c[0] == P.get('id') and cal[i + 1]:      # the next period starts the day after this one ends
                import datetime as _dt
                cal[i + 1][1] = (_dt.date.fromisoformat(P['end']) + _dt.timedelta(days=1)).isoformat()
        P['calendar'] = cal
        core['period'] = P
    # open to-dos, plus the ones done in the last 7 days so AJ can see and reopen them in Chi West (AJ 11/9: undo)
    done_lim = (dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=7)).isoformat()

    def _recent_done(v):
        when = str(v.get('doneAt') or '')
        try:
            when = dt.datetime.fromisoformat(when.replace("Z", "+00:00")).astimezone(dt.timezone.utc).isoformat()
        except ValueError:
            return False
        return when >= done_lim
    core['todos'] = [dict(id=k, **{f: v.get(f) for f in ('text', 'detail', 'acct', 'ini', 'caseId', 'due', 'src', 'ref', 'created', 'status', 'doneAt')})
                     for k, v in sorted(todos.items()) if v.get('status') != 'done' or _recent_done(v)]
    keep = ('id', 'date', 'ini', 'alx', 'acct', 'short', 'surgeon', 'prod', 'product', 'size', 'sz', 'qty', 'lots', 'price',
            'po', 'poDate', 'match', 'submitted', 'status', 'flags', 'outstanding', 'gh', 'look', 'hold')
    cases = []
    for m in months[-3:]:
        for c in m['cases']:
            d = {k: c.get(k) for k in keep if k not in ('look', 'hold') or c.get(k)}   # look: why the 12/11 rule put it in Needs a look
            d['notes'] = cut(c.get('notes'), 220)
            # the case's own files (case sheet, transport log) by file name; Chi West opens them from its copies listed in
            # its data/files doc (tools/chiwest_files.py keeps those in step with GT, AJ 11/5)
            d['files'] = [{'f': f.get('f'), 'kind': f.get('kind') or 'Case sheet'} for f in (c.get('files') or [])
                          if str(f.get('f') or '').lower().endswith('.jpg')]
            d['ym'], d['period'] = m['ym'], m.get('period')
            cases.append(d)
    items = []
    for i in (fc or {}).get('items', []):
        items.append({k: i.get(k) for k in ('acct', 'g', 'ini', 'surgeon', 'product', 'size', 'downSize', 'freq', 'apps', 'visits',
                                            'downVisits', 'up', 'down', 'start', 'ship', 'po')} | {'note': cut(i.get('note'), 180)})
    locs = []
    for l in (stock or {}).get('locations', []):
        locs.append({'name': l.get('name'), 'acct': l.get('acct'), 'kind': l.get('kind'), 'key': l.get('key'), 'counted': l.get('counted'),
                     'summary': l.get('summary'), 'about': cut(l.get('about'), 300), 'alerts': alerts_with_incoming(l),
                     'rules': cut(l.get('rules'), 300) if isinstance(l.get('rules'), str) else l.get('rules'),
                     'sizes': [{k: s.get(k) for k in ('product', 'size', 'onHand', 'min', 'max', 'usePerWeek', 'patients', 'runsOut',
                                                       'weeksLeft', 'order', 'status', 'pipeline', 'value', 'nextExp')} | ({'assumed': s['assumed']} if s.get('assumed') else {}) | {'note': cut(s.get('note'), 160), 'incoming': incoming_of(s), 'arriving': arriving_of(s)}
                               for s in l.get('sizes', [])],
                     'boxes': [{k: b.get(k) for k in ('product', 'size', 'lot', 'left', 'perBox', 'exp', 'flag')} for b in l.get('boxes', [])],
                     'incoming': l.get('incoming')})
    return core, {'cases': cases}, {'items': items, 'rules': (fc or {}).get('rules'), 'projectFrom': (fc or {}).get('projectFrom')}, {'locations': locs}


def safe_name(n):
    """Drop anything like an insurance or birth date tacked onto the name."""
    n = re.sub(r'\s*\(.*$', '', str(n or '')).strip()
    return re.sub(r'\s+', ' ', n)


# fields a patient needs when it is in the Patients app but not yet in the patient list Excel (a new patient AJ just
# added): overlay key -> Patients app field
NEW_FIELDS = {'acct': 'account', 'prov': 'provider', 'freq': 'freq', 'notes': 'notes', 'coverage': 'coverage',
              'last': 'last', 'caseDate': 'caseDate', 'pa': 'pa'}


# data/patients sat at the 256 KiB document limit (12/4: 262,427 bytes, refused; split in two docs on 12/15, see
# tools/patients_join.py, so no new limit like this one is needed for room). Log notes are Claude's filing notes,
# shown behind a tap at most (AJ 12/2), so the page gets the first 120 characters; the records keep the full text.
LOG_NOTE = 120


def dnotes_of(d):
    """Notes AJ added on a patient in the Patients app (dnotes), text only (photo notes keep their caption)."""
    out = []
    for n in d.get('dnotes') or []:
        if isinstance(n, dict) and str(n.get('note') or '').strip():
            out.append({'date': n.get('date') or '', 'note': cut(n.get('note'), 300)})
    return out[-12:]


def labels_of(d):
    """AJ's label for a booked visit, by date (Patients app `visitLabels`, e.g. {"2026-11-13": "Stravix follow up"}):
    the schedule shows the label instead of an application number (AJ 11/6)."""
    v = d.get('visitLabels') or d.get('labels') or {}
    return {str(k)[:10]: cut(str(t), 60) for k, t in v.items() if str(t or '').strip()} if isinstance(v, dict) else {}


def poss_of(d):
    """Possible applications (AJ 12/23: nobody was at the visit; ask the account to confirm), by visit date, from the
    record's `possibleVisits` {date: {note, tap, at}}. A date that has a result in the log is settled and left out."""
    v = d.get('possibleVisits') or d.get('poss') or {}
    if not isinstance(v, dict):
        return {}
    logged = {str(e.get('date') or '')[:10] for e in d.get('log') or [] if isinstance(e, dict)}
    out = {}
    for k, t in v.items():
        k = str(k)[:10]
        if k in logged:
            continue
        t = t if isinstance(t, dict) else {'note': t if isinstance(t, str) else ''}
        out[k] = {'n': cut(str(t.get('note') or t.get('n') or ''), 120), 'a': str(t.get('tap') or t.get('a') or '')}
    return out


def load_extra(pdb, overlay):
    """Names, coverage, next-visit location, verify flags and events, by patient id."""
    ex, events, raw = {}, [], {}
    if pdb and os.path.isdir(os.path.join(pdb, 'patients')):
        for pid, d in loadall(os.path.join(pdb, 'patients')).items():
            d = d.get('data', d)
            raw[pid] = d
            ex[pid] = {'name': safe_name(d.get('name')), 'cover': d.get('cover') or '', 'status': d.get('status') or '',
                       'apps': d.get('apps'), 'next': d.get('next') or '', 'nextTime': d.get('nextTime') or '', 'nextLoc': d.get('nextLoc') or '',
                       'verify': cut(d.get('verify'), 120), 'fuVerify': cut(d.get('fuVerify'), 120), 'ini': d.get('initials') or '',
                       'size': d.get('size') or '', 'product': d.get('product') or '', 'log': d.get('log') or [],
                       'ivrDate': d.get('ivrDate') or '', 'paExp': d.get('paExp') or ''}
            ex[pid].update({k: d.get(src) or '' for k, src in NEW_FIELDS.items()})
            ex[pid]['dnotes'] = dnotes_of(d)
            ex[pid]['labels'] = labels_of(d)
            ex[pid]['poss'] = poss_of(d)
            ex[pid]['alx'] = str(d.get('alexianId') or '')  # Alexian patient ID, shown on the patient sheet (AJ 12/3)
        for eid, d in loadall(os.path.join(pdb, 'events')).items():
            d = d.get('data', d)
            events.append({'id': eid, 'title': d.get('title') or d.get('kind') or 'Event', 'kind': d.get('kind') or 'Other', 'place': d.get('place') or '',
                           'date': d.get('date') or '', 'time': d.get('time') or '', 'end': d.get('end') or '', 'note': cut(d.get('note'), 200)})
    elif overlay and os.path.exists(overlay):
        o = json.load(open(overlay))
        for d in o.get('patients', []):
            raw[d['id']] = d
            ex[d['id']] = {k: (safe_name(d.get(k)) if k == 'name' else d.get(k, '')) for k in ('name', 'cover', 'status', 'apps', 'next', 'nextTime', 'nextLoc', 'verify', 'fuVerify', 'ini', 'size', 'product', 'ivrDate', 'paExp')}
            ex[d['id']]['ini'] = ex[d['id']]['ini'] or d.get('initials') or ''
            ex[d['id']]['log'] = d.get('log') or []
            ex[d['id']].update({k: d.get(k) or d.get(src) or '' for k, src in NEW_FIELDS.items()})
            ex[d['id']]['dnotes'] = dnotes_of(d)
            ex[d['id']]['labels'] = labels_of(d)
            ex[d['id']]['poss'] = poss_of(d)
            ex[d['id']]['alx'] = str(d.get('alexianId') or d.get('alx') or '')
        events = [{'id': e.get('id'), 'title': e.get('title') or 'Event', 'kind': e.get('kind') or 'Other', 'place': e.get('place') or '', 'date': e.get('date') or '',
                   'time': e.get('time') or '', 'end': e.get('end') or '', 'note': cut(e.get('note'), 200)} for e in o.get('events', [])]
    # AJ 12/3: the size logged on a graft is the patient's size from then on. The run writes it to the record
    # (tools/size_carry.py); this is the safety net, so the page never shows a size that is behind the last graft.
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import size_carry
    for pid, d in raw.items():
        c = size_carry.carry(d)
        if c and c[0] != '?' and pid in ex:
            print(f"SIZE CARRY: {pid}: {ex[pid].get('size') or '(none)'} -> {c[0]} (grafted {c[1]}); write size + sizeAt to the patients record")
            ex[pid]['size'] = c[0]
    return ex, events


def build_patients(xlsx, today, extra=None, events=None):
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    extra = extra or {}
    pts = []
    for r in rows(wb['All Patients']):
        nd, nt = next_appt(r.get('Next Appointment'))
        acct = r.get('Account') or ''
        pid = r.get('ID') or slug(f"{acct}-{r.get('Initials')}")
        x = extra.get(pid, {})
        if x.get('next') or x.get('next') == '' and x:
            nd, nt = x.get('next') or '', x.get('nextTime') or ''
        pts.append({'id': pid, 'acct': acct, 'short': SHORT.get(acct, acct),
                    'status': x.get('status') or STATUS.get(r.get('Status'), 'active'), 'prov': r.get('Provider') or '', 'ini': x.get('ini') or r.get('Initials') or '',
                    'name': x.get('name') or '', 'cover': x.get('cover') if x.get('cover') in ('Caroline', 'Pete', 'Not covered') else '',
                    'coverage': cut(r.get('Coverage Status'), 140), 'pa': r.get('PA Required?') or '', 'product': x.get('product') or r.get('Product') or '',
                    'size': str(x.get('size') or r.get('Size') or ''), 'freq': r.get('Frequency') or '', 'apps': (x.get('apps') if x.get('apps') is not None else r.get('Application Count')) or 0,
                    'last': iso(r.get('Last Graft')), 'caseDate': iso(r.get('Case Date')), 'next': nd, 'time': nt, 'loc': x.get('nextLoc') or '',
                    'verify': x.get('verify') or '', 'fuVerify': x.get('fuVerify') or '', 'notes': cut(r.get('Notes'), 420),
                    'ivrDate': x.get('ivrDate') or '', 'paExp': x.get('paExp') or '', 'dnotes': x.get('dnotes') or [],
                    'labels': x.get('labels') or {}, **({'alx': x['alx']} if x.get('alx') else {}),
                    **({'poss': x['poss']} if x.get('poss') else {})})
        # the Patients app is the source of truth: a field AJ edited there (or through a Chi West tap) wins over the patient
        # list Excel, which only changes when the morning update rebuilds it (AJ 11/6: what he changes shows and stays)
        for k, lim in (('prov', 0), ('freq', 0), ('coverage', 140), ('pa', 0), ('caseDate', 0), ('last', 0), ('notes', 420)):
            if x.get(k) not in (None, ''):
                pts[-1][k] = cut(x[k], lim) if lim else x[k]
    # patients in the Patients app that the patient list Excel doesn't have yet (AJ 11/5: a new patient he adds
    # shows up in Chi West at the next sync, not only after the Excel is rebuilt)
    have = {p['id'] for p in pts}
    for pid, x in extra.items():
        if pid in have or not x.get('acct'):
            continue
        acct = CANON_ACCT.get(x['acct'], x['acct'])
        pts.append({'id': pid, 'acct': acct, 'short': SHORT.get(acct, acct), 'status': x.get('status') or 'pending',
                    'prov': x.get('prov') or '', 'ini': x.get('ini') or '', 'name': x.get('name') or '',
                    'cover': x.get('cover') if x.get('cover') in ('Caroline', 'Pete', 'Not covered') else '',
                    'coverage': cut(x.get('coverage'), 140), 'pa': x.get('pa') or '', 'product': x.get('product') or '',
                    'size': str(x.get('size') or ''), 'freq': x.get('freq') or '', 'apps': x.get('apps') or 0,
                    'last': x.get('last') or '', 'caseDate': x.get('caseDate') or '', 'next': x.get('next') or '',
                    'time': x.get('nextTime') or '', 'loc': x.get('nextLoc') or '', 'verify': x.get('verify') or '',
                    'fuVerify': x.get('fuVerify') or '', 'notes': cut(x.get('notes'), 420),
                    'ivrDate': x.get('ivrDate') or '', 'paExp': x.get('paExp') or '', 'dnotes': x.get('dnotes') or [],
                    'labels': x.get('labels') or {}, **({'alx': x['alx']} if x.get('alx') else {}),
                    **({'poss': x['poss']} if x.get('poss') else {})})
    t0 = (dt.date.fromisoformat(today) - dt.timedelta(days=63)).isoformat()
    acct_of = {p['id']: p['acct'] for p in pts}
    ini_of = {p['id']: p['ini'] for p in pts}
    dbl = {}  # (acct, initials, date) -> db log entry
    for pid, x in extra.items():
        for e in x.get('log') or []:
            # AJ 11/6: a result dated after today (a no-show logged on the next booked visit) doesn't close that visit
            if t0 <= (e.get('date') or '') <= today and pid in acct_of:
                dbl[(acct_of[pid], re.sub(r'[^A-Za-z]', '', ini_of[pid] or '').upper(), e['date'])] = (pid, e)
    visits = []
    for r in rows(wb['Follow-ups']):
        d = iso(r.get('Date'))
        if d >= t0:
            visits.append({'date': d, 'time': hhmm(r.get('Time')), 'loc': r.get('Location') or '', 'acct': r.get('Account') or '',
                           'ini': r.get('Initials') or '', 'prov': r.get('Surgeon') or '', 'product': r.get('Product') or '',
                           'size': str(r.get('Size') or ''), 'status': r.get('Status') or '', 'app': r.get('App #')})
    log = []
    seen = set()
    for r in rows(wb['Application Log']):
        d = iso(r.get('Date'))
        key = (r.get('Account') or '', re.sub(r'[^A-Za-z]', '', str(r.get('Initials') or '')).upper(), d)
        if t0 <= d <= today and key not in dbl:
            seen.add(key)
            log.append({'date': d, 'acct': r.get('Account') or '', 'ini': r.get('Initials') or '', 'result': r.get('Result') or '',
                        'size': str(r.get('Size') or ''), 'app': r.get('App #'), 'cover': r.get('Covered by') or '', 'note': cut(r.get('Note'), LOG_NOTE)})
    for (acct, _ini, d), (pid, e) in dbl.items():  # entries the Excel doesn't have yet (or has older)
        log.append({'date': d, 'acct': acct, 'ini': ini_of[pid], 'result': 'Grafted' if e.get('grafted') else 'Not grafted', 'size': str(e.get('size') or ''),
                    'app': e.get('app'), 'cover': e.get('cover') or '', 'note': cut(e.get('note'), LOG_NOTE), 'time': e.get('time') or '', 'loc': e.get('loc') or ''})
        st = ('Grafted' if e.get('grafted') else 'Not grafted') + (': ' + e['note'] if e.get('note') and not e.get('grafted') else '')
        cand = [v for v in visits if v['acct'] == acct and v['date'] == d and (v['time'] == (e.get('time') or '') or not v['time'])]
        # a visit booked under these initials wins; a visit with no initials yet is taken only when there is none,
        # so one patient's graft never lands on another patient's blank-initials visit the same day (12/11: J.H.'s
        # OR case had turned Dr. Taha's cancelled 12/11 OR visit into "J.H. Grafted")
        hit = [v for v in cand if _ini and re.sub(r'[^A-Za-z]', '', v['ini']).upper() == _ini] or [v for v in cand if v['ini'] in ('', '??')]
        if hit:
            for v in hit:
                v.update({'status': st, 'ini': ini_of[pid], 'app': e.get('app') or v.get('app'), 'size': str(e.get('size') or v.get('size') or ''), 'time': e.get('time') or v.get('time') or ''})
        else:
            visits.append({'date': d, 'time': e.get('time') or '', 'loc': e.get('loc') or '', 'acct': acct, 'ini': ini_of[pid], 'prov': '', 'product': '',
                           'size': str(e.get('size') or ''), 'status': st, 'app': e.get('app')})
    # A# on the upcoming visits follows the Patients app's application count (AJ's A# taps and graft logs land there),
    # not the patient list Excel's App #, which only changes when the morning tracker update rebuilds it (AJ 11/5)
    norm = lambda s: re.sub(r'[^A-Za-z]', '', str(s or '')).upper()
    active = {}
    for p in pts:
        if p['status'] == 'active':
            active.setdefault((p['acct'], norm(p['ini'])), []).append(p)
    for (acct, ini), ps in active.items():
        x = extra.get(ps[0]['id'], {})
        if len(ps) > 1 or x.get('apps') in (None, ''):  # two grafting patients share account + initials: leave the Excel's numbers
            continue
        fut = sorted([v for v in visits if v['acct'] == acct and norm(v['ini']) == ini and v['date'] >= today
                      and not re.match(r'^(Grafted|Not grafted)', str(v.get('status') or ''))], key=lambda v: (v['date'], v['time'] or ''))
        # a possible application (AJ 12/23) that `next` has moved past is not counted: it carries no A# and the
        # next visit keeps the number it had, even on the day itself
        nx = x.get('next') or ''
        skip = [v for v in fut if v['date'] in (x.get('poss') or {}) and nx and v['date'] < nx]
        for v in skip:
            v['app'] = None
        fut = [v for v in fut if v not in skip]
        for i, v in enumerate(fut):
            v['app'] = int(x['apps']) + 1 + i
    log.sort(key=lambda x: x['date'], reverse=True)
    # data/patients sits at the 256 KiB document limit (12/4 6 PM: 263,203 bytes, refused again after LOG_NOTE). A log
    # entry's empty cover / time / loc / note is left out: Chi West reads each as `l.x||''` and assoc_view.py / build_site.py
    # use .get(), so nothing shown changes.
    for e in log:
        for k in ('cover', 'time', 'loc', 'note'):
            if k in e and e[k] in ('', None):
                del e[k]
    notes = []
    for r in rows(wb['Day Notes']):
        d = iso(r.get('Date'))
        if d >= t0:
            notes.append({'date': d, 'acct': r.get('Account') or '', 'ini': r.get('Initials') or '', 'note': cut(r.get('Note'), 240)})
    return {'patients': pts, 'visits': visits, 'log': log, 'notes': notes, 'events': events or [], 'names': bool(extra)}


# VERSAJET (AJ 11/9; AJ 12/14: "CDH/Delnor are mine for VersaJet"): AJ also sells VERSAJET, at Alexian Brothers (Elk Grove
# Village) and at Northwestern Medicine Central DuPage Hospital and Delnor Hospital. Targets are general,
# vascular, podiatry, plastics and anyone else who debrides in the OR; it is also a way to get tissue in with the same
# provider. 'yes' = tied to Alexian Brothers, CDH or Delnor (the text names the hospital or its campus), 'check' = in the
# St. Alexius / Alexian area, Alexian privileges not confirmed (the page words it "confirm Alexian", so the NM area has no 'check').
# Same rule as vjOf() in the Targets app page; when another account opens up, change both.
VJ_GROUPS = {'Podiatry / foot & ankle', 'Vascular surgery', 'Plastics / reconstruction', 'General / trauma / colorectal',
             'Orthopedics (trauma / F&A)', 'Wound center clinician', 'Wound care / WCC'}
VJ_AT = re.compile(r'alexian|biesterfield|beisner|elk grove|central dupage|\bcdh\b|delnor|25 n\.? winfield', re.I)


def versajet(r, hosp):
    if (r.get('Specialty group') or '') not in VJ_GROUPS:
        return ''
    where = ' '.join(str(r.get(k) or '') for k in ('Hospital affiliation (source)', 'Office(s)', 'Practice', 'Existing customer',
                                                   'Where to find / clinic days', 'Role / program'))
    where = re.sub(r'central dupage foot', '', where, flags=re.I)  # a practice name, not the hospital
    if VJ_AT.search(where):
        return 'yes'
    return 'check' if 'Alexi' in f"{hosp} {r.get('Hospital') or ''}" else ''


# Hospital affiliation filter (AJ 11/9): each target's hospitals, from the workbook's "Hospital affiliation (source)" text.
# [short name, how sure]: "y" = the text names the hospital, "l" = named but hedged (verify / likely / presumed / claims),
# "a" = nothing named, so the hospitals of the target's area are assumed. A hospital the text rules out ("Good Sam NOT listed",
# "not GlenOaks") is left off, even as an area guess.
HOSPITALS = [('Good Sam', r'good sam'), ('GlenOaks', r'glen\s?oaks'), ('St. Alexius', r'(?:saint|st\.?)\s+alexius'),
             ('Alexian', r'alexian'), ('Elmhurst', r'elmhurst'), ('Sherman', r'sherman'),
             ('St. Joe Elgin', r'(?:saint|st\.?)\s+jo(?:seph|e)\b(?!\s*[-\u2013\u2014]?\s*\(?chicago)'),
             ('CDH', r'central dupage|\bcdh\b'), ('Delnor', r'delnor')]
_HEDGE = re.compile(r'verify|likely|presum|assum|suggest|claims|legacy|former|prior|probabl|unconfirm|inferred|appears', re.I)
_NEG_AFTER = re.compile(r'^[^;.]{0,45}?(?:\bNOT\b|\bnot (?:listed|found|verifi|confirmed|stated)|unverified|\b404)', re.I)
_NEG_BEFORE = re.compile(r"\b(?:no|not)\s+[\w\s/&'-]{0,22}$", re.I)


def hospitals(affil, cluster):
    """[[short, 'y'|'l'|'a'], ...] for one target; see HOSPITALS above."""
    text = str(affil or '')
    elgin = bool(re.search(r'elgin', f'{cluster} {text}', re.I))
    found, ruled_out = {}, set()
    for clause in re.split(r';|(?<!\bSt)(?<!\bDr)\.\s|\s[-\u2013\u2014]\s|\s->\s', text):
        for name, pat in HOSPITALS:
            for m in re.finditer(pat, clause, re.I):
                if name == 'St. Joe Elgin' and not (elgin or re.search(r'airlite|prime', clause, re.I)):
                    continue
                if _NEG_BEFORE.search(clause[:m.start()]) or _NEG_AFTER.search(clause[m.end():]):
                    ruled_out.add(name)
                    continue
                sure = 'l' if _HEDGE.search(clause) else 'y'
                if found.get(name) != 'y':
                    found[name] = sure
    for name in ruled_out:
        found.pop(name, None) if found.get(name) != 'y' else None
    if not found:
        area = [n for n, pat in HOSPITALS if re.search(pat, str(cluster or ''), re.I)]
        if re.search(r'elgin', str(cluster or ''), re.I):
            area = ['Sherman', 'St. Joe Elgin']
        found = {n: 'a' for n in area if n not in ruled_out}
    order = [n for n, _ in HOSPITALS]
    return [[n, found[n]] for n in order if n in found]


def build_targets(xlsx, outreach_dir, plans_dir=None):
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    byh = list(rows(wb['By hospital']))
    con = list(rows(wb['Contacts & emails']))
    cmap = {(c.get('Name'), c.get('Credentials')): c for c in con}
    orx = loadall(outreach_dir) if outreach_dir and os.path.isdir(outreach_dir) else {}
    out, seen = [], set()
    for r in byh:
        c = cmap.get((r.get('Name'), r.get('Credentials'))) or {}
        hosp = c.get('Hospital') or r.get('Hospital') or ''
        tid = slug(f"{r.get('Name')}-{hosp}")
        seen.add(tid)
        o = orx.get(tid, {})
        hist = [{'d': (h.get('d') or '')[:10], 'a': h.get('a'), 'n': cut(h.get('n'), 200), 'who': h.get('who') or ''} for h in (o.get('history') or [])][-6:]
        out.append({'id': tid, 'name': r.get('Name') or '', 'cred': r.get('Credentials') or '', 'tier': str(r.get('Tier') or ''),
                    'hosp': hosp, 'hospFull': r.get('Hospital') or '', 'acct': HOSP_ACCT.get(hosp, ''), 'grp': r.get('Specialty group') or '',
                    'spec': r.get('Specialty') or '', 'practice': cut(r.get('Practice'), 120), 'office': cut(r.get('Office(s)'), 160),
                    'phone': r.get('Phone') or '', 'where': cut(r.get('Where to find / clinic days'), 160), 'fit': cut(r.get('Case types / biologics fit'), 200),
                    'role': cut(r.get('Role / program'), 160), 'angle': cut(r.get('Why / angle'), 320), 'notes': cut(r.get('Notes'), 200),
                    'customer': r.get('Existing customer') or '', 'score': r.get('Claims score'), 'wound': r.get('Wound claims'),
                    'orc': r.get('OR/surgical claims'), 'qsn': r.get('Q-codes S+N'), 'qcomp': r.get('Q-codes competitor'), 'npi': r.get('NPI') or '',
                    'email': c.get('Email (published)') or '', 'emailFmt': cut(c.get('Email format (system)'), 80),
                    'status': o.get('status') or 'none', 'followUp': o.get('followUp') or '', 'onote': cut(o.get('note'), 400),
                    'obj': cut(o.get('objection') or o.get('objections'), 200), 'hist': hist,
                    'lunch': o.get('lunch') or None, 'using': o.get('using') or [],
                    'fav': bool(o.get('fav')), 'assoc': bool(o.get('assoc'))})  # AJ 11/9: Set Target / Assign to Associates
        out[-1]['vj'] = versajet(r, hosp)
        out[-1]['_office'] = r.get('Office(s)')  # the whole text, for the address list (AJ 12/9)
        out[-1]['aff'] = hospitals(r.get('Hospital affiliation (source)'), f"{hosp} {r.get('Hospital') or ''}")
        if (o.get('edits') or {}).get('office'):  # office corrected in the Targets app
            out[-1]['office'] = cut(o['edits']['office'], 160)
            out[-1]['_office'] = o['edits']['office']
    for tid, o in orx.items():  # contacts added in the Targets app (e.g. cwl-*)
        if tid in seen:
            continue
        e = o.get('edits') or {}
        a = o.get('add') or {}  # a target added from a Chi West `newtarget` tap (AJ 11/9); the same fields are in TGT custom/<id>
        if a:
            out.append({'id': tid, 'name': a.get('name') or tid, 'cred': a.get('cred') or '', 'tier': str(a.get('tier') or '2'),
                        'hosp': a.get('hosp') or '', 'hospFull': a.get('hosp') or '', 'acct': HOSP_ACCT.get(a.get('hosp') or '', ''),
                        'grp': a.get('group') or 'Other', 'spec': a.get('spec') or '', 'practice': cut(a.get('practice'), 120),
                        'office': cut(e.get('office') or a.get('office'), 160), 'phone': a.get('phone') or '', 'email': a.get('email') or '',
                        'angle': cut(a.get('why'), 320), 'notes': cut(a.get('notes'), 200), 'npi': a.get('npi') or '',
                        'status': o.get('status') or 'none', 'followUp': o.get('followUp') or '', 'onote': cut(o.get('note'), 400),
                        'obj': cut(o.get('objection') or o.get('objections'), 200), 'lunch': o.get('lunch') or None, 'using': o.get('using') or [],
                        'fav': bool(o.get('fav')), 'assoc': bool(o.get('assoc')),
                        'vj': versajet({'Specialty group': a.get('group'), 'Hospital affiliation (source)': a.get('affil'), 'Office(s)': a.get('office'),
                                        'Practice': a.get('practice'), 'Hospital': a.get('hosp')}, a.get('hosp') or ''),
                        'aff': hospitals(a.get('affil'), a.get('hosp') or ''),
                        'hist': [{'d': (h.get('d') or '')[:10], 'a': h.get('a'), 'n': cut(h.get('n'), 200), 'who': h.get('who') or ''} for h in (o.get('history') or [])][-6:]})
            out[-1]['_office'] = e.get('office') or a.get('office')
            continue
        out.append({'id': tid, 'name': e.get('name') or tid.replace('cwl-', '').replace('-', ' ').title(), 'cred': '', 'tier': '',
                    'hosp': e.get('hospital') or 'NM CDH / Delnor expansion' if 'cdh' in tid or tid.startswith('cwl-') else '', 'acct': '',
                    'fav': bool(o.get('fav')), 'assoc': bool(o.get('assoc')),
                    'grp': 'Office / scheduling contact', 'spec': e.get('role') or '', 'office': cut(e.get('officeContact'), 160),
                    'status': o.get('status') or 'none', 'followUp': o.get('followUp') or '', 'onote': cut(o.get('note'), 400), 'obj': '',
                    'hist': [{'d': (h.get('d') or '')[:10], 'a': h.get('a'), 'n': cut(h.get('n'), 200), 'who': h.get('who') or ''} for h in (o.get('history') or [])][-6:]})
    for t in out:  # AJ 12/9: each office as its own address (and the weekdays there, when research found them): tools/target_offices.py
        locs, note = target_offices.offices(t['id'], t.pop('_office', None) or t.get('office'), t.get('phone'))
        if locs:
            t['locs'] = locs
        if note:
            t['locNote'] = note
        if t['id'] not in target_offices.overrides() and not any(l.get('days') for l in locs):  # AJ 12/9: a note that names the days someone is in must reach the weekday strip
            for line in target_offices.day_mentions(orx.get(t['id'], {})):
                print(f"OFFICE DAYS TO CHECK {t.get('name')} ({t['id']}): \"{line}\" -> add the days to tools/target_offices.json and rebuild, or tell AJ why not")
    for t in out:  # AJ 11/9: Archive / Current customer take a surgeon off the target list; Chi West hides both and lists them for Restore
        o = orx.get(t['id'], {})
        if o.get('archived'):
            t['arch'] = True
        elif o.get('customer'):
            t['cust'] = True
    for t in out:  # office contacts and anything else without a parsed affiliation: the hospitals of its area
        if 'aff' not in t:
            t['aff'] = hospitals('', t.get('hosp') or '')
    # route plans (manual stops / hidden drop-ins per day and person) from the Targets app's `plans` collection;
    # Chi West keeps its own copy in its `plans` collection and shows whichever is newer
    plans = {}
    for k, v in (loadall(plans_dir) if plans_dir and os.path.isdir(plans_dir) else {}).items():
        k = k.replace('@', '~')  # ArtifactData spells the "~" in a doc id as "@" in the file name
        if isinstance(v, dict) and (v.get('stops') or v.get('skip')):
            plans[k] = {'stops': v.get('stops') or [], 'skip': v.get('skip') or [], 'updated': v.get('updated') or ''}
    return {'targets': out, 'plans': plans}


# ---------------------------------------------------------------- recent events
EV_KINDS = ('opp', 'chg', 'warn', 'new', 'upd')


def build_events(repo_file, intel_file, prev, targets):
    """Chi West Grow > Targets > Recent events (AJ 11/9): what changed in the territory, newest first.

    Three sources: the Targets app's `intel/latest` doc from the Monday web refresh (news, people who moved or need
    confirming, new people, one line per check for the ones confirmed), tools/territory_events.json `news` (the 10/12
    baseline) and its `log` (updates Claude makes by hand: a merge, a new target, a rule change; append one there).
    Research briefs are not listed here: the app adds them from data/research. Without the intel file, the web items
    of the last data/events are kept."""
    base = load(repo_file) if repo_file and os.path.isfile(repo_file) else {}
    # log lines added since the refreshes stopped writing to GitHub (AJ 12/29): {"log": [...]} in the Project files
    live = load(os.path.join(os.environ.get('CW_LIVE') or '/mnt/project-files/tracker-live', 'territory_events.json')) or {}
    base = dict(base, log=(base.get('log') or []) + (live.get('log') or []))
    intel = load(intel_file) if intel_file and os.path.isfile(intel_file) else None
    byid = {t['id']: t for t in targets}
    gone = {t['id'] for t in targets if t.get('arch')}  # archived: nothing about them shows anywhere
    gone_npi = {str(t['npi']) for t in targets if t.get('arch') and t.get('npi')}
    gone_nm = {str(t.get('name') or '').lower() for t in targets if t.get('arch')}
    items = []

    def add(d, k, h, t, s='', src='', p=3, target='', o='log'):
        if isinstance(src, (list, tuple)):
            src = src[0] if src else ''
        if not t:
            return
        items.append({'d': str(d or '')[:10], 'k': k if k in EV_KINDS else 'upd', 'h': h or '', 't': cut(t, 110), 's': cut(s, 420) or '',
                      'src': src if re.match(r'https?://', str(src or '')) else '', 'p': p if p in (1, 2, 3) else 3,
                      'target': target if target in byid else '', 'o': o})

    checked = ''
    if intel:
        checked = str(intel.get('updated') or '')[:10]
        for n in intel.get('news') or []:
            add(n.get('d'), n.get('k'), n.get('h'), n.get('t'), n.get('s'), n.get('src'), n.get('p'), o='web')
        conf = {}
        for tid, v in (intel.get('people') or {}).items():
            if tid in gone:
                continue
            t = byid.get(tid) or {}
            nm = t.get('name') or tid.replace('-', ' ').title()
            if v.get('s') == 'moved':
                add(v.get('d'), 'chg', t.get('hosp'), f'{nm} moved', v.get('n'), v.get('src'), 2, tid, 'web')
            elif v.get('s') == 'unclear':
                add(v.get('d'), 'warn', t.get('hosp'), f'Confirm {nm} is still there', v.get('n'), v.get('src'), 2, tid, 'web')
            elif v.get('s') == 'confirmed':
                conf.setdefault(str(v.get('d') or '')[:10], []).append(nm)
        for d, L in conf.items():
            add(d, 'upd', '', f'{len(L)} target{"" if len(L) == 1 else "s"} checked online, no change', ', '.join(sorted(L)), o='web')
        for n in intel.get('add') or []:
            if (n.get('npi') and str(n['npi']) in gone_npi) or str(n.get('name') or '').lower() in gone_nm:
                continue  # found by the web refresh, but AJ archived this surgeon
            add(n.get('d'), 'new', n.get('hosp'), f"New: {n.get('name')}{', ' + n['cred'] if n.get('cred') else ''}",
                ' · '.join(x for x in (n.get('spec'), n.get('practice'), n.get('why')) if x), n.get('src'), 2, o='web')
    else:
        items += [e for e in (prev or {}).get('items') or [] if e.get('o') == 'web']
        checked = (prev or {}).get('checked') or ''
    for n in base.get('log') or []:
        add(n.get('d'), n.get('k') or 'upd', n.get('h'), n.get('t'), n.get('s'), n.get('src'), n.get('p') or 3, n.get('target'), 'log')
    for n in base.get('news') or []:
        add(n.get('d'), n.get('k'), n.get('h'), n.get('t'), n.get('s'), n.get('src'), n.get('p'), o='base')
    seen, out = set(), []
    for e in items:
        key = e['src'] + '|' + e['t'].lower()
        if key in seen:
            continue
        seen.add(key)
        e['id'] = 'e' + hashlib.md5(key.encode()).hexdigest()[:8]
        out.append(e)
    out.sort(key=lambda e: e['d'], reverse=True)
    return {'items': out[:120], 'checked': checked}


# ---------------------------------------------------------------- writes
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--gt', required=True); ap.add_argument('--patients', required=True)
    ap.add_argument('--targets', required=True); ap.add_argument('--outreach'); ap.add_argument('--plans'); ap.add_argument('--cw')
    ap.add_argument('--pdb'); ap.add_argument('--overlay')
    ap.add_argument('--intel'); ap.add_argument('--todos')
    ap.add_argument('out')
    a = ap.parse_args()
    core, cases, fc, stock = build_tracker(a.gt, a.todos)
    today = core.get('today') or dt.date.today().isoformat()
    docs = {'core': core, 'cases': cases, 'forecast': fc, 'stock': stock,
            'patients': build_patients(a.patients, today, *load_extra(a.pdb, a.overlay)), 'targets': build_targets(a.targets, a.outreach, a.plans)}
    docs['stock'] = stock_users(docs['stock'], docs['patients'], today)
    # AJ 12/15: the patients file is split, not trimmed. data/patients had reached about 98% of the 256 KiB a document
    # holds, so it is written as two docs: data/patients (open patients, visits, events) and data/patients2 (the
    # patients archive: done / denied patients with their log and day notes). The page joins them when it loads, and
    # the two parts are checked here to join back into exactly the doc built above before anything is written.
    import patients_join
    whole = json.loads(json.dumps(docs['patients']))
    p_main, p_arch, p_rep = patients_join.split(whole)
    p_bad = patients_join.differences(whole, patients_join.join(json.loads(json.dumps(p_main)), json.loads(json.dumps(p_arch))))
    if p_bad or patients_join.join(p_main, p_arch) != whole:
        for b in p_bad[:20]:
            print('PATIENTS SPLIT FAILED: ' + b)
        sys.exit('STOP: the two parts of the patients file do not join back into the whole file. Nothing was written; fix tools/patients_join.py.')
    docs = {k: v for k0, v0 in docs.items() for k, v in ((('patients', p_main), ('patients2', p_arch)) if k0 == 'patients' else ((k0, v0),))}
    # AJ 12/29: the targets file is split the same way: data/targets (every target, the basics) and data/targets2 (the
    # longer details of the same targets, by id). The page and assoc_view.py join them.
    import targets_join
    whole_t = json.loads(json.dumps(docs['targets']))
    t_main, t_more, t_rep = targets_join.split(whole_t)
    t_bad = targets_join.differences(whole_t, targets_join.join(json.loads(json.dumps(t_main)), json.loads(json.dumps(t_more))))
    if t_bad or targets_join.join(t_main, t_more) != whole_t:
        for b in t_bad[:20]:
            print('TARGETS SPLIT FAILED: ' + b)
        sys.exit('STOP: the two parts of the targets file do not join back into the whole file. Nothing was written; fix tools/targets_join.py.')
    docs = {k: v for k0, v0 in docs.items() for k, v in ((('targets', t_main), ('targets2', t_more)) if k0 == 'targets' else ((k0, v0),))}
    # AJ 12/3: every sales figure must add up before anything is published. A mismatch goes into core.checks (Chi West's
    # Home shows a red "Numbers to recheck" line) and this run exits 2 after writing its files, so it can't pass unnoticed.
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import reconcile
    bad = reconcile.checks(core, cases, fc)
    if bad:
        core['checks'] = bad
    intel = a.intel or (os.path.join(os.path.dirname(os.path.abspath(a.outreach)), 'intel', 'latest.json') if a.outreach else '')
    prev_ev = load(os.path.join(a.cw, 'data', 'events.json')) if a.cw and os.path.isfile(os.path.join(a.cw, 'data', 'events.json')) else None
    docs['events'] = build_events(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'territory_events.json'), intel, prev_ev,
                                  whole_t['targets'])
    if not docs['patients']['names']:
        print('NOTE: no --pdb or --overlay, so patients carry no names, coverage or events', file=sys.stderr)
    stamp = dt.datetime.now(dt.timezone(dt.timedelta(hours=-6))).isoformat(timespec='seconds')
    os.makedirs(os.path.join(a.out, 'data'), exist_ok=True)
    prev = loadall(os.path.join(a.cw, 'data')) if a.cw else {}
    vers = load(os.path.join(a.cw, 'versions.json')) if a.cw else None
    writes = []
    for k, d in docs.items():
        old = prev.get(k)
        same = old is not None and {x: y for x, y in old.items() if x != 'synced'} == json.loads(json.dumps(d))
        d['synced'] = stamp
        p = os.path.join(a.out, 'data', k + '.json')
        json.dump(d, open(p, 'w'), separators=(',', ':'))
        n = os.path.getsize(p)
        print(f'data/{k}: {n:,} bytes' + ('  <-- over 240 KB' if n > 240000 else '') + ('  (unchanged)' if same else ''))
        if not same:
            w = {'op': 'set', 'collection': 'data', 'doc_id': k, 'file_path': os.path.abspath(p)}
            if vers and k in vers:
                w['if_version'] = vers[k]
            elif old is not None:
                w['if_version'] = 'VERSION'
            writes.append(w)
    # the two parts of the patients file (and of the targets file) always go together, in one batch, so the page never
    # joins an old part to a new one
    ids = {w['doc_id'] for w in writes}
    for one, two in (('patients', 'patients2'), ('targets', 'targets2')):
        if (one in ids) == (two in ids):
            continue
        k = two if one in ids else one
        w = {'op': 'set', 'collection': 'data', 'doc_id': k, 'file_path': os.path.abspath(os.path.join(a.out, 'data', k + '.json'))}
        if vers and k in vers:
            w['if_version'] = vers[k]
        elif prev.get(k) is not None:
            w['if_version'] = 'VERSION'
        writes.append(w)
    # core last, so the app's "synced" time only moves once everything else is in
    writes.sort(key=lambda w: (w['doc_id'] == 'core', w['doc_id']))
    tot = 0; batch = []; batches = [batch]
    for w in writes:
        s = os.path.getsize(w['file_path'])
        if batch and tot + s > 900000 and w['doc_id'] not in ('patients2', 'targets2'):
            batch = []; batches.append(batch); tot = 0
        batch.append(w); tot += s
    json.dump([b for b in batches if b], open(os.path.join(a.out, 'batches.json'), 'w'), indent=1)
    json.dump(dict(whole, synced=stamp), open(os.path.join(a.out, 'patients_whole.json'), 'w'), separators=(',', ':'))
    json.dump(dict(whole_t, synced=stamp), open(os.path.join(a.out, 'targets_whole.json'), 'w'), separators=(',', ':'))
    print(f"TARGETS SPLIT OK: {len(whole_t['targets'])} targets in data/targets, their details in data/targets2"
          + (f" ({', '.join(t_rep['extra'])} also moved to keep room)" if t_rep['extra'] else '') + f"; the parts join back into the whole file, "
          f"every field equal. data/targets is at {t_rep['main'] * 100 // 262144}% of the limit, data/targets2 at {t_rep['more'] * 100 // 262144}%.")
    print(f"PATIENTS SPLIT OK: {len(whole['patients'])} patients = {len(p_main['patients'])} open in data/patients + {p_rep['closed']} closed "
          f"(done / denied) in data/patients2, with {p_rep['log']} of {len(whole['log'])} log entries and {p_rep['notes']} of {len(whole['notes'])} day notes"
          + (''.join('; also moved to keep room: ' + x for x in p_rep['extra'])) + f". The parts join back into the whole file, every field "
          f"equal. data/patients is at {p_rep['main'] * 100 // 262144}% of the limit, data/patients2 at {p_rep['archive'] * 100 // 262144}%.")
    print(f'{len(writes)} doc(s) to write in {len([b for b in batches if b])} batch(es): {os.path.join(a.out, "batches.json")}')
    for b in bad:
        print('RECONCILE FAILED: ' + b)
    if bad:
        print('STOP: the sales figures do not reconcile. Fix the cause and rebuild; if it cannot be fixed in this run, tell AJ at the top of the reply.')
        sys.exit(2)
    print('RECONCILE OK: Booked, the pipeline boxes, projections and the year all add up')


if __name__ == '__main__':
    main()
