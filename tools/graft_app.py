#!/usr/bin/env python3
"""The tracker build: turns the master tracker Excel into the documents Chi West and the web view are built from.

Since 12/2/2026 (AJ retired the Graft Tracker app) this script lives in the repo and its documents are kept in
Chi West's own db (https://claude.ai/artifact/HzjrjSVDB4oF6oAfWUuwDN), in the collections the old app used:
  meta/*    snap, forecast, stock, assets (case sheet image name -> Chi West asset id)
  months/*  one doc per month tab, with every case
  files/*   the master Excel in chunks (Chi West's "Download tracker" button reads it)
Step by step: tools/chiwest_HOWTO.md.

The master tracker Excel in the repo is the source of truth. AJ's taps and uploads live in Chi West's `actions`
and `uploads`; `tools/cw_taps.py` writes the ones that touch the tracker into DB/actions and DB/uploads in the
shape this script reads, with the same doc ids:
  actions/*  AJ's Submitted / In SFDC taps and his notes for Claude (status "new" until applied)
  uploads/*  case sheets, POs, SFDC reports, shelf photos (status "new" until filed)

DB below = a folder made by ArtifactData list with out_dir on Chi West for the collections
meta, months and files (DB/meta/snap.json, ...), plus DB/actions and DB/uploads from tools/cw_taps.py.

  python3 -I graft_app.py xlsx DB/files OUT.xlsx
      Rebuild the Excel the app holds.
  python3 -I graft_app.py todo DB
      What's waiting in the app: taps/notes not applied, uploads not filed.
  python3 -I graft_app.py apply TRACKER.xlsx DB [--dry-run]
      Put AJ's taps into the Excel (Submitted column; the row colors follow from the
      sheet's conditional formatting) and list his notes. Run it before other edits.
  python3 -I graft_app.py ids TRACKER.xlsx
      Every row's case id: the id the app uses.
  python3 -I graft_app.py mark DB action NOTE_ID
  python3 -I graft_app.py mark DB upload UPLOAD_ID TRACKER.xlsx CASE_ID|-
      After handling a note / filing an upload. Status changes wait in DB/_pending.json
      and go out with the Excel in the first write batch.
  python3 -I graft_app.py build TRACKER.xlsx CASE_SHEETS_DIR OUT --prev=DB [--name=FILE] [--updated=ISO] [--today=YYYY-MM-DD]
      The app's documents as JSON files under OUT, plus OUT/upload.txt (case files the
      app doesn't hold yet) and OUT/meta/assets.json. CASE_SHEETS_DIR = the repo's
      case-sheets folder; a case whose page isn't there keeps the files the app shows.
  python3 -I graft_app.py assets-add OUT NAME=ASSET_ID [NAME=ASSET_ID ...]
      Record uploaded case files in OUT/meta/assets.json.
  python3 -I graft_app.py writes OUT DB [--versions=FILE] [--hold-status]
      The ArtifactData batch writes for Chi West (unchanged documents skipped). With --hold-status the
      "applied" / "filed" status changes are left out of the batches and written to OUT/status.json, so they can
      go in the same batch as Chi West's refreshed `data` docs (AJ 11/23: never before the data).
  python3 -I graft_app.py extend TRACKER.xlsx MONTH ADD
      When a month tab has no empty case row left: ADD more rows (e.g. 30). Moves the summary
      down and re-points every formula, conditional format and dropdown that uses the table.
"""
import base64, datetime as dt, json, os, re, shutil, sys
from zoneinfo import ZoneInfo
import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import stock_orders  # AJ 12/4: an order is on the shelf the day after it is placed

TZ = ZoneInfo('America/Chicago')
SUBMITTED = ('No', 'Yes', 'In SFDC')
FLAG_ORDER = ['billing', 'info', 'pono', 'uncertain', 'transfer', 'nolot']
RECALC = 'python3 -I tools/recalc.py {}'  # headless LibreOffice recalc, in the repo

ACCT_SHORT = {
    'Advocate Good Samaritan Hospital': 'Good Sam',
    'Alexian Brothers Wound Center': 'Alexian WCC',
    'Alexian Brothers - Ambulatory': 'Alexian Ambulatory',
    'Alexian Ambulatory': 'Alexian Ambulatory',
    'Alexian Brothers Medical Center': 'Alexian Main OR',   # the hospital's main OR (AJ 11/9); Ambulatory care is its own account
    'Northwest Suburban Foot and Ankle Clinic': 'NW Suburban F&A',
    'Saint Joseph Hospital - Elgin': 'St. Joseph Elgin',
    'Sherman': 'Sherman',
    'Ascension Saint Alexius': 'St. Alexius',
    'Central DuPage Foot and Ankle': 'Central DuPage',
    'Elmhurst Hospital': 'Elmhurst',
    'UChicago Medicine AdventHealth GlenOaks': 'GlenOaks',
    'Suburban Foot and Ankle Center': 'Suburban F&A',   # S+N payer 310947; ship-to 310950 Elmhurst, 310948 Bloomingdale, 310951 Hoffman Estates (AJ 12/11)
    'Romano Orthopaedics - Lombard': 'Romano Lombard',
    'Hoffman Estates Surgery Center': 'Hoffman Surgery Ctr',   # S+N acct 202505, bill only (AJ 11/30)
    'Advocate Podiatry': 'Advocate Podiatry',   # Dr. Ayesh's office, its own account, not Good Sam (AJ 12/3)
    'InStep Podiatry': 'InStep Podiatry',   # Dr. Russo, Wheaton, S+N acct 256369 (AJ 12/30)
}
ACCT_CANON = {'Alexian Ambulatory': 'Alexian Brothers - Ambulatory'}
MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August',
          'September', 'October', 'November', 'December']
YELLOW, BLUE = 'FFFFF2CC', 'FFDDEBF7'


def canon(a):
    a = (a or '').strip()
    return ACCT_CANON.get(a, a)


def short(a):
    return ACCT_SHORT.get((a or '').strip(), (a or '').strip())


def iso(v):
    if isinstance(v, dt.datetime):
        return v.date().isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    return None


def num(v):
    if isinstance(v, bool) or v is None or v == '':
        return None
    if isinstance(v, (int, float)):
        return round(float(v), 2)
    try:
        return round(float(str(v).replace('$', '').replace(',', '')), 2)
    except ValueError:
        return None


def txt(v):
    if v is None:
        return ''
    if isinstance(v, (dt.datetime, dt.date)):
        return iso(v)
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def headers(ws, row):
    """Map header text -> column index for a header row."""
    out = {}
    for c in ws[row]:
        if isinstance(c.value, str) and c.value.strip():
            out.setdefault(c.value.strip(), c.column)
    return out


def find_row(ws, col, pred, start=1, end=None):
    end = end or ws.max_row
    for r in range(start, end + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and pred(v.strip()):
            return r
    return None


def size_short(s):
    s = txt(s)
    s = re.sub(r'\b(\d+)x\s+(?=\d)', r'\1× ', s)
    s = re.sub(r'\s*disc\b', '', s)
    s = re.sub(r'(\d(?:\.\d)?)\s*x\s*(\d(?:\.\d)?)', r'\1x\2', s)
    return s


def prod_short(p):
    p = txt(p)
    if re.match(r'(?i)grafix', p):
        return 'Grafix'
    if re.match(r'(?i)stravix', p):
        return 'Stravix'
    m = re.match(r'(?i)oasis\s+(\w+)', p)
    if m:
        w = m.group(1).capitalize()
        return 'OASIS ' + ('Wound' if w == 'Wound' else w)
    return p


# ---------------------------------------------------------------- case sheets
def case_sheet_files(slug, cs_dir):
    """Images and PDFs a case-sheet page references, in page order."""
    if not cs_dir or not os.path.isdir(cs_dir):
        return []
    md = os.path.join(cs_dir, slug + '.md')
    if not os.path.exists(md):
        return []
    s = open(md, encoding='utf-8').read()
    out, seen = [], set()
    for m in re.finditer(r'(!?)\[([^\]]*)\]\(\./([^)]+)\)', s):
        img, label, f = m.group(1) == '!', m.group(2).strip(), m.group(3).strip()
        if f.endswith('.md') or f in seen or not os.path.exists(os.path.join(cs_dir, f)):
            continue
        seen.add(f)
        low = (label + ' ' + f).lower()
        if 'transport' in low or 'transfer' in low:
            kind = 'Transport log'
        elif 'implant' in low:
            kind = 'Implant record'
        elif 'log' in low and 'application' in low:
            kind = 'Application log'
        elif 'dashboard' in low or 'billing record' in low:
            kind = 'Billing record'
        elif f.endswith('.pdf') and f[:-4] == slug:
            kind = 'Case sheet'
        elif img and f[:-4] == slug:
            kind = 'Case sheet'
        else:
            kind = re.sub(r'^(Case sheet|PDF)$', 'Case sheet', label) or 'File'
        out.append({'f': f, 'kind': kind, 'pdf': f.lower().endswith('.pdf')})
    # case sheet image first, then other images, then PDFs
    out.sort(key=lambda x: (x['pdf'], x['kind'] != 'Case sheet'))
    return out


# ---------------------------------------------------------------- month tabs
def tab_year(name, today):
    """The year a month tab belongs to. The tabs carry no year, and September to December 2026 stay in the tracker
    when 2027 starts, so the year is not simply today's: a tab is this month, one of the ten before it, or next month's
    (a period's tab is made a few days early: P12 began 11/26)."""
    y, m = int(today[:4]), int(today[5:7])
    ahead = (MONTHS.index(name) + 1 - m) % 12
    k = y * 12 + m - 1 + (ahead if ahead <= 1 else ahead - 12)
    return k // 12


def month_sheets(wb_v):
    out = []
    for name in MONTHS:
        if name not in wb_v.sheetnames:
            continue
        ws = wb_v[name]
        if txt(ws['A7'].value) == 'Application Date' and txt(ws['A6'].value) == 'Application Log':
            out.append(name)
    return out


def is_vj(c):
    """A VERSAJET line (AJ 11/17, 11/24): its own row, a lot but no SN, outside the month total and the forecast."""
    return str(c.get('product') or '').upper().startswith('VERSAJET')


def case_status(c):
    s = c['submitted']
    if s == 'In SFDC':
        return 'insfdc'
    if s == 'Yes':
        return 'submitted'
    if not c['price'] and not c['outstanding']:
        return 'stock'
    if not c['po'] or (c['outstanding'] or 0) > 0:
        return 'needspo'
    # OASIS is bought by the box and has no unit SN, so a box order with a certain PO is ready without lots;
    # the same goes for a VERSAJET handpiece (a lot, no SN)
    if s == 'No' and (c['lots'] or str(c.get('product') or '').startswith('OASIS') or is_vj(c)) and c['match'] == 'Certain':
        return 'ready'
    return 'check'


# Needs a look (AJ 12/11): "Put cases that I've been waiting on a PO for over 30 days into the needs a look category."
# Only the pipeline box changes: the row, its price and the tab total (Booked) stay as they are. Submitted / In SFDC
# rows are never moved (that would change the gauge and the commission).
# Romano Lombard (AJ 12/16: "For Romano, move all grafts to waiting for PO"): his 12/11 "put all of Romano Lombard
# cases into needs a look" is taken back. A Romano case with no PO sits in Waiting on a PO however long it has waited
# (WAIT_ACCTS: the 30 days do not apply there). LOOK_ACCTS is empty now; an account goes back in it only on his say-so.
# AJ 12/17: a WAIT_ACCTS row whose PO is already in (PO Match "Account not set up") sits in Waiting on a PO too (`hold`).
# AJ 12/23 ("Also move all of Romano Ortho cases into needs a look"): the 12/16 and 12/17 moves are taken back. Every
# Romano Lombard case that is not submitted sits in Needs a look again, a PO on file or not (LOOK_ACCTS), and no
# account is held in Waiting on a PO by name (WAIT_ACCTS is empty, so `hold` is no longer set).
LOOK_DAYS = 30
LOOK_ACCTS = ('Romano Orthopaedics - Lombard',)
WAIT_ACCTS = ()
LOOK_WHY = {'romano': 'Romano Lombard', 'wait': 'Waiting on a PO over 30 days', 'billing': 'Billed incorrectly'}
# Billed incorrectly (AJ 12/14): a row whose PO Match says "Billed incorrectly" sits in Needs a look whatever its
# Submitted column says, an In SFDC row included (AJ: "bring the one already submitted ... and put in needs a look").
# The row keeps its Submitted value on the tracker; only the pipeline box (and so the In SFDC figure the apps show) moves.
BILLED_WRONG = 'billed incorrectly'


def look_rule(c, today):
    """'billing' / 'romano' / 'wait' when the rule moves this case into Needs a look, else ''."""
    if str(c.get('match') or '').strip().lower() == BILLED_WRONG and not is_vj(c) and c.get('status') != 'stock':
        return 'billing'
    if c.get('status') not in ('needspo', 'ready', 'check') or is_vj(c):
        return ''
    if c.get('acct') in LOOK_ACCTS:
        return 'romano'
    if c.get('status') == 'needspo' and c.get('date') and c.get('acct') not in WAIT_ACCTS:
        try:
            if (dt.date.fromisoformat(today) - dt.date.fromisoformat(str(c['date'])[:10])).days > LOOK_DAYS:
                return 'wait'
        except ValueError:
            pass
    return ''


def parse_month(name, wb_v, wb_f, year, cs_dir, used_ids):
    ws, wf = wb_v[name], wb_f[name]
    H = headers(ws, 7)
    H8 = headers(ws, 8)
    col = lambda k: H.get(k) or H8.get(k)
    c_date, c_ini, c_alx = col('Application Date'), col('Initials'), col('Alexian')
    c_loc, c_surg, c_prod, c_size = col('Location'), col('Surgeon'), col('Product'), col('Size (cm)')
    c_lot, c_sn, c_lotsn, c_price = col('Lot'), col('Unit (SN)'), col('Lot/SN'), col('Price')
    c_recv, c_drecv, c_out, c_po = col('Received'), col('Date Recv'), col('Outstanding'), col('PO Number')
    c_match, c_sub, c_acct, c_ref = col('PO Match'), col('Submitted'), col('Acct #'), col('REF')
    c_exp, c_notes, c_sheet = col('Expiry'), col('Notes'), col('Case Sheet')
    cases = []
    r = 9
    while r <= ws.max_row:
        a = ws.cell(r, 1).value
        if isinstance(a, str) and re.search(r'number of graft cases|^TOTAL$|^Legend$', a.strip()):
            break
        if not isinstance(a, (dt.datetime, dt.date)):
            r += 1
            continue
        g = lambda c: ws.cell(r, c).value if c else None
        lots_txt = txt(g(c_lotsn))
        lots = re.findall(r'[A-Z]{2,4}-\d{5,7}_\d{4,6}', lots_txt)
        if not lots and txt(g(c_lot)) and txt(g(c_sn)) and 'TBD' not in txt(g(c_lot)):
            lots = [txt(g(c_lot)) + '_' + txt(g(c_sn))]
        size_raw = txt(g(c_size))
        qty = len(lots) or 0
        mult = re.findall(r'\(x(\d+)\)', size_raw)
        if mult:
            qty = sum(int(x) for x in mult)
        qty = qty or 1
        hl = wf.cell(r, c_sheet).hyperlink if c_sheet else None
        # The recalculation splits a Chi West link at the '#': the part with the case sheet's name is then in `location`
        link = '#'.join(x for x in (hl.target, hl.location) if x) if hl else ''
        m = re.search(r'case-sheets/([^/]+)\.md$', link or '')
        slug = m.group(1) if m else ''
        fills = {}
        for cc in wf[r]:
            if cc.fill is not None and cc.fill.fill_type and cc.fill.fgColor is not None:
                rgb = cc.fill.fgColor.rgb
                if rgb in (YELLOW, BLUE):
                    fills.setdefault(rgb, []).append(txt(ws.cell(7, cc.column).value) or txt(ws.cell(8, cc.column).value) or cc.column_letter)
        acct = canon(txt(g(c_loc)))
        date = iso(a)
        c = {
            'date': date, 'ini': txt(g(c_ini)), 'alx': txt(g(c_alx)), 'acct': acct, 'short': short(acct),
            'surgeon': txt(g(c_surg)), 'product': txt(g(c_prod)), 'prod': prod_short(g(c_prod)),
            'size': size_raw, 'sz': size_short(size_raw), 'qty': qty, 'lots': lots,
            'lotNote': lots_txt if lots_txt and not lots else (re.sub(r'[A-Z]{2,4}-\d{5,7}_\d{4,6}(,\s*)?', '', lots_txt).strip(' ,()') if lots_txt else ''),
            'price': num(g(c_price)), 'received': num(g(c_recv)), 'poDate': iso(g(c_drecv)),
            'outstanding': num(g(c_out)) or 0, 'po': txt(g(c_po)), 'match': txt(g(c_match)),
            'submitted': txt(g(c_sub)), 'acctNo': txt(g(c_acct)), 'ref': txt(g(c_ref)),
            'exp': iso(g(c_exp)) or txt(g(c_exp)), 'notes': txt(g(c_notes)),
            'slug': slug, 'gh': link if 'github.com' in (link or '') else '', 'row': r,  # a case sheet kept off GitHub has no page to link
        }
        c['status'] = case_status(c)
        flags = []
        if 'BILLING ISSUE' in c['notes'].upper():
            flags.append('billing')
        if YELLOW in fills:
            flags.append('info')
            c['infoFields'] = fills[YELLOW]
        if BLUE in fills:
            flags.append('pono')
        if c['match'] and c['match'] != 'Certain' and c['status'] not in ('insfdc',):
            flags.append('uncertain')
        if 'TRANSFER' in c['notes'] or any(f['kind'] == 'Transport log' for f in (case_sheet_files(slug, cs_dir) if slug else [])):
            flags.append('transfer')
        if c['ini'] and not lots and c['status'] != 'stock' and not is_vj(c):
            flags.append('nolot')
        c['flags'] = flags
        c['files'] = case_sheet_files(slug, cs_dir) if slug else []
        # stable id: the case-sheet slug, else date + account + initials + product + size
        # (the PO is only added to break a tie, so filling in a PO later keeps the id)
        key = lambda v: re.sub(r'[^a-z0-9]+', '', (v or '').lower())
        base = slug or '-'.join(x for x in [date[5:].replace('-', ''), key(c['short']), key(c['ini']), key(c['prod']), key(c['sz'])[:24]] if x)
        cid = base
        if cid in used_ids and not slug and c['po']:
            cid = f"{base}-{key(c['po'])[-6:]}"
        k = 2
        while cid in used_ids:
            cid, k = f'{base}-{k}', k + 1
        used_ids.add(cid)
        c['id'] = cid
        cases.append(c)
        r += 1
    hdr = {
        'sales': num(ws['A3'].value), 'quota': num(ws['C3'].value), 'pct': num(ws['E3'].value),
        'rate': num(ws['G3'].value), 'commission': num(ws['I3'].value), 'cases': num(ws['K3'].value),
        'mix': txt(ws['A4'].value), 'quotaLabel': txt(ws['C4'].value), 'gap': txt(ws['E4'].value),
        'rateNote': txt(ws['G4'].value), 'avg': txt(ws['K4'].value), 'title': txt(ws['A1'].value),
    }
    mnum = MONTHS.index(name) + 1
    pm = re.search(r'\((P\d+)\)', hdr['title'])
    return {'tab': name, 'ym': f'{year}-{mnum:02d}', 'period': pm.group(1) if pm else '', 'hdr': hdr, 'cases': cases}


# ---------------------------------------------------------------- projections
def proj_rows(ws, hdr_row, accounts, stop_labels=()):
    H = headers(ws, hdr_row)
    rows, r = [], hdr_row + 1
    while r <= ws.max_row:
        a = ws.cell(r, 1).value
        a = a.strip() if isinstance(a, str) else a
        if a in accounts:
            rows.append((r, {k: ws.cell(r, c).value for k, c in H.items()}))
        elif a is None and not any(isinstance(ws.cell(r, c).value, str) and ws.cell(r, c).value.strip()
                                   for c in range(2, 18)):
            # a spacer row: no account and no text. It may still carry formula results (a 0 in Visits / Upside $ /
            # Downside $), which used to end the table early and drop every row under it (12/2: 16 new starts).
            pass
        else:
            if not stop_labels or any(str(a).startswith(s) for s in stop_labels):
                break
        r += 1
    return rows, r


def first_sentence(s, n=150):
    s = txt(s)
    if len(s) <= n:
        return s
    cut = s[:n]
    i = max(cut.rfind('. '), cut.rfind('; '))
    return (cut[:i + 1] if i > 60 else cut.rstrip() + '…')


def parse_projections(wb_v):
    ws = wb_v['Projections']
    accounts = set(ACCT_SHORT) | {'Alexian Brothers - Ambulatory'}
    # every account in the tracker's own account table counts too, so a new account's rows are never skipped
    r0 = find_row(ws, 1, lambda v: v == 'Account', 20, 40)
    if r0:
        for r in range(r0 + 1, r0 + 60):
            a = ws.cell(r, 1).value
            if not isinstance(a, str) or not a.strip() or a.strip().startswith('Total'):
                break
            accounts.add(a.strip())
    # summary block (labels in D, upside E, downside F)
    S = {}
    for r in range(3, 30):
        lab = ws.cell(r, 4).value
        if isinstance(lab, str) and lab.strip():
            S[lab.strip()] = (ws.cell(r, 5).value, ws.cell(r, 6).value, txt(ws.cell(r, 7).value))
    g = lambda k, i=0: (S.get(k) or (None, None, ''))[i]
    title = txt(ws['A1'].value)
    period_id = (re.match(r'(P\d+)', title) or [None, ''])[1] if re.match(r'(P\d+)', title) else ''
    summary = {
        'title': title, 'rule': txt(ws['A2'].value),
        'start': iso(ws['B4'].value), 'end': iso(ws['B5'].value), 'weeks': num(ws['B6'].value),
        'projectFrom': iso(ws['B7'].value), 'visitsRule': txt(ws['B8'].value),
        'current': num(g('Current October sales')) if g('Current October sales') is not None else None,
        'parts': [],
        'up': num(g(f'Projected {period_id} total')), 'down': num(g(f'Projected {period_id} total', 1)),
        'target': num(g(f'{period_id} target')), 'pctUp': num(g('% of target')), 'pctDown': num(g('% of target', 1)),
        'gapUp': num(g('Gap to target')), 'gapDown': num(g('Gap to target', 1)),
        'commUp': num(g('Projected commission')), 'commDown': num(g('Projected commission', 1)),
    }
    summary['vjSheet'] = next((num(S[lab][0]) for lab in S if lab.startswith('VERSAJET in ')), None)
    for lab in S:
        if lab.startswith('Current ') and lab.endswith(' sales'):
            summary['current'] = num(S[lab][0]); summary['currentLabel'] = lab
    for r in range(4, 11):
        lab = txt(ws.cell(r, 4).value)
        if lab.startswith('+') or lab.startswith('  incl'):
            summary['parts'].append({'label': lab.lstrip('+ ').strip(), 'up': num(ws.cell(r, 5).value),
                                     'down': num(ws.cell(r, 6).value), 'sub': lab.startswith('  ')})
    year = {
        'target': num(g('Full-year target')), 'sfdcYtd': num(g('SFDC YTD tissue sales')), 'sfdcNote': g('SFDC YTD tissue sales', 2),
        'projNotInSfdcUp': num(g(f'+ {period_id} projected, not yet in SFDC')), 'projNotInSfdcDown': num(g(f'+ {period_id} projected, not yet in SFDC', 1)),
        'projYtdUp': num(g(f'Projected YTD through {period_id}')), 'projYtdDown': num(g(f'Projected YTD through {period_id}', 1)),
        'projPctUp': num(g('% of full-year target')), 'projPctDown': num(g('% of full-year target', 1)),
        'remainUp': num(g(f'Remaining after {period_id}')), 'remainDown': num(g(f'Remaining after {period_id}', 1)),
        'perPeriodUp': num(g('Needed per period (P11, P12)')), 'perPeriodDown': num(g('Needed per period (P11, P12)', 1)),
        'perPeriodLabel': next((k for k in S if k.startswith('Needed per period')), ''),
    }
    # by account
    hr = find_row(ws, 1, lambda v: v == 'Account', 20, 40)
    acc_rows, _ = proj_rows(ws, hr, accounts)
    acc = []
    for _, d in acc_rows:
        a = canon(d['Account'])
        acc.append({'acct': a, 'short': short(a), 'sold': num(d.get('Sales')) or 0, 'cases': int(d.get('Cases') or 0),
                    'projUp': num(d.get('Projected upside')) or 0, 'projDown': num(d.get('Projected downside')) or 0,
                    'up': num(d.get(f'{period_id} upside')) or 0, 'down': num(d.get(f'{period_id} downside')) or 0})
    items = []
    # weekly / biweekly patients
    t = find_row(ws, 1, lambda v: v.startswith('Weekly / biweekly'))
    rows, _ = proj_rows(ws, t + 1, accounts)
    for r, d in rows:
        up, down = num(d.get('Upside $')) or 0, num(d.get('Downside $')) or 0
        items.append({'g': 'patients', 'acct': canon(d['Account']), 'surgeon': txt(d.get('Surgeon')), 'ini': txt(d.get('Initials')),
                      'product': prod_short(d.get('Product')), 'size': size_short(d.get('Size')), 'freq': txt(d.get('Freq')),
                      'start': iso(d.get('Start')), 'apps': num(d.get('Apps to date')), 'visits': num(d.get('Visits')),
                      'units': num(d.get('Units / visit')), 'price': num(d.get('Unit price')), 'up': up,
                      'downSize': size_short(d.get('Downside size')), 'downVisits': num(d.get('Downside visits')),
                      'downPrice': num(d.get('Downside price')), 'down': down, 'note': txt(d.get('Note')), 'row': r})
    # WCC stock offset (already sold stock covering projected visits)
    t = find_row(ws, 1, lambda v: 'WCC stock on hand' in v)
    wcc_title = txt(ws.cell(t, 1).value) if t else ''
    if t:
        rows, _ = proj_rows(ws, t + 1, accounts)
        for r, d in rows:
            items.append({'g': 'wcc', 'acct': canon(d['Account']), 'po': txt(d.get('PO')), 'ship': iso(d.get('Ship date')),
                          'product': prod_short(d.get('Product')), 'size': size_short(d.get('Size')),
                          'unitsUp': num(d.get('Proj. units (upside)')), 'inStock': num(d.get('Units in stock (now)')),
                          'unitsDown': num(d.get('Proj. units (downside)')), 'price': num(d.get('Unit price')),
                          'up': num(d.get('Upside offset')) or 0, 'down': num(d.get('Downside offset')) or 0,
                          'note': txt(d.get('Note')), 'row': r})
    # Stravix: current cases (already in sales) and upcoming
    t = find_row(ws, 1, lambda v: v == 'Stravix')
    if t:
        H = headers(ws, t + 1)
        r = t + 2
        while r <= ws.max_row:
            a = ws.cell(r, 1).value
            if isinstance(a, str) and a.strip().startswith('Upcoming Stravix'):
                break
            if isinstance(a, str) and a.strip() in accounts:
                d = {k: ws.cell(r, c).value for k, c in H.items()}
                st = txt(d.get('Status'))
                current = st.startswith('Current case') or st.startswith('Done')
                if not current:
                    items.append({'g': 'stravix', 'acct': canon(a), 'surgeon': txt(d.get('Surgeon')), 'ini': txt(d.get('Initials')),
                                  'product': prod_short(d.get('Product')), 'size': size_short(d.get('Size')), 'date': iso(d.get('Date')),
                                  'units': num(d.get('Units')), 'price': num(d.get('Unit price')),
                                  'up': num(d.get('Upside $')) or 0, 'down': num(d.get('Downside $')) or 0, 'note': st, 'row': r})
            r += 1
    # potential new starts
    t = find_row(ws, 1, lambda v: v.startswith('Potential new starts ('))
    if t:
        rows, _ = proj_rows(ws, t + 1, accounts)
        for r, d in rows:
            items.append({'g': 'newstart', 'acct': canon(d['Account']), 'surgeon': txt(d.get('Surgeon')), 'ini': txt(d.get('Initials')),
                          'product': prod_short(d.get('Product')), 'size': size_short(d.get('Suggested size')), 'freq': txt(d.get('Freq')),
                          'start': iso(d.get('Start')), 'visits': num(d.get('Visits')), 'units': num(d.get('Units / visit')),
                          'price': num(d.get('Unit price')), 'up': num(d.get('Upside $')) or 0,
                          'downSize': size_short(d.get('Downside size')), 'downPrice': num(d.get('Downside price')),
                          'down': num(d.get('Downside $')) or 0, 'note': txt(d.get('Note')), 'row': r})
    # OASIS patients (context, not dollars) and OASIS reorders (dollars)
    oasis_pts = []
    t = find_row(ws, 1, lambda v: v.startswith('OASIS patients (re-orders'))
    if t:
        rows, _ = proj_rows(ws, t + 1, accounts)
        H = headers(ws, t + 1)
        for r, d in rows:
            note = txt(d.get('Note')) or txt(ws.cell(r, (H.get('Apps to date') or 8) + 1).value)
            oasis_pts.append({'acct': canon(d['Account']), 'surgeon': txt(d.get('Surgeon')), 'ini': txt(d.get('Initials')),
                              'product': prod_short(d.get('Product')), 'size': size_short(d.get('Size')), 'freq': txt(d.get('Freq')),
                              'status': txt(d.get('Status')), 'apps': num(d.get('Apps to date')), 'note': note})
    t = find_row(ws, 1, lambda v: v.startswith('OASIS reorders (estimated, by the box)'))
    oasis_rule = txt(ws.cell(t, 1).value) if t else ''
    if t:
        rows, _ = proj_rows(ws, t + 1, accounts)
        for r, d in rows:
            items.append({'g': 'oasis', 'acct': canon(d['Account']), 'surgeon': txt(d.get('Surgeon')), 'patients': txt(d.get('Patients')),
                          'product': prod_short(d.get('Product')), 'size': size_short(d.get('Size')), 'perBox': num(d.get('Sheets / box')),
                          'ref': txt(d.get('REF')), 'active': num(d.get('Active pts')), 'boxesUp': num(d.get('Boxes (upside)')),
                          'boxesDown': num(d.get('Boxes (downside)')), 'boxPrice': num(d.get('Box price')),
                          'up': num(d.get('Upside $')) or 0, 'down': num(d.get('Downside $')) or 0,
                          'onHand': num(d.get('On hand')), 'usePerWeek': num(d.get('Use / week')),
                          'leftAtEnd': num(d.get('Left at period end')), 'note': txt(d.get('Basis')), 'row': r})
    # check: items add up to each account's projected upside/downside
    for a in acc:
        su = round(sum(i['up'] for i in items if i['acct'] == a['acct']), 2)
        sd = round(sum(i['down'] for i in items if i['acct'] == a['acct']), 2)
        a['check'] = abs(su - a['projUp']) < 0.02 and abs(sd - a['projDown']) < 0.02
        if not a['check']:
            print(f"WARN forecast items for {a['short']}: up {su} vs {a['projUp']}, down {sd} vs {a['projDown']}", file=sys.stderr)
    return summary, year, acc, items, oasis_pts, {'wcc': wcc_title, 'oasis': oasis_rule}


# ---------------------------------------------------------------- stock
def table(ws, hdr_row, stop=lambda row: False):
    H = headers(ws, hdr_row)
    out, r = [], hdr_row + 1
    while r <= ws.max_row:
        vals = {k: ws.cell(r, c).value for k, c in H.items()}
        first = ws.cell(r, 1).value
        if first in (None, '') and not any(v not in (None, '') for v in vals.values()):
            break
        if stop(first):
            break
        out.append(vals)
        r += 1
    return out


def parse_stock(wb_v, items, today):
    locs = []
    # Alexian WCC (Stock sheet)
    if 'Stock' in wb_v.sheetnames:
        ws = wb_v['Stock']
        hr = find_row(ws, 1, lambda v: v == 'Reorder status')
        rows = table(ws, hr + 1, stop=lambda a: isinstance(a, str) and a.strip().endswith('total')) if hr else []
        sizes = []
        alerts = []
        for d in rows:
            prod = prod_short(d.get('Product'))
            sz = size_short(d.get('Size'))
            row = {'product': prod, 'size': sz, 'ref': txt(d.get('REF')), 'perBox': num(d.get('Per box')),
                   'onHand': num(d.get('On hand')), 'patients': num(d.get('Patients')), 'usePerWeek': num(d.get('Use / week')),
                   'weeksLeft': num(d.get('Weeks left')), 'runsOut': iso(d.get('Runs out (week of)')), 'status': txt(d.get('Status')),
                   'order': num(d.get('Order (boxes)')), 'nextExp': iso(d.get('Next expiry')), 'expBeforeUse': num(d.get('Expire before use')),
                   'boxPrice': num(d.get('Price per box')), 'value': num(d.get('Consignment value')), 'pipeline': num(d.get('Pipeline')),
                   'note': txt(d.get('Note')), 'min': num(d.get('Target min')), 'max': num(d.get('Target max')),
                   'after1wk': num(d.get('After 1 wk of use'))}
            # AJ 12/4: an order is on the shelf the day after it is placed. On order (U) with its order date (V): the tab's
            # column W moves it into On hand from the next day, so `incoming` is only what is still on the way today and
            # `assumed` is what was counted in from an order and not confirmed by a shelf count yet.
            on_order, landed = num(d.get('On order')) or 0, num(d.get('Delivered (assumed)')) or 0
            row['incoming'] = max(0, int(on_order - landed))
            row['assumed'] = int(landed)
            row['ordered'] = iso(d.get('Ordered')) if on_order else None
            sizes.append(row)
            unit = 'sheets' if prod.startswith('OASIS') else 'on hand'
            if re.search(r'reorder|order soon', row['status'], re.I):
                tgt = f" (target {int(row['min'])}–{int(row['max'])})" if row['min'] and row['max'] else ''
                alerts.append({'level': 'warn', 'title': f"{prod} {sz}: {int(row['onHand'] or 0)} {unit}{tgt}",
                               'text': ((f"Order {int(row['order'])}" + ((' box' if int(row['order']) == 1 else ' boxes') if prod.startswith('OASIS') else '') +
                                         (' soon' if 'soon' in row['status'].lower() else ' now')) if row['order'] else row['status']) +
                                       (f" · runs out week of {row['runsOut'][5:].replace('-', '/').lstrip('0')}" if row['runsOut'] else '')})
            if (row['expBeforeUse'] or 0) > 0:
                exp = row['nextExp']
                who = 'No patients on it' if not row['patients'] else f"{int(row['patients'])} patient(s) on it"
                alerts.append({'level': 'bad', 'title': f"{prod} {sz}: {int(row['expBeforeUse'])} expire {exp[5:7].lstrip('0')}/{exp[8:].lstrip('0')}/{exp[2:4]}" if exp else f"{prod} {sz}: {int(row['expBeforeUse'])} expire before use",
                               'text': who + (f" · ${row['value']:,.0f} of consignment" if row['value'] else '')})
        users = []
        hr = find_row(ws, 1, lambda v: v.startswith('Patients using'))
        if hr:
            for d in table(ws, hr + 1):
                users.append({'product': prod_short(d.get('Product')), 'size': size_short(d.get('Size')), 'surgeon': txt(d.get('Surgeon')),
                              'ini': txt(d.get('Patient')), 'freq': txt(d.get('Freq')), 'perVisit': num(d.get('Per visit')),
                              'status': txt(d.get('Status')), 'usePerWeek': num(d.get('Use / week')), 'note': txt(d.get('Note'))})
        boxes = []
        hr = find_row(ws, 1, lambda v: v.startswith('OASIS boxes on the shelf'))
        if hr:
            for d in table(ws, hr + 1):
                boxes.append({'product': prod_short(d.get('Product')), 'size': size_short(d.get('Size')), 'ref': txt(d.get('REF')),
                              'lot': txt(d.get('Lot')), 'exp': iso(d.get('Expiry')), 'perBox': num(d.get('Sheets per box')),
                              'left': num(d.get('Sheets left')), 'flag': txt(d.get('Flag'))})
        units = []
        hr = find_row(ws, 1, lambda v: v.startswith('Grafix boxes on the shelf'))
        if hr:
            for d in table(ws, hr + 1):
                units.append({'product': prod_short(d.get('Product')), 'size': size_short(d.get('Size')), 'ref': txt(d.get('REF')),
                              'lot': txt(d.get('Lot')), 'sn': txt(d.get('SN')), 'exp': iso(d.get('Expiry')), 'status': txt(d.get('Status')),
                              'order': num(d.get('Use order')), 'estUse': iso(d.get('Est. use date')), 'added': iso(d.get('Added')),
                              'flag': txt(d.get('Flag')), 'note': txt(ws.cell(0, 1).value) if False else ''})
        locs.append({'key': 'alexian', 'name': 'Alexian WCC', 'acct': 'Alexian Brothers Wound Center', 'kind': 'Consignment shelf',
                     'counted': iso(ws['B4'].value), 'about': txt(ws['A2'].value), 'summary': txt(ws['A9'].value), 'note': txt(ws['A10'].value),
                     'rules': [txt(ws['A26'].value), txt(ws['A27'].value), txt(ws['A28'].value)],
                     'alerts': alerts, 'sizes': sizes, 'users': users, 'boxes': boxes,
                     'units': [u for u in units if u['status'] == 'On shelf'],
                     'usedUnits': [u for u in units if u['status'] != 'On shelf']})
    # Good Sam WCC: WCC offset rows + Good Sam OASIS reorder rows from Projections
    gs_items = [i for i in items if i['acct'] == 'Advocate Good Samaritan Hospital' and i['g'] in ('wcc', 'oasis')]
    if gs_items:
        sizes = []
        for i in gs_items:
            if i['g'] == 'wcc':
                sizes.append({'product': i['product'], 'size': i['size'], 'onHand': i['inStock'], 'usePerWeek': None,
                              'covers': i['unitsUp'], 'status': '', 'note': i['note'], 'po': i['po']})
            else:
                sizes.append({'product': i['product'], 'size': i['size'], 'onHand': i['onHand'], 'usePerWeek': i['usePerWeek'],
                              'perBox': i['perBox'], 'status': ('Order ' + str(int(i['boxesUp'])) + ' box (upside)') if i['boxesUp'] else '',
                              'note': i['note']})
        locs.append({'key': 'goodsamwcc', 'name': 'Good Sam WCC', 'acct': 'Advocate Good Samaritan Hospital', 'kind': 'Clinic stock (already sold)',
                     'counted': None, 'about': 'Wound care center shelf. Bought on Good Sam POs, so it counts as a sale when it ships; the forecast takes '
                     'out the visits this stock will cover so nothing is counted twice.', 'summary': '', 'note': '',
                     'alerts': [], 'sizes': sizes, 'users': [], 'boxes': [], 'units': [], 'usedUnits': []})
    # St. Joe Elgin clinic shelf (AJ 12/4): the Elgin rows of the same Projections stock table. Orders are registered
    # here as shelf stock, never assigned to a patient; tools/chiwest_sync.py alerts when next week's visits are short.
    el_items = [i for i in items if i['acct'] == 'Saint Joseph Hospital - Elgin' and i['g'] in ('wcc', 'oasis')]
    if el_items:
        sizes = []
        for i in el_items:
            if i['g'] == 'wcc':
                sizes.append({'product': i['product'], 'size': i['size'], 'onHand': i['inStock'], 'usePerWeek': None,
                              'covers': i['unitsUp'], 'status': '', 'note': i['note'], 'po': i['po']})
            else:
                sizes.append({'product': i['product'], 'size': i['size'], 'onHand': i['onHand'], 'usePerWeek': i['usePerWeek'],
                              'perBox': i['perBox'], 'status': ('Order ' + str(int(i['boxesUp'])) + ' box (upside)') if i['boxesUp'] else '',
                              'note': i['note']})
        locs.append({'key': 'stjoeelgin', 'name': 'St. Joe Elgin', 'acct': 'Saint Joseph Hospital - Elgin', 'kind': 'Clinic stock',
                     'counted': None, 'about': 'Clinic shelf. Bought on St. Joseph Elgin sale orders; an order counts on the shelf the day '
                     'after it is placed. Stock is not assigned to a patient.', 'summary': '', 'note': '',
                     'alerts': [], 'sizes': sizes, 'users': [], 'boxes': [], 'units': [], 'usedUnits': []})
    # OR shelves
    for sheet, key, name, acct, kind in [
        ('St Alexius Stock', 'stalexius', 'St. Alexius OR', 'Ascension Saint Alexius', 'Bill & replace'),
        ('Good Sam OR Stock', 'goodsamor', 'Good Sam OR', 'Advocate Good Samaritan Hospital', 'Consigned'),
        ('GlenOaks OR Stock', 'glenoaks', 'GlenOaks OR', 'UChicago Medicine AdventHealth GlenOaks', 'Consigned, Bill Only'),
        ('Elmhurst OR Stock', 'elmhurst', 'Elmhurst OR', 'Elmhurst Hospital', 'Consigned + bought on PO'),
        ('Suburban Stock', 'suburban', 'Suburban F&A', 'Suburban Foot and Ankle Center', 'Transferred in, a sale when used'),
    ]:
        if sheet not in wb_v.sheetnames:
            continue
        ws = wb_v[sheet]
        units = [{'product': prod_short(d.get('Product')), 'size': size_short(d.get('Size')), 'ref': txt(d.get('REF')),
                  'lot': txt(d.get('Lot')), 'sn': txt(d.get('SN')), 'exp': iso(d.get('Expiry')), 'status': txt(d.get('Status')),
                  'counted': iso(d.get('Counted')),
                  'assumed': str(d.get('Source') or d.get('Note') or '').startswith('Assumed delivered')} for d in table(ws, 4)]
        # a unit is on the shelf unless its status says it's coming (Incoming...) or gone (Used..., Billed..., etc.)
        # AJ 12/4: an order is on the shelf the day after it is placed. tools/stock_orders.py turns a dated Incoming row
        # ("Incoming: ordered 11/21, ...") into On shelf on that day; a row it has not reached yet is counted the same way here.
        landed = lambda u: stock_orders.delivered(u['status'], dt.date.fromisoformat(today))
        state = lambda u: ('onhand' if u['status'].lower().startswith('incoming') and landed(u) else
                           'incoming' if u['status'].lower().startswith('incoming') else
                           'used' if re.match(r'(used|billed|transferred|returned|expired|wasted)', u['status'], re.I) else 'onhand')
        groups = {}
        for u in units:
            k = (u['product'], u['size'])
            gg = groups.setdefault(k, {'product': u['product'], 'size': u['size'], 'ref': u['ref'], 'onHand': 0, 'incoming': 0, 'nextExp': None})
            if state(u) == 'incoming':
                gg['incoming'] += 1
            elif state(u) == 'onhand':
                gg['onHand'] += 1
                if u['exp'] and (not gg['nextExp'] or u['exp'] < gg['nextExp']):
                    gg['nextExp'] = u['exp']
        counted = max((u['counted'] for u in units if u['counted'] and state(u) == 'onhand'), default=None)
        sr = find_row(ws, 1, lambda v: v == 'Summary')
        notes = {}
        if sr:
            for r in range(sr + 1, ws.max_row + 1):
                a = txt(ws.cell(r, 1).value)
                if not a:
                    break
                notes[a] = re.sub(r'^(earliest )?exp [\d/]+\s*(·\s*)?', '', txt(ws.cell(r, 3).value)).strip()
        sizes = []
        for (p, s), gg in groups.items():
            key2 = f"{'Stravix PL' if p == 'Stravix' else 'Grafix PL Prime'} {s}"
            gg['note'] = notes.get(key2, '') if not re.fullmatch(r'\d+', notes.get(key2, '') or '') else ''
            gg['status'] = ''
            gg['assumed'] = sum(1 for u in units if (u['product'], u['size']) == (p, s) and state(u) == 'onhand' and (u['assumed'] or u['status'].lower().startswith('incoming')))
            sizes.append(gg)
        alerts = []
        if key == 'stalexius':
            # AJ's targets live in the tab's Targets block (AJ 11/12: 8 Stravix 3x6, 8 Grafix 5x5, 4 Stravix 2x4); 7 when a size isn't there
            targets = {}
            tr = find_row(ws, 1, lambda v: v == 'Targets')
            if tr:
                for r in range(tr + 1, ws.max_row + 1):
                    a = txt(ws.cell(r, 1).value)
                    if not a:
                        break
                    t = num(ws.cell(r, 2).value)
                    if t is not None:
                        targets[re.sub(r'(?<=\d)\s*x\s*(?=\d)', 'x', a)] = int(t)
            for gg in sizes:
                key2 = f"{'Stravix PL' if gg['product'] == 'Stravix' else 'Grafix PL Prime'} {gg['size']}"
                gg['min'] = gg['max'] = targets.get(key2, 7)
            for gg in sizes:
                if gg['onHand'] < gg['min']:
                    alerts.append({'level': 'warn', 'title': f"{gg['product']} {gg['size']}: {gg['onHand']} on the shelf (target {gg['min']})",
                                   'text': 'Restock not counted in the forecast' if gg['size'] == '2x4' else ''})
        locs.append({'key': key, 'name': name, 'acct': acct, 'kind': kind, 'counted': counted, 'about': txt(ws['A2'].value),
                     'summary': '', 'note': '', 'alerts': alerts, 'sizes': sizes, 'users': [], 'boxes': [],
                     'units': [u for u in units if state(u) == 'onhand'], 'usedUnits': [u for u in units if state(u) == 'used'],
                     'incoming': [u for u in units if state(u) == 'incoming']})
    return locs


# ---------------------------------------------------------------- year / analytics
def period_calendar(periods, pid, start, end, today):
    """Pace calendar: [[period, start, end, company shipping days or None], ...]. The tracker wins over the dates built
    in here (AJ 11/24: P11 ended Wed 11/25, P12 runs from 11/26): first the Analytics period table's Dates column
    ("Nov 1 - Nov 25"), then Projections B4/B5 for the current period. A period whose dates changed loses the company's
    shipping-day count, so the days are counted from its dates."""
    cal = [['P10', '2026-09-27', '2026-10-31', 25], ['P11', '2026-11-01', '2026-11-28', None], ['P12', '2026-11-29', '2026-12-31', None]]
    last, pn = int((end or start or today)[:4]), int((re.search(r'\d+', pid or '') or ['0'])[0])
    mon = {m[:3]: i + 1 for i, m in enumerate(MONTHS)}

    def put(p, s, e):
        row = next((c for c in cal if c[0] == p), None)
        if row is None:
            cal.append([p, s, e, None])
        elif (row[1], row[2]) != (s, e):
            row[1], row[2], row[3] = s, e, None

    for p in periods or []:
        m = re.fullmatch(r'([A-Z][a-z]{2})[a-z]*\.? (\d{1,2})\s*[-–]\s*([A-Z][a-z]{2})[a-z]*\.? (\d{1,2})', (p.get('dates') or '').strip())
        if m and m.group(1) in mon and m.group(3) in mon and p.get('p'):
            n = int((re.search(r'\d+', p['p']) or ['0'])[0])
            ye = last - 1 if pn and n > pn + 6 else last          # in P1 2027 the table's P10 to P12 are still 2026's
            ys = ye - 1 if mon[m.group(1)] > mon[m.group(3)] else ye
            put(p['p'], f'{ys}-{mon[m.group(1)]:02d}-{int(m.group(2)):02d}', f'{ye}-{mon[m.group(3)]:02d}-{int(m.group(4)):02d}')
    if pid and start and end:
        put(pid, start[:10], end[:10])
    cal.sort(key=lambda c: c[1])
    return cal


def parse_year(wb_v):
    if 'Analytics' not in wb_v.sheetnames:
        return {}, [], [], {}
    ws = wb_v['Analytics']
    lab = {}
    for r in range(8, 25):
        a = txt(ws.cell(r, 1).value)
        if a:
            lab[a] = (ws.cell(r, 2).value, ws.cell(r, 3).value)
    y = {
        'target': num((lab.get('Full-year target') or [None])[0]),
        'sfdcYtd': num((lab.get('SFDC YTD tissue sales') or [None])[0]), 'sfdcAsOf': iso((lab.get('SFDC YTD tissue sales') or [None, None])[1]),
        'pending': num((lab.get('+ In this tracker, not yet in SFDC') or [None])[0]),
        'ytd': num((lab.get('YTD sales incl. pending') or [None])[0]), 'pct': num((lab.get('% of full-year target') or [None])[0]),
        'remaining': num((lab.get('Remaining to full-year target') or [None])[0]),
        'perPeriod': num(next((v[0] for k, v in lab.items() if k.startswith('Needed per period')), None)),
        'perPeriodLabel': next((k for k in lab if k.startswith('Needed per period')), ''),
        'note': txt(ws['A17'].value),
    }
    months = []
    r = find_row(ws, 5, lambda v: v == 'Month', 8, 12)
    if r:
        for rr in range(r + 1, r + 16):
            m = txt(ws.cell(rr, 5).value)
            if not m or m.startswith('YTD'):
                break
            months.append({'m': m, 'sales': num(ws.cell(rr, 6).value), 'target': num(ws.cell(rr, 7).value), 'pct': num(ws.cell(rr, 8).value)})
    periods = []
    r = find_row(ws, 10, lambda v: v == 'Period', 8, 12)
    if r:
        for rr in range(r + 1, r + 8):
            p = txt(ws.cell(rr, 10).value)
            if not re.match(r'P\d+', p):
                break
            periods.append({'p': p.split(' ')[0], 'tab': p, 'dates': txt(ws.cell(rr, 11).value), 'commission': num(ws.cell(rr, 12).value),
                            'reports': iso(ws.cell(rr, 13).value), 'paid': iso(ws.cell(rr, 14).value)})
    weekly = []
    r = find_row(ws, 1, lambda v: v.startswith('Week of'))
    if r:
        for rr in range(r + 1, ws.max_row + 1):
            w = iso(ws.cell(rr, 1).value)
            if not w:
                break
            s = num(ws.cell(rr, 2).value)
            if s is None:
                continue
            weekly.append({'week': w, 'sales': s, 'cases': num(ws.cell(rr, 3).value)})
    mix = {}
    r = find_row(ws, 1, lambda v: v == 'By product line')
    if r:
        mix['lines'] = [{'name': txt(d.get('Product line')), 'units': num(d.get('Units')), 'sales': num(d.get('Sales'))}
                        for d in table(ws, r + 1, stop=lambda a: txt(a) == 'Total')]
    return y, months, periods, weekly


# ---------------------------------------------------------------- shared helpers
def now_chi():
    return dt.datetime.now(TZ)


def load_dir(path):
    """{doc_id: data} for a folder of documents saved by ArtifactData out_dir."""
    out = {}
    if path and os.path.isdir(path):
        for f in sorted(os.listdir(path)):
            if f.endswith('.json'):
                try:
                    out[f[:-5]] = json.load(open(os.path.join(path, f), encoding='utf-8'))
                except (OSError, ValueError) as e:
                    print(f'WARN could not read {f}: {e}', file=sys.stderr)
    return out


def load_tracker(xlsx, cs_dir, today):
    wb_v = openpyxl.load_workbook(xlsx, data_only=True)
    wb_f = openpyxl.load_workbook(xlsx)
    used = set()
    tabs = sorted(((tab_year(n, today), MONTHS.index(n), n) for n in month_sheets(wb_v)))   # oldest first, across a year end too
    months = [parse_month(n, wb_v, wb_f, y, cs_dir, used) for y, _, n in tabs]
    return wb_v, wb_f, months


def sort_files(files):
    files.sort(key=lambda x: (x['pdf'], x['kind'] != 'Case sheet'))
    return files


def label(a):
    bits = [a.get('ini') or '(no initials)', (a.get('date') or '')[5:].replace('-', '/'), short(canon(a.get('acct'))),
            prod_short(a.get('product')), size_short(a.get('size'))]
    return ' '.join(b for b in bits if b)


def case_ref(c):
    """What a tap or a filed upload stores to find its row again, even after row ids move."""
    return {'date': c['date'], 'ini': c['ini'], 'acct': c['acct'], 'product': c['product'], 'size': c['size'],
            'po': c['po'], 'lots': c['lots']}


def match_case(ref, months, byid):
    """The (month, case) a tap or filed upload belongs to, or None when it can't be told for sure.

    Lot numbers decide when the ref has them. Otherwise date + initials + account + product + size,
    with the PO to break a tie. The id alone is used only when the details changed since (say a size
    correction) while date, initials and account still agree. Ids can move between look-alike rows
    when a case-sheet link is added, so an id match is never taken on its own."""
    allc = [(m, c) for m in months for c in m['cases']]
    if not ref.get('date'):  # only an id (an upload filed without its case details)
        hit = byid.get(ref.get('caseId') or '')
        if not hit:
            return None
        c = hit[1]
        twins = [x for x in allc if case_ref(x[1]) | {'po': '', 'lots': []} == case_ref(c) | {'po': '', 'lots': []}]
        return hit if len(twins) == 1 else None
    lots = set(ref.get('lots') or [])
    if lots:
        hits = [x for x in allc if lots & set(x[1]['lots'])]
        if len(hits) == 1:
            return hits[0]
        if hits:
            allc = hits
    same = lambda c: c['date'] == ref.get('date') and c['ini'] == (ref.get('ini') or '') and c['acct'] == canon(ref.get('acct'))
    group = [x for x in allc if same(x[1]) and x[1]['product'] == (ref.get('product') or '') and x[1]['size'] == (ref.get('size') or '')]
    if len(group) == 1:
        return group[0]
    if group:
        g2 = [x for x in group if x[1]['po'] == (ref.get('po') or '')]
        return g2[0] if len(g2) == 1 else None
    hit = byid.get(ref.get('caseId') or '')
    if hit and same(hit[1]) and hit in allc:
        return hit
    return None


def check_calculated(wb_v, wb_f, months, xlsx):
    """openpyxl drops calculated values when it saves; the app needs them."""
    bad = []
    for m in months:
        f = wb_f[m['tab']]['A3'].value
        if m['cases'] and isinstance(f, str) and f.startswith('=') and wb_v[m['tab']]['A3'].value is None:
            bad.append(m['tab'])
    if bad:
        sys.exit('STOP: the Excel has formulas without calculated values (' + ', '.join(bad) + ' A3). '
                 'Recalculate it first: ' + RECALC.format(os.path.abspath(xlsx)))


def pending_path(db):
    return os.path.join(db, '_pending.json')


def load_pending(db):
    p = pending_path(db)
    return json.load(open(p, encoding='utf-8')) if os.path.exists(p) else []


def add_pending(db, coll, doc_id, data):
    """A status change to send with the Excel in the first write batch, never before it. The downloaded
    documents stay as they were, so starting over from the original Excel re-applies everything."""
    items = [x for x in load_pending(db) if not (x['collection'] == coll and x['doc_id'] == doc_id)]
    items.append({'collection': coll, 'doc_id': doc_id, 'data': data})
    json.dump(items, open(pending_path(db), 'w'), indent=1)


# ---------------------------------------------------------------- xlsx
def cmd_xlsx(db_files, out):
    idx = json.load(open(os.path.join(db_files, 'xlsx.json'), encoding='utf-8'))
    parts = []
    for i in range(idx['parts']):
        p = json.load(open(os.path.join(db_files, f'xlsx-{i}.json'), encoding='utf-8'))
        if p.get('i') != i:
            sys.exit(f'STOP: files/xlsx-{i} is out of order')
        parts.append(p['b64'])
    raw = base64.b64decode(''.join(parts))
    if len(raw) != idx['bytes']:
        sys.exit(f"STOP: rebuilt {len(raw):,} bytes but files/xlsx says {idx['bytes']:,}")
    open(out, 'wb').write(raw)
    print(f"{out}: {len(raw):,} bytes = {idx['name']} (the app's copy, saved {idx['updated']})")


# ---------------------------------------------------------------- ids
def cmd_ids(xlsx):
    _, _, months = load_tracker(xlsx, '', now_chi().date().isoformat())
    print('tab\trow\tcase id\tdate\tinitials\taccount\tproduct\tPO\tSubmitted\tstatus')
    for m in months:
        for c in m['cases']:
            print('\t'.join([m['tab'], str(c['row']), c['id'], c['date'], c['ini'] or '-', c['short'],
                             f"{c['prod']} {c['sz']}".strip(), c['po'] or '-', c['submitted'] or '-', c['status']]))


# ---------------------------------------------------------------- apply (AJ's taps)
def cmd_apply(xlsx, db, dry):
    act_dir = os.path.join(db, 'actions')
    acts = [dict(d, _id=k) for k, d in load_dir(act_dir).items() if d.get('status') == 'new']
    acts.sort(key=lambda a: a.get('at') or '')
    res = {'applied': [], 'already': [], 'superseded': [], 'notes': [], 'unmatched': []}
    if not acts:
        print('No new taps or notes in the app.')
        print('RESULT ' + json.dumps(res))
        return
    _, wb_f, months = load_tracker(xlsx, '', now_chi().date().isoformat())
    byid = {c['id']: (m, c) for m in months for c in m['cases']}
    current, changed = {}, 0
    for a in acts:
        hit = match_case(a, months, byid)
        base = {'id': a['_id'], 'kind': a.get('kind'), 'case': label(a), 'at': a.get('at')}
        if not hit:
            res['unmatched'].append(dict(base, caseId=a.get('caseId'), to=a.get('to', ''), text=a.get('text', '')))
            continue
        m, c = hit
        base.update(caseId=c['id'], where=f"{m['tab']} row {c['row']}")
        if a.get('kind') == 'note':
            res['notes'].append(dict(base, text=a.get('text', '')))
            continue
        to, frm = a.get('to'), a.get('from') or ''
        if a.get('kind') != 'sfdc' or to not in SUBMITTED:
            res['unmatched'].append(dict(base, why='not a Submitted tap this script knows'))
            continue
        key = (m['tab'], c['row'])
        cur = current.get(key, c['submitted'])
        if cur == to:
            res['already'].append(dict(base, to=to))
        elif cur == frm:
            ws = wb_f[m['tab']]
            col = headers(ws, 7).get('Submitted') or headers(ws, 8).get('Submitted')
            ws.cell(c['row'], col).value = to
            current[key] = to
            changed += 1
            res['applied'].append(dict(base, frm=cur or '(blank)', to=to))
        else:
            res['superseded'].append(dict(base, why=f"the Excel says {cur or '(blank)'} now; the tap was {frm or '(blank)'} -> {to}"))
    if changed and not dry:
        bak = re.sub(r'\.xlsx$', '', xlsx) + '.before-taps.xlsx'
        shutil.copy2(xlsx, bak)
        wb_f.save(xlsx)
    if not dry:
        when = now_chi().isoformat(timespec='seconds')
        for k in ('applied', 'already', 'superseded'):
            for r in res[k]:
                add_pending(db, 'actions', r['id'], {'status': 'applied', 'appliedAt': when})
    for r in res['applied']:
        print(f"{'WOULD SET' if dry else 'SET'} {r['where']} Submitted {r['frm']} -> {r['to']}  ({r['case']})")
    for r in res['already']:
        print(f"ALREADY {r['where']} is {r['to']}  ({r['case']})")
    for r in res['superseded']:
        print(f"SUPERSEDED {r['where']}: {r['why']}  ({r['case']})")
    for r in res['notes']:
        print(f"NOTE {r['id']} for {r['where']} ({r['case']}): {r['text']}")
    for r in res['unmatched']:
        print(f"NO MATCH {r['kind']} tap {r['id']} ({r['case']}): leave it \"new\" and tell AJ")
    if changed and not dry:
        print(f'Saved {xlsx} ({changed} change(s); copy before: {bak}). Recalculate before building: {RECALC.format(os.path.abspath(xlsx))}')
    if res['notes']:
        print('Put each note into its row, then: graft_app.py mark DB action <note id>')
    print('Their "applied" status is written with the Excel by `writes` (not before).')
    print('RESULT ' + json.dumps(res))


# ---------------------------------------------------------------- mark (after filing an upload / handling a note)
def cmd_mark(db, kind, doc_id, rest):
    when = now_chi().isoformat(timespec='seconds')
    if kind == 'action':
        if not os.path.exists(os.path.join(db, 'actions', doc_id + '.json')):
            sys.exit(f'STOP: no action {doc_id} in {db}/actions')
        add_pending(db, 'actions', doc_id, {'status': 'applied', 'appliedAt': when})
        print(f'action {doc_id}: applied (written with the Excel)')
        return
    if kind != 'upload' or len(rest) != 2:
        sys.exit(__doc__)
    xlsx, case_id = rest
    if not os.path.exists(os.path.join(db, 'uploads', doc_id + '.json')):
        sys.exit(f'STOP: no upload {doc_id} in {db}/uploads')
    data = {'status': 'filed', 'filedAt': when}
    if case_id != '-':
        _, _, months = load_tracker(xlsx, '', now_chi().date().isoformat())
        hit = next(((m, c) for m in months for c in m['cases'] if c['id'] == case_id), None)
        if not hit:
            sys.exit(f'STOP: no row with case id {case_id} in {xlsx} (graft_app.py ids lists them)')
        data.update(caseId=case_id, case=case_ref(hit[1]))
        print(f"upload {doc_id}: filed into {hit[0]['tab']} row {hit[1]['row']} ({label(hit[1])})")
    else:
        print(f'upload {doc_id}: filed (no single case)')
    add_pending(db, 'uploads', doc_id, data)


# ---------------------------------------------------------------- todo
def cmd_todo(db):
    done = {(p['collection'], p['doc_id']) for p in load_pending(db)}
    acts = [k for k, d in load_dir(os.path.join(db, 'actions')).items() if d.get('status') == 'new' and ('actions', k) not in done]
    ups = [(k, d) for k, d in load_dir(os.path.join(db, 'uploads')).items() if d.get('status') == 'new' and ('uploads', k) not in done]
    print(f'{len(acts)} tap(s) or note(s) in the app not handled yet' + (' -> graft_app.py apply' if acts else ''))
    for k, u in sorted(ups, key=lambda x: x[1].get('uploaded') or ''):
        bits = [f"UPLOAD {k}: {u.get('kind')}", f"{u.get('name')} ({u.get('type')})", f"uploaded {u.get('uploaded')}", f"asset {u.get('asset')}"]
        if u.get('caseId'):
            bits.append(f"added on case {u['caseId']}" + (' (AJ confirmed)' if u.get('confirmed') else ''))
        if u.get('loc'):
            bits.append(f"shelf {u['loc']}")
        if u.get('read'):
            bits.append('app read: ' + json.dumps(u['read'], separators=(',', ':'))[:400])
        print(' · '.join(bits))
    print(f'{len(ups)} upload(s) to file.' if ups else 'No uploads waiting in the app.')


# ---------------------------------------------------------------- build
def ext_for(u):
    t = (u.get('type') or '').lower()
    return {'application/pdf': '.pdf', 'image/png': '.png', 'image/webp': '.webp', 'image/gif': '.gif'}.get(t, '.jpg')


def cmd_build(xlsx, cs_dir, out, opts):
    prev = opts.get('prev')
    if not prev or not os.path.exists(os.path.join(prev, 'meta', 'assets.json')) or not os.path.isdir(os.path.join(prev, 'months')):
        sys.exit('STOP: --prev=DB must point at the downloaded app db (DB/meta/assets.json and DB/months/). '
                 'Without it every case would lose its files.')
    now = now_chi()
    updated = opts.get('updated') or now.isoformat(timespec='seconds')
    today = opts.get('today') or now.date().isoformat()
    have_repo = os.path.isdir(cs_dir)
    wb_v, wb_f, months = load_tracker(xlsx, cs_dir if have_repo else '', today)
    check_calculated(wb_v, wb_f, months, xlsx)
    months = [m for m in months if m['cases'] or m['hdr']['sales']]
    for m in months:   # Needs a look (AJ 12/11): waiting on a PO over 30 days (not at Romano Lombard, AJ 12/16)
        for c in m['cases']:
            why = look_rule(c, today)
            if why:
                c['look'], c['status'] = why, 'check'
            elif c.get('acct') in WAIT_ACCTS and c.get('status') in ('check', 'ready') and not is_vj(c):
                # AJ 12/17 (decision card, "Move them too"): every Romano Lombard graft that is not submitted sits in
                # Waiting on a PO, the ones whose PO is already in included (the account is not set up in SFDC yet)
                c['hold'], c['status'] = 'acct', 'needspo'
    known = {}
    for m in months:
        for c in m['cases']:
            if c['alx'] and c['ini']:
                known[(c['ini'], c['surgeon'], c['acct'])] = c['alx']
    for m in months:
        for c in m['cases']:
            if not c['alx'] and c['ini'] and c['acct'] == 'Alexian Brothers Wound Center':
                k = known.get((c['ini'], c['surgeon'], c['acct']))
                if k:
                    c['alx'], c['alxFrom'] = k, 'earlier row'
                else:
                    mm = re.search(r'(?:Alexian|Patient) ID (\d{8,12})', c['notes'])
                    if mm:
                        c['alx'], c['alxFrom'] = mm.group(1), 'notes'
    # What the app shows now: a case whose case-sheet page isn't in the folder (no repo this run, or an
    # old copy) keeps the files it already has.
    amap = dict((load_dir(os.path.join(prev, 'meta')).get('assets') or {}).get('files', {}))
    prev_files = {}
    for doc in load_dir(os.path.join(prev, 'months')).values():
        for c in doc.get('cases', []):
            prev_files[c['id']] = [f for f in c.get('files', []) if not f.get('up')]
    byid = {c['id']: (m, c) for m in months for c in m['cases']}
    kept, lost = 0, []
    for m, c in byid.values():
        page = bool(c['slug']) and have_repo and os.path.exists(os.path.join(cs_dir, c['slug'] + '.md'))
        old = prev_files.get(c['id'], [])
        if not page and old:
            c['files'] = list(old)
            kept += 1
            if any(f['kind'] == 'Transport log' for f in c['files']) and 'transfer' not in c['flags']:
                c['flags'].append('transfer')
                c['flags'].sort(key=FLAG_ORDER.index)
        gone = sorted({f['f'] for f in old} - {f['f'] for f in c['files']})
        if gone:
            lost.append(f"{c['id']}: {', '.join(gone)}")
    if not have_repo:
        print(f'NOTE no case-sheets folder at {cs_dir}: cases keep the files the app already shows', file=sys.stderr)
    if lost:
        print('WARN the repo\'s case-sheet pages drop files these cases showed before (fine if the page was '
              'edited on purpose; tell AJ otherwise): ' + ' | '.join(lost), file=sys.stderr)
    # A case-sheet photo AJ uploaded in the app shows on its case once filed, until the repo has that case's sheet.
    shown, unplaced = 0, []
    ups = load_dir(os.path.join(prev, 'uploads'))
    for p in load_pending(prev):  # uploads filed in this run count already
        if p['collection'] == 'uploads' and p['doc_id'] in ups:
            ups[p['doc_id']] = dict(ups[p['doc_id']], **p['data'])
    for uid, u in sorted(ups.items(), key=lambda x: x[1].get('uploaded') or ''):
        if u.get('status') != 'filed' or u.get('kind') != 'case_sheet' or not u.get('asset'):
            continue
        hit = match_case(dict(u.get('case') or {}, caseId=u.get('caseId')), months, byid)
        if not hit:
            if u.get('caseId'):
                unplaced.append(uid)
            continue
        c = hit[1]
        if any(f['kind'] == 'Case sheet' and not f.get('up') for f in c['files']):
            continue
        name = f'up-{uid}{ext_for(u)}'
        if not any(f['f'] == name for f in c['files']):
            c['files'].append({'f': name, 'kind': 'Case sheet', 'pdf': name.endswith('.pdf'), 'up': True})
            sort_files(c['files'])
            shown += 1
        amap[name] = u['asset']
    if unplaced:
        print(f"NOTE filed case-sheet photo(s) not matched to one row, so not shown: {', '.join(unplaced)}", file=sys.stderr)
    summary, pyear, accounts, items, oasis_pts, rules = parse_projections(wb_v)
    yr, ymonths, periods, weekly = parse_year(wb_v)
    stock = parse_stock(wb_v, items, today)
    # the current period's month = the month tab whose header names the forecast's period
    pid = (re.match(r'(P\d+)', summary['title']) or [None, ''])[1]
    cur = next((m for m in months if m['period'] == pid), months[-1] if months else None)
    cases = cur['cases'] if cur else []
    by = lambda st: [c for c in cases if c['status'] == st and not is_vj(c)]   # the month total leaves VERSAJET out
    tot = lambda cs: round(sum((c['price'] or 0) for c in cs), 2)
    sales = {
        'total': cur['hdr']['sales'] if cur else 0, 'target': cur['hdr']['quota'] if cur else None,
        'pct': cur['hdr']['pct'] if cur else None, 'rate': cur['hdr']['rate'] if cur else None,
        'commission': cur['hdr']['commission'] if cur else None, 'cases': cur['hdr']['cases'] if cur else None,
        'mix': cur['hdr']['mix'] if cur else '', 'avg': cur['hdr']['avg'] if cur else '', 'rateNote': cur['hdr']['rateNote'] if cur else '',
        'inSfdc': tot(by('insfdc')), 'pending': round((cur['hdr']['sales'] or 0) - tot(by('insfdc')), 2) if cur else 0,
        'outstanding': round(sum(c['outstanding'] or 0 for c in cases), 2),
    }
    # pace calendar: shipping days per period (company count where known) and holidays
    calendar = period_calendar(periods, pid, summary['start'], summary['end'], today)
    snap = {
        'v': 1, 'updated': updated, 'today': today,
        'file': None,
        'period': {'id': pid, 'tab': cur['tab'] if cur else '', 'ym': cur['ym'] if cur else '', 'start': summary['start'], 'end': summary['end'],
                   'weeks': summary['weeks'], 'calendar': calendar, 'holidays': ['2026-11-26', '2026-11-27', '2026-11-30'],   # AJ 12/3 (final): P12 has 23 shipping days, Tue 12/1 is day 1 and Thu 12/3 is day 3 (11/30 is not one, 12/25 counts)
                   'rateMiss': 0.07, 'rateHit': 0.10},
        'sales': sales,
        'forecast': {k: summary[k] for k in ('up', 'down', 'target', 'pctUp', 'pctDown', 'gapUp', 'gapDown', 'commUp', 'commDown',
                                             'projectFrom', 'visitsRule', 'rule', 'parts', 'current')},
        'accounts': accounts,
        'year': {**yr, **{k: v for k, v in pyear.items() if v is not None}},
        'months': ymonths, 'periods': periods, 'weekly': weekly,
        'tabs': [{'tab': m['tab'], 'ym': m['ym'], 'period': m['period'], 'n': len(m['cases']), 'sales': m['hdr']['sales'], 'target': m['hdr'].get('quota')} for m in months],
    }
    # CENTRIO sold by period, for the By quarter tables on Year (AJ 12/29: "Add quarterly breakdowns for me in GitHub and app").
    # The tracker holds only a year figure, so the periods are kept in tools/sales_page/centrio_sold.json.
    try:
        ck = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'sales_page', 'centrio_sold.json'), encoding='utf8'))
        if str(ck['year']) == str(summary['end'])[:4]:
            snap['year']['centrio'] = ck['periods']
    except (OSError, KeyError, ValueError) as e:
        print(f'NOTE no CENTRIO sales by period ({e}): Year shows quarters for tissue only', file=sys.stderr)
    # VERSAJET in the period (AJ 12/4: "Add my VersaJet PO from ambulatory to projections"): its own line in the
    # projections, measured against the VERSAJET year target (Analytics, "VERSAJET full-year target"), never added to
    # the tissue numbers. `sheet` is the Projections tab's own VERSAJET figure, for tools/reconcile.py.
    vjc = [c for c in cases if is_vj(c)]
    if vjc or summary.get('vjSheet'):
        wa = wb_v['Analytics'] if 'Analytics' in wb_v.sheetnames else None
        vt = next((num(wa.cell(r, 2).value) for r in range(15, 30)
                   if wa is not None and str(wa.cell(r, 1).value or '').startswith('VERSAJET full-year target')), None)
        VST = {'ready': 'PO in hand, not submitted', 'submitted': 'Submitted', 'insfdc': 'In SFDC', 'needspo': 'Waiting on a PO'}
        amt = tot(vjc)
        snap['forecast']['vj'] = {
            'amt': amt, 'n': len(vjc), 'target': vt, 'pct': round(amt / vt, 4) if vt else None, 'sheet': summary.get('vjSheet'),
            'lines': [{'acct': c.get('short') or c.get('acct'), 'ini': c.get('ini') or '', 'price': c.get('price') or 0,
                       'po': c.get('po') or '', 'status': c.get('status'), 'label': VST.get(c.get('status'), 'Needs a look')} for c in vjc]}
    # CENTRIO in the period (AJ 12/4: "Yes add Centrio line next to VersaJet line. Add Centrio into projections"): its own
    # line, measured against the CENTRIO year target and never added to the tissue numbers. It is kept on the Analytics
    # tab under the year targets (projected upside / downside, in SFDC year to date); `sheetUp` / `sheetDown` are the
    # Projections tab's own CENTRIO figures, for tools/reconcile.py.
    if 'Analytics' in wb_v.sheetnames:
        wa = wb_v['Analytics']
        A = {str(wa.cell(r, 1).value or '').strip(): r for r in range(15, 30)}
        av = lambda pre: next((num(wa.cell(r, 2).value) for lab, r in A.items() if lab.startswith(pre)), None)
        cu, cd, cnote = None, None, ''
        ctg, cy = av('CENTRIO full-year target'), av('CENTRIO in SFDC')
        for lab, r in A.items():
            if lab.startswith('CENTRIO projected in') and lab.endswith('upside'):
                cu = num(wa.cell(r, 2).value); cnote = txt(wa.cell(r, 3).value)
            if lab.startswith('CENTRIO projected in') and lab.endswith('downside'):
                cd = num(wa.cell(r, 2).value)
        if cu is not None:
            wp = wb_v['Projections']
            sh = next((r for r in range(3, 30) if str(wp.cell(r, 9).value or '').startswith('CENTRIO in ')), None)
            cy = cy or 0
            snap['forecast']['ct'] = {
                'up': cu, 'down': cd if cd is not None else cu, 'target': ctg, 'ytd': cy,
                'pctUp': round((cy + cu) / ctg, 4) if ctg else None,
                'pctDown': round((cy + (cd if cd is not None else cu)) / ctg, 4) if ctg else None,
                'sub': cnote.split(': ')[0].strip(),
                'sheetUp': num(wp.cell(sh, 10).value) if sh else None, 'sheetDown': num(wp.cell(sh, 11).value) if sh else None}
    forecast = {'items': items, 'oasisPatients': oasis_pts, 'rules': rules, 'projectFrom': summary['projectFrom']}
    for d in ('meta', 'months', 'files'):
        os.makedirs(os.path.join(out, d), exist_ok=True)
    # the Excel, chunked under the 256 KiB document limit
    raw = open(xlsx, 'rb').read()
    b64 = base64.b64encode(raw).decode()
    size = 180000
    parts = [b64[i:i + size] for i in range(0, len(b64), size)]
    fname = opts.get('name') or f'Graft_Tracker_BIOT_Chicago_West_{today}.xlsx'
    for f in os.listdir(os.path.join(out, 'files')):
        if re.fullmatch(r'xlsx-\d+\.json', f):
            os.remove(os.path.join(out, 'files', f))
    for i, p in enumerate(parts):
        json.dump({'i': i, 'b64': p}, open(os.path.join(out, 'files', f'xlsx-{i}.json'), 'w'))
    json.dump({'name': fname, 'parts': len(parts), 'bytes': len(raw), 'updated': updated}, open(os.path.join(out, 'files', 'xlsx.json'), 'w'))
    snap['file'] = {'name': fname, 'parts': len(parts), 'bytes': len(raw)}
    json.dump(snap, open(os.path.join(out, 'meta', 'snap.json'), 'w'), indent=1)
    json.dump(forecast, open(os.path.join(out, 'meta', 'forecast.json'), 'w'), indent=1)
    json.dump({'locations': stock, 'updated': updated}, open(os.path.join(out, 'meta', 'stock.json'), 'w'), indent=1)
    need = []
    for m in months:
        doc = {'tab': m['tab'], 'ym': m['ym'], 'period': m['period'], 'hdr': m['hdr'], 'cases': m['cases'], 'updated': updated}
        json.dump(doc, open(os.path.join(out, 'months', f"{m['ym']}.json"), 'w'), indent=1)
        for c in m['cases']:
            for f in c['files']:
                if not f.get('up') and f['f'] not in need:
                    need.append(f['f'])
    json.dump(need, open(os.path.join(out, 'assets_needed.json'), 'w'), indent=1)
    json.dump({'files': amap, 'updated': updated}, open(os.path.join(out, 'meta', 'assets.json'), 'w'), indent=1)
    # Chi West shows images only; the PDFs stay in the repo's case-sheets folder
    missing = [n for n in need if n not in amap and n.lower().endswith(('.jpg', '.jpeg', '.png'))]
    if missing and not have_repo:
        print(f"WARN {len(missing)} case file(s) the app has no copy of and no repo to upload them from: {', '.join(missing)}", file=sys.stderr)
        missing = []
    paths = [os.path.abspath(os.path.join(cs_dir, n)) for n in missing]
    open(os.path.join(out, 'upload.txt'), 'w').write(''.join(p + '\n' for p in paths))
    sizes = {p: os.path.getsize(os.path.join(out, p)) for p in ['meta/snap.json', 'meta/forecast.json', 'meta/stock.json'] +
             [f"months/{m['ym']}.json" for m in months]}
    for k, v in sizes.items():
        flag = '  <-- over 240 KB' if v > 240000 else ''
        print(f'{k}: {v:,} bytes{flag}')
    print(f'xlsx: {len(raw):,} bytes in {len(parts)} part(s) as {fname}')
    print(f'case files referenced: {len(need)}' + (f' · kept from the app: {kept} case(s)' if kept and not have_repo else '') +
          (f' · app case-sheet photos shown: {shown}' if shown else ''))
    for m in months:
        cnt = {}
        for c in m['cases']:
            cnt[c['status']] = cnt.get(c['status'], 0) + 1
        print(m['tab'], m['period'], len(m['cases']), cnt)
    if missing:
        print(f'UPLOAD {len(missing)} new case file(s) listed in {os.path.join(out, "upload.txt")} '
              '(Artifact publish: url = Chi West, asset true, file_paths), then: graft_app.py assets-add OUT NAME=ID ...')
    else:
        print('No new case files to upload.')


# ---------------------------------------------------------------- assets-add
def cmd_assets_add(out, pairs):
    p = os.path.join(out, 'meta', 'assets.json')
    d = json.load(open(p, encoding='utf-8'))
    up = os.path.join(out, 'upload.txt')
    left = [l for l in open(up).read().splitlines() if l.strip()] if os.path.exists(up) else []
    for pair in pairs:
        name, _, aid = pair.partition('=')
        name, aid = os.path.basename(name.strip()), aid.strip()
        if not re.fullmatch(r'[0-9a-f]{32}', aid):
            sys.exit(f'STOP: not an asset id: {pair}')
        d['files'][name] = aid
        left = [l for l in left if os.path.basename(l) != name]
    json.dump(d, open(p, 'w'), indent=1)
    open(up, 'w').write(''.join(l + '\n' for l in left))
    print(f"meta/assets.json: {len(d['files'])} files" + (f' · still to upload: {len(left)}' if left else ' · all case files recorded'))


# ---------------------------------------------------------------- writes
def same(a, b):
    strip = lambda d: {k: v for k, v in d.items() if k not in ('updated', 'today')} if isinstance(d, dict) else d
    return strip(a) == strip(b)


def cmd_writes(out, db, opts):
    up = os.path.join(out, 'upload.txt')
    if os.path.exists(up) and open(up).read().strip():
        sys.exit('STOP: upload the files in upload.txt and run assets-add first')
    versions = json.load(open(opts['versions'])) if opts.get('versions') else {}
    ver = lambda key: versions.get(key, 'VERSION')
    xls, rest, skipped = [], [], []
    for coll in ('meta', 'months', 'files'):
        folder = os.path.join(out, coll)
        if not os.path.isdir(folder):
            continue
        for f in sorted(os.listdir(folder)):
            if not f.endswith('.json'):
                continue
            did, path, key = f[:-5], os.path.abspath(os.path.join(folder, f)), f'{coll}/{f[:-5]}'
            new = json.load(open(path, encoding='utf-8'))
            old_p = os.path.join(db, coll, f)
            old = json.load(open(old_p, encoding='utf-8')) if os.path.exists(old_p) else None
            if old is not None and same(old, new) and key != 'meta/snap':
                skipped.append(key)
                continue
            w = {'op': 'set', 'collection': coll, 'doc_id': did, 'file_path': path}
            if old is not None:
                w['if_version'] = ver(key)
            (xls if coll == 'files' and re.fullmatch(r'xlsx(-\d+)?', did) else rest).append((w, os.path.getsize(path)))
    idx = json.load(open(os.path.join(out, 'files', 'xlsx.json'), encoding='utf-8'))
    old_files = os.path.join(db, 'files')
    for f in sorted(os.listdir(old_files)) if os.path.isdir(old_files) else []:
        m = re.fullmatch(r'xlsx-(\d+)\.json', f)
        if m and int(m.group(1)) >= idx['parts']:
            xls.append(({'op': 'delete', 'collection': 'files', 'doc_id': f[:-5], 'if_version': ver(f'files/{f[:-5]}')}, 0))
    # taps applied and uploads filed travel in the same atomic batch as the Excel that holds them
    pend = load_pending(db)
    status = [({'op': 'update', 'collection': p['collection'], 'doc_id': p['doc_id'], 'data': p['data'],
                'if_version': ver(f"{p['collection']}/{p['doc_id']}")}, len(json.dumps(p['data']))) for p in pend]
    held = 'hold-status' in opts
    json.dump([w for w, _ in status] if held else [], open(os.path.join(out, 'status.json'), 'w'), indent=1)
    if held:
        status = []
    first = xls + status
    rest.sort(key=lambda x: x[0]['collection'] + '/' + x[0]['doc_id'] == 'meta/snap')  # snap last
    limit = 900_000
    if sum(s for _, s in first) > limit or len(first) > 50:
        sys.exit('STOP: the Excel and the status changes don\'t fit one batch (50 writes, ~900 KB). '
                 'Send fewer status changes per run, or the tool needs updating for a bigger Excel.')
    batches, cur, cur_size = [], [w for w, _ in first], sum(s for _, s in first)
    for w, s in rest:
        if cur and (cur_size + s > limit or len(cur) >= 50):
            batches.append(cur)
            cur, cur_size = [], 0
        cur.append(w)
        cur_size += s
    if cur:
        batches.append(cur)
    json.dump(batches, open(os.path.join(out, 'writes.json'), 'w'), indent=1)
    n = sum(len(b) for b in batches)
    only_snap = n == 1 and batches[0][0]['doc_id'] == 'snap'
    print(f'{n} write(s) in {len(batches)} batch(es)' + (f' incl. {len(status)} status change(s)' if status else '') +
          (f'; unchanged, skipped: {", ".join(skipped)}' if skipped else '') + ('. Only the refresh time changed.' if only_snap else ''))
    for i, b in enumerate(batches, 1):
        print(f'--- batch {i} of {len(batches)}')
        print(json.dumps(b, indent=1))
    if any(w.get('if_version') == 'VERSION' for b in batches for w in b):
        print('Replace each "VERSION" with that document\'s version from your ArtifactData list, then send the batches '
              'in order, each exactly as printed (ArtifactData action "batch", writes = the list). A refused batch '
              'writes nothing: re-list the collections, rerun `writes` and resend; never send part of a batch.')
    if pend and held:
        print(f'{len(pend)} status change(s) held in {os.path.join(out, "status.json")}: send them in the same batch as '
              'Chi West\'s refreshed data docs (chiwest_sync.py batches.json, last batch), never before.')
    elif pend:
        print(f'After batch 1 succeeds, delete {pending_path(db)} so a rerun doesn\'t resend it.')


# ---------------------------------------------------------------- extend a month tab
def cmd_extend(xlsx, sheet, add):
    """Give a month tab ADD more case rows: the summary/legend block moves down, and every formula in the
    workbook that points at the table (ranges ending at its last row, refs below it), plus the tab's
    conditional formats and dropdowns, grow with it. New rows get the last row's styles and J/N formulas."""
    from copy import copy
    from openpyxl.formatting.formatting import ConditionalFormattingList
    from openpyxl.formula.tokenizer import Token, Tokenizer
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.cell_range import MultiCellRange
    from openpyxl.worksheet.formula import ArrayFormula
    add = int(add)
    wb = openpyxl.load_workbook(xlsx)
    ws = wb[sheet]
    lab = next((r for r in range(9, ws.max_row + 1)
                if isinstance(ws.cell(r, 1).value, str) and 'number of graft cases' in ws.cell(r, 1).value), None)
    if not lab:
        sys.exit(f'{sheet}: no "number of graft cases" row')
    last = lab - 1
    while last > 9 and all(ws.cell(last, c).value in (None, '') for c in range(1, ws.max_column + 1)):
        last -= 1
    new_last = last + add
    ref_re = re.compile(r"^(?:(?P<sheet>'[^']+'|[A-Za-z0-9_]+)!)?(?P<ref>.+)$")
    cell_re = re.compile(r'^(\$?)([A-Z]{1,3})(\$?)(\d+)$')

    def shift(ref):
        parts = ref.split(':')
        if len(parts) > 2:
            return ref
        out = []
        for i, p in enumerate(parts):
            m = cell_re.match(p)
            if not m:
                return ref
            row = int(m.group(4))
            if row > last:
                row += add
            elif len(parts) == 2 and i == 1 and row == last:
                row = new_last
            out.append(f'{m.group(1)}{m.group(2)}{m.group(3)}{row}')
        return ':'.join(out)

    def transform(f, cur):
        tok = Tokenizer(f)
        if '=' + ''.join(t.value for t in tok.items) != f:
            raise ValueError('formula did not round-trip: ' + f[:80])
        changed = False
        for t in tok.items:
            if t.type == Token.OPERAND and t.subtype == Token.RANGE:
                m = ref_re.match(t.value)
                sh, ref = m.group('sheet'), m.group('ref')
                if (sh.strip("'") if sh else cur) != sheet:
                    continue
                new = shift(ref)
                if new != ref:
                    t.value, changed = (sh + '!' if sh else '') + new, True
        return '=' + ''.join(t.value for t in tok.items), changed

    ncol = ws.max_column
    heights = {r: ws.row_dimensions[r].height for r in range(last + 1, ws.max_row + 1)}
    ws.move_range(f'A{last + 1}:{get_column_letter(ncol)}{ws.max_row}', rows=add, cols=0, translate=False)
    for r, h in heights.items():
        ws.row_dimensions[r + add].height = h
        ws.row_dimensions[r].height = ws.row_dimensions[last].height
    n = 0
    for sh in wb.worksheets:
        for row in sh.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, ArrayFormula):
                    new, ch = transform(v.text, sh.title)
                    if ch:
                        c.value, n = ArrayFormula(ref=v.ref, text=new), n + 1
                elif isinstance(v, str) and v.startswith('='):
                    new, ch = transform(v, sh.title)
                    if ch:
                        c.value, n = new, n + 1
    grow = lambda rng: re.sub(rf'(\$?[A-Z]+\$?){last}\b', lambda m: f'{m.group(1)}{new_last}', rng)
    cfs = [(str(cf.sqref), cf.rules) for cf in ws.conditional_formatting]
    ws.conditional_formatting = ConditionalFormattingList()
    for sq, rules in cfs:
        for rule in rules:
            ws.conditional_formatting.add(grow(sq), rule)
    for dv in ws.data_validations.dataValidation:
        dv.sqref = MultiCellRange(grow(str(dv.sqref)))
    own = lambda t, r: re.sub(rf'(?<![$A-Z])([A-Z]{{1,2}}){last}\b', lambda m: f'{m.group(1)}{r}', t)
    for r in range(last + 1, new_last + 1):
        for col in range(1, ncol + 1):
            s, d = ws.cell(last, col), ws.cell(r, col)
            d.font, d.alignment, d.border = copy(s.font), copy(s.alignment), copy(s.border)
            d.number_format, d.fill, d.protection = s.number_format, copy(s.fill), copy(s.protection)
            if isinstance(s.value, ArrayFormula):
                d.value = ArrayFormula(ref=f'{d.column_letter}{r}', text=own(s.value.text, r))
            elif isinstance(s.value, str) and s.value.startswith('='):   # per-row formulas (N); case data is never a formula
                d.value = own(s.value, r)
    wb.save(xlsx)
    print(f'{sheet}: case rows 9-{last} -> 9-{new_last}; summary now starts at row {lab + add}; {n} formulas re-pointed. Recalculate next.')


# ---------------------------------------------------------------- main
def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    opts = dict((a[2:].split('=', 1) + [''])[:2] for a in sys.argv[1:] if a.startswith('--'))
    cmd = args[0] if args else ''
    if cmd == 'xlsx' and len(args) == 3:
        cmd_xlsx(args[1], args[2])
    elif cmd == 'ids' and len(args) == 2:
        cmd_ids(args[1])
    elif cmd == 'apply' and len(args) == 3:
        cmd_apply(args[1], args[2], 'dry-run' in opts)
    elif cmd == 'todo' and len(args) == 2:
        cmd_todo(args[1])
    elif cmd == 'mark' and len(args) >= 4:
        cmd_mark(args[1], args[2], args[3], args[4:])
    elif cmd == 'build' and len(args) == 4:
        cmd_build(args[1], args[2], args[3], opts)
    elif cmd == 'assets-add' and len(args) >= 3:
        cmd_assets_add(args[1], args[2:])
    elif cmd == 'writes' and len(args) == 3:
        cmd_writes(args[1], args[2], opts)
    elif cmd == 'extend' and len(args) == 4:
        cmd_extend(args[1], args[2], args[3])
    else:
        sys.exit(__doc__)


if __name__ == '__main__':
    main()
