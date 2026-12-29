#!/usr/bin/env python3
"""Builds the repo page "Chi West Sales & POs" (Chi-West-Sales-POs.md and view/sales/*.svg) from Chi West itself.

AJ 12/29: "Use Chi West's data and calculations. Do not write separate formulas." So read_app.js opens the published Chi West
page with its exported data and writes down what its screens show, and this script lays that out. It adds nothing up except to
check: every number on the finished page is read back and compared with Chi West, and when one differs nothing is written, the
last good page stays, and the differences are printed for AJ.

    python3 -I tools/sales_page/build.py --page INDEX.html --cw CW --repo REPO [--live LIVE] [--keep DIR] [--check]

--page   Chi West's index.html as published (read_file with paths ["index.html"] saves it)
--cw     the folder tools/cw_db.py unpacked, listed AFTER the refresh was written: data, actions, uploads
--live   Project files tracker-live (default): case sheets made since 12/29. The ones a listed case opens are copied into the
         repo's case-sheets folder, because the page's links open them there. Those copies follow the repo's privacy rules.
--keep   also save app.json, the app's screenshots and check.json there
--check  build and compare, write nothing
Exit 2: a number differs or something could not be read. Nothing was written; tell AJ which.
Needs node with playwright (pre-installed in a cloud session).
"""
import argparse
import datetime as dt
import glob
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import draw  # noqa: E402

PAGE = 'Chi-West-Sales-POs.md'
PICS = 'view/sales'
WD = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun']


def stop(lines):
    print('SALES PAGE NOT UPDATED: the last good page stays. Tell AJ:')
    for x in lines:
        print('  - ' + x)
    sys.exit(2)


def E(s):
    """text for a markdown table cell or line"""
    s = str(s or '').replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    return re.sub(r'([\\`*_\[\]|~$#])', r'\\\1', s)


def m0(v):
    return ('−' if v < 0 else '') + '$' + format(int(abs(v) + .5), ',')


def m2(v):
    return ('−' if v < 0 else '') + '$' + format(round(abs(v) + 1e-9, 2), ',.2f')


def low(s):
    """the app's capitals back to a sentence, amounts untouched"""
    t = ' '.join(w if '$' in w or w in ('OR', 'PO', 'SFDC', 'OASIS') or re.match(r'P\d', w) else w.lower() for w in str(s).split(' '))
    return t[:1].upper() + t[1:]


def md(s):
    return f'{int(s[5:7])}/{int(s[8:10])}' if re.match(r'\d{4}-\d\d-\d\d', s or '') else ''


def table(head, rows, right=()):
    a = ['--:' if i in right else ':--' for i in range(len(head))]
    return '\n'.join('| ' + ' | '.join(r) + ' |' for r in [head, a] + rows) + '\n'


def fold(summary, body, open_=False):
    summary = summary if '</b>' in summary else summary + '</b>'
    return f'<details{" open" if open_ else ""}><summary><b>{summary}</summary>\n\n{body}\n</details>\n'


def H(s):
    return str(s).replace('&', '&amp;').replace('<', '&lt;').replace('$', '&#36;')


def submitted_only(a):
    """AJ 12/29: "The commissions should only reflect what has been submitted, not a projected commission", then "Keep the projected
    commission" (the line on Projections). So the current period's payout is Home's commission (In SFDC + submitted); the figure
    Chi West's Payouts still works out on everything booked is taken out here, and out of what the check accepts. "Projected
    commission should be on the projections page": the Projected line in Home's Commission sheet is left out too."""
    a['core']['periods'][-1].pop('commission', None)
    a['sheets']['comm']['dl'][0] = [x for x in a['sheets']['comm']['dl'][0] if x[0] != ['Projected']]
    for r in a['year']['pay']['rows']:
        if len(r['l']) > 3:
            r['l'], r['cur'] = r['l'][:2], True


class Build:
    def __init__(self, app, repo, live):
        submitted_only(app)
        self.a, self.repo, self.live = app, repo, live
        self.core, self.copy, self.badlinks, self.pics = app['core'], {}, [], {}

    # ------------------------------------------------------------ pieces
    def pic(self, name, make, alt):
        src = {}
        for th, c in (('light', draw.LIGHT), ('dark', draw.DARK)):
            t = make(c).out()
            f = f'{PICS}/{name}-{th}-{hashlib.sha256(t.encode()).hexdigest()[:8]}.svg'   # a new name for new content: GitHub caches pictures
            self.pics[f] = t
            src[th] = f
        return (f'<picture><source media="(prefers-color-scheme: dark)" srcset="{src["dark"]}">'
                f'<img src="{src["light"]}" width="100%" alt="{H(alt)}"></picture>\n')

    def find(self, name):
        for d in (os.path.join(self.live, 'case-sheets'), os.path.join(self.repo, 'case-sheets')):
            if os.path.exists(os.path.join(d, name)):
                return os.path.join(d, name)

    def sheets(self, c):
        out = []
        for f in c['files']:
            n = f['f']
            log = re.search(r'trans(port|fer)', (f['kind'] or '') + n, re.I)
            stem = os.path.splitext(n)[0]
            tgt = n if log else stem + '.md'
            p = self.find(tgt) if n else None
            if not p:
                self.badlinks.append(f"{c['ini']} {md(c['date'])} {c['acct']}: {tgt or 'a photo'} is not in the repo or tracker-live")
                continue
            need = [tgt] + ([x for x in re.findall(r'\]\(([^)#]+)\)', open(p, encoding='utf-8').read()) + re.findall(r'src="([^"]+)"', open(p, encoding='utf-8').read()) if not re.match(r'https?:|\.\./|/', x)] if tgt.endswith('.md') else [])
            for x in need:
                q = self.find(x)
                if not q:
                    self.badlinks.append(f"{c['ini']} {md(c['date'])} {c['acct']}: {stem}.md points to {x}, which is missing")
                elif not q.startswith(self.repo + os.sep):
                    self.copy[f'case-sheets/{x}'] = q
            out.append(f'[{"Transfer&nbsp;log" if log else "Case&nbsp;sheet"}](case-sheets/{tgt})')
        return '<br>'.join(dict.fromkeys(out)) or '—'

    def size(self, c):
        return E(c['size']) + (f" ×{c['qty']}" if c['qty'] > 1 and not re.search(r'x\d+\)', c['size']) else '')

    def lots(self, c):
        return '<br>'.join(E(x) for x in c['lots']) or 'to come'

    def dr(self, c):
        return E(re.sub(r'^Dr\. ', '', c['prov'])) if c['prov'] and c['prov'] != '—' else '—'

    def po_table(self, L, why=False):
        head = ['Date', 'Initials', 'PO', 'Product', 'Size', 'Lot / SN', 'Price', 'Surgeon', 'Alexian ID', 'Case sheet']
        rows = [[md(c['date']) + (' · period TBD' if c['tbd'] else ''), E(c['ini']), E(c['po']), E(c['prod']), self.size(c), self.lots(c), E(m2(c['price'])), self.dr(c), E(c['aid']) or '—',
                 self.sheets(c)] + ([E(self.why(c))] if why else []) for c in L]
        if not any(c['aid'] for c in L):
            head.pop(8)
            [r.pop(8) for r in rows]
        return table(head + (['Waiting on'] if why else []), rows, (6,))

    def by_acct(self, L, why=False):
        by = {}
        for c in sorted(L, key=lambda c: (c['date'] or '', c['ini'])):
            by.setdefault(c['acct'], []).append(c)
        return '\n'.join(f"#### {E(a)} · {len(x)} · {E(m2(sum(c['price'] for c in x)))}\n\n{self.po_table(x, why)}" for a, x in by.items())

    def why(self, c):
        return self.whys.get(c['id']) or c['look'] or ''

    def dl(self, L, head=('', '')):
        return table(list(head), [[('**' + E(' · '.join(a)) + '**') if i == len(L) - 1 and head[0] == '' else E(' · '.join(a)), E(' · '.join(b)) or '—'] for i, (a, b) in enumerate(L)], (1,))

    def tb(self, t):
        return table([E(low(' · '.join(c))) for i, c in enumerate(t[0])],
                     [[E(' · '.join(c)) for c in r] for r in t[1:]], range(1, len(t[0])))

    # ------------------------------------------------------------ the four sections
    def home(self):
        h, s = self.a['home'], self.a['sheets']
        alt = f"{h['num']}, {h['sub'][0]}, in SFDC + submitted. {h['ahead'].replace(' ›', '')}. " + ' '.join(f"{low(a.replace(' ›', ''))} {b}." for a, b in h['stats']) + ' ' + ' '.join(
            f"{low(p['lab'])}: {p['n']}, {p['d']}." for p in h['pipe'])
        o = ['## Home sales\n', self.pic('home', lambda c: draw.home(h, c), alt)]
        c = s['comm']['text']
        rate = next((x for x in c if x.startswith('Rate:')), '')
        o.append(fold(f"Commission so far: {H(c[1])}</b> · {H(c[2])}", '\n'.join([
            self.tb(s['comm']['tables'][0]), E(rate) + '\n', '**By account**\n', self.tb(s['comm']['tables'][1]),
            '\n\n'.join(f'**{E(a[0])}:** {E(re.sub(r"(PO|submitted) (They)", r"\1. \2", " ".join(b)))}' for a, b in s['comm']['dl'][0]) + '\n']), True))
        o.append(fold(f"Booked: {H(s['booked']['head'][1])}", self.dl(s['booked']['dl'][0]) + '\n' + E(' '.join(s['booked']['dl'][1][0][0] + s['booked']['dl'][1][0][1])) + '. ' + E(s['booked']['dl'][1][1][0][0]) + '.\n'))
        o.append(fold(f"To go: {H(s['togo']['head'][1])}", self.dl(s['togo']['dl'][0]) + '\n' + self.dl([x for x in s['togo']['dl'][1] if x[1]], ('Also', 'Amount'))))
        p = s['pace']
        o.append(fold(f"Pace: {H(h['ahead'].replace(' ›', ''))}", E(p['text'][2] + '. ' + p['text'][3]) + '\n\n' + self.tb(p['tables'][0])))
        o.append(fold(f"Year: {H(s['year']['head'][1])} of the year's target", self.dl(s['year']['dl'][0], ('Year to date', ' '))))
        o.append(fold('Accounts: last 4 weeks against the 4 before', table(['Account', 'Change'], [[E(a['n']), E(a['d'])] for a in h['accts']], (1,))))
        return '\n'.join(o)

    def pos(self):
        C = self.a['cases']
        self.whys = {r['id']: r['why'] for r in C['rows']}
        L = [c for c in C['L']]
        T = lambda st: [c for c in L if c['st'] == st and not c['vj']]
        ready, chk, wait, sub = T('ready'), [c for c in T('check') if c['cur']], [c for c in T('needspo') if c['cur']], T('submitted')
        hold = [c for c in chk if c['po'] and c['match'].lower().startswith('account not set up')]
        part = [c for c in chk if c['po'] and c not in hold]
        look = [c for c in chk if not c['po']]
        vj = [c for c in L if c['vj'] and c['st'] in ('ready', 'needspo', 'check', 'submitted')]
        come = [c for c in L if 'nolot' in c['flags'] and c['cur'] and not c['vj'] and c['st'] in ('insfdc', 'submitted', 'check')]
        self.g = dict(ready=ready, hold=hold, part=part, look=look, wait=wait, sub=sub, vj=vj, come=come, chk=chk)
        tot = lambda x: sum(c['price'] for c in x)
        cells = lambda c: draw.strip([(str(len(ready)), 'ready to submit', m0(tot(ready)), 'good'), (str(len(hold)), 'on hold', m0(tot(hold)), 'bad'),
                                      (str(len(wait)), 'waiting on a PO', m0(tot(wait)), 'mu'), (str(len(sub)), 'submitted, not in SFDC', m0(tot(sub)), 'bl')], c)
        o = ['## POs to submit\n', self.pic('pos', cells, f'{len(ready)} ready to submit, {m0(tot(ready))}. {len(hold)} on hold, {m0(tot(hold))}. {len(wait)} waiting on a PO, {m0(tot(wait))}. {len(sub)} submitted, not in SFDC yet, {m0(tot(sub))}.'),
             f'### Ready to submit · {len(ready)} · {E(m2(tot(ready)))}\n']
        o.append(self.by_acct(ready) if ready else 'Nothing to submit right now.\n')
        vr = [c for c in vj if c['st'] == 'ready']
        if vr:
            o.append(f'#### VERSAJET · {len(vr)} · {E(m2(tot(vr)))}\n\n' + self.po_table(sorted(vr, key=lambda c: c['date'])))
        o.append(f'### On hold · {len(hold)} · {E(m2(tot(hold)))}\n\nThe PO is in, but the account is not set up in SFDC yet.\n')
        o.append(self.by_acct(hold) if hold else 'None.\n')
        if part:
            o.append(f'### PO in, not ready yet · {len(part)} · {E(m2(tot(part)))}\n\n' + self.by_acct(part, True))
        old = sorted(sub, key=lambda c: c['date'])
        o.append(fold(f'Submitted, not in SFDC yet · {len(sub)} · {H(m2(tot(sub)))}', self.simple(old, ['PO', 'Lot / SN'], lambda c: [E(c['po']), self.lots(c)])))
        today = dt.date.fromisoformat(self.a['now'][:10])
        age = lambda c: (today - dt.date.fromisoformat(c['date'])).days
        o.append(fold(f'Waiting on a PO · {len(wait)} · {H(m2(tot(wait)))}', self.simple(sorted(wait, key=lambda c: c['date']), ['Since the case', 'Lot / SN', 'Alexian ID'],
                      lambda c: [f"{age(c)} day{'' if age(c) == 1 else 's'}", self.lots(c), E(c['aid']) or '—'])))
        if look:
            o.append(fold(f'Needs a look, no PO yet · {len(look)} · {H(m2(tot(look)))}', self.simple(sorted(look, key=lambda c: c['date']), ['Why', 'Lot / SN'], lambda c: [E(self.why(c)), self.lots(c)])))
        if come:
            o.append(fold(f'Case sheets to come · {len(come)}', self.simple(sorted(come, key=lambda c: c['date']), ['PO'], lambda c: [E(c['po'])])))
        vs = [c for c in vj if c['st'] != 'ready']
        if vs:
            o.append(fold(f'VERSAJET, not in SFDC yet · {len(vs)}', self.simple(vs, ['PO'], lambda c: [E(c['po']) or 'no PO'])))
        return '\n'.join(o)

    def simple(self, L, extra, f):
        if not L:
            return 'None.\n'
        return table(['Date', 'Initials', 'Account', 'Surgeon', 'Product', 'Size'] + extra + ['Price', 'Case sheet'],
                     [[md(c['date']), E(c['ini']), E(c['acct']), self.dr(c), E(c['prod']), self.size(c)] + f(c) + [E(m2(c['price'])), self.sheets(c)] for c in L], (6 + len(extra),))

    def projections(self):
        p, F, core = self.a['proj'], self.core['forecast'], self.core
        c0 = p['cards'][0]
        b = ' '.join(f"{r[0]} {' '.join(r[1:])}." for k in p['cards'] if k['id'] == 'bktcard' for r in k['rows'])
        o = ['## Projections\n', self.pic('projections', lambda c: draw.proj(p, c), f"{core['period']['id']} lands between {c0['big']}, {c0['sub']}. " + ' '.join(f"{low(k['k'])} {k['v']} ({k['s']})." for k in c0['cells']) + ' ' + b)]
        gap = lambda v: 'over by ' + m0(v - F['target']) if v >= F['target'] else 'short ' + m0(F['target'] - v)
        rows = [['Booked so far', E(m0(F['current'])), E(m0(F['current']))]] + [['\\+ ' + E(x['label']), E(m0(x['up'])), E(m0(x['down']))] for x in F['parts']]
        rows += [[f"**{core['period']['id']} projection**", f"**{E(m0(F['up']))}**", f"**{E(m0(F['down']))}**"], ['Target', E(m0(F['target'])), E(m0(F['target']))],
                 ['Percent of target', f"{F['pctUp'] * 100:.0f}%", f"{F['pctDown'] * 100:.0f}%"], ['Against target', E(gap(F['up'])), E(gap(F['down']))],
                 ['Projected commission', E(m0(F['commUp'])), E(m0(F['commDown']))]]
        o.append(table(['', 'Upside (high)', 'Downside (low)'], rows, (1, 2)))
        for k in p['cards']:
            if k['id'] == 'bktcard':
                o.append('\n'.join(f"**{E(r[0])}:** {E(' '.join(r[1:]))} upside (downside)  " for r in k['rows']) + '\n')
        A = sorted(core['accounts'], key=lambda a: -a['up'])
        on = [a for a in A if a['up'] or a['sold']]
        body = table(['Account', 'Cases', 'Booked', 'Still to come, upside', 'Still to come, downside', 'Upside', 'Downside'],
                     [[E(a['short']), str(a['cases']), E(m0(a['sold'])), E(m0(a['projUp'])), E(m0(a['projDown'])), f"**{E(m0(a['up']))}**", E(m0(a['down']))] for a in on] +
                     [['**Total**', str(sum(a['cases'] for a in on)), f"**{E(m0(sum(a['sold'] for a in on)))}**", f"**{E(m0(sum(a['projUp'] for a in on)))}**", f"**{E(m0(sum(a['projDown'] for a in on)))}**",
                       f"**{E(m0(sum(a['up'] for a in on)))}**", f"**{E(m0(sum(a['down'] for a in on)))}**"]], range(1, 7))
        o.append(fold('By account', body + ('\n' + E(' '.join(p['acct']['foot'])) + '\n' if p['acct']['foot'] else ''), True))
        g = p['swing']
        o.append(fold('Biggest swings', E(low(' · '.join(g['head']))) + '\n\n' + table(['Who', 'Graft', 'Account', 'Swing', 'Low to high'], [[E(r[0]), E(r[1]), E(r[4] if len(r) > 4 else ''), E(r[2]), E(r[3])] for r in g['rows']], (3, 4))))
        body = []
        for grp in p['pat']:
            items = [i for i in grp['items'] if i['grp'] != 'zero']
            zero = [i for i in grp['items'] if i['grp'] == 'zero']
            wcc = [x for i in items if i['grp'] == 'wcc' for x in i['sheet']['items'] if x['ini'] == 'Shelf stock']
            real = [i for i in items if i['grp'] != 'wcc']
            body.append(f"**{E(low(' · '.join(grp['g'])))}**\n")
            if real:
                rows = []
                for i in real:
                    kv, two = dict((a, b) for a, b in i['sheet']['kv']), i['sheet']['two']
                    g_ = re.sub(r' · A\d+$', '', i['what'])
                    rows.append([E(i['ini']), E(' '.join(kv.get('Account', []))), E(' '.join(kv.get('Doctor', []))), E(g_), E(' '.join(kv.get('Applications', []))).replace(' so far', '') or '—',
                                 E((kv.get('Schedule') or [''])[0]) or '—', E(next((' '.join(v) for a, v in kv.items() if a.startswith('Visits left')), '')) or '—', E(two[1][1]), E(two[0][1]), E(two[0][2] if len(two[0]) > 2 else '')])
                body.append(table(['Who', 'Account', 'Doctor', 'Graft', 'Applications', 'How often', 'Visits left', 'Upside', 'Downside', 'Why the downside'], rows, (4, 6, 7, 8)))
            if wcc:
                it = next(i for i in items if i['grp'] == 'wcc')
                body.append(f"Clinic stock, {E(it['what'])}: {E(it['amt'])}\n\n" + table(['Already sold to the clinic', 'Account', 'Comes off'], [[E(x['what']), E(x['l2'].replace('Already sold to the clinic', '').strip()), E(x['amt'])] for x in wcc], (2,)))
            for z in zero:
                body.append(f"{E(z['ini'])}: {E(z['what'])}, {E(z['amt'])}\n")
        o.append(fold('Every line in the projection', '\n'.join(body)))
        return '\n'.join(o)

    def year(self):
        y, core = self.a['year'], self.core
        Y, c0 = core['year'], y['cards'][0]
        b = ' '.join(f"{r[0]} {' '.join(r[1:])}." for k in y['cards'] if k['id'] == 'ybkt' for r in k['rows'])
        o = ['## Year\n', self.pic('year', lambda c: draw.year(y, c), f"2026 tissue: {c0['big']}. {c0['sub']} {c0['chip']}. " + ' '.join(f"{low(k['k'])} {k['v']} ({k['s']})." for k in c0['cells']) + ' ' + b)]
        rows = [[f"In SFDC as of {md(Y['sfdcAsOf'])}", E(m0(Y['sfdcYtd']))], ['In the tracker, not in SFDC yet', E(m0(Y['pending']))], ['**Year to date**', f"**{E(m0(Y['ytd']))}**"],
                ['Year target', E(m0(Y['target']))], ['Left to target', E(m0(Y['remaining']))], ['Projected finish, upside', E(f"{m0(Y['projYtdUp'])} · {Y['projPctUp'] * 100:.0f}%")],
                ['Projected finish, downside', E(f"{m0(Y['projYtdDown'])} · {Y['projPctDown'] * 100:.0f}%")]]
        for k in y['cards']:
            if k['id'] == 'ybkt':
                rows += [[E(r[0]), E(' '.join(r[1:]))] for r in k['rows']]
        o.append(table(['2026, tissue', ''], rows, (1,)))
        comm = self.a['sheets']['comm']['text'][1]
        P, pay = [], core['periods']
        for r, d in zip(y['pay']['rows'], pay):
            cur = r.get('cur')
            P.append([f"**{E(d['p'])}**", E(d['dates']), E(r['l'][1]), E(m2(d['commission'])) if not cur else
                      E(comm + ' so far')])
        o.append(fold('Payouts', table(['Period', 'Dates', 'Payout', 'Commission'], P, (3,)) + '\n' + E(' '.join(y['pay']['foot'])) + '\n', True))
        ms = []
        for i, (m, v) in enumerate(zip(core['months'], y['months'])):
            last = i == len(core['months']) - 1
            ms.append([f'P{i + 1}', E(m['m']), E(m0(m['sales'])), E(m0(m['target'])), f"{int(m['pct'] * 100 + .5)}%",
                       E(f"in SFDC so far; {v['a'].split(' ')[0]} booked. {v['b'].split(' · ')[0]}" if last else v['b'].split(' · ', 1)[1])])
        o.append(fold('Month by month', table(['Period', 'Month', 'Sales', 'Target', 'Percent', 'Against target'], ms, (2, 3, 4)), True))
        rows = []
        for r in y['acct']['rows']:
            n = r['l'][2].split(' → ')
            rows.append([E(r['l'][0]), E(r['l'][1])] + [E(x) for x in n[0].split(' · ')] + [E(n[1]) if len(n) > 1 else '—'])
        ps = y['acct']['text'][1].split(' · ')
        o.append(fold('Accounts since P10', table(['Account', 'Total'] + [E(x) for x in ps] + [f'{E(ps[-1])} projected'], rows, range(1, 6))))
        o.append(fold('Products by period', self.pic('mix', lambda c: draw.mix(y['prod'], c), 'Mix by period: ' + ', '.join(' '.join(s['l']) for s in y['prod']['stk'])) + '\n' + self.tb(y['prod']['table'])))
        return '\n'.join(o)

    def page(self):
        n = dt.datetime.fromisoformat(self.a['now'])
        hr = f"{WD[n.weekday()]} {n.month}/{n.day}, {n.hour % 12 or 12}:{n.minute:02d} {'AM' if n.hour < 12 else 'PM'} CT"
        si = self.a['home']['top'].split(' · ')
        secs = [self.home(), self.pos(), self.projections(), self.year()]
        r = self.g['ready']
        return '\n'.join(['<!-- Generated by tools/sales_page/build.py from Chi West. Edits here are overwritten at the next update: change the script instead. -->\n',
                          '# Chi West Sales & POs\n', f"**Last updated {hr}** · {si[1]} · {si[2].lower()} · every number checked against Chi West\n",
                          f"[Home sales](#home-sales) · [POs to submit ({len(r)})](#pos-to-submit) · [Projections](#projections) · [Year](#year)\n", *secs])


# ---------------------------------------------------------------- the check
TOK = re.compile(r'[−-]?\$(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?[KMkm]?|\d+(?:\.\d+)?%')


def plain(t):
    return re.sub(r'\\(.)', r'\1', t).replace('&#36;', '$').replace('&amp;', '&').replace('&lt;', '<')


def strings(o):
    if isinstance(o, str):
        yield o
    elif isinstance(o, dict):
        for v in o.values():
            yield from strings(v)
    elif isinstance(o, list):
        for v in o:
            yield from strings(v)


def money(s):
    m = re.search(r'([−-]?)\$([\d,]+(?:\.\d+)?)(?![\d.]*[KM])', s)
    return None if not m else float(m[2].replace(',', '')) * (-1 if m[1] else 1)


def check(b, text, cw):
    """reads the finished page back; returns (differences, comparison rows)"""
    a, core, bad, cmp_ = b.a, b.core, [], []
    t = plain(text)
    home, rest = t.split('## POs to submit', 1)
    pos, rest = rest.split('\n## Projections', 1)
    proj, yr = rest.split('\n## Year', 1)

    def row(sec, start, col=-1):
        for ln in sec.splitlines():
            if ln.startswith('|'):
                c = [x.strip().strip('*').strip() for x in ln.strip('|').split('|')]
                if c[0].startswith(start):
                    return money(c[col])

    def same(name, page, chi, cents=False):
        ok = page is not None and chi is not None and abs(page - (chi if cents else round(chi + 1e-9))) < (.011 if cents else 1.01 if not cents and abs(chi % 1 - .5) < .02 else .51)
        cmp_.append({'what': name, 'page': page, 'chiwest': chi, 'ok': ok})
        if not ok:
            bad.append(f'{name}: the page has {page}, Chi West has {chi}')
    # Chi West's own self-check, and the numbers against the data docs it was built from
    bad += ['Chi West itself says: ' + x for x in a['home']['bad'] + list(core.get('checks') or [])]
    N, g, F, Y = a['nums'], b.g, core['forecast'], core['year']
    cases = [c for c in json.load(open(os.path.join(cw, 'data', 'cases.json')))['cases'] if c['period'] == core['period']['id'] and not str(c['prod']).upper().startswith('VERSA')]
    st = lambda *k: sum(c['price'] or 0 for c in cases if c['status'] in k)
    waiting = a['waiting']
    src = (lambda k, *s: st(*s)) if not waiting else (lambda k, *s: next(p['a'] for p in a['home']['pipe'] if p['k'] == s[0]) if any(p['k'] == s[0] for p in a['home']['pipe']) else 0)
    sf, sb = src('x', 'insfdc'), src('x', 'submitted')
    same('Home: In SFDC', row(home, 'In SFDC', 1), sf, True)
    same('Home: Submitted', row(home, 'Submitted', 1), sb, True)
    same('Home: In SFDC + submitted', money(a['home']['num']), sf + sb)
    same('Home: Booked', row(home, 'Booked'), core['sales']['total'] if not waiting else N['sales']['booked'])
    same('Home: To go', row(home, 'To go'), max(0, core['sales']['target'] - sf - sb - N['togo']['po']))
    same('Home: Commission', row(home, 'Total', 2), (sf + sb) * N['comm']['rate'], True)
    acc = [x for x in home.split('**By account**')[1].split('**Not counted')[0].splitlines() if x.startswith('|')][2:]
    same('Home: commission by account adds up', sum(money(x.split('|')[4]) for x in acc), (sf + sb) * N['comm']['rate'] if len(acc) != 1 else money(acc[0].split('|')[4]), len(acc) < 2)
    for lab, k in (('ready to submit', 'ready'), ('needs a look', 'check'), ('waiting on a PO', 'needspo'), ('submitted', 'submitted')):
        L = {'ready': g['ready'], 'check': g['chk'], 'needspo': g['wait'], 'submitted': [c for c in g['sub'] if c['cur']]}[k]
        box = next((p for p in a['home']['pipe'] if p['k'] == k), {'n': '0', 'a': 0})
        same(f'POs: {lab}, count', len([c for c in L if c['cur']]), int(box['n']), True)
        same(f'POs: {lab}, total', sum(c['price'] for c in L if c['cur']), src('x', k), True)
    for title, L in (('Ready to submit', g['ready']), ('On hold', g['hold']), ('PO in, not ready yet', g['part'])):
        m = re.search(r'### ' + title + r' · (\d+) · (\S+)', pos)
        if L or title != 'PO in, not ready yet':
            sec = pos[m.end():].split('\n### ')[0].split('<details')[0].split('#### VERSAJET')[0]
            P = [ln for ln in sec.splitlines() if re.match(r'\| \d+/\d+', ln)]
            same(f'POs: {title}, rows on the page', len(P), int(m[1]), True)
            same(f'POs: {title}, prices add up', round(sum(money(ln) or 0 for ln in P), 2), money(m[2]), True)
            for c in L:
                raw = next((x for x in json.load(open(os.path.join(cw, 'data', 'cases.json')))['cases'] if x['id'] == c['id']), None)
                ln = [x for x in P if f"| {c['ini']} | {c['po']} |" in x and md(c['date']) in x]
                if not ln or not all(x in ln[0] for x in c['lots']) or (raw and (raw['po'] != c['po'] or raw['price'] != c['price'] or raw['lots'] != c['lots'])):
                    bad.append(f"POs: the row for {c['ini']} {md(c['date'])} (PO {c['po']}) does not match Chi West")
    same('Projections: upside', row(proj, core['period']['id'] + ' projection', 1), F['up'])
    same('Projections: downside', row(proj, core['period']['id'] + ' projection', 2), F['down'])
    same('Projections: parts add to the upside', F['current'] + sum(x['up'] for x in F['parts']), F['up'], True)
    same('Projections: parts add to the downside', F['current'] + sum(x['down'] for x in F['parts']), F['down'], True)
    same('Projections: accounts add to the upside', row(proj, 'Total', 5), F['up'])
    same('Projections: accounts add to the downside', row(proj, 'Total', 6), F['down'])
    same('Year: year to date', row(yr, 'Year to date'), Y['sfdcYtd'] + Y['pending'])
    same('Year: projected, upside', row(yr, 'Projected finish, upside'), Y['projYtdUp'])
    same('Year: projected, downside', row(yr, 'Projected finish, downside'), Y['projYtdDown'])
    for d in core['periods'][:-1]:
        same(f"Year: {d['p']} payout", row(yr, d['p']), d['commission'], True)
    same(f"Year: {core['period']['id']} commission so far is Home's", row(yr, core['period']['id']), (sf + sb) * N['comm']['rate'], True)
    # every dollar amount and percent on the page and in its pictures must be one Chi West shows or holds
    ok = set()
    for s in strings({k: v for k, v in a.items() if k != 'core'}):
        ok |= {x.replace('-', '−') for x in TOK.findall(s.replace('+−', '−'))}
    nums = [c['price'] for c in a['cases']['L']] + [v for v in _nums(core)]
    for v in nums:
        ok |= {m0(v), m2(v), f'{v * 100:.0f}%', f'{int(v * 100 + .5)}%'}
    ok |= {m0(F['up'] - F['target']), m0(F['target'] - F['up']), m0(F['down'] - F['target']), m0(F['target'] - F['down'])}
    sums = [sum(c['price'] for c in L) for L in g.values()] + [sum(x[k] for x in core['accounts']) for k in ('sold', 'projUp', 'projDown', 'up', 'down')]
    for L in g.values():
        for ac in {c['acct'] for c in L}:
            sums.append(sum(c['price'] for c in L if c['acct'] == ac))
    for v in sums:
        ok |= {m0(v), m2(v)}
    body = re.sub(r'(srcset|src|width)="[^"]*"', '', t)
    for where, s in [('the page', body)] + [(f, ' '.join(plain(x) for x in re.findall(r'data-t="([^"]*)"', x_))) for f, x_ in b.pics.items()]:
        for x in dict.fromkeys(TOK.findall(s)):
            if x.replace('-', '−') not in ok:
                bad.append(f'{where} shows {x}, which Chi West does not')
    return bad, cmp_


def _nums(o):
    if isinstance(o, (int, float)) and not isinstance(o, bool):
        yield o
    elif isinstance(o, dict):
        for v in o.values():
            yield from _nums(v)
    elif isinstance(o, list):
        for v in o:
            yield from _nums(v)


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument('--page', required=True)
    p.add_argument('--cw', required=True)
    p.add_argument('--repo', required=True)
    p.add_argument('--live', default=os.environ.get('CW_LIVE') or '/mnt/project-files/tracker-live')
    p.add_argument('--keep')
    p.add_argument('--check', action='store_true')
    x = p.parse_args()
    repo, cw = os.path.abspath(x.repo), os.path.abspath(x.cw)
    keep = os.path.abspath(x.keep) if x.keep else tempfile.mkdtemp()
    os.makedirs(keep, exist_ok=True)
    r = subprocess.run([sys.executable, '-I', os.path.join(HERE, '..', 'reconcile.py'), os.path.join(cw, 'data')], capture_output=True, text=True, env=dict(os.environ, TZ='America/Chicago'))
    if r.returncode:
        stop(['tools/reconcile.py: ' + ln for ln in (r.stdout + r.stderr).strip().splitlines()[-8:]])
    out = os.path.join(keep, 'app.json')
    r = subprocess.run(['node', os.path.join(HERE, 'read_app.js'), os.path.abspath(x.page), cw, out] + (['--shots', os.path.join(keep, 'app')] if x.keep else []), capture_output=True, text=True)
    if r.returncode:
        stop(['Chi West could not be read: ' + (r.stderr.strip().splitlines() or ['no message'])[0]])
    app = json.load(open(out, encoding='utf-8'))
    # his taps and uploads the last sync has not filed yet: the app shows them, the data docs do not
    app['waiting'] = sum(1 for d in ('actions', 'uploads') for f in glob.glob(os.path.join(cw, d, '*.json')) if json.load(open(f)).get('status') == 'new')
    b = Build(app, repo, x.live)
    try:
        text = b.page()
        bad, cmp_ = check(b, text, cw)
    except Exception as e:   # a screen changed shape: keep the last good page rather than guess
        stop([f'the page could not be built ({type(e).__name__}: {e}); a Chi West screen may have changed'])
    json.dump({'compared': cmp_, 'different': bad, 'links': b.badlinks, 'now': app['now']}, open(os.path.join(keep, 'check.json'), 'w'), indent=1, ensure_ascii=False)
    if bad:
        stop(bad)
    print(f'SALES PAGE CHECK OK: {len(cmp_)} totals and every amount on the page match Chi West')
    for ln in b.badlinks:
        print('CASE SHEET LINK: ' + ln)
    if x.check:
        return
    os.makedirs(os.path.join(repo, PICS), exist_ok=True)
    for f in glob.glob(os.path.join(repo, PICS, '*.svg')):     # only this script's own pictures, replaced by the new ones
        if os.path.relpath(f, repo) not in b.pics:
            os.remove(f)
    for f, s in b.pics.items():
        open(os.path.join(repo, f), 'w', encoding='utf-8').write(s)
    for f, q in b.copy.items():
        shutil.copyfile(q, os.path.join(repo, f))
        print('case sheet added to the repo: ' + f)
    open(os.path.join(repo, PAGE), 'w', encoding='utf-8').write(text)
    g = b.g
    print(f"wrote {PAGE}: {len(g['ready'])} ready to submit, {m2(sum(c['price'] for c in g['ready']))}; {len(g['hold'])} on hold, {m2(sum(c['price'] for c in g['hold']))}")


if __name__ == '__main__':
    main()
