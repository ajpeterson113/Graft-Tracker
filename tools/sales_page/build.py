#!/usr/bin/env python3
"""Builds the repo page "Chi West Sales & POs" (Chi-West-Sales-POs.md, view/sales/*.svg and a page per case in view/cases/) from Chi West itself.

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
CASES = 'view/cases'
RAW = 'https://github.com/ajpeterson113/Graft-Tracker/raw/main/case-sheets/'      # GitHub sends a PDF from here as a download; a .jpg would only open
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


def slug(s):
    """the anchor GitHub gives a heading"""
    return re.sub(r'[^\w\- ]', '', s.lower()).replace(' ', '-')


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


def kd(v):
    """the app's short dollars: $24.1K, $1.23M"""
    return f'${v / 1e6:.2f}M' if v >= 999950 else f'${v / 1e3:.1f}K' if v >= 1000 else m0(v)


def sales_so_far(a, cw):
    """AJ 12/29: "For P12 (or any current month), the sales should be based on SFDC + Submitted". Chi West's Year screen still shows the
    current period as In SFDC alone in the table and as everything booked in the chart, the year to date, accounts and products, until
    AJ has closed P12. So those figures are put on Home's base here: the cases Home counts as In SFDC or Submitted. Closed periods and
    the projection are left as they are. check() compares each with Chi West's case list."""
    core, y, geo = a['core'], a['year'], a['home']['geo']
    pid, Y, M = core['period']['id'], core['year'], core['months'][-1]
    done = [c for c in a['cases']['L'] if c['st'] in ('insfdc', 'submitted') and not c['vj']]
    now, T = geo['inS'] + geo['sub'], M['target']
    # month by month
    M.update(m=M['m'].split(' (')[0] + ' (so far)', sales=now, pct=now / T)
    v = y['months'][-1]
    bars, F = dict(v['bars']), core['forecast']
    unit = float(bars['c-cur'].rstrip('%')) / F['current'] if F['current'] else 0
    v['bars'] = [[k, w] for k, w in v['bars'] if k == 'c-hi'] + [['c-proj', f"{max(0, F['down'] - now) * unit}%"], ['c-cur', f'{now * unit}%']]
    gap = lambda d: ('over by ' if d >= 0 else 'short ') + kd(abs(d))
    v['a'] = f"{kd(now)} {v['a'].split(' ', 1)[1].replace(' so far', '')} so far · {int(now / T * 100 + .5)}%"
    v['b'] = f'Target {kd(T)} · {gap(now - T)}'
    # the year
    sub = sum(c['price'] for c in done if c['st'] == 'submitted')
    Y['submitted'], Y['booked'] = sub, Y['pending'] - sub
    Y['ytd'] = Y['sfdcYtd'] + sub
    left = Y['remaining'] = max(0, Y['target'] - Y['ytd'])
    pc = f"{Y['ytd'] / Y['target'] * 100:.0f}%"
    for st in a['home']['stats']:
        if st[0].startswith('YEAR'):
            st[1] = pc
    S = a['sheets']['year']
    S['head'][1] = pc
    n = 13 - int(re.sub(r'\D', '', pid))
    for r in S['dl'][0]:
        t = r[0][0]
        if t.startswith('In the tracker'):
            r[0], r[1] = ['Submitted, not in SFDC yet'], [m0(sub)]
        elif t.startswith('Needed per period'):
            r[1] = [m0(left / n)]
        elif t.startswith('Left to'):
            r[1] = [m0(left)]
    c = y['cards'][0]
    c['big'], c['sub'] = f"{kd(Y['ytd'])} of {kd(Y['target'])}", pc + ' of the year. ' + c['sub'].split('. ', 1)[1]
    u = float(c['bar'][0][1].rstrip('%')) / Y['sfdcYtd']
    c['bar'] = [[k, f'{sub * u}%' if k == 's-mid' else f"{max(0, Y['projYtdDown'] - Y['ytd']) * u}%" if k == 's-dn' else w] for k, w in c['bar']]
    for x in c['cells']:
        if x['k'] == 'NOT POSTED':
            x.update(k='SUBMITTED', v=kd(sub), s='not in SFDC yet')
        elif x['k'] == 'STILL TO COME':
            lo, hi = (max(0, Y[k] - Y['ytd']) for k in ('projYtdDown', 'projYtdUp'))
            x.update(v=kd(lo) if kd(lo) == kd(hi) else f'{kd(lo)[:-1]}–{kd(hi)[1:]}' if kd(lo)[-1] == kd(hi)[-1] == 'K' else f'{kd(lo)}–{kd(hi)[1:]}', s=f'rest of the {pid} projection')
        elif x['k'] == 'LEFT TO TARGET':
            x['v'] = kd(left)
        elif x['k'] == 'LIKELY SHORT' and re.fullmatch(r'\$0(–0)?', x['v']):
            x.update(v='$0', c='')
    # CENTRIO kits sold this period that the tracker's year figure leaves out until the period closes
    ct, k = core['forecast']['ct'], json.load(open(os.path.join(HERE, 'centrio_sold.json')))
    if k['period'] == pid and k['ytd'] == ct['ytd']:
        for card in y['cards']:
            for r in card['rows'] if card['id'] == 'ybkt' else []:
                if r[0] == 'CENTRIO':
                    t = k['ytd'] + k['sold']
                    r[1:] = [f"{m0(t)} of {m0(ct['target'])} · {t / ct['target'] * 100:.0f}%"]
    # accounts and products, the current period's part
    raw = json.load(open(os.path.join(cw, 'data', 'cases.json')))['cases']
    short = {r['id']: r['short'] for r in raw}
    old = [r for r in raw if r['period'] != pid and not str(r['prod']).upper().startswith('VERSA')]
    a['year']['pp'] = [x for x in y['acct']['text'][1].split(' · ')]
    names = {r['l'][0] for r in y['acct']['rows']}
    a['year']['odd'] = sorted({short.get(c['id'], c['acct']) for c in done} - names)
    for r in y['acct']['rows']:
        mine = [c['price'] for c in done if c['cur'] and short.get(c['id'], c['acct']) == r['l'][0]]
        past = [sum(x['price'] or 0 for x in old if x['short'] == r['l'][0] and x['period'] == p) for p in a['year']['pp'][:-1]]
        cells, _, proj = r['l'][2].partition(' → ')
        cells = cells.split(' · ')[:-1] + [kd(sum(mine))]
        r['l'][1], r['l'][2] = kd(sum(past) + sum(mine)), ' · '.join(cells) + (' → ' + proj if proj else '')
        r['now'] = sum(mine)
    P = y['prod']
    tot = {g: sum(c['price'] for c in done if c['cur'] and c['prod'].upper().startswith(g.upper())) for g in (r[0][0] for r in P['table'][1:])}
    for r in P['table'][1:]:
        r[-1] = [kd(tot[r[0][0]]), f"{int(tot[r[0][0]] / now * 100 + .5) if now else 0}%"]
    k = P['stk'][-1]
    k['w'] = f"{float(k['w'].rstrip('%')) * now / F['current'] if F['current'] else 0}%"
    k['l'][-1], k['seg'] = kd(now), [f'{t / now * 100 if now else 0}%' for t in tot.values()]
    P['now'] = tot


class Build:
    def __init__(self, app, repo, live, cw):
        submitted_only(app)
        self.a, self.repo, self.live = app, repo, live
        self.core, self.copy, self.badlinks, self.pics, self.heads = app['core'], {}, [], {}, []
        self.info = {}
        for c in app['cases']['L']:
            c['ini'] = '' if c['ini'] == '—' else c['ini']
            c['shelf'] = not c['ini'] and c['prov'] in ('', '—') and not c['aid']      # an order for a clinic's shelf: no patient, no case sheet
        sales_so_far(app, cw)

    # ------------------------------------------------------------ pieces
    def pic(self, name, make, alt, to=None, width=None, side=False):
        """one picture, light and dark. to: the heading a tap on it goes to (a picture with no link opens as a bare image file on
        GitHub). side: what follows sits beside it on a computer and under it on a phone, because every width is in pixels."""
        src = {}
        for th, c in (('light', draw.LIGHT), ('dark', draw.DARK)):
            v = make(c)
            t = v.out()
            f = f'{PICS}/{name}-{th}-{hashlib.sha256(t.encode()).hexdigest()[:8]}.svg'   # a new name for new content: GitHub caches pictures
            self.pics[f] = t
            src[th] = f
        o = (f'<picture><source media="(prefers-color-scheme: dark)" srcset="{src["dark"]}">'
             f'<img src="{src["light"]}" width="{width or v.w}"{' align="left"' if side else ''} alt="{H(alt)}"></picture>')
        return f'<a href="#{slug(to)}">{o}</a>' if to else o

    def sec(self, name, body, back):
        """a breakdown a figure opens: always showing, because a jump to a closed section would land on nothing"""
        self.heads.append(name)
        return f'### {name}\n\n{body.rstrip()}\n\n[↑ {back}](#{slug(back)})\n'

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

    def downloads(self, c):
        """[(button, PDF)] for a case's sheet and its transfer logs (AJ 12/29: "add a button that downloads the case sheet and
        transfer logs")"""
        out = {}
        for f in c['files']:
            stem = os.path.splitext(f['f'])[0]
            log = re.search(r'trans(port|fer)', (f['kind'] or '') + stem, re.I)
            for x in [stem] if log else [stem, stem + '-transport-log']:
                q = stem and self.find(x + '.pdf')
                if q:
                    if not q.startswith(self.repo + os.sep):
                        self.copy[f'case-sheets/{x}.pdf'] = q
                    out[x + '.pdf'] = 'transfer log' if log or x != stem else 'case sheet'
                elif x == stem and stem:
                    self.badlinks.append(f"{c['ini']} {md(c['date'])} {c['acct']}: no PDF of {f['f']}, so its page has no download button for it")
        return [('Download ' + lab + (f' {list(out.values())[:i + 1].count(lab)}' if list(out.values()).count(lab) > 1 else ''), x) for i, (x, lab) in enumerate(out.items())]

    def button(self, lab, url):
        o = self.pic('button-' + slug(lab), lambda c: draw.button(lab, c), lab)
        return f'<a href="{url}">' + o.replace(PICS + '/', '../sales/') + '</a>'

    def name(self, c):
        return c['ini'] or ('Stock' if c['shelf'] else 'No initials')

    def who(self, c):
        """the initials, linked to the case's own page (AJ 12/29: "every case should be listed, and the initials should be a
        hyperlink to the case information"). A shelf order has no patient, so its link says Stock."""
        f = re.sub(r'[^A-Za-z0-9-]+', '-', c['id']) + '.md'
        c['page'] = f
        return f"[{E(self.name(c))}]({CASES}/{f})"

    def case_page(self, c, sec):
        """what the app's case details show, less the tracker notes, which stay in the app"""
        d = c['date']
        day = f'{int(d[5:7])}/{int(d[8:10])}/{d[2:4]}' if d else 'no date'
        po = c['poDate']
        rows = [('Status', E(sec) + (f" · {E(self.why(c))}" if c['st'] == 'check' and self.why(c) else '')), ('Account', E(c['acct'])), ('Patient', 'none, shelf stock' if c['shelf'] else E(c['ini'] or 'initials not on file')),
                ('Alexian ID', E(c['aid'])), ('Surgeon', self.dr(c)), ('Date', day + (' · period TBD' if c['tbd'] else '')), ('Product', E(c['prod'])), ('Size', self.size(c)),
                ('Lot / SN', self.lots(c)), ('PO', E(c['po']) or 'none yet'), ('PO date', f'{int(po[5:7])}/{int(po[8:10])}/{po[2:4]}' if po else ''), ('PO match', E(c['match'])), ('Price', self.usd(c))]
        up = lambda x: x.replace('](case-sheets/', '](../../case-sheets/')
        o = ['<!-- Generated by tools/sales_page/build.py from Chi West. Edits here are overwritten at the next update. -->\n', f"# {E(self.name(c))} · {day} · {E(c['acct'])}\n",
             f'[‹ Cases, {E(sec)}](../../{PAGE}#{slug(sec)})\n']
        # a code block is the one thing GitHub gives a copy button (AJ 12/29: "add the copy text buttons like the old GitHub page")
        dl = self.downloads(c)
        if dl:
            o.append(' '.join(self.button(lab, RAW + x) for lab, x in dl) + '\n')
        for lab, L in (('Lot/SN', c['lots']), ('PO', [c['po']] if c['po'] else [])):
            if L:
                o.append(f'**{lab}**\n' + '\n'.join(f'```\n{x}\n```' for x in L) + '\n')
        o += [table(['', ''], [['**' + a + '**', b] for a, b in rows if b])]
        link = self.sheets(c)
        if link != '—':
            o.append(up(link.replace('<br>', ' · ')) + '\n')
            for f in c['files']:
                if re.search(r'\.(jpe?g|png)$', f['f'], re.I) and self.find(f['f']):
                    if not self.find(f['f']).startswith(self.repo + os.sep):
                        self.copy[f"case-sheets/{f['f']}"] = self.find(f['f'])
                    o.append(f"![{E(f['kind'] or 'Case sheet')}](../../case-sheets/{f['f']})\n")
        elif not c['shelf']:
            o.append('No case sheet on file.\n')
        return '\n'.join(o)

    def usd(self, c):
        return 'no new sale' if c['st'] == 'stock' and not c['price'] else E(m2(c['price']))

    def size(self, c):
        return E(c['size']) + (f" ×{c['qty']}" if c['qty'] > 1 and not re.search(r'x\d+\)', c['size']) else '')

    def lots(self, c):
        return '<br>'.join(E(x) for x in c['lots']) or ('—' if c['shelf'] else 'to come')

    def dr(self, c):
        return E(re.sub(r'^Dr\. ', '', c['prov'])) if c['prov'] and c['prov'] != '—' else '—'

    def po_table(self, L, why=False):
        head = ['Date', 'Initials', 'PO', 'Product', 'Size', 'Lot / SN', 'Price', 'Surgeon', 'Alexian ID', 'Case sheet']
        rows = [[md(c['date']) + (' · period TBD' if c['tbd'] else ''), self.who(c), E(c['po']), E(c['prod']), self.size(c), self.lots(c), E(m2(c['price'])), self.dr(c), E(c['aid']) or '—',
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
        up = 'Home sales'
        jump = {'BOOKED': 'Booked', 'TO GO': 'To go', 'COMMISSION': 'Commission so far', 'YEAR': 'Year so far'}
        box = {'needspo': 'Waiting on a PO', 'check': 'Needs a look', 'ready': 'Ready to submit', 'submitted': 'Submitted, not in SFDC yet', 'insfdc': 'In SFDC'}
        o = ['## Home sales\n', self.pic('gauge', lambda c: draw.gauge(h, c), f"{h['num']}, {h['sub'][0]}, in SFDC + submitted. {h['ahead'].replace(' ›', '')}.", 'Pace', 344, True)]
        o.append(' '.join(self.pic('home-' + slug(a.replace(' ›', '')), lambda c, a=a, b=b: draw.stat(a.replace(' ›', ''), b, c), f"{low(a.replace(' ›', ''))} {b}", jump[a.replace(' ›', '')]) for a, b in h['stats']) + '<br>')
        o.append(' '.join(self.pic('pipe-' + p['k'], lambda c, i=i, p=p: draw.stage(p, i, c), f"{low(p['lab'])}: {p['n']}, {p['d']}", box[p['k']]) for i, p in enumerate(h['pipe'])) + '<br>')
        o.append(self.pic('accounts', lambda c: draw.accts(h, c), 'Accounts, last 4 weeks against the 4 before: ' + ', '.join(f"{a['n']} {a['d']}" for a in h['accts'][:6]), 'Accounts') + '<br clear="all">\n')
        c = s['comm']['text']
        rate = next((x for x in c if x.startswith('Rate:')), '')
        o.append(self.sec('Commission so far', '\n'.join([f'**{E(c[1])}** · {E(c[2])}\n',
            self.tb(s['comm']['tables'][0]), E(rate) + '\n', '**By account**\n', self.tb(s['comm']['tables'][1]),
            '\n\n'.join(f'**{E(a[0])}:** {E(re.sub(r"(PO|submitted) (They)", r"\1. \2", " ".join(b)))}' for a, b in s['comm']['dl'][0]) + '\n']), up))
        o.append(self.sec('Booked', self.dl(s['booked']['dl'][0]) + '\n' + E(' '.join(s['booked']['dl'][1][0][0] + s['booked']['dl'][1][0][1])) + '. ' + E(s['booked']['dl'][1][1][0][0]) + '.\n', up))
        o.append(self.sec('To go', self.dl(s['togo']['dl'][0]) + '\n' + self.dl([x for x in s['togo']['dl'][1] if x[1]], ('Also', 'Amount')), up))
        p = s['pace']
        o.append(self.sec('Pace', f"**{E(h['ahead'].replace(' ›', ''))}**\n\n" + E(p['text'][2] + '. ' + p['text'][3]) + '\n\n' + self.tb(p['tables'][0]), up))
        o.append(self.sec('Year so far', f"**{E(s['year']['head'][1])} of the year's target**\n\n" + self.dl(s['year']['dl'][0], ('Year to date', ' ')), up))
        o.append(self.sec('Accounts', 'Last 4 weeks against the 4 before.\n\n' + table(['Account', 'Change'], [[E(a['n']), E(a['d'])] for a in h['accts']], (1,)), up))
        return '\n'.join(o)

    def pos(self):
        C = self.a['cases']
        self.whys = {r['id']: r['why'] for r in C['rows']}
        L = [c for c in C['L']]
        T = lambda st: [c for c in L if c['st'] == st and not c['vj']]
        ready, chk, wait, sub = T('ready'), [c for c in T('check') if c['cur']], [c for c in T('needspo') if c['cur']], T('submitted')
        stk = [c for c in T('stock') if c['cur']]
        done = [c for c in T('insfdc') if c['cur']]
        hold = [c for c in chk if c['po'] and c['match'].lower().startswith('account not set up')]
        part = [c for c in chk if c['po'] and c not in hold]
        look = [c for c in chk if not c['po']]
        vj = [c for c in L if c['vj'] and c['st'] in ('ready', 'needspo', 'check', 'submitted') or c['vj'] and c['cur']]
        come = [c for c in L if 'nolot' in c['flags'] and c['cur'] and not c['vj'] and c['st'] in ('insfdc', 'submitted', 'check')]
        self.g = dict(ready=ready, hold=hold, part=part, look=look, wait=wait, sub=sub, vj=vj, come=come, chk=chk, done=done, stk=stk)
        tot = lambda x: sum(c['price'] for c in x)
        up = self.top = f'Cases ({len(ready)})'      # AJ 12/29: "Change 'POs to submit' to 'Cases (0)'"
        n_ = lambda x: f'**{len(x)} · {E(m2(tot(x)))}**\n\n'
        cells = [('ready', ready, 'ready to submit', 'good', 'Ready to submit'), ('hold', hold, 'on hold', 'bad', 'On hold')] + ([('part', part, 'PO in, not ready yet', 'orink', 'PO in, not ready yet')] if part else []) + [
            ('wait', wait, 'waiting on a PO', 'mu', 'Waiting on a PO'), ('sub', sub, 'submitted, not in SFDC', 'bl', 'Submitted, not in SFDC yet'), ('done', done, 'in SFDC', 'bl', 'In SFDC')]
        o = [f'## {up}\n', ' '.join(self.pic('po-' + k, lambda c, x=x, lab=lab, col=col: draw.count(str(len(x)), lab, m0(tot(x)), col, c), f'{len(x)} {lab}, {m0(tot(x))}', to, 138) for k, x, lab, col, to in cells) + '\n']
        vr = [c for c in vj if c['st'] == 'ready']
        o.append(self.sec('Ready to submit', n_(ready) + (self.by_acct(ready) if ready else 'Nothing to submit right now.\n') +
                          (f'\n#### VERSAJET · {len(vr)} · {E(m2(tot(vr)))}\n\n' + self.po_table(sorted(vr, key=lambda c: c['date'])) if vr else ''), up))
        o.append(self.sec('On hold', n_(hold) + 'The PO is in, but the account is not set up in SFDC yet.\n\n' + (self.by_acct(hold) if hold else 'None.\n'), up))
        if part:
            o.append(self.sec('PO in, not ready yet', n_(part) + self.by_acct(part, True), up))
        today = dt.date.fromisoformat(self.a['now'][:10])
        age = lambda c: (today - dt.date.fromisoformat(c['date'])).days
        o.append(self.sec('Waiting on a PO', n_(wait) + self.simple(sorted(wait, key=lambda c: c['date']), ['Since the case', 'Lot / SN', 'Alexian ID'],
                      lambda c: [f"{age(c)} day{'' if age(c) == 1 else 's'}", self.lots(c), E(c['aid']) or '—']), up))
        if chk:
            also = [f'[{t}: {len(x)}](#{slug(t)})' for t, x in (('On hold', hold), ('PO in, not ready yet', part)) if x]
            o.append(self.sec('Needs a look', n_(chk) + (' · '.join(also + [f'No PO yet: {len(look)}']) + '\n\n' if also else '') +
                              (self.simple(sorted(look, key=lambda c: c['date']), ['Why', 'Lot / SN'], lambda c: [E(self.why(c)), self.lots(c)]) if look else ''), up))
        o.append(self.sec('Submitted, not in SFDC yet', n_(sub) + self.simple(sorted(sub, key=lambda c: c['date']), ['PO', 'Lot / SN'], lambda c: [E(c['po']), self.lots(c)]), up))
        new = lambda x: sorted(x, key=lambda c: c['date'], reverse=True)
        o.append(self.sec('In SFDC', n_(done) + self.simple(new(done), ['PO', 'Lot / SN'], lambda c: [E(c['po']) or '—', self.lots(c)]), up))
        if stk:
            o.append(self.sec('Clinic stock, no new sale', self.simple(new(stk), ['PO', 'Lot / SN'], lambda c: [E(c['po']) or '—', self.lots(c)]), up))
        if vj:
            say = {'ready': 'ready to submit', 'needspo': 'waiting on a PO', 'check': 'needs a look', 'submitted': 'submitted', 'insfdc': 'in SFDC'}
            o.append(self.sec('VERSAJET', self.simple(new(vj), ['Status', 'PO', 'Lot'], lambda c: [say[c['st']], E(c['po']) or 'no PO', self.lots(c)]), up))
        if come:
            o.append(fold(f'Case sheets to come · {len(come)}', self.simple(sorted(come, key=lambda c: c['date']), ['PO'], lambda c: [E(c['po'])])))
        for t, x in (('Ready to submit', ready), ('On hold', hold), ('PO in, not ready yet', part), ('Waiting on a PO', wait), ('Needs a look', look), ('Submitted, not in SFDC yet', sub), ('In SFDC', done), ('Clinic stock, no new sale', stk), ('VERSAJET', vj)):
            for c in x:
                self.who(c)
                self.info[f"{CASES}/{c['page']}"] = self.case_page(c, t)
        return '\n'.join(o)

    def simple(self, L, extra, f):
        if not L:
            return 'None.\n'
        return table(['Date', 'Initials', 'Account', 'Surgeon', 'Product', 'Size'] + extra + ['Price', 'Case sheet'],
                     [[md(c['date']), self.who(c), E(c['acct']), self.dr(c), E(c['prod']), self.size(c)] + f(c) + [self.usd(c), self.sheets(c)] for c in L], (6 + len(extra),))

    def projections(self):
        p, F, core = self.a['proj'], self.core['forecast'], self.core
        c0 = p['cards'][0]
        up = 'Projections'
        o = ['## Projections\n', self.pic('range', lambda c: draw.rng(c0, ['bl', 'orr', 'HATCH'], 'Projections', 560, c), f"{core['period']['id']} lands between {c0['big']}, {c0['sub']}. " + ' '.join(f"{low(k['k'])} {k['v']} ({k['s']})." for k in c0['cells']), 'Low and high', 455, True)]
        bk, mv = next((k for k in p['cards'] if k['id'] == 'bktcard'), None), next((k for k in p['cards'] if k['mv']), None)
        if bk:
            o.append(self.pic('buckets', lambda c: draw.bucket(bk, 'VERSAJET and CENTRIO', 404, c), ' '.join(f"{r[0]} {' '.join(r[1:])}." for r in bk['rows']), 'VERSAJET and CENTRIO', 372) + '<br>')
        if mv:
            o.append(self.pic('swing', lambda c: draw.moves(mv, c), f"{low(mv['rows'][0][0])}: " + ', '.join(f"{k['k']} {k['v']}" for k in mv['cells']), 'Biggest swings', 372))
        o.append('<br clear="all">\n')
        gap = lambda v: 'over by ' + m0(v - F['target']) if v >= F['target'] else 'short ' + m0(F['target'] - v)
        rows = [['Booked so far', E(m0(F['current'])), E(m0(F['current']))]] + [['\\+ ' + E(x['label']), E(m0(x['up'])), E(m0(x['down']))] for x in F['parts']]
        rows += [[f"**{core['period']['id']} projection**", f"**{E(m0(F['up']))}**", f"**{E(m0(F['down']))}**"], ['Target', E(m0(F['target'])), E(m0(F['target']))],
                 ['Percent of target', f"{F['pctUp'] * 100:.0f}%", f"{F['pctDown'] * 100:.0f}%"], ['Against target', E(gap(F['up'])), E(gap(F['down']))],
                 ['Projected commission', E(m0(F['commUp'])), E(m0(F['commDown']))]]
        o.append(self.sec('Low and high', table(['', 'Upside (high)', 'Downside (low)'], rows, (1, 2)), up))
        if bk:
            o.append(self.sec('VERSAJET and CENTRIO', '\n'.join(f"**{E(r[0])}:** {E(' '.join(r[1:]))} upside (downside)  " for r in bk['rows']), up))
        A = sorted(core['accounts'], key=lambda a: -a['up'])
        on = [a for a in A if a['up'] or a['sold']]
        body = table(['Account', 'Cases', 'Booked', 'Still to come, upside', 'Still to come, downside', 'Upside', 'Downside'],
                     [[E(a['short']), str(a['cases']), E(m0(a['sold'])), E(m0(a['projUp'])), E(m0(a['projDown'])), f"**{E(m0(a['up']))}**", E(m0(a['down']))] for a in on] +
                     [['**Total**', str(sum(a['cases'] for a in on)), f"**{E(m0(sum(a['sold'] for a in on)))}**", f"**{E(m0(sum(a['projUp'] for a in on)))}**", f"**{E(m0(sum(a['projDown'] for a in on)))}**",
                       f"**{E(m0(sum(a['up'] for a in on)))}**", f"**{E(m0(sum(a['down'] for a in on)))}**"]], range(1, 7))
        o.append(self.sec('Projected by account', body + ('\n' + E(' '.join(p['acct']['foot'])) + '\n' if p['acct']['foot'] else ''), up))
        g = p['swing']
        o.append(self.sec('Biggest swings', E(low(' · '.join(g['head']))) + '\n\n' + table(['Who', 'Graft', 'Account', 'Swing', 'Low to high'], [[E(r[0]), E(r[1]), E(r[4] if len(r) > 4 else ''), E(r[2]), E(r[3])] for r in g['rows']], (3, 4)), up))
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
        up = 'Year'
        o = ['## Year\n', self.pic('year', lambda c: draw.rng(c0, ['bl', 'mid', 'HATCH'], 'Year', 480, c), f"2026 tissue: {c0['big']}. {c0['sub']} {c0['chip']}. " + ' '.join(f"{low(k['k'])} {k['v']} ({k['s']})." for k in c0['cells']), '2026 against target', 410, True)]
        o += [self.pic('year-buckets', lambda c, k=k: draw.bucket(k, 'VERSAJET and CENTRIO', 480, c), ' '.join(f"{r[0]} {' '.join(r[1:])}." for r in k['rows']), '2026 against target', 410) + '<br>' for k in y['cards'] if k['id'] == 'ybkt']
        o.append(self.pic('months', lambda c: draw.months(y, c), 'Month by month: ' + y['months'][-1]['a'] + ', ' + y['months'][-1]['b'], 'Month by month', 410))
        if y.get('qtr'):       # its own card, because the table below runs off a phone's screen before the last columns
            o.append('<br clear="all">\n' + self.pic('quarters', lambda c: draw.quarters(y['qtr'], c), 'By quarter. ' + ' '.join(f"{q['lab']}: " + ' '.join(f"{r[0]} {r[1]} of {r[2]}, {r[3]}, to 100% {r[4]}, to 105% {r[5]}." for r in q['rows']) for q in y['qtr']['t']), 'By quarter', 410))
        o.append('<br clear="all">\n')
        rows = [[f"In SFDC as of {md(Y['sfdcAsOf'])}", E(m0(Y['sfdcYtd']))], ['Submitted, not in SFDC yet', E(m0(Y['submitted']))], ['**Year to date**', f"**{E(m0(Y['ytd']))}**"],
                ['Year target', E(m0(Y['target']))], ['Left to target', E(m0(Y['remaining']))], ['Booked, not submitted yet', E(m0(Y['booked']))], ['Projected finish, upside', E(f"{m0(Y['projYtdUp'])} · {Y['projPctUp'] * 100:.0f}%")],
                ['Projected finish, downside', E(f"{m0(Y['projYtdDown'])} · {Y['projPctDown'] * 100:.0f}%")]]
        for k in y['cards']:
            if k['id'] == 'ybkt':
                rows += [[E(r[0]), E(' '.join(r[1:]))] for r in k['rows']]
        o.append(self.sec('2026 against target', table(['2026, tissue', ''], rows, (1,)), up))
        comm = self.a['sheets']['comm']['text'][1]
        P, pay = [], core['periods']
        for r, d in zip(y['pay']['rows'], pay):
            cur = r.get('cur')
            P.append([f"**{E(d['p'])}**", E(d['dates']), E(r['l'][1]), E(m2(d['commission'])) if not cur else
                      E(comm + ' so far')])
        o.append(self.sec('Payouts', table(['Period', 'Dates', 'Payout', 'Commission'], P, (3,)) + '\n' + E(' '.join(y['pay']['foot'])) + '\n', up))
        ms = []
        for i, (m, v) in enumerate(zip(core['months'], y['months'])):
            ms.append([f'P{i + 1}', E(m['m']), E(m0(m['sales'])), E(m0(m['target'])), f"{int(m['pct'] * 100 + .5)}%",
                       E(v['b'].split(' · ', 1)[1])])
        if y.get('qtr'):       # AJ 12/29: "Add quarterly breakdowns for me in GitHub and app"
            o.append(self.sec('By quarter', '\n'.join(f"**{E(q['lab'])}**\n\n" + table(['Quarter', 'Sales', 'Target', 'Percent', 'Left to 100%', 'Left to 105%'], [[f'**{E(x)}**' if r[0] == 'Year' else E(x) for x in r] for r in q['rows']], range(1, 6)) for q in y['qtr']['t'])
                              + f"\n{E(y['qtr']['note'])}. Q1 is P1 to P3, Q2 P4 to P6, Q3 P7 to P9, Q4 P10 to P12.\n", up))
        o.append(self.sec('Month by month', table(['Period', 'Month', 'Sales', 'Target', 'Percent', 'Against target'], ms, (2, 3, 4)), up))
        rows = []
        for r in y['acct']['rows']:
            n = r['l'][2].split(' → ')
            rows.append([E(r['l'][0]), E(r['l'][1])] + [E(x) for x in n[0].split(' · ')] + [E(n[1]) if len(n) > 1 else '—'])
        ps = y['acct']['text'][1].split(' · ')
        o.append(fold('Accounts since P10', table(['Account', 'Total'] + [E(x) for x in ps] + [f'{E(ps[-1])} projected'], rows, range(1, 6))))
        o.append(self.sec('Products by period', self.pic('mix', lambda c: draw.mix(y['prod'], c), 'Mix by period: ' + ', '.join(' '.join(s['l']) for s in y['prod']['stk']), 'Products by period') + '\n\n' + self.tb(y['prod']['table']), up))
        return '\n'.join(o)

    def page(self):
        n = dt.datetime.fromisoformat(self.a['now'])
        hr = f"{WD[n.weekday()]} {n.month}/{n.day}, {n.hour % 12 or 12}:{n.minute:02d} {'AM' if n.hour < 12 else 'PM'} CT"
        si = self.a['home']['top'].split(' · ')
        secs = [self.home(), self.pos(), self.projections(), self.year()]
        return '\n'.join(['<!-- Generated by tools/sales_page/build.py from Chi West. Edits here are overwritten at the next update: change the script instead. -->\n',
                          '# Chi West Sales & POs\n', f"**Last updated {hr}** · {si[1]} · {si[2].lower()} · every number checked against Chi West\n",
                          f"[Home sales](#home-sales) · [{self.top}](#{slug(self.top)}) · [Projections](#projections) · [Year](#year)\n", *secs])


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
    home, rest = t.split('\n## Cases (', 1)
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
        m = re.search(r'### ' + title + r'\n\n\*\*(\d+) · (\S+?)\*\*', pos)
        if L or title != 'PO in, not ready yet':
            sec = pos[m.end():].split('\n### ')[0].split('<details')[0].split('#### VERSAJET')[0]
            P = [ln for ln in sec.splitlines() if re.match(r'\| \d+/\d+', ln)]
            same(f'POs: {title}, rows on the page', len(P), int(m[1]), True)
            same(f'POs: {title}, prices add up', round(sum(money(ln) or 0 for ln in P), 2), money(m[2]), True)
            for c in L:
                raw = next((x for x in json.load(open(os.path.join(cw, 'data', 'cases.json')))['cases'] if x['id'] == c['id']), None)
                ln = [x for x in P if f"/{c['page']}) | {c['po']} |" in x and md(c['date']) in x]
                if not ln or not all(x in ln[0] for x in c['lots']) or (raw and (raw['po'] != c['po'] or raw['price'] != c['price'] or raw['lots'] != c['lots'])):
                    bad.append(f"POs: the row for {c['ini']} {md(c['date'])} (PO {c['po']}) does not match Chi West")
    # every case of the period is listed once, with a page of its own, and carries the tracker's PO, price and lots
    every = {c['id']: c for c in json.load(open(os.path.join(cw, 'data', 'cases.json')))['cases']}
    listed = {c['id']: c for k in ('ready', 'chk', 'wait', 'sub', 'done', 'stk', 'vj') for c in g[k]}
    period = [c for c in every.values() if c['period'] == core['period']['id']]
    miss = [c['id'] for c in period if c['id'] not in listed]
    if miss:
        bad.append('Cases: not on the page: ' + ', '.join(miss))
    same('Cases: every case of the period, count', len([c for c in listed.values() if c['cur'] and c['id'] in every]), len(period), True)
    same('Cases: every tissue case of the period adds up to Booked', sum(c['price'] for c in listed.values() if c['cur'] and not c['vj'] and c['st'] != 'stock'), core['sales']['total'] if not waiting else N['sales']['booked'], not waiting)
    links = set(re.findall(r'\]\((' + CASES + r'/[^)]+)\)', text))
    if links != set(b.info) or len(b.info) != len(listed):
        bad.append(f'Cases: {len(listed)} cases, {len(links)} linked, {len(b.info)} case pages')
    for c in listed.values():
        r, pg = every.get(c['id']), plain(b.info.get(f"{CASES}/{c['page']}", ''))
        if r and not waiting and ((r['po'] or '') != c['po'] or (r['price'] or 0) != c['price'] or r['lots'] != c['lots']):
            bad.append(f"Cases: {c['ini']} {md(c['date'])} {c['acct']} differs from Chi West's data")
        raw = b.info.get(f"{CASES}/{c['page']}", '')
        if re.findall(r'```\n(.*)\n```', raw) != c['lots'] + ([c['po']] if c['po'] else []):
            bad.append(f"Cases: the copy buttons for {c['ini']} {md(c['date'])} {c['acct']} do not hold its lots and PO")
        if (c['price'] and m2(c['price']) not in pg) or (c['po'] and c['po'] not in pg) or not all(x in pg for x in c['lots']):
            bad.append(f"Cases: the page for {c['ini']} {md(c['date'])} {c['acct']} is missing its price, PO or lot")
    same('Projections: upside', row(proj, core['period']['id'] + ' projection', 1), F['up'])
    same('Projections: downside', row(proj, core['period']['id'] + ' projection', 2), F['down'])
    same('Projections: parts add to the upside', F['current'] + sum(x['up'] for x in F['parts']), F['up'], True)
    same('Projections: parts add to the downside', F['current'] + sum(x['down'] for x in F['parts']), F['down'], True)
    same('Projections: accounts add to the upside', row(proj, 'Total', 5), F['up'])
    same('Projections: accounts add to the downside', row(proj, 'Total', 6), F['down'])
    same('Year: year to date', row(yr, 'Year to date'), Y['sfdcYtd'] + sum(c['price'] for c in g['sub']))
    ms = [x for x in yr.split('\n### Month by month')[1].split('\n###')[0].splitlines() if x.startswith('| P')][1:]
    same(f"Year: {core['period']['id']} in month by month is Home's In SFDC + submitted", money(ms[-1]), sf + sb)
    got, want = sum(money(x) for x in ms), Y['sfdcYtd'] + sb       # each month is shown in whole dollars, so up to $8 of rounding
    same('Year: the months add up to the year to date', want if abs(got - want) <= 8 else got, want, True)
    same('Year: accounts add up to the same', sum(r['now'] for r in a['year']['acct']['rows']), sf + sb, True)
    same('Year: products add up to the same', sum(a['year']['prod']['now'].values()), sf + sb, True)
    same('Year: projected, upside', row(yr, 'Projected finish, upside'), Y['projYtdUp'])
    same('Year: projected, downside', row(yr, 'Projected finish, downside'), Y['projYtdDown'])
    for d in core['periods'][:-1]:
        same(f"Year: {d['p']} payout", row(yr, d['p']), d['commission'], True)
    same(f"Year: {core['period']['id']} commission so far is Home's", row(yr, core['period']['id']), (sf + sb) * N['comm']['rate'], True)
    # quarters: the page's rows against the months, the VERSAJET rows, CENTRIO by period and the year targets
    quarters = []
    if a['year'].get('qtr'):
        cur, ce = int(core['period']['id'][1:]), Y.get('centrio') or {}
        vj = lambda p: sum(c['price'] or 0 for c in every.values() if str(c['prod']).upper().startswith('VERSA') and c['status'] in ('insfdc', 'submitted') and c['period'] == p)
        parts = yr.split('\n### By quarter')[1].split('\n###')[0].split('\n**')[1:]
        ctT, vjT = F['ct']['target'], F['vj']['target']
        # each section's sales in a period and full-year target; a quarter of the CENTRIO and VERSAJET targets is a fourth (AJ 12/29)
        T = lambda p: sf + sb if p == cur else core['months'][p - 1]['sales']
        B = [('Tissue', T, Y['target'], 0), ('CENTRIO', lambda p: ce.get(f'P{p}', 0), ctT, ctT), ('VERSAJET', lambda p: vj(f'P{p}'), vjT, vjT),
             ('Total Combined', lambda p: T(p) + ce.get(f'P{p}', 0) + vj(f'P{p}'), Y['target'] + ctT + vjT, ctT + vjT)]
        B = B if ce else B[:1]
        if [x.split('**')[0] for x in parts] != [f'{b[0]}' for b in B]:
            bad.append(f"Year: the quarter sections on the page are {[x.split('**')[0] for x in parts]}")
        for part, (nm, sales, full, even) in zip(parts, B):
            for q in [*range(1, (cur - 1) // 3 + 2), 0]:       # 0 = the full-year row (AJ 12/30)
                P = range(3 * q - 2, 3 * q + 1) if q else range(1, 13)
                r = f'Q{q}' if q else 'Year'
                s = sum(sales(p) for p in P if p <= cur)
                tg = full if not q else even / 4 + (sum(core['months'][p - 1]['target'] for p in P) if nm in ('Tissue', 'Total Combined') else 0)
                lab = f'Year: {r} {nm}'
                same(lab, row(part, r, 1), s)
                same(lab + ' target', row(part, r, 2), tg)
                for i, m in ((4, 1), (5, 1.05)):
                    same(f'{lab}, left to {m * 100:.0f}%', row(part, r, i) or 0, max(0, tg * m - s))
                quarters += [s, tg, max(0, tg - s), max(0, tg * 1.05 - s), f'{s / tg * 100:.1f}%', '105%', '100%']
    for h in re.findall(r'\]\(#([^)]+)\)|href="#([^"]+)"', text):     # every figure and jump link has somewhere to land, once
        n = sum(slug(x) == (h[0] or h[1]) for x in re.findall(r'^#+ (.+)$', t, re.M))
        if n != 1:
            bad.append(f'the link to #{h[0] or h[1]} finds {n} headings')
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
    ok |= {v for v in quarters if isinstance(v, str)}
    for v in sums + [v for v in quarters if not isinstance(v, str)]:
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
    try:
        b = Build(app, repo, x.live, cw)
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
    # GitHub can serve the page before this one for some minutes after a merge, so the pictures that page names stay until the next update
    old = os.path.join(repo, PAGE)
    last = set(re.findall(PICS + r'/[^"\s]+\.svg', open(old, encoding='utf-8').read())) if os.path.exists(old) else set()
    for f in glob.glob(os.path.join(repo, PICS, '*.svg')):     # only this script's own pictures
        if os.path.relpath(f, repo) not in b.pics and os.path.relpath(f, repo) not in last:
            os.remove(f)
    os.makedirs(os.path.join(repo, CASES), exist_ok=True)
    for f in glob.glob(os.path.join(repo, CASES, '*.md')):     # the same for its case pages; case sheets are never touched
        if os.path.relpath(f, repo) not in b.info:
            os.remove(f)
    for f, s in b.info.items():
        open(os.path.join(repo, f), 'w', encoding='utf-8').write(s)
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
