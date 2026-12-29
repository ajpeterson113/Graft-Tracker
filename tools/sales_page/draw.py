"""SVG pictures for the Chi West Sales & POs page, in the app's colors. Text is drawn as outlines (glyphs.json, made from the
fonts in tools/site/fonts) because a picture on GitHub can't load a font. Every string drawn is also kept in data-t, so the
page's number check can read the pictures too. Nothing is worked out here except where a bar or an arc ends."""
import html
import json
import math
import os
import re

G = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'glyphs.json'), encoding='utf-8'))
FONT = {'d5': 'BarlowSC-500', 'd6': 'BarlowSC-600', 'd7': 'BarlowSC-700', 'b4': 'SourceSans3-400', 'b6': 'SourceSans3-600', 'b7': 'SourceSans3-700'}
LIGHT = dict(bg='#EEF1F4', surface='#FFFFFF', sunk='#F5F7F9', ink='#1F2933', mu='#5D6976', mu2='#8793A0', rule='#DFE4EA', orr='#E9963E',
             orink='#A95E17', orsoft='#FCEBD9', bl='#3F7097', blsoft='#E3ECF3', blmid='#9DB9CF', tl='#4E9A94', good='#2E7D52', goodsoft='#E2F1E8',
             bad='#B03A2E', badsoft='#F8E3E0', mid='#8FB0CB', track='#E6EAEE', wait='#8793A0')
DARK = dict(bg='#13191F', surface='#1B232B', sunk='#171E25', ink='#E8EDF2', mu='#A5AFBA', mu2='#76818D', rule='#2A343F', orr='#F0A458',
            orink='#F7C993', orsoft='#3A2A18', bl='#6E9FC6', blsoft='#1F2F3D', blmid='#3F5F7A', tl='#6DB8B1', good='#5FB37F', goodsoft='#1B3326',
            bad='#E27A6B', badsoft='#3C1F1C', mid='#47708F', track='#26303A', wait='#5F6B78')
STAGE = {'needspo': None, 'check': '#B5544A', 'ready': '#D9822B', 'submitted': '#5E8FB5', 'insfdc': '#3F7097'}


def width(s, font, size):
    f = G[FONT[font]]
    return sum(f['g'].get(c, f['g']['?'])[0] for c in s) * size / f['em']


class Svg:
    def __init__(self, w, h, title, c):
        self.w, self.h, self.title, self.c, self.o, self.used = w, h, title, c, [], {}

    def rect(self, x, y, w, h, fill, r=0, stroke=None):
        if w > 0 and h > 0:
            self.o.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" rx="{r}" fill="{fill}"' + (f' stroke="{stroke}"' if stroke else '') + '/>')

    def card(self, x, y, w, h):
        self.rect(x + .5, y + .5, w - 1, h - 1, self.c['surface'], 14, self.c['rule'])

    def line(self, x1, y1, x2, y2, col, w=1, extra=''):
        self.o.append(f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" stroke="{col}" stroke-width="{w}" {extra}/>')

    def path(self, d, fill='none', stroke=None, w=1, extra=''):
        self.o.append(f'<path d="{d}" fill="{fill}"' + (f' stroke="{stroke}" stroke-width="{w}"' if stroke else '') + f' {extra}/>')

    def text(self, x, y, s, font, size, col, anchor='l', track=0, fit=None):
        s = str(s)
        while fit and size > 7 and width(s, font, size) + track * len(s) > fit:
            size -= .5
        up = {'▲': 'M80 0 L520 0 L300 420Z', '▼': 'M80 420 L520 420 L300 0Z'}
        f = G[FONT[font]]
        k = size / f['em']
        w = sum(600 if c in up else f['g'].get(c, f['g']['?'])[0] for c in s) * k + track * len(s)
        cx = x - (w if anchor == 'r' else w / 2 if anchor == 'm' else 0)
        self.o.append(f'<g data-t="{html.escape(s)}" fill="{col}">')
        for c in s:
            adv, d = (600, up[c]) if c in up else f['g'].get(c, f['g']['?'])
            if d:
                i = self.used.setdefault((font, c), (f'{font}{len(self.used)}', d))[0]
                self.o.append(f'<use href="#{i}" transform="translate({cx:.2f} {y:.2f}) scale({k:.5f} {-k:.5f})"/>')
            cx += adv * k + track
        self.o.append('</g>')
        return w

    def label(self, x, y, s, col=None, anchor='l', size=12):
        return self.text(x, y, s.upper(), 'd7', size, col or self.c['mu'], anchor, .7)

    def out(self):
        defs = ''.join(f'<path id="{i}" d="{d}"/>' for i, d in self.used.values())
        return (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {self.w} {self.h}" width="{self.w}" height="{self.h}" role="img"><title>{html.escape(self.title)}</title>'
                f'<defs>{defs}<pattern id="ht" width="6" height="6" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><rect width="6" height="6" fill="{self.c["orsoft"]}"/>'
                f'<rect width="3" height="6" fill="{self.c["orr"]}"/></pattern></defs>' + ''.join(self.o) + '</svg>\n')


def pct(s):
    return float(str(s).rstrip('%') or 0) / 100


def home(h, c):
    s = Svg(980, 372, 'Home', c)
    s.card(0, 0, 372, 372)
    g = h['geo']
    T = g['target'] or 1
    sf, su, rd = g['inS'] / T * 100, (g['inS'] + g['sub']) / T * 100, (g['inS'] + g['sub'] + g['po']) / T * 100
    dn, up, day = g['dn'] / T * 100, g['up'] / T * 100, g['day'] * 100
    band = any(x.startswith('Projected') for x in h['legend'])
    mx = max(120, math.ceil((max(up, rd) + 5) / 10) * 10)          # the app's own scale for its gauge
    cx, cy, r = 186, 214, 140

    def pt(p, rr=r):
        a = math.pi * (1 - max(0, min(mx, p)) / mx)
        return cx + rr * math.cos(a), cy - rr * math.sin(a)

    def arc(a, b, col, w, extra=''):
        a, b = max(0, min(mx, a)), max(0, min(mx, b))
        if b - a >= .05:
            (x1, y1), (x2, y2) = pt(a), pt(b)
            s.path(f'M{x1:.1f} {y1:.1f} A{r} {r} 0 0 1 {x2:.1f} {y2:.1f}', stroke=col, w=w, extra=extra)
    s.label(186, 30, h['top'], anchor='m')
    arc(0, mx, c['track'], 26)
    if band:
        arc(dn, up, c['orsoft'], 26)
        arc(dn, up, c['orr'], 2, 'stroke-dasharray="5 4"')
    arc(0, sf, c['bl'], 26)
    arc(sf, su, c['mid'], 26)
    arc(su, rd, c['orr'], 26)
    for p, col, lab in ((100, c['ink'], 'TARGET'), (day, c['good'], '' if abs(day - 100) < 14 else 'TODAY')):
        (x1, y1), (x2, y2), (lx, ly) = pt(p, r - 18), pt(p, r + 18), pt(p, r + 31)
        s.line(x1, y1, x2, y2, col, 3, 'stroke-linecap="round"')
        if lab:
            s.text(max(26, min(342, lx)), ly, lab, 'b7', 11, col, 'm')
    s.text(186, 176, h['num'], 'd7', 46, c['ink'], 'm')
    s.text(186, 199, h['sub'][0], 'b4', 15, c['mu'], 'm')
    s.text(186, 217, h['sub'][1], 'b4', 15, c['mu'], 'm')
    a = h['ahead'].replace(' ›', '')
    w = width(a.replace('▲', 'M').replace('▼', 'M'), 'b7', 14) + 26
    s.rect(186 - w / 2, 240, w, 28, c['badsoft'] if h['behind'] else c['goodsoft'], 14)
    s.text(186, 259, a, 'b7', 14, c['bad'] if h['behind'] else c['good'], 'm')
    cols = [c['bl'], c['mid'], c['orr'], None]
    rows = [h['legend'][:3], h['legend'][3:]]
    y = 298
    for ri, L in enumerate(rows):
        tot = sum(width(t, 'b4', 13) + 32 for t in L)
        x = 186 - tot / 2 + 6
        for i, t in enumerate(L):
            k = cols[ri * 3 + i]
            s.rect(x, y - 10, 11, 11, k or c['orsoft'], 3, None if k else c['orr'])
            x += 16 + s.text(x + 16, y, t, 'b4', 13, c['mu']) + 16
        y += 24
    # the four buttons
    for i, (lab, val) in enumerate(h['stats']):
        x = 388 + i * 150
        s.card(x, 0, 142, 92)
        s.label(x + 14, 32, lab.replace(' ›', ''), c['orink'], size=13)
        s.text(x + 14, 68, val, 'd7', 29, c['ink'], fit=116)
    # the pipeline
    s.card(388, 108, 592, 146)
    P = h['pipe']
    n, x0, W, tip = len(P), 402, 564, 15
    step = (W - tip) / n
    for i, b in enumerate(P):
        x, x2, y1, y2 = x0 + i * step, x0 + (i + 1) * step - 3, 124, 238
        ym = (y1 + y2) / 2
        s.path(f'M{x:.1f} {y1} L{x2:.1f} {y1} L{x2 + tip:.1f} {ym} L{x2:.1f} {y2} L{x:.1f} {y2}' + (f' L{x + tip:.1f} {ym}' if i else '') + 'Z', STAGE[b['k']] or c['wait'])
        tx = x + (24 if i else 14)
        s.text(tx, 164, b['n'], 'd7', 32, '#FFFFFF')
        w = b['lab'].split(' ')
        two = [' '.join(w[:-1]), w[-1]] if len(w) > 1 and b['k'] != 'insfdc' else [b['lab']]
        for j, t in enumerate(two):
            s.text(tx, 184 + j * 13, t, 'b7', 11.5, '#FFFFFF', track=.2)
        s.text(tx, 224, b['d'], 'b6', 15, '#FFFFFF', fit=step - 28)
    # accounts: last 4 weeks against the 4 before
    s.card(388, 270, 592, 102)
    s.label(402, 292, 'Accounts')
    s.text(966, 292, '6 weeks · last 4 vs prior 4', 'b4', 12.5, c['mu'], 'r')
    for i, a in enumerate([a for a in h['accts']][:6]):
        x, y = 402 + (i % 3) * 190, 308 + (i // 3) * 32
        s.text(x, y + 14, a['n'], 'd6', 14.5, c['ink'], fit=94)
        for j, v in enumerate(a['bars']):
            bh = max(2, v / 100 * 20)
            s.rect(x + 98 + j * 6, y + 17 - bh, 4.6, bh, c['orr'] if j == 5 else c['blmid'], 1)
        s.text(x + 178, y + 14, a['d'], 'b7', 12.5, c['good'] if a['cls'].endswith('up') else c['bad'] if a['cls'].endswith('dn') else c['mu'], 'r')
    return s


def strip(cells, c):
    """count big, label, dollars: the app's 'N ready to submit' line, side by side"""
    s = Svg(980, 92, 'POs', c)
    w = (980 - 12 * (len(cells) - 1)) / len(cells)
    for i, (n, lab, usd, col) in enumerate(cells):
        x = i * (w + 12)
        s.card(x, 0, w, 92)
        nw = s.text(x + 18, 62, n, 'd7', 48, c[col])
        s.text(x + 30 + nw, 42, lab, 'd6', 18, c['ink'], fit=w - nw - 44)
        s.text(x + 30 + nw, 64, usd, 'b4', 15, c['mu'])
    return s


FILL = {'s-bk': 'bl', 's-mid': 'mid', 's-dn': 'orr', 's-up': 'HATCH'}


def rangecard(s, d, x, w, c, dots):
    s.card(x, 0, w, 330)
    s.label(x + 18, 30, d['rows'][0][0])
    if d['chip']:
        cw = width(d['chip'], 'b7', 12.5) + 18
        s.rect(x + w - 18 - cw, 15, cw, 22, c['sunk'], 7)
        s.text(x + w - 18 - cw / 2, 30, d['chip'], 'b7', 12.5, c['mu'], 'm')
    s.text(x + 18, 72, d['big'], 'd7', 36, c['ink'], fit=w - 36)
    s.text(x + 18, 96, d['sub'], 'b4', 15, c['mu'], fit=w - 36)
    bx, bw, by = x + 18, w - 36, 126
    s.rect(bx, by, bw, 22, c['track'], 6)
    q = bx
    for k, v in d['bar']:
        L = bw * pct(v)
        L = min(L, bx + bw - q)
        s.rect(q, by, L, 22, 'url(#ht)' if FILL[k] == 'HATCH' else c[FILL[k]], 0)
        q += max(0, L)
    if d['tick']:
        tx = bx + bw * pct(d['tick'][1])
        s.line(tx, by - 6, tx, by + 28, c['ink'], 2.5)
        tw = width(d['tick'][0], 'b7', 12.5)
        s.text(max(bx + tw / 2, min(bx + bw - tw / 2, tx)), by - 10, d['tick'][0], 'b7', 12.5, c['ink'], 'm')
    top, rest = d['cells'][:3], d['cells'][3:]
    for row, y in ((top, 178), (rest, 260)):
        cwid = bw / len(row)
        for i, k in enumerate(row):
            kx = bx + i * cwid
            if row is top:
                s.rect(kx, y - 9, 10, 10, 'url(#ht)' if dots[i] == 'HATCH' else c[dots[i]], 3)
            s.label(kx + (15 if row is top else 0), y, k['k'], size=11.5)
            s.text(kx, y + 25, k['v'], 'd7', 23, c['bad'] if k['c'] == 'bad' and k['k'].startswith('LIKELY') else c['ink'], fit=cwid - 8)
            s.text(kx, y + 44, k['s'], 'b4', 13.5, c[k['c']] if k['c'] else c['mu'], fit=cwid - 8)
    s.line(bx, 236, bx + bw, 236, c['rule'], 1, 'stroke-dasharray="4 3"')


def lines(s, d, x, y, w, c):
    s.card(x, y, w, 16 + 26 * len(d['rows']))
    for i, (a, b) in enumerate((r[0], ' '.join(r[1:])) for r in d['rows']):
        s.label(x + 18, y + 27 + i * 26, a)
        s.text(x + w - 18, y + 28 + i * 26, b, 'b6', 15, c['ink'], 'r')
    return y + 16 + 26 * len(d['rows'])


def proj(p, c):
    s = Svg(980, 330, 'Projections', c)
    C = p['cards']
    rangecard(s, C[0], 0, 560, c, ['bl', 'orr', 'HATCH'])
    y = 0
    b = [k for k in C if k['id'] == 'bktcard']
    if b:
        y = lines(s, b[0], 576, 0, 404, c) + 14
    m = [k for k in C if k['mv']]
    if m:
        m = m[0]
        s.card(576, y, 404, 330 - y)
        s.label(594, y + 30, m['rows'][0][0])
        s.text(962, y + 30, re.sub(r'LOW TO HIGH', 'low to high', m['rows'][0][1]), 'b6', 13.5, c['mu'], 'r')
        tot, q, col = sum(max(0, v) for v, _ in m['mv']) or 1, 594, ['orr', 'bl', 'tl', 'mu2']
        s.rect(594, y + 46, 368, 16, c['track'], 5)
        for i, (v, _) in enumerate(m['mv']):
            L = 368 * max(0, v) / tot
            s.rect(q, y + 46, max(0, L - 2), 16, c[col[i % 4]], 3)
            q += L
        cw = 184
        for i, k in enumerate(m['cells']):
            kx, ky = 594 + (i % 2) * cw, y + 94 + (i // 2) * 60
            s.rect(kx, ky - 9, 10, 10, c[col[i % 4]], 3)
            s.text(kx + 15, ky, k['k'], 'b6', 14, c['mu'])
            s.text(kx, ky + 26, k['v'].replace('+−', '−'), 'd7', 23, c['ink'])
    return s


def year(yv, c):
    s = Svg(980, 420, 'Year', c)
    C = yv['cards']
    rangecard(s, C[0], 0, 480, c, ['bl', 'mid', 'HATCH'])
    b = [k for k in C if k['id'] == 'ybkt']
    if b:
        lines(s, b[0], 0, 346, 480, c)
    s.card(496, 0, 484, 420)
    s.label(514, 30, 'Month by month')
    M = yv['months']
    s.text(514, 60, M[-1]['a'], 'd7', 23, c['ink'], fit=448)
    s.text(514, 82, M[-1]['b'], 'b4', 14.5, c['mu'], fit=448)
    base, H, cw = 350, 240, 448 / len(M)
    kind = {'c-hit': c['bl'], 'c-miss': c['mid'], 'c-pend': c['blsoft'], 'c-proj': 'url(#ht)', 'c-hi': c['orsoft'], 'c-cur': c['orr']}
    for i, m in enumerate(M):
        x, y = 514 + i * cw, base
        for k, v in reversed(m['bars']):
            L = H * pct(v)
            y -= L
            s.rect(x + 3, y, cw - 6, L, kind[k], 2)
        ty = base - H * pct(m['t'])
        s.line(x, ty, x + cw, ty, c['ink'], 2)
        s.text(x + cw / 2, base + 17, f'P{i + 1}', 'b6', 12, c['mu'], 'm')
    s.line(514, base, 962, base, c['rule'])
    x = 514
    for t, k in (('hit target', c['bl']), ('missed', c['mid']), ('so far', c['orr']), ('projected low', 'url(#ht)'), ('high', c['orsoft'])):
        s.rect(x, 388, 11, 11, k, 3)
        x += 15 + s.text(x + 15, 398, t, 'b4', 13, c['mu']) + 13
    s.line(x, 394, x + 14, 394, c['ink'], 2)
    s.text(x + 18, 398, 'target', 'b4', 13, c['mu'])
    return s


def mix(prod, c):
    s = Svg(980, 34 + 34 * len(prod['stk']) + 14, 'Mix by period', c)
    s.card(0, 0, 980, s.h)
    x = 90
    for t, k in zip([r[0][0] for r in prod['table'][1:]], ('bl', 'orr', 'tl')):
        s.rect(x, 13, 11, 11, c[k], 3)
        x += 16 + s.text(x + 16, 23, t, 'b6', 13, c['mu']) + 18
    for i, r in enumerate(prod['stk']):
        y = 38 + i * 34
        s.text(18, y + 17, r['l'][0], 'd7', 17, c['ink'])
        W, q = 790 * pct(r['w']), 90
        for v, k in zip(r['seg'], ('bl', 'orr', 'tl')):
            s.rect(q, y, max(0, W * pct(v) - 2), 22, c[k], 3)
            q += W * pct(v)
        s.text(q + 8, y + 17, r['l'][-1], 'd6', 16, c['ink'])
    return s
