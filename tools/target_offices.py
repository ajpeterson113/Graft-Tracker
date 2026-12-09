#!/usr/bin/env python3
"""Office addresses for the targets (AJ 12/9): "For targets, create an easy way for me to locate office addresses. If
they're listed at multiple locations and are known to be at certain locations on specific weekdays allow me to easily
find where they're at during the week."

tools/chiwest_sync.py calls offices() for every target and sends the result as `locs` in Chi West data/targets:
  locs = [{"n": office or practice name ("" when none), "a": street address with suite and town, "p": phone,
           "days": {"1": "PM", "2": "", "3": "9-4"}}]      # days only when known; 1 = Monday ... 6 = Saturday,
                                                             # the value is the time of day ("" = all day / not known)
A target can also carry `locNote` (one line: what is not known and who to ask).

Where it comes from:
  1. tools/target_offices.json, by target id: offices and weekdays read by research (Zocdoc / Healthgrades / the
     practice's scheduler, AJ's own screenshots, what an office told him). An entry there replaces the parsed list.
     {"<target id>": {"locs": [...], "note": "...", "at": "2026-12-04", "src": "where the days came from"}}
     Research adds or corrects an entry whenever it finds clinic days by office (rule in .claude/CLAUDE.md).
     Never guess a weekday: a day goes in only when a source showed it, and `note` says how firm it is.
  2. Otherwise the target's "Office(s)" text is split into its addresses (parse()). No weekdays come from parsing.

Usage (check what the parser makes of the workbook):  python3 -I tools/target_offices.py Chi_West_Surgeon_Targets.xlsx
"""
import json, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
STREET = (r'(?:Rd|Road|Ave|Avenue|St|Street|Dr|Drive|Blvd|Boulevard|Ln|Lane|Hwy|Highway|Pkwy|Parkway|Ct|Court|Cir|Circle|Way|'
          r'Plz|Plaza|Pl|Place|Ter|Terrace|Trl|Trail|Tpke|Sq)')
ADDR = re.compile(r'\b\d{1,5}[NSEW]?\d{0,3}\s+(?:[NSEW]\.?\s+)?(?:[A-Z0-9][\w\'’.\-]*\s+){1,4}?' + STREET + r'\b\.?')
PHONE = re.compile(r'\(?\b\d{3}\)?[\s.\-]\d{3}[\s.\-]\d{4}\b')
STOP = re.compile(r'\s+[—–]\s+|\s+-\s+|;|,?\s*\(?\b(?:phone|fax|hours|tel)\b|\s*\(?\d{3}\)?[\s.\-]\d{3}[\s.\-]\d{4}|\s*\((?!Bldg|Building|Suite|Ste)|\s+and/or\s+|\s+and\s+|\s+\+\s+|\s+or\s+(?=\d)|\.\s+[A-Z]')


def _phone(seg):
    """First phone number in the text that is not a fax."""
    for m in PHONE.finditer(seg):
        if not re.search(r'fax\s*:?\s*\(?$', seg[max(0, m.start() - 8):m.start()], re.I):
            d = re.sub(r'\D', '', m.group(0))
            return f'{d[:3]}-{d[3:6]}-{d[6:]}'
    return ''


def parse(text, phone=''):
    """Split an "Office(s)" text into [{n, a, p}]. Text with no street address in it gives []."""
    text = re.sub(r'\s+', ' ', str(text or '')).replace('…', '').strip()
    if not text:
        return []
    locs = []
    for seg in re.split(r';\s*', text):
        ms = list(ADDR.finditer(seg))
        if not ms:
            p = _phone(seg)
            if p and locs and not locs[-1]['p']:
                locs[-1]['p'] = p
            continue
        for i, m in enumerate(ms):
            end = ms[i + 1].start() if i + 1 < len(ms) else len(seg)
            rest = seg[m.end():end]
            cut = STOP.search(rest)
            tail = rest[:cut.start()] if cut else rest
            addr = (m.group(0) + tail).strip(' ,.-–—(/')
            addr = re.sub(r',?\s*IL\b\.?\s*(\d{5})?(-?\d{4})?\s*$', '', addr).strip(' ,')
            addr = re.sub(r'\s+(and|or|also)$', '', addr).strip(' ,')
            name = ''
            if i == 0:
                name = re.sub(r'^(NOW|NPI|Claims|Unconfirmed|Also|also)\b:?\s*', '', seg[:m.start()]).strip(' ,:–—-(')
                if len(name) < 4 or len(name) > 70 or PHONE.search(name) or '(' in name or '/' in name[-2:]:
                    name = ''
            p = _phone(seg[m.end():end])
            if any(l['a'].lower() == addr.lower() for l in locs):
                continue
            locs.append({'n': name, 'a': addr, 'p': p})
    all_p = re.search(r'\ball\s+(' + PHONE.pattern + ')', text)
    for l in locs:
        if not l['p'] and all_p:
            l['p'] = _phone(all_p.group(1))
    if len(locs) == 1 and not locs[0]['p'] and phone:
        locs[0]['p'] = _phone(str(phone)) or ''
    return locs[:8]


_OVER = None


def overrides():
    global _OVER
    if _OVER is None:
        p = os.path.join(HERE, 'target_offices.json')
        _OVER = json.load(open(p, encoding='utf8')) if os.path.exists(p) else {}
    return _OVER


def offices(tid, text, phone=''):
    """-> (locs, note) for one target: the researched entry when there is one, else the parsed office text."""
    o = overrides().get(tid)
    if o and o.get('locs'):
        locs = [{'n': l.get('n') or '', 'a': l.get('a') or '', 'p': l.get('p') or '',
                 **({'days': {str(k): str(v or '') for k, v in l['days'].items()}} if l.get('days') else {})} for l in o['locs'] if l.get('a')]
        return locs, str(o.get('note') or '')
    return parse(text, phone), ''


if __name__ == '__main__':
    import openpyxl
    wb = openpyxl.load_workbook(sys.argv[1], read_only=True)
    rows = list(wb['By hospital'].iter_rows(values_only=True))
    hi = next(i for i, r in enumerate(rows[:6]) if r and 'Office(s)' in [str(c) for c in r])
    H = [str(c) for c in rows[hi]]
    oi, pi, ni = H.index('Office(s)'), H.index('Phone'), H.index('Name')
    none = 0
    for r in rows[hi + 1:]:
        if not r[ni]:
            continue
        L = parse(r[oi], r[pi])
        none += not L
        print(f'{r[ni]}\n   {r[oi]}')
        for l in L:
            print(f'   -> {l["n"]!r} | {l["a"]!r} | {l["p"]}')
    print('no address parsed:', none)
