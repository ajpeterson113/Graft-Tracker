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
  2. Otherwise the target's "Office(s)" text is split into its addresses (parse()). A weekday comes from that text
     only when it is written in brackets right after an address as the days the person is in, the way a filing run
     writes down what AJ was told: "27650 Ferry Rd (in office Wed and Fri, AJ 12/7)", "(in on Tuesdays)",
     "(Mon PM, Tue)". Practice hours ("open Mon to Fri 8 to 4", "Office hours ...") are never read as the person's days.
  3. AJ 12/9 ("I submitted notes that he's at Warrenville Wednesday and Friday"; the note was on file, the strip was
     blank): a note of his that says which days someone is at an office must reach the strip. day_mentions() finds
     note lines that name weekdays for a target with no days on file; tools/chiwest_sync.py prints each as an
     "OFFICE DAYS TO CHECK" line, and the run adds the entry to target_offices.json and rebuilds (tools/chiwest_HOWTO.md).

Usage (check what the parser makes of the workbook):  python3 -I tools/target_offices.py Chi_West_Surgeon_Targets.xlsx
"""
import json, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
STREET = (r'(?:Rd|Road|Ave|Avenue|St|Street|Dr|Drive|Blvd|Boulevard|Ln|Lane|Hwy|Highway|Pkwy|Parkway|Ct|Court|Cir|Circle|Way|'
          r'Plz|Plaza|Pl|Place|Ter|Terrace|Trl|Trail|Tpke|Sq)')
ADDR = re.compile(r'\b\d{1,5}[NSEW]?\d{0,3}\s+(?:[NSEW]\.?\s+)?(?:[A-Z0-9][\w\'’.\-]*\s+){1,4}?' + STREET + r'\b\.?')
PHONE = re.compile(r'\(?\b\d{3}\)?[\s.\-]\d{3}[\s.\-]\d{4}\b')
STOP = re.compile(r'\s+[—–]\s+|\s+-\s+|;|,?\s*\(?\b(?:phone|fax|hours|tel)\b|\s*\(?\d{3}\)?[\s.\-]\d{3}[\s.\-]\d{4}|\s*\((?!Bldg|Building|Suite|Ste)|\s+and/or\s+|\s+and\s+|\s+\+\s+|\s+or\s+(?=\d)|\.\s+[A-Z]')


DAYW = {'mon': 1, 'tue': 2, 'tues': 2, 'wed': 3, 'weds': 3, 'thu': 4, 'thur': 4, 'thurs': 4, 'fri': 5, 'sat': 6}
DAYRE = r'(?:Mon|Tues?|Wed(?:nes)?|Thu(?:rs?)?|Fri|Sat(?:ur)?)(?:days?)?\b\.?'
DAYTOK = re.compile(r'\b(Mon|Tues?|Weds?|Thu(?:rs?)?|Fri|Sat)(?:nes|ur)?(?:days?)?\b\.?(?:\s+(AM|PM|mornings?|afternoons?)\b)?', re.I)
INDAYS = re.compile(r'^\s*(?:(?:he|she)\s+is\s+)?(?:in\s+(?:the\s+)?office|in\s+on|in|there(?:\s+on)?|clinic(?:\s+days?)?:?|days?:?)?\s*(?:on\s+)?(?=' + DAYRE + ')', re.I)


def days_in(par):
    """Weekdays written in the brackets after an address ("in office Wed and Fri, AJ 12/7") -> {"3": "", "5": ""}.
    {} when the text is practice hours, a range, a date, or anything else that is not plainly the person's days."""
    par = str(par or '')
    if re.search(r'\b(open|hours?|closed|to|through|thru)\b|\d\s*(?:-|–|to)\s*\d', par.split(',')[0], re.I) or not INDAYS.search(par):
        return {}
    body = re.split(r',\s*(?:AJ|Pete|Caroline|per|from|her|his)\b|;', par)[0]
    if re.search(r'\d{1,2}/\d{1,2}', body):
        return {}
    out = {}
    for m in DAYTOK.finditer(body):
        t = (m.group(2) or '').lower()
        out[str(DAYW[m.group(1).lower()])] = 'AM' if t.startswith(('am', 'morn')) else 'PM' if t.startswith(('pm', 'after')) else ''
    left = DAYTOK.sub('', INDAYS.sub('', body))
    return out if not re.search(r'[A-Za-z]{3,}', re.sub(r'\b(and|or|only|all day)\b', '', left, flags=re.I)) else {}


def day_mentions(o):
    """Lines in a target's outreach record (its note and its history) that name weekdays someone is in: the lines a
    run has to carry into target_offices.json. Meeting dates ("Mon 12/14") and practice hours are left out."""
    seen, out = set(), []
    texts = [o.get('note')] + [h.get('n') for h in (o.get('history') or [])] + [(o.get('edits') or {}).get(k) for k in ('office', 'officeContact', 'best')]
    for t in texts:
        for sent in re.split(r'(?<=[.;])\s+', str(t or '')):
            if not re.search(r'\b' + DAYRE + r'(?!\s*\d{1,2}/)', sent) or re.search(r'\bhours\b|\bopen\b|lunch|booked|follow.?up moved|Zocdoc', sent, re.I):
                continue
            if not re.search(r'\boffice\b|\bclinic\b|\bthere\b|\bin on\b|days in\b|\bmarked\b|\breach\b', sent, re.I):
                continue
            k = re.sub(r'\W+', ' ', sent.lower()).strip()
            if k not in seen:
                seen.add(k)
                out.append(sent.strip())
    return out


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
            par = re.match(r'[^()]{0,40}\(([^()]*)\)', rest)
            dy = days_in(par.group(1)) if par else {}
            if any(l['a'].lower() == addr.lower() for l in locs):
                continue
            locs.append({'n': name, 'a': addr, 'p': p, **({'days': dy} if dy else {})})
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
        # entries added since the refreshes stopped writing to GitHub (AJ 12/29): one there wins over the repo's
        q = os.path.join(os.environ.get('CW_LIVE') or '/mnt/project-files/tracker-live', 'target_offices.json')
        if os.path.exists(q):
            _OVER = dict(_OVER, **json.load(open(q, encoding='utf8')))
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
