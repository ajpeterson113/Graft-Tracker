"""Check that every sales figure Chi West is about to show adds up (AJ 12/3).

AJ: "This dashboard should never show incorrect information ... Every single time the apps get published, the data
should be 100% accurate with zero exceptions. If there's a discrepancy or error, alert me."

Usage:  python3 -I tools/reconcile.py DIR      DIR holds core.json, cases.json and forecast.json: the `data` folder
                                               tools/chiwest_sync.py just wrote (OUT_CW/data), or an export of Chi West's
                                               `data` collection (CW/data) to check what is live right now.
Prints "RECONCILE OK" and exits 0, or one "RECONCILE FAILED: ..." line per mismatch and exits 2.
tools/chiwest_sync.py runs the same checks on every build, puts any failure in core.checks (Chi West's Home then shows
a red "Numbers to recheck" line) and exits 2, so a run can't publish numbers that disagree without saying so.
The checks compare numbers to the cent; none of them changes anything.
"""
import json, os, re, sys

# Shipping days AJ has given for a period (AJ 12/3: P12 is Monday-Friday 11/30-12/31, 24 days). The calendar the apps
# count from must give exactly this many; a period that is not listed here is not checked, so ask AJ and add it.
SHIP_DAYS = {'P12': (23, '2026-12-01')}   # (days, first shipping day)
STATUSES = ('insfdc', 'submitted', 'ready', 'needspo', 'check')   # the five pipeline boxes on Home
VJ = re.compile(r'^VERSAJET', re.I)


def usd(v):
    return f'${v:,.2f}'


def checks(core, cases, forecast):
    """Return a list of plain-language mismatches (empty when everything reconciles)."""
    bad = []
    S, F, Y, P = core.get('sales') or {}, core.get('forecast') or {}, core.get('year') or {}, core.get('period') or {}
    pid = P.get('id')
    n = lambda v: float(v or 0)

    def same(label, a, b, tol=0.011):
        if a is None or b is None:
            return
        if abs(n(a) - n(b)) > tol:
            bad.append(f'{label}: {usd(n(a))} against {usd(n(b))} (off by {usd(abs(n(a) - n(b)))})')

    rows = [c for c in (cases.get('cases') or []) if c.get('period') == pid and not VJ.match(c.get('product') or '')]
    by = {}
    for c in rows:
        by.setdefault(c.get('status') or '?', []).append(c)
    tot = lambda L: round(sum(n(c.get('price')) for c in L), 2)
    boxes = sum(tot(by.get(k, [])) for k in STATUSES)
    other = {k: tot(v) for k, v in by.items() if k not in STATUSES and tot(v)}
    if other:
        bad.append(f'{pid} rows with a price that sit in no pipeline box: ' + ', '.join(f'{k} {usd(v)}' for k, v in other.items()))
    same(f'{pid} tab total (Booked) against the sum of its cases', S.get('total'), tot(rows))
    same('Booked against the five pipeline boxes', S.get('total'), boxes)
    same('In SFDC on the tab against the In SFDC cases', S.get('inSfdc'), tot(by.get('insfdc', [])))
    same('Not yet in SFDC (pending) against Booked less In SFDC', S.get('pending'), n(S.get('total')) - n(S.get('inSfdc')))
    # a case with money still outstanding is in Waiting on a PO, or in Needs a look when it has waited over 30 days
    # (AJ 12/11; Romano Lombard cases stay in Waiting on a PO, AJ 12/16); either way the tab's outstanding total is
    # those cases, nothing more or less
    # a Romano Lombard row whose PO is already in is shown in Waiting on a PO as well (`hold`, AJ 12/17): the tab has
    # nothing outstanding for it, so it is left out of this sum
    out = [c for c in rows if (c.get('status') == 'needspo' and not (c.get('hold') and n(c.get('outstanding')) == 0))
           or (c.get('status') == 'check' and c.get('look') and n(c.get('outstanding')) > 0)]
    for c in rows:
        if c.get('hold') and c.get('status') != 'needspo':
            bad.append(f"{c.get('id')} is held in Waiting on a PO ({c.get('hold')}) but sits in {c.get('status')}")
    same('Waiting on a PO (outstanding) against the cases with no PO yet', S.get('outstanding'), tot(out))
    for c in rows:
        if c.get('look') and c.get('status') != 'check':
            bad.append(f"{c.get('id')} is marked for Needs a look ({c.get('look')}) but sits in {c.get('status')}")
    if S.get('rate') is not None:
        same('Tab commission against total x rate', S.get('commission'), n(S.get('total')) * n(S.get('rate')))
    if S.get('target'):
        same('Percent of target on the tab', n(S.get('pct')) * 100, round(n(S.get('total')) / n(S['target']), 2) * 100)
    same('Target: tab against Projections', S.get('target'), F.get('target'))
    same('Projections start from the tab total', F.get('current'), S.get('total'))
    for side in ('up', 'down'):
        parts = [p for p in (F.get('parts') or []) if not p.get('sub')]
        if parts and F.get(side) is not None:
            same(f'Projected {side}side against current + its parts', F.get(side), n(F.get('current')) + sum(n(p.get(side)) for p in parts), 0.02)
        items = (forecast or {}).get('items') or []
        if items and parts:
            same(f'Projection lines ({side}) against the Projections parts', sum(n(i.get(side)) for i in items), sum(n(p.get(side)) for p in parts), 0.05)
        if F.get('target') and F.get(side) is not None:
            same(f'Projected {side}side percent of target', n(F.get('pct' + side.title())) * 100, round(n(F[side]) / n(F['target']), 2) * 100)
    acc = core.get('accounts') or []
    if acc:
        same('Accounts sold against Booked', sum(n(a.get('sold')) for a in acc), S.get('total'), 0.02)
    cur = next((t for t in (core.get('tabs') or []) if t.get('period') == pid), None)
    if cur:
        same('Period tab list against Booked', cur.get('sales'), S.get('total'))
    if Y.get('target'):
        same('Year to date against In SFDC + not yet in SFDC', Y.get('ytd'), n(Y.get('sfdcYtd')) + n(Y.get('pending')))
        same('Year percent', n(Y.get('pct')) * 100, round(n(Y.get('ytd')) / n(Y['target']), 2) * 100)
        same('Left to the year target', Y.get('remaining'), max(0, n(Y['target']) - n(Y.get('ytd'))))
        for side in ('Up', 'Down'):
            if Y.get('projYtd' + side) is not None and F.get(side.lower()) is not None:
                # everything already in the tracker, plus what the current period still projects
                same(f'Projected year ({side.lower()}) against year to date + what {pid} still projects',
                     Y['projYtd' + side], n(Y.get('ytd')) + n(F[side.lower()]) - n(S.get('total')), 0.02)
                same(f'Projected year percent ({side.lower()})', n(Y.get('projPct' + side)) * 100, round(n(Y['projYtd' + side]) / n(Y['target']), 2) * 100)
    # Month by month (AJ 12/4: "The year data is wrong"; P11 showed 97% of an old target instead of 103% of the tissue target).
    # A month that has a tab shows that tab's tissue target, and the months add up to the SFDC year to date.
    # VERSAJET has its own line in the projections (AJ 12/4): it must equal the VERSAJET lines on the period tab,
    # and it is never part of Booked or the projected total (those are checked above with VERSAJET left out)
    V = F.get('vj') or {}
    vrows = [c for c in (cases.get('cases') or []) if c.get('period') == pid and VJ.match(c.get('product') or '')]
    if V or vrows:
        same('VERSAJET in the projections against the VERSAJET lines on the period tab', V.get('amt'), sum(n(c.get('price')) for c in vrows))
        if V.get('sheet') is not None:
            same("VERSAJET on the tracker's Projections tab against the VERSAJET lines on the period tab", V.get('sheet'), V.get('amt'))
    # CENTRIO has its own line too (AJ 12/4): what the build sends must equal the tracker's Projections tab line, its
    # percent is (in SFDC + projected) over the CENTRIO year target, and it is never part of Booked or the projected total
    CT = F.get('ct') or {}
    if CT:
        if CT.get('sheetUp') is not None:
            same("CENTRIO projected (upside) against the tracker's Projections tab", CT.get('up'), CT.get('sheetUp'))
            same("CENTRIO projected (downside) against the tracker's Projections tab", CT.get('down'), CT.get('sheetDown'))
        if CT.get('target'):
            same('CENTRIO percent of its year target (upside)', n(CT.get('pctUp')) * 100, round((n(CT.get('ytd')) + n(CT.get('up'))) / n(CT['target']), 4) * 100)
            same('CENTRIO percent of its year target (downside)', n(CT.get('pctDown')) * 100, round((n(CT.get('ytd')) + n(CT.get('down'))) / n(CT['target']), 4) * 100)
        # by period (the By quarter tables, AJ 12/29) against the tracker's year figure, which takes the current period's kits only once it closes
        C = Y.get('centrio')
        if C is not None and CT.get('ytd') is not None:
            tot = sum(n(v) for v in C.values())
            if abs(tot - n(CT['ytd'])) > .01:
                same('CENTRIO sold in closed periods against the CENTRIO year to date', tot - n(C.get(pid)), CT['ytd'])
    M = core.get('months') or []
    for t in core.get('tabs') or []:
        ym = str(t.get('ym') or '')
        if ym[:4] != str(P.get('end') or ym)[:4]:
            continue          # last year's tabs stay in the tracker after the new year starts; the chart shows one year
        if t.get('target') and len(ym) == 7 and ym[5:].isdigit() and int(ym[5:]) <= len(M):
            m = M[int(ym[5:]) - 1]
            same(f"{t.get('period')} target in the month by month chart against the {t.get('tab')} tab's target", m.get('target'), t.get('target'))
    if len(M) == 12 and Y.get('sfdcYtd') is not None and all(m.get('sales') is not None for m in M):
        same('Months added up against the SFDC year to date', sum(n(m.get('sales')) for m in M), Y.get('sfdcYtd'), 1.0)
    if pid in SHIP_DAYS and P.get('start') and P.get('end'):
        import datetime as dt
        d, end, hol, days, first = dt.date.fromisoformat(P['start']), dt.date.fromisoformat(P['end']), set(P.get('holidays') or []), 0, ''
        while d <= end:
            if d.weekday() < 5 and d.isoformat() not in hol:
                days += 1
                first = first or d.isoformat()
            d += dt.timedelta(days=1)
        want, want_first = SHIP_DAYS[pid]
        if days != want or first != want_first:
            bad.append(f'{pid} shipping days: the calendar counts {days} from {first}, AJ gave {want} from {want_first}')
    return bad


def main():
    d = sys.argv[1] if len(sys.argv) > 1 else ''
    if not os.path.isfile(os.path.join(d, 'core.json')):
        sys.exit(__doc__)
    ld = lambda k: json.load(open(os.path.join(d, k + '.json'), encoding='utf8')) if os.path.isfile(os.path.join(d, k + '.json')) else {}
    bad = checks(ld('core'), ld('cases'), ld('forecast'))
    for b in bad:
        print('RECONCILE FAILED: ' + b)
    if bad:
        sys.exit(2)
    print('RECONCILE OK: Booked, the pipeline boxes, projections and the year all add up')


if __name__ == '__main__':
    main()
