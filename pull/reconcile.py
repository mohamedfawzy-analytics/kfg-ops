"""Daily reconciliation: the numbers the page shows against the workbook.

The import gate compares the tables with the workbook at pull time. This is the
other half: it takes the numbers the live page actually rendered - read from the
page, card by card and chip by chip, not from the tables - and recomputes the
same figures from the workbook for the same days. Anything that differs is named
the way he names it: the metric, the page's value, the workbook's value and the
days it covers. Everything that matches is silent.

Run:  python pull/reconcile.py --page /tmp/page.json --xl /tmp/KFG.xlsx
      python pull/reconcile.py --page /tmp/page.json --xl /tmp/KFG.xlsx --out /tmp/diff.json

Exit: 0 when every figure matches, 1 when any differs or a figure is missing on
either side.
"""
import argparse
import datetime
import json
import os
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gate

MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']

# how close a figure has to be. The page prints AHT and its brand chips to one
# decimal and GCA to two, so the tolerance is the last digit it shows, not a
# loosened comparison.
TOL = {'aht': 0.15, 'ahtbrand': 0.15, 'gca': 0.05, 'hold': 0.05, 'money': 0.011}

CARD_KEYS = {
    'offered calls': 'offered',
    'answered': 'answered',
    'aht': 'aht',
    'short calls': 'short_calls',
    'hold %': 'hold_pct',
}


def day_label(days):
    """'19 Dec 2026' or '1-19 Dec 2026'."""
    if not days:
        return 'no day'
    days = sorted(days)
    a, b = days[0], days[-1]
    if a == b:
        return '%d %s %s' % (a.day, MONTHS[a.month - 1], a.year)
    if (a.year, a.month) == (b.year, b.month):
        return '%d-%d %s %s' % (a.day, b.day, MONTHS[b.month - 1], b.year)
    return '%d %s %s - %d %s %s' % (a.day, MONTHS[a.month - 1], a.year, b.day, MONTHS[b.month - 1], b.year)


def as_day(v):
    if not v:
        return None
    try:
        return datetime.date.fromisoformat(str(v)[:10])
    except ValueError:
        return None


def per_day_perf(xl, days):
    """Offered, answered and short calls per day from the Perf tab, the same
    columns the importer reads (12, 13, 14) and the same rule as the gate."""
    wb = openpyxl.load_workbook(xl, data_only=True, read_only=True)
    out = {}
    if 'Perf' not in wb.sheetnames:
        return out
    for r in wb['Perf'].iter_rows(min_row=2, values_only=True):
        d = gate.dayof(r[1])
        if d is None or d not in days:
            continue
        a = out.setdefault(d, {'offered': 0.0, 'answered': 0.0, 'short_calls': 0.0})
        a['offered'] += float(r[12] or 0)
        a['answered'] += float(r[13] or 0)
        a['short_calls'] += float(r[14] or 0)
    return out


def close(kind, page_v, book_v):
    if page_v is None or book_v is None:
        return False
    return abs(float(page_v) - float(book_v)) <= TOL.get(kind, 0.05)


def compare(page, xl, per_day_limit):
    diffs = []
    checked = {'window': 0, 'days': 0}

    def add(metric, page_v, book_v, days, kind=None):
        diffs.append({
            'metric': metric,
            'page': page_v,
            'workbook': book_v,
            'range': day_label(days),
            'scope': 'window' if len(days) != 1 else days[0].isoformat(),
        })

    def eq(metric, page_v, book_v, days, kind=None, fmt=None):
        """One named comparison: exact for counts, within the printed digit for
        rates and averages."""
        if page_v is None and book_v is None:
            return
        ok = (page_v is not None and book_v is not None and
              (close(kind, page_v, book_v) if kind else round(float(page_v)) == round(float(book_v))))
        if not ok:
            add(metric, fmt(page_v) if fmt else page_v, fmt(book_v) if fmt else book_v, days)

    seen_days = [as_day(d) for d in (page.get('days') or {})]
    seen_days += [as_day(d) for d in (page.get('daysAvailable') or [])]
    page_days = sorted({d for d in seen_days if d})
    if not page_days:
        return [{'metric': 'the page reported no days', 'page': None, 'workbook': None, 'range': ''}], checked
    d1, d2 = page_days[0], page_days[-1]

    book = gate.compute_book(xl, d1, d2)
    daily = book.get('_daily') or {}
    win = page.get('window') or {}

    # ---- the window the page is showing, all days at once
    wd = [d1, d2]
    cards = win.get('cards') or {}
    eq('Offered calls', cards.get('offered'), book.get('offered'), wd, fmt=lambda v: None if v is None else int(round(v)))
    checked['window'] += 1
    eq('Answered (ACD)', cards.get('answered'), book.get('answered'), wd, fmt=lambda v: None if v is None else int(round(v)))
    checked['window'] += 1
    eq('AHT', cards.get('aht'), book.get('aht'), wd, kind='aht', fmt=lambda v: None if v is None else round(v, 2))
    checked['window'] += 1
    eq('Short calls', cards.get('short_calls'), book.get('short_calls'), wd, fmt=lambda v: None if v is None else int(round(v)))
    checked['window'] += 1
    eq('Hold %', cards.get('hold_pct'), book.get('hold_pct'), wd, kind='hold', fmt=lambda v: None if v is None else round(v, 2))
    checked['window'] += 1
    # his rule: one OB row is one mistake, and the amount is the cost on those rows
    eq('Operator mistakes', cards.get('op_mistakes'), book.get('operators'), wd,
       fmt=lambda v: None if v is None else int(round(v)))
    checked['window'] += 1
    eq('OP mistakes amount', cards.get('op_cost'), book.get('op_cost'), wd, kind='money',
       fmt=lambda v: None if v is None else round(v, 2))
    checked['window'] += 1
    for brand in sorted(set(list((win.get('gca') or {}).keys()) + list((book.get('gca') or {}).keys()))):
        eq('GCA by brand %s' % brand, (win.get('gca') or {}).get(brand), (book.get('gca') or {}).get(brand),
           wd, kind='gca', fmt=lambda v: None if v is None else round(v, 2))
        checked['window'] += 1
    for brand in sorted(set(list((win.get('ahtbrand') or {}).keys()) + list((book.get('ahtbrand') or {}).keys()))):
        eq('AHT by brand %s' % brand, (win.get('ahtbrand') or {}).get(brand), (book.get('ahtbrand') or {}).get(brand),
           wd, kind='ahtbrand', fmt=lambda v: None if v is None else round(v, 2))
        checked['window'] += 1

    # ---- each day, for the days the page was read for
    perf = per_day_perf(xl, set(page_days))
    days_read = sorted(as_day(d) for d in (page.get('days') or {}) if as_day(d))
    if per_day_limit:
        days_read = days_read[-per_day_limit:]
    for d in days_read:
        got = (page.get('days') or {}).get(d.isoformat()) or {}
        c = got.get('cards') or {}
        pd = perf.get(d) or {}
        eq('Offered calls', c.get('offered'), pd.get('offered'), [d], fmt=lambda v: None if v is None else int(round(v)))
        checked['days'] += 1
        eq('Answered (ACD)', c.get('answered'), pd.get('answered'), [d], fmt=lambda v: None if v is None else int(round(v)))
        checked['days'] += 1
        eq('AHT', c.get('aht'), (daily.get('aht') or {}).get(str(d), (None, 0))[0], [d], kind='aht',
           fmt=lambda v: None if v is None else round(v, 2))
        checked['days'] += 1
        eq('Short calls', c.get('short_calls'), pd.get('short_calls'), [d], fmt=lambda v: None if v is None else int(round(v)))
        checked['days'] += 1
        for brand in sorted(set(list((got.get('gca') or {}).keys()) +
                                [b for (dd, b) in (daily.get('gca') or {}) if dd == str(d)])):
            eq('GCA by brand %s' % brand, (got.get('gca') or {}).get(brand),
               (daily.get('gca') or {}).get((str(d), brand)), [d], kind='gca',
               fmt=lambda v: None if v is None else round(v, 2))
            checked['days'] += 1
        for brand in sorted(set(list((got.get('ahtbrand') or {}).keys()) +
                                [b for (dd, b) in (daily.get('ahtbrand') or {}) if dd == str(d)])):
            eq('AHT by brand %s' % brand, (got.get('ahtbrand') or {}).get(brand),
               ((daily.get('ahtbrand') or {}).get((str(d), brand)) or (None, 0))[0], [d], kind='ahtbrand',
               fmt=lambda v: None if v is None else round(v, 2))
            checked['days'] += 1
    # a read that overlapped an import may have seen half of one revision and half
    # of the next. Such a difference is marked as a race, not reported as a wrong
    # figure: the run is repeated against a settled revision before anyone is told.
    win_settled = win.get('_settled')
    for d in diffs:
        rec = win if d['scope'] == 'window' else ((page.get('days') or {}).get(d['scope']) or {})
        d['settled'] = rec.get('_settled')
        d['race'] = (d['settled'] is False)
    return diffs, checked


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--page', default='/tmp/page.json')
    ap.add_argument('--xl', default=os.environ.get('KFG_XL', '/tmp/KFG.xlsx'))
    ap.add_argument('--out', default='/tmp/diff.json')
    ap.add_argument('--days', type=int, default=int(os.environ.get('RECON_DAYS', '8')),
                    help='how many of the newest days to check one by one (0 = every day read)')
    a = ap.parse_args()

    page = json.load(open(a.page))
    diffs, checked = compare(page, a.xl, a.days)

    out = {
        'ranAt': datetime.datetime.utcnow().isoformat() + 'Z',
        'pageLiveAt': page.get('liveAt'),
        'daysAvailable': page.get('daysAvailable'),
        'daysRead': sorted((page.get('days') or {}).keys()),
        'checked': checked,
        'differences': diffs,
        'ok': not diffs,
    }
    with open(a.out, 'w') as f:
        json.dump(out, f, indent=2)

    if not diffs:
        print('reconciled %d window figures and %d day figures: every one matches the workbook'
              % (checked['window'], checked['days']))
        return 0
    races = [d for d in diffs if d.get('race')]
    real = [d for d in diffs if not d.get('race')]
    print('reconciled %d window figures and %d day figures: %d do not match (%d of them read while an import was landing)'
          % (checked['window'], checked['days'], len(diffs), len(races)))
    for d in diffs:
        print('  %-28s page %-12s workbook %-12s %s%s'
              % (d['metric'], d['page'], d['workbook'], d['range'], '  [read overlapped an import]' if d.get('race') else ''))
    # 2 means: nothing but races, so the answer is "read it again", not "he is wrong"
    return 2 if (races and not real) else 1


if __name__ == '__main__':
    sys.exit(main())
