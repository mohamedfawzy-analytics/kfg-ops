"""The check must not invent a difference.

Every figure below is put on a fake page exactly as the workbook computes it,
labelled the way the page labels it ("KB & FF", with the spaces he says). The
comparison has to come back with nothing: a check that reads a label as a code
and reports the page's own right number as wrong is worse than no check,
because it teaches him to ignore it.

Run:  python pull/recon_test.py /tmp/KFG.xlsx
Exit: 0 nothing invented, 1 the check invented a difference.
"""
import datetime
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gate
import book_person
import reconcile

LABELS = {'PH': 'PH & WS', 'KB&FF': 'KB & FF', 'APB': 'APB & IHOP'}


def main(xl):
    d = datetime.date(2026, 12, 20)
    book = gate.compute_book(xl, d, d)
    pb = book_person.Book(xl, d, d)

    panels = {'gca': {}, 'ahtbrand': {}, 'activity': {'brands': [], 'total': 0}}
    for code, v in (book.get('gca') or {}).items():
        panels['gca'][LABELS.get(code, code)] = v
    for code, v in (book.get('ahtbrand') or {}).items():
        if code == 'SB':          # the page draws six bars, not seven
            continue
        panels['ahtbrand'][LABELS.get(code, code)] = v
    orders = {}
    for (day, code), v in pb.brand_day.items():
        orders[code] = orders.get(code, 0) + v['orders']
    total = sum(orders.values())
    panels['activity']['total'] = total
    for code, n in sorted(orders.items()):
        panels['activity']['brands'].append({'name': LABELS.get(code, code), 'orders': n,
                                             'share': (100.0 * n / total) if total else 0})

    cards = {'offered calls': {'value': book.get('offered')},
             'answered (acd)': {'value': book.get('answered')},
             'aht': {'value': book.get('aht')},
             'short calls': {'value': book.get('short_calls')},
             'hold %': {'value': book.get('hold_pct')},
             'whatsapp answered': {'value': book.get('wa_answered')},
             'avg responded per reply (sec)': {'value': book.get('wa_per_reply')},
             'avg first respond (sec)': {'value': book.get('wa_first')}}

    page = {'daysAvailable': [d.isoformat()], 'days': {},
            'window': {'project': {'cards': cards, 'panels': panels}, 'am': {}, 'tl': {}, 'agent': {}},
            'org': [], 'coverage': {}}
    diffs, ck, _ = reconcile.compare(page, xl)

    bad = []
    chips = reconcile.chips({'chips': ['KB & FF 94.17%', 'APB & IHOP 122.71%']})
    if chips.get('KB&FF') != 94.17:
        bad.append('a chip labelled "KB & FF 94.17%" was not read as the brand KB&FF')
    if chips.get('APB') != 122.71:
        bad.append('a chip labelled "APB & IHOP 122.71%" was not read as the brand APB')
    if diffs:
        bad.append('%d figure(s) the page and the workbook agree on were reported as different: %s'
                   % (len(diffs), '; '.join('%s page %s workbook %s' % (x['metric'], x['page'], x['workbook'])
                                            for x in diffs[:8])))
    for b in bad:
        print('BROKEN: ' + b)
    if not bad:
        print('the check invents nothing: %d figure(s) compared, all equal' % ck.checked['window'])
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else '/tmp/KFG.xlsx'))
