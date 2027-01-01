"""The rules tab, tested on a workbook made here: no Drive, no database.

It proves the five things the change rests on, on a workbook small enough to read
in the diff:

  1. a workbook with no Rules tab still reads KFG-Rules.xlsx, as it does today;
  2. a workbook with a Rules tab reads the tab, and the tab wins over the file;
  3. the tab can sit anywhere in the workbook, first or last;
  4. the figures the gate computes are the same whichever place the rules came
     from, so moving them into his workbook cannot move a number;
  5. a rule missing from both is named and the pull stops, and a value changed in
     the tab is the value that computes.

Run:  python pull/rules_tab_test.py
"""
import datetime
import os
import sys
import tempfile

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import gate
import rules
import rules_file
import rules_tab_copy

BRAND_TABS = [('PH', 'Pizza Hut'), ('BK', 'Burger King')]
OB_TABS = [('PH', 'PH OB', 190), ('BK', 'BK OB', 190)]


def rules_book(path, drop=()):
    """A small rules workbook in the shape his own file has."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Rules'
    ws.append(['Rule', 'Item', 'Value', 'Detail'])
    rows = [
        ('brands', None, 'PH, BK', None),
        ('queues', None, 'IB AR, OB Sales', None),
        ('client_hide', None, 'IB EN', None),
        ('ob_minimum', 'PH', 6.5, None),
        ('ob_minimum', 'BK', 4.5, None),
        ('ob_tabs', 'PH', 'PH OB', 190),
        ('ob_tabs', 'BK', 'BK OB', 190),
        ('brand_tabs', 'PH', 'Pizza Hut', None),
        ('brand_tabs', 'BK', 'Burger King', None),
        ('target_type', 'IB AR', 'manual program level', None),
        ('qa_attr', 'IB AR', 9, None),
        ('order_status', None, 'Closed', None),
        ('source_name', None, 'Call Center (Default)', None),
        ('aht_cdm', None, 'CDM', None),
        ('brand_labels', 'PH', 'PH & WS', None),
        ('brand_labels', 'BK', 'BK', None),
    ]
    for row in rows:
        if row[0] in drop:
            continue
        ws.append(list(row))
    wb.save(path)
    return path


def data_book(path, rules_first=False):
    """A workbook with his shape: brand tabs, their OB tabs and the GCA targets."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    if rules_first:
        wb.create_sheet('Rules')
    day = datetime.date(2026, 12, 1)
    for code, name in BRAND_TABS:
        ws = wb.create_sheet(name)
        ws.append(['dob', 'orders', 'ordr_subtotal', 'src_name', 'orderstatus'])
        for i in range(3):
            ws.append([day, 'A%s%d' % (code, i), 10.0 * (i + 1), 'Call Center (Default)', 'Closed'])
        ws.append([day, 'CALLONLY', 99.0, 'Call Center (Default)', 'Cancelled'])
        ws.append([day, 'FROMOB', 50.0, 'Call Center (Default)', 'Closed'])
        ob = wb.create_sheet(dict((c, t) for c, t, _comp in OB_TABS)[code])
        ob.append(['orders'])
        ob.append(['FROMOB'])
    gt = wb.create_sheet('GCA Target')
    gt.append(['Date'] + ['GCA (%s)' % c for c, _ in BRAND_TABS])
    gt.append([day] + [100 for _ in BRAND_TABS])
    wb.save(path)
    return path


def read(xl, rules_xlsx=None):
    os.environ['KFG_XL'] = xl
    if rules_xlsx:
        os.environ['KFG_RULES_XLSX'] = rules_xlsx
    rules_file.reset()
    got = rules_file.load()
    return got, rules_file.source(), rules_file.source_line()


def book(xl):
    os.environ['KFG_XL'] = xl
    rules_file.reset()
    wb = openpyxl.load_workbook(xl, data_only=True, read_only=True)
    d1, d2 = gate.window(wb)
    wb.close()
    return gate.compute_book(xl, d1, d2)


def main():
    fails = []

    def want(cond, msg):
        if not cond:
            fails.append(msg)
        return cond

    tmp = tempfile.mkdtemp(prefix='rules-tab-')
    rb = rules_book(os.path.join(tmp, 'KFG-Rules.xlsx'))
    xl = data_book(os.path.join(tmp, 'KFG.xlsx'))
    copy = os.path.join(tmp, 'KFG-WithRules.xlsx')
    rules_tab_copy.build(xl, rb, copy)

    # 1. no tab in the workbook: the rules file, exactly as today
    got, src, line = read(xl, rb)
    want(src.get('from') == 'file', 'a workbook with no Rules tab did not read the rules file (%r)' % (src,))
    want(got.get('brands') == ['PH', 'BK'], 'the rules file was not read: %r' % (got.get('brands'),))
    file_rules = dict(got)

    # 2. the tab, and it wins over the file
    got, src, line = read(copy, rb)
    want(src.get('from') == 'tab', 'the copy with a Rules tab did not read the tab (%r)' % (src,))
    want(got == file_rules, 'the tab did not carry the same rules as the file')
    # a tab that says something different from the file is the one that counts
    other = rules_book(os.path.join(tmp, 'other-rules.xlsx'))
    wb = openpyxl.load_workbook(other)
    wb['Rules'].append(['order_status', None, 'Shipped', None])
    wb.save(other)
    got2, src2, _ = read(copy, other)
    want(str(got2.get('order_status') or '').casefold() == 'closed',
         'the tab did not win over a different rules file: %r' % (got2.get('order_status'),))

    # 3. the tab can be first in the workbook
    first = data_book(os.path.join(tmp, 'KFG-first.xlsx'), rules_first=True)
    wb = openpyxl.load_workbook(first)
    src_ws = openpyxl.load_workbook(copy)['Rules']
    for row in src_ws.iter_rows(values_only=True):
        wb['Rules'].append(list(row))
    wb.save(first)
    got3, src3, _ = read(first, rb)
    want(src3.get('from') == 'tab', 'a Rules tab that sits first in the workbook was not read (%r)' % (src3,))
    want(got3 == file_rules, 'the tab that sits first did not carry the same rules')

    # 4. the figures do not move
    b_file = book(xl)
    b_tab = book(copy)
    moved = []
    for key in sorted(set(b_file) | set(b_tab)):
        if b_file.get(key) != b_tab.get(key):
            moved.append(key)
    want(not moved, 'the figures moved when the rules came from the tab: %s' % ', '.join(moved))
    want(b_tab.get('_daily', {}).get('orders'), 'the test workbook produced no order figures at all')
    want(b_tab.get('gca'), 'the test workbook produced no GCA figures at all')

    # 5a. a value changed in the tab is the value that computes
    changed = os.path.join(tmp, 'KFG-Changed.xlsx')
    rules_tab_copy.build(xl, rb, changed, change=('order_status', '', 'Cancelled'))
    got4, src4, _ = read(changed, rb)
    want(str(got4.get('order_status') or '').casefold() == 'cancelled',
         'the changed row did not reach the rules: %r' % (got4.get('order_status'),))
    b_changed = book(changed)
    want(b_changed.get('_daily', {}).get('orders') != b_tab.get('_daily', {}).get('orders'),
         'the changed rule changed no figure, so the tab was not driving the pull')

    # 5b. a rule missing from both is named, and nothing is substituted
    thin = rules_book(os.path.join(tmp, 'thin-rules.xlsx'), drop=('brands',))
    thin_copy = os.path.join(tmp, 'KFG-Thin.xlsx')
    rules_tab_copy.build(xl, thin, thin_copy)
    got5, src5, line5 = read(thin_copy, thin)
    want(src5.get('from') == 'tab', 'the thin copy did not read its tab')
    try:
        rules.brands(got5)
        fails.append('a missing rule was not reported')
    except SystemExit as exc:
        text = str(exc)
        want('brands' in text, 'the missing rule was not named: %s' % text)
        want('Rules tab' in text, 'the message did not say where the rules are read from: %s' % text)

    if fails:
        print('FAIL')
        for f in fails:
            print('  - ' + f)
        return 1
    print('PASS  the Rules tab is read first, the file is the fallback, the figures do not move,')
    print('      the tab counts whether it sits first or last, and a missing rule is named.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
