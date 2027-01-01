"""Prove the rules come from his month's tab, and that the figures do not move.

His decision, 1 January: the rules live in the Raw Data workbook itself, because
some of them differ from month to month. This runs the same pull code twice on
the same workbook - once with the rules read from KFG-Rules.xlsx, once from a
Rules tab inside a copy of that workbook - and says out loud:

  1. which place each run read its rules from;
  2. that the two places carry exactly the same rules;
  3. that every figure the gate computes is identical, so moving the rules into
     his workbook changes nothing about the numbers;
  4. with --db, that the figures still equal the ones the page shows, read from
     the live tables through the same gate the pull uses;
  5. that a value changed in the tab is the value that computes: one rule changed
     in the tab alone moves the figure it governs, with the rules file untouched.

Nothing here writes to a table, to Drive or to his workbook. The copy lives in
/tmp and goes away with the runner.

Run:  python pull/rules_tab_proof.py <workbook> <rules-xlsx> [--db] [--dir /tmp]
"""
import argparse
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import openpyxl

import gate
import rules_file
import rules_tab_copy

KEYS = ('offered', 'answered', 'aht', 'short_calls', 'hold_pct', 'wa_answered',
        'wa_first', 'wa_per_reply', 'operators', 'op_cost', 'adherence',
        'conformance', 'absenteeism')


def read_rules(xl):
    """The rules this workbook gives, and where they came from."""
    os.environ['KFG_XL'] = xl
    rules_file.reset()
    got = rules_file.load()
    return got, rules_file.source(), rules_file.source_line()


def compute(xl, d1, d2):
    """The gate's own figures for this workbook, with the rules it gives."""
    os.environ['KFG_XL'] = xl
    rules_file.reset()
    return gate.compute_book(xl, d1, d2)


def diff(a, b, path='', out=None, limit=12):
    """Every leaf where two computed books disagree."""
    out = [] if out is None else out
    if len(out) >= limit:
        return out
    if isinstance(a, dict) and isinstance(b, dict):
        for k in sorted(set(a) | set(b), key=str):
            diff(a.get(k), b.get(k), path + '/' + str(k), out, limit)
    elif isinstance(a, (list, tuple)) and isinstance(b, (list, tuple)):
        if len(a) != len(b):
            out.append('%s: %r vs %r' % (path, a, b))
        else:
            for i, (x, y) in enumerate(zip(a, b)):
                diff(x, y, '%s[%d]' % (path, i), out, limit)
    elif isinstance(a, float) or isinstance(b, float):
        if a is None or b is None or abs(float(a) - float(b)) > 1e-9:
            out.append('%s: %r vs %r' % (path, a, b))
    elif a != b:
        out.append('%s: %r vs %r' % (path, a, b))
    return out


def figures(book):
    """The headline figures, as one line."""
    parts = []
    for k in ('offered', 'answered', 'aht', 'short_calls', 'hold_pct'):
        v = book.get(k)
        parts.append('%s %s' % (k, ('%.2f' % v) if isinstance(v, float) else v))
    ob = book.get('_daily', {}).get('orders') or {}
    parts.append('OB orders %d' % sum(ob.values()))
    return ' | '.join(parts)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('workbook')
    ap.add_argument('rules_xlsx')
    ap.add_argument('--db', action='store_true', help='also compare against the live tables')
    ap.add_argument('--dir', default='/tmp')
    args = ap.parse_args()

    wb = openpyxl.load_workbook(args.workbook, data_only=True, read_only=True)
    d1, d2 = gate.window(wb)
    try:
        wb.close()
    except Exception:
        pass
    print('window: %s to %s' % (d1, d2))

    copy = os.path.join(args.dir, 'KFG-WithRules.xlsx')
    rules_tab_copy.build(args.workbook, args.rules_xlsx, copy)
    changed = os.path.join(args.dir, 'KFG-WithRules-Changed.xlsx')
    rules_tab_copy.build(args.workbook, args.rules_xlsx, changed,
                         change=('order_status', '', 'Cancelled'))

    # 1 and 2: where each run reads its rules, and whether the two agree
    file_rules, file_src, file_line = read_rules(args.workbook)
    tab_rules, tab_src, tab_line = read_rules(copy)
    print('rules from his workbook as it is : %s' % file_line)
    print('rules from the copy with a tab   : %s' % tab_line)
    if file_src.get('from') != 'file' or tab_src.get('from') != 'tab':
        print('PROOF FAILED: the source was not what it should be (%r, %r)' % (file_src, tab_src))
        return 1
    if file_rules != tab_rules:
        bad = diff(file_rules, tab_rules)
        print('PROOF FAILED: the tab does not carry the same rules as the file: %s' % '; '.join(bad))
        return 1
    print('same rules both ways: %d rule groups, %d rule rows named'
          % (len(file_rules), sum(len(v) if isinstance(v, (list, dict)) else 1
                                  for v in file_rules.values())))

    # 3: the figures the gate computes do not move
    book_file = compute(args.workbook, d1, d2)
    book_tab = compute(copy, d1, d2)
    moved = diff(book_file, book_tab)
    if moved:
        print('PROOF FAILED: the figures moved when the rules came from the tab: %s'
              % '; '.join(moved))
        return 1
    print('no figure moved: every value the gate computes is identical')
    print('figures: %s' % figures(book_tab))

    # 4: and they are still the figures on the page
    if args.db:
        os.environ['KFG_XL'] = copy
        rules_file.reset()
        con = gate.connect()
        try:
            rows, bad = gate.run(copy, d1, d2, con=con)
            print('live tables: %s' % gate.summary(rows, bad))
            print('cards compared: %d, differing: %d' % (len(rows), len(bad)))
            if bad:
                return 1
            db = gate.compute_db(con, d1, d2)
            print('the page holds: %s' % figures(db))
        finally:
            con.close()
    else:
        print('live tables: not checked (no --db)')

    # 5: the tab's value is the one that computes
    changed_rules, changed_src, changed_line = read_rules(changed)
    if changed_rules.get('order_status') == file_rules.get('order_status'):
        print('PROOF FAILED: the changed row did not reach the rules (%r)' % changed_line)
        return 1
    print('a row changed in the tab alone is the row that reads: order_status %r in the tab, %r in the file'
          % (changed_rules.get('order_status'), file_rules.get('order_status')))
    book_changed = compute(changed, d1, d2)
    moved = diff(book_tab, book_changed)
    if not moved:
        print('PROOF FAILED: the changed rule changed no figure, so the tab was not driving the pull')
        return 1
    print('and it moves the figures it governs: %d values changed, for example %s'
          % (len(moved), moved[0]))

    # the copy goes away with the runner, never with his Drive
    for path in (copy, changed):
        try:
            os.remove(path)
        except OSError:
            pass
    print('PROOF PASSED')
    return 0


if __name__ == '__main__':
    sys.exit(main())
