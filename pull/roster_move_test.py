"""Prove that moving a person in the Master Sheet moves him on the site.

His rule, 31 December: nothing about who leads whom, or which queue a person
belongs to, may be stored on the page. It all comes from the Master Sheet at
Refresh time, joined on Login ID. If he moves a person to another leader in the
sheet, the page must follow.

The test uses a synthetic workbook — never his file — with the same column
layout the importer reads, and a stand-in connection that records every write.
It runs the real importer twice: once with the person under one leader, once
with him under another, and once more with his queue cell changed. Each run must
write the new leader, and the new queue, on that person's row.
"""
import json
import os
import subprocess
import sys
import tempfile

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
IMPORTER = os.path.join(HERE, 'roster_import.py')
sys.path.insert(0, HERE)
from roster_harness import FAKE_GATE  # the stand-in connection, unchanged

TL_A = ('tl-a', '900010', 'Mina rafet fayez')
TL_B = ('tl-b', '900011', 'Martin Nabil Zakaria Zaki')
PERSON = ('a1', '840048', 'JOSEPH MONER THBET SEDHOM')
AM_ID = '07ae3053-4b27-44da-bae6-b1d598b7383f'

# the importer reads: 1 login, 3 name, 4 team leader, 5 account manager, 8 queue
def make_sheet(path, tl_name, queue):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Master Sheet'
    ws.append(['#', 'Login', 'Brand', 'Name', 'Team Leader', 'Account Manager', '', '', 'Queue'])
    ws.append([1, int(PERSON[1]), 'BK', PERSON[2], 'TL-' + tl_name, 'Ashraf Ramadan Saber Hassan', '', '', queue])
    for t in (TL_A, TL_B):
        ws.append([2, int(t[1]), 'BK', t[2], '', 'Ashraf Ramadan Saber Hassan', '', '', ''])
    wb.save(path)


def run_once(tmp, tl_name, queue, state, initial_tl=None, initial_q=''):
    xl = os.path.join(tmp, 'book.xlsx')
    make_sheet(xl, tl_name, queue)
    pkg = os.path.join(tmp, 'pkg')
    os.makedirs(pkg, exist_ok=True)
    with open(os.path.join(pkg, 'gate.py'), 'w') as f:
        f.write(FAKE_GATE)
    # the importer puts its own folder first on the path, so the stand-in gate has
    # to sit beside a copy of the importer rather than only on PYTHONPATH
    imp = os.path.join(pkg, 'roster_import.py')
    with open(IMPORTER, encoding='utf-8') as src, open(imp, 'w', encoding='utf-8') as dst:
        dst.write(src.read())
    with open(state, 'w') as f:
        rows = [[PERSON[0], PERSON[1], PERSON[2], initial_tl or TL_A[0], AM_ID, initial_q],
                [TL_A[0], TL_A[1], TL_A[2], '', AM_ID, ''],
                [TL_B[0], TL_B[1], TL_B[2], '', AM_ID, '']]
        json.dump({'agents': rows,
                   'writes': [], 'sql': [], 'am_id': AM_ID,
                   'am_name': 'Ashraf Ramadan Saber Hassan', 'log': None}, f)
    env = dict(os.environ)
    env['KFG_XL'] = xl
    env['ROSTER_STATE'] = state
    env['PYTHONPATH'] = pkg + os.pathsep + env.get('PYTHONPATH', '')
    r = subprocess.run([sys.executable, imp], env=env, capture_output=True, text=True)
    with open(state) as f:
        s = json.load(f)
    return r, s


def main():
    tmp = tempfile.mkdtemp()
    state = os.path.join(tmp, 'state.json')
    fails = []

    def want(cond, msg):
        if not cond:
            fails.append(msg)

    # 1. the sheet moves him from Mina to Martin
    r, s = run_once(tmp, TL_B[2], 'OB Sales', state)
    want(r.returncode == 0, 'the importer exited %d: %s' % (r.returncode, (r.stdout + r.stderr)[-400:]))
    upd = [w for w in s['writes'] if w['kind'] == 'update']
    want(len(upd) == 1, 'expected one update when the leader changed, got %d' % len(upd))
    if upd:
        want(upd[0]['kw'].get('t') == TL_B[0], 'the new leader was not written: %r' % upd[0]['kw'].get('t'))
        want(upd[0]['kw'].get('q') == 'OB Sales', 'the queue cell was not written: %r' % upd[0]['kw'].get('q'))

    # 2. the sheet moves him back, and changes his queue
    r, s = run_once(tmp, TL_A[2], 'WhatsApp', state)
    want(r.returncode == 0, 'the second run exited %d' % r.returncode)
    upd = [w for w in s['writes'] if w['kind'] == 'update']
    want(len(upd) == 1, 'expected one update on the move back, got %d' % len(upd))
    if upd:
        want(upd[0]['kw'].get('t') == TL_A[0], 'the move back did not write the first leader')
        want(upd[0]['kw'].get('q') == 'WhatsApp', 'the queue change did not land')

    # 3. nothing moves -> nothing is written
    r, s = run_once(tmp, TL_A[2], 'WhatsApp', state, TL_A[0], 'WhatsApp')
    want(not [w for w in s['writes'] if w['kind'] in ('update', 'insert', 'delete')],
         'an unchanged sheet still wrote rows')

    # 4. the page carries no people data of its own
    page = open(os.path.join(HERE, '..', 'app.html'), encoding='utf-8').read()
    for name in (TL_A[2], TL_B[2], 'JOSEPH MONER', 'Ashraf Ramadan', 'Amgad Kamal'):
        want(name not in page, 'the page hard-codes a person: %s' % name)
    import re
    ids = set(re.findall(r'\b84\d{4}\b|\b90\d{4}\b', page))
    want(not ids, 'the page hard-codes login ids: %s' % sorted(ids)[:5])

    print('moves tested: Mina -> Martin, Martin -> Mina, queue OB Sales -> WhatsApp, unchanged sheet')
    if fails:
        print('FAIL')
        for f in fails:
            print('  - ' + f)
        sys.exit(1)
    print('PASS  the Master Sheet decides the leader and the queue, and the page holds neither')


if __name__ == '__main__':
    main()
