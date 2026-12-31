"""Prove the roster writer on a copy before it touches his database.

The importer is a script, so it is run here exactly as the pull runs it - as a
subprocess, against a stand-in connection that answers the three reads it makes
and records every write. The workbook is a real .xlsx with a Master Sheet, so the
sheet parsing is the real one too.

What it proves:
  a login the sheet has and the table does not  -> created, with the sheet's
                                                   team leader and manager
  a login whose name changed                    -> updated, not created
  a login that did not change                   -> untouched
  a new login whose manager cell is not a real  -> created with no manager,
  manager (QA, TR, blank)                          and reported
  a row the sheet gives no name for             -> not created, and reported
  anything at all                               -> nothing is ever deleted
"""
import json
import os
import subprocess
import sys
import tempfile

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
IMPORTER = os.path.join(HERE, 'roster_new.py')

TL_ID = '34a1b829-f176-4d62-aee3-045e39514a6b'
AM_ID = '07ae3053-4b27-44da-bae6-b1d598b7383f'
AM_NAME = 'Ashraf Ramadan Saber Hassan Amgad Kamal Gad'
TL_NAME = 'TL-Mina rafet fayez'

AGENTS = [
    ('a1', '840048', 'JOSEPH MONER THBET SEDHOM', TL_ID, AM_ID),
    ('a2', '840078', 'KARIM HAMADA HUSSEIN NOUR ELDIN', TL_ID, AM_ID),
    ('a3', '846282', 'Fatma Yasser  Abdelnagy Shehat', TL_ID, AM_ID),
    # the team leader the sheet names, so a team-leader cell resolves to a person
    (TL_ID, '844765', 'Mina rafet fayez', '', AM_ID),
]


def make_sheet(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Master Sheet'
    ws.append(['#', 'Login', 'Queue', 'Name', 'Team Leader', 'Account Manager'])
    ws.append([1, 840048, 'BK', 'JOSEPH MONER THBET SEDHOM RENAMED', TL_NAME, AM_NAME])   # renamed
    ws.append([2, 840078, 'BK', 'KARIM HAMADA HUSSEIN NOUR ELDIN', TL_NAME, AM_NAME])     # unchanged
    ws.append([3, 900001, 'BK', 'Test New Hire', TL_NAME, AM_NAME])                        # new
    ws.append([4, 900002, 'BK', 'Test No Manager', TL_NAME, 'QA'])                         # new, unresolved manager
    ws.append([5, 900003, 'BK', '', TL_NAME, AM_NAME])                                     # new, no name
    wb.save(path)


FAKE_GATE = '''
import json, os
STATE = os.environ['ROSTER_STATE']

def _load():
    with open(STATE) as f:
        return json.load(f)

def _save(s):
    with open(STATE, 'w') as f:
        json.dump(s, f, indent=1)

class Conn:
    def run(self, sql, **kw):
        s = _load()
        t = ' '.join(sql.split()).lower()
        s['sql'].append(t)
        if 'information_schema.columns' in t:
            # the writer asks the table what columns it has before it writes to one
            return [[1]] if kw.get('c') == 'staff_function' else []
        if t.startswith('select id::text, login_id'):
            return [list(r) for r in s['agents']]
        if t.startswith('select id::text, name from agents'):
            return [[r[0], r[2]] for r in s['agents']]
        if t.startswith('select id::text, name from account_managers'):
            return [['%s' % s['am_id'], s['am_name']]]
        if t.startswith('update agents'):
            s['writes'].append({'kind': 'update', 'kw': {k: str(v) for k, v in kw.items()}})
        elif t.startswith('insert into agents'):
            s['writes'].append({'kind': 'insert', 'kw': {k: str(v) for k, v in kw.items()}})
            s['agents'].append(['new%d' % len(s['agents']), str(kw.get('l')), str(kw.get('n')),
                                str(kw.get('t') or ''), str(kw.get('a') or '')])
        elif t.startswith('delete'):
            s['writes'].append({'kind': 'delete', 'kw': {k: str(v) for k, v in kw.items()}})
        _save(s)
        return []

def connect():
    return Conn()

def log(con, ok, note, source, rows=None, bad=None, through=None):
    s = _load()
    s['log'] = {'ok': bool(ok), 'note': note, 'source': source}
    _save(s)
'''


def main():
    tmp = tempfile.mkdtemp()
    xl = os.path.join(tmp, 'book.xlsx')
    make_sheet(xl)
    # the importer is copied out of the repository and run as its own script, so
    # what is tested is exactly the file the pull runs, never a hand-kept twin
    importer = os.path.join(tmp, 'roster_new.py')
    with open(os.path.join(HERE, 'roster_import.py')) as f:
        src = f.read()
    with open(importer, 'w') as f:
        f.write(src)
    state = os.path.join(tmp, 'state.json')
    with open(state, 'w') as f:
        json.dump({'agents': [list(a) for a in AGENTS], 'writes': [], 'sql': [],
                   'am_id': AM_ID, 'am_name': AM_NAME, 'log': None}, f)
    pkg = os.path.join(tmp, 'pkg')
    os.makedirs(pkg, exist_ok=True)
    with open(os.path.join(pkg, 'gate.py'), 'w') as f:
        f.write(FAKE_GATE)
    env = dict(os.environ)
    env['KFG_XL'] = xl
    env['ROSTER_STATE'] = state
    env['PYTHONPATH'] = pkg + os.pathsep + env.get('PYTHONPATH', '')
    r = subprocess.run([sys.executable, importer], env=env, capture_output=True, text=True)
    out = r.stdout + r.stderr
    with open(state) as f:
        s = json.load(f)

    fails = []

    def want(cond, msg):
        if not cond:
            fails.append(msg)

    inserts = [w for w in s['writes'] if w['kind'] == 'insert']
    updates = [w for w in s['writes'] if w['kind'] == 'update']
    deletes = [w for w in s['writes'] if w['kind'] == 'delete']

    want(r.returncode == 0, 'the importer exited %d: %s' % (r.returncode, out[-400:]))
    want(not deletes, 'the importer deleted rows: %s' % deletes)
    want(len(inserts) == 2, 'expected 2 created people, got %d' % len(inserts))
    new = {w['kw']['l']: w['kw'] for w in inserts}
    want('900001' in new, 'the new hire was not created')
    if '900001' in new:
        want(new['900001']['n'] == 'Test New Hire', 'the new hire got the wrong name')
        want(new['900001']['t'] == TL_ID, 'the new hire did not get the sheet team leader')
        want(new['900001']['a'] == AM_ID, 'the new hire did not get the sheet manager')
    want('900002' in new, 'the row with an unresolved manager was not created')
    if '900002' in new:
        want(new['900002']['a'] in ('', 'None'), 'an unresolved manager was written instead of left empty')
    want('900003' not in new, 'a row with no name was created')

    want(len(updates) == 1, 'expected 1 update, got %d' % len(updates))
    if updates:
        want(updates[0]['kw']['i'] == 'a1', 'the wrong person was updated')
        want(updates[0]['kw']['n'] == 'JOSEPH MONER THBET SEDHOM RENAMED', 'the rename did not land')
        want(updates[0]['kw']['t'] == TL_ID, 'the update lost the team leader')

    log = s.get('log') or {}
    want(log.get('source') == 'roster', 'the roster verdict was not logged')
    want('created 2' in (log.get('note') or ''), 'the verdict does not report what it created: %r' % log.get('note'))
    want('unmatched 1' in (log.get('note') or ''),
         'the verdict does not report the one row it could not create: %r' % log.get('note'))

    print(out.strip())
    print('---')
    print('created %d, updated %d, deleted %d' % (len(inserts), len(updates), len(deletes)))
    if fails:
        print('FAIL')
        for f in fails:
            print('  - ' + f)
        sys.exit(1)
    print('PASS  the roster writer creates, updates, and deletes nothing')


if __name__ == '__main__':
    main()
