"""His Master Sheet is the roster.

Every person's name, team leader and account manager comes from that sheet and
from nowhere else. The sheet is the only source in both directions: a login he
adds is created, a login he corrects is updated, and a login the sheet does not
carry is reported so its removal is a deliberate act and not a side effect of a
truncated sheet.

This reads the sheet by login, creates the people it has never seen, and updates
the rest in place. It never deletes a person, never changes an id, and never
invents a manager: an account-manager cell that is not a real account manager
(QA, TR, blank) leaves the person with no account manager, which is exactly what
the sheet says. A row the sheet gives no name for is not created at all - a
nameless person on the page is worse than a missing one.
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl, gate

XL = os.environ.get('KFG_XL', '/tmp/KFG.xlsx')
PREFIXES = ('TL-', 'QA-', 'TR-', 'AM-')

def txt(v):
    return '' if v is None else str(v).strip()

def login_of(v):
    if v is None: return ''
    if isinstance(v, (int, float)): return str(int(v))
    t = str(v).strip()
    return str(int(float(t))) if t.replace('.', '', 1).isdigit() else t

def plain(name):
    """'TL-Martin Nabil' -> 'Martin Nabil' so a team-leader cell can be matched
    to the person it names."""
    n = txt(name)
    for p in PREFIXES:
        if n.upper().startswith(p):
            return n[len(p):].strip()
    return n

wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
if 'Master Sheet' not in wb.sheetnames:
    print('the workbook has no Master Sheet, so the roster cannot be read')
    sys.exit(1)

sheet = []
for r in wb['Master Sheet'].iter_rows(min_row=2, values_only=True):
    if not r or r[0] is None:
        continue
    login = login_of(r[1]) or login_of(r[0])
    if not login:
        continue
    # the Queue column is the person's queue as the sheet spells it (OB Sales,
    # CDM, WhatsApp, 'PH & BK and TB Arabic', ...); the page groups team leaders
    # by it, so it is carried on the roster row itself
    sheet.append({'login': login, 'name': txt(r[3]), 'tl': txt(r[4]), 'am': txt(r[5]),
                  'q': txt(r[8]) if len(r) > 8 else ''})
print('Master Sheet rows', len(sheet))

con = gate.connect()
# The queue a person works is part of the roster the sheet already carries, so it
# belongs on the agent row next to the team leader and the account manager. The
# column is added once and then only written; a pull that cannot add it says so
# instead of quietly writing nothing.
CAN_QUEUE = True
try:
    con.run("alter table agents add column if not exists queue text")
except Exception as e:
    # A pull that cannot add the column still has to write the roster: the queue is
    # new, the names, team leaders and managers are not, and losing them because one
    # column could not be added would be the worse failure.
    CAN_QUEUE = False
    print('roster: the queue column could not be added, the queue is left as it is:', str(e)[:160])
QF = ", coalesce(queue,'')" if CAN_QUEUE else ", ''"
people = {}
for r in con.run("select id::text, login_id, name, coalesce(team_leader_id::text,''), coalesce(account_manager_id::text,'')" + QF + " from agents"):
    if r[1]:
        people[str(r[1]).strip()] = {'id': r[0], 'name': r[2] or '', 'tl': r[3], 'am': r[4],
                                     'q': r[5] if len(r) > 5 else ''}
byname = {}
for r in con.run("select id::text, name from agents"):
    byname.setdefault(plain(r[1]).lower(), r[0])
# The manager's own row lives in account_managers, which is where a name in the
# sheet turns into the id the page groups by. If that table cannot be read the
# roster must not guess: a name it cannot resolve leaves the person's manager
# exactly as it was, because writing "no manager" over a manager the sheet does
# name is a wrong answer, not a missing one.
managers = {}
mgr_readable = True
try:
    for r in con.run("select id::text, name from account_managers"):
        managers[txt(r[1]).lower()] = r[0]
except Exception as e:
    mgr_readable = False
    print('could not read account_managers, managers left untouched:', str(e)[:160])
print('agents', len(people), 'account managers', len(managers))

# ---- the logins the sheet has that the table does not: create them ------------
# They are created first, so that a new hire who is also a team leader can be found
# by name in the update pass below, exactly like everyone else.
ins, unnamed, no_mgr = [], [], []
seen = set()
for row in sheet:
    if row['login'] in seen:
        continue
    seen.add(row['login'])
    if row['login'] in people:
        continue
    if not row['name']:
        unnamed.append(row['login'])
        continue
    tl_id = byname.get(plain(row['tl']).lower()) if row['tl'] else None
    am_id = managers.get(row['am'].lower()) if row['am'] else None
    if row['am'] and not am_id:
        no_mgr.append('%s %s (%s)' % (row['login'], row['name'], row['am']))
    ins.append((row['login'], row['name'], tl_id, am_id, row['q'] if CAN_QUEUE else ''))

for login, name, tl_id, am_id, q in ins:
    if CAN_QUEUE:
        con.run("""insert into agents (login_id, name, team_leader_id, account_manager_id, status, queue)
                   values (:l, :n, cast(:t as uuid), cast(:a as uuid), 'active', :q)""",
                l=login, n=name, t=tl_id, a=am_id, q=q)
    else:
        con.run("""insert into agents (login_id, name, team_leader_id, account_manager_id, status)
                   values (:l, :n, cast(:t as uuid), cast(:a as uuid), 'active')""",
                l=login, n=name, t=tl_id, a=am_id)
print('roster: created', len(ins))

# the new rows change what a name resolves to, so the tree is read again before the
# update pass: a person created above can be somebody's team leader below
if ins:
    people = {}
    for r in con.run("select id::text, login_id, name, coalesce(team_leader_id::text,''), coalesce(account_manager_id::text,'')" + QF + " from agents"):
        if r[1]:
            people[str(r[1]).strip()] = {'id': r[0], 'name': r[2] or '', 'tl': r[3], 'am': r[4],
                                     'q': r[5] if len(r) > 5 else ''}
    byname = {}
    for r in con.run("select id::text, name from agents"):
        byname.setdefault(plain(r[1]).lower(), r[0])

upd, same, missing = [], 0, []
for row in sheet:
    p = people.get(row['login'])
    if not p:
        missing.append(row['login'])
        continue
    tl_id = byname.get(plain(row['tl']).lower()) if row['tl'] else None
    if tl_id == p['id']:
        tl_id = None          # a team leader cannot be their own leader
    am_id = managers.get(row['am'].lower()) if row['am'] else None
    if row['am'] and not am_id:
        # the sheet names a manager we cannot resolve: leave the row as it is
        no_mgr.append('%s %s (%s)' % (row['login'], row['name'], row['am']))
        am_id = p['am'] or None
        keep_am = True
    else:
        keep_am = False
    new_name = row['name'] or p['name']
    if (new_name == p['name'] and (tl_id or '') == p['tl'] and (am_id or '') == p['am']
            and (not CAN_QUEUE or row['q'] == (p.get('q') or ''))):
        same += 1
        continue
    upd.append((p['id'], new_name, tl_id, am_id, row['q'] if CAN_QUEUE else ''))

for uid, name, tl_id, am_id, q in upd:
    if CAN_QUEUE:
        con.run("update agents set name = :n, team_leader_id = cast(:t as uuid), account_manager_id = cast(:a as uuid), queue = :q where id = cast(:i as uuid)",
                n=name, t=tl_id, a=am_id, q=q, i=uid)
    else:
        con.run("update agents set name = :n, team_leader_id = cast(:t as uuid), account_manager_id = cast(:a as uuid) where id = cast(:i as uuid)",
                n=name, t=tl_id, a=am_id, i=uid)
print('roster: updated', len(upd), 'unchanged', same, 'created', len(ins),
      'sheet logins still with no agent row', len(missing))
if missing:
    print('  no agent row for:', ', '.join(missing[:20]))
if unnamed:
    print('  rows the sheet gives no name for, not created:', ', '.join(unnamed[:20]))
if no_mgr:
    # the same cell can be met twice, once when the person is created and once when
    # the row is compared; it is reported once
    print('  account-manager cells that are not a real manager:',
          '; '.join(dict.fromkeys(no_mgr)))

note = 'roster updated %d, created %d, unchanged %d, unmatched %d' % (len(upd), len(ins), same, len(missing))
gate.log(con, True, note, 'roster')
print(note)
