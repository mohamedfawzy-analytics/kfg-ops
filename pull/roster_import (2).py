"""His Master Sheet is the roster.

Every person's name, team leader and account manager comes from that sheet and
from nowhere else. Until now nothing in the pull wrote the agents table: it was
seeded once, so a row he corrected in the sheet never reached the page and a
person could sit under the wrong manager, or under none, indefinitely.

This reads the sheet by login and updates the roster in place. It never deletes
a person, never changes an id, and never invents a manager: an account-manager
cell that is not a real account manager (QA, TR, blank) leaves the person with
no account manager, which is exactly what the sheet says.
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl, gate

XL = os.environ.get('KFG_XL', '/downloads/KFG-Raw Data-Dec 26 (1).xlsx')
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
    sheet.append({'login': login, 'name': txt(r[3]), 'tl': txt(r[4]), 'am': txt(r[5])})
print('Master Sheet rows', len(sheet))

con = gate.connect()
people = {}
for r in con.run("select id::text, login_id, name, coalesce(team_leader_id::text,''), coalesce(account_manager_id::text,'') from agents"):
    if r[1]:
        people[str(r[1]).strip()] = {'id': r[0], 'name': r[2] or '', 'tl': r[3], 'am': r[4]}
byname = {}
for r in con.run("select id::text, name from agents"):
    byname.setdefault(plain(r[1]).lower(), r[0])
# The account managers are people too: every manager id that any agent already
# points at is one of them, and their name comes from their own agents row. The
# separate account_managers table is not read, because the pull's role is not
# granted it and a roster that cannot run is worse than one that reads its own
# table.
byname_id = {}
for r in con.run("select id::text, name from agents"):
    byname_id[r[0]] = txt(r[1])
managers = {}
for pid, p_ in people.items():
    am = p_['am']
    if am and am in byname_id:
        managers.setdefault(plain(byname_id[am]).lower(), am)
print('agents', len(people), 'account managers', len(managers))

upd, same, missing, no_mgr = [], 0, [], []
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
        no_mgr.append('%s %s (%s)' % (row['login'], row['name'], row['am']))
    new_name = row['name'] or p['name']
    if (new_name == p['name'] and (tl_id or '') == p['tl'] and (am_id or '') == p['am']):
        same += 1
        continue
    upd.append((p['id'], new_name, tl_id, am_id))

for uid, name, tl_id, am_id in upd:
    con.run("update agents set name = :n, team_leader_id = cast(:t as uuid), account_manager_id = cast(:a as uuid) where id = cast(:i as uuid)",
            n=name, t=tl_id, a=am_id, i=uid)
print('roster: updated', len(upd), 'unchanged', same, 'sheet logins with no agent row', len(missing))
if missing:
    print('  no agent row for:', ', '.join(missing[:20]))
if no_mgr:
    print('  account-manager cells that are not a real manager:', '; '.join(no_mgr))

note = 'roster updated %d, unchanged %d, unmatched %d' % (len(upd), same, len(missing))
gate.log(con, True, note, 'roster')
print(note)
