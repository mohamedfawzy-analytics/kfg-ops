"""His Master Sheet is the roster.

Every person's name, team leader and account manager comes from that sheet and
from nowhere else. Until now nothing in the pull wrote the agents table: it was
seeded once, so a row he corrected in the sheet never reached the page and a
person could sit under the wrong manager, or under none, indefinitely.

This reads the sheet by login and updates the roster in place. It never changes an
id, and never invents a manager: an account-manager
cell that is not a real account manager (QA, TR, blank) leaves the person with
no account manager, which is exactly what the sheet says.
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

# ---- a login the sheet has renamed ------------------------------------------------
# A person can be in the sheet under an Avaya login while the page still holds him
# under a placeholder one (TL-YOUSSEF-ESSAM). The sheet is the source of truth for
# the login, so the row is renamed to the sheet's login. The id does not change, so
# every team link that points at the person survives, and the old login is kept in
# legacy_login_id.
alias_of = {}
for login, p in people.items():
    if any(login.upper().startswith(pre) for pre in PREFIXES):
        alias_of.setdefault(plain(p['name']).lower(), []).append((login, p))
sheet_logins = set(row['login'] for row in sheet)
renamed = []
for row in sheet:
    if row['login'] in people:
        continue
    cands = alias_of.get(plain(row['name']).lower(), [])
    if len(cands) != 1:
        continue          # no name match, or more than one: the sheet does not settle it
    old_login, p = cands[0]
    try:
        con.run("update agents set login_id = :new, legacy_login_id = coalesce(legacy_login_id, :old) where id = cast(:i as uuid)",
                new=row['login'], old=old_login, i=p['id'])
    except Exception as e:
        # A rename the database refuses must not stop the pull: the page keeps the
        # login it had, and the reason is printed so it can be fixed.
        print('roster: rename %s -> %s refused: %s' % (old_login, row['login'], str(e)[:200]))
        refusals.append('rename %s: %s' % (row['login'], str(e)[:120]))
        continue
    people[row['login']] = p
    people.pop(old_login, None)
    renamed.append('%s -> %s' % (old_login, row['login']))
if renamed:
    print('roster: logins renamed to the sheet:', ', '.join(renamed))

# ---- a login the sheet no longer has -----------------------------------------------
# His rule: the Master Sheet is the roster, so a login that is not in it is removed,
# not kept inactive. A row is only removed when nothing on the page depends on it: no
# metric row points at its id, nobody reports to it, and the sheet does not name the
# person under another login. Anything else is left in place and reported, because a
# wrong removal is a missing person on the page, not a missing row.
sheet_all = set()
for r in wb['Master Sheet'].iter_rows(min_row=2, values_only=True):
    if not r:
        continue
    for v in (r[0], r[1]):
        k = login_of(v)
        if k:
            sheet_all.add(k)
sheet_names = set(plain(row['name']).lower() for row in sheet if row['name'])
referenced = set()
for col in ('team_leader_id', 'account_manager_id'):
    try:
        for r in con.run("select distinct %s::text from agents where %s is not null" % (col, col)):
            referenced.add(r[0])
    except Exception as e:
        referenced.add('?')      # cannot tell who reports to whom: remove nobody
        print('roster: could not read %s, no removal this pull: %s' % (col, str(e)[:160]))
removed, kept, refusals = [], [], []
for login, p in list(people.items()):
    if login in sheet_all:
        continue
    if plain(p['name']).lower() in sheet_names:
        kept.append('%s (%s, the sheet has him under another login)' % (login, p['name']))
        continue
    if p['id'] in referenced:
        kept.append('%s (%s, someone reports to him)' % (login, p['name']))
        continue
    used = 0
    for t in ('daily_agent_metrics', 'daily_agent_brand_metrics', 'daily_agent_workforce'):
        try:
            for r in con.run("select count(*) from %s where agent_id = cast(:i as uuid)" % t, i=p['id']):
                used += int(r[0] or 0)
        except Exception as e:
            used += 1     # cannot tell whether the page needs him: keep the row
    if used:
        kept.append('%s (%s, %d metric rows)' % (login, p['name'], used))
        continue
    try:
        con.run("delete from agents where id = cast(:i as uuid)", i=p['id'])
    except Exception as e:
        # The row is still referenced somewhere the guard does not know about: the
        # person stays on the page and the reason is printed, because a refused
        # removal must not stop the pull.
        kept.append('%s (%s, the database refused: %s)' % (login, p['name'], str(e)[:160]))
        refusals.append('remove %s: %s' % (login, str(e)[:120]))
        continue
    removed.append('%s (%s)' % (login, p['name']))
    people.pop(login, None)
print('roster: removed', len(removed), 'not in the sheet:', ', '.join(removed) if removed else '-')
if kept:
    print('  left in place although not in the sheet:', '; '.join(kept))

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
        # the sheet names a manager we cannot resolve: leave the row as it is
        no_mgr.append('%s %s (%s)' % (row['login'], row['name'], row['am']))
        am_id = p['am'] or None
        keep_am = True
    else:
        keep_am = False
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
if refusals:
    note += '; the database refused %d roster write(s): %s' % (len(refusals), refusals[0].replace('\n', ' ')[:160])
# TEMPORARY diagnostic: why the sheet's login for a person did not reach his row.
note += ('; diag sheet %d agents %d alias-rows %d sheet-has-845334 %s agents-has-845334 %s '
         'sheet-all %d seven-present %d rename-cands %d' % (
             len(sheet), len(people), len(alias_of),
             'yes' if '845334' in sheet_logins else 'no',
             'yes' if '845334' in people else 'no',
             len(sheet_all), sum(1 for x in ('840078', '844268', '844283', '844874', '845448', '845479', '845933') if x in people),
             len(alias_of.get('youssef essam tadrous', []))))
gate.log(con, True, note, 'roster')
print(note)
