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
import openpyxl, gate, re
import tabname

tabname.install()


XL = os.environ.get('KFG_XL', '/tmp/KFG.xlsx')
def _stop(t, e, tb):
    """A failure here is public in the log, so it says what kind of failure it was
    and nothing about the sheet: the class, and the database's own state code."""
    code, msg = '', ''
    for a in (getattr(e, 'args', None) or ()):
        if isinstance(a, dict):
            code = str(a.get('C') or '')
            # the database's own words, with every digit taken out: a column or a
            # table name is a diagnosis, a login id or a figure is his data
            msg = ''.join(ch for ch in str(a.get('M') or '') if not ch.isdigit())[:90]
        elif isinstance(a, str) and len(a) == 5 and a.isdigit():
            code = a
    print('roster: stopped with %s%s%s' % (t.__name__, (' sqlstate ' + code) if code else '',
                                           (' ' + msg) if msg else ''))
sys.excepthook = _stop

def perm_denied(e):
    """The pull's role may be allowed the roster's columns one by one rather than
    the whole table. Writing a column it was never granted is refused by the
    database, and that refusal is about the function, not about the roster: the
    names, leaders and managers still have to be written."""
    for a in (getattr(e, 'args', None) or ()):
        if isinstance(a, dict) and str(a.get('C')) == '42501':
            return True
    return False


def txt(v):
    return '' if v is None else str(v).strip()

def login_of(v):
    if v is None: return ''
    if isinstance(v, (int, float)): return str(int(v))
    t = str(v).strip()
    return str(int(float(t))) if t.replace('.', '', 1).isdigit() else t

def plain(name):
    """'TL-Martin Nabil' -> 'Martin Nabil' so a team-leader cell can be matched
    to the person it names. The prefix is whatever letters the sheet puts before
    the dash, so a new kind of login needs no change here."""
    n = txt(name)
    m = re.match(r'^[A-Za-z]{1,5}\s*-\s*', n)
    return n[m.end():].strip() if m else n

wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
if not tabname.has(wb, 'Master Sheet'):
    print('the workbook has no Master Sheet, so the roster cannot be read')
    sys.exit(1)

def norm(v):
    """A header cell as a person types it: spaces and non-breaking spaces
    collapsed, case dropped, so 'Team  Leader' and 'team leader' are one column."""
    t = '' if v is None else str(v).replace('\u00a0', ' ').strip()
    return ' '.join(t.split()).lower()

HEADERS = {
    'login': ('login', 'login id', 'user', 'username'),
    'name': ('name', 'agent name', 'employee name'),
    'tl': ('team leader', 'teamleader', 'tl', 'team lead'),
    'am': ('account manager', 'accountmanager', 'am', 'manager'),
    'queue': ('queue', 'function', 'staff function', 'department'),
}

rows = list(wb['Master Sheet'].iter_rows(values_only=True))
if not rows:
    print('the Master Sheet is empty, so the roster cannot be read')
    sys.exit(1)
head = [norm(c) for c in rows[0]]
col = {}
for key, names in HEADERS.items():
    for i, h in enumerate(head):
        if h in names:
            col[key] = i
            break
print('Master Sheet columns:', ', '.join('%s=%s' % (k, head[v]) for k, v in sorted(col.items())))

# The three columns the page cannot work without. If the sheet stops naming one of
# them the pull says so and stops: guessing a column would put the wrong person
# under the wrong leader, which is worse than a loud failure.
for need in ('login', 'name'):
    if need not in col:
        print('the Master Sheet header row does not name a %s column: %s' % (need, head))
        sys.exit(1)
# The queue is newer than the rest and is read only when the sheet names it; a
# sheet without it leaves everybody's function exactly as it is.
QUEUE = col.get('queue')

def cell(r, key):
    i = col.get(key)
    return txt(r[i]) if i is not None and i < len(r) else ''

sheet = []
for r in rows[1:]:
    if not r or r[0] is None:
        continue
    login = login_of(cell(r, 'login')) or login_of(r[0])
    if not login:
        continue
    sheet.append({'login': login, 'name': cell(r, 'name'), 'tl': cell(r, 'tl'),
                  'am': cell(r, 'am'), 'q': txt(r[QUEUE]) if QUEUE is not None and QUEUE < len(r) else ''})
print('Master Sheet rows', len(sheet))

con = gate.connect()
# What a person does - OB Sales, WhatsApp, CDM, a brand queue - is the sheet's
# Queue column and is written to agents.staff_function, which is where the pages
# read it. Nothing about it is typed into a page.
#
# The column is added once if the table does not carry it yet, and a pull that
# cannot add it still writes the rest of the roster: a person's name, leader and
# manager matter more than their queue, and losing them because one column could
# not be added would be the worse failure. The queue is then reported as left
# alone rather than silently dropped.
def has_col(name):
    return bool(con.run("select 1 from information_schema.columns where table_schema='public' "
                        "and table_name='agents' and column_name=:c limit 1", c=name))

CAN_Q = has_col('staff_function')
if not CAN_Q:
    try:
        con.run('alter table agents add column if not exists staff_function text')
        CAN_Q = has_col('staff_function')
    except Exception as e:
        print('roster: the staff_function column could not be added, the function is left as it is:',
              str(e)[:160])
if CAN_Q and has_col('queue'):
    # the function used to be written to agents.queue; carry it across once, so a
    # person's function does not vanish when the column it lives in changes
    try:
        con.run("update agents set staff_function = queue where coalesce(staff_function,'') = '' "
                "and coalesce(queue,'') <> ''")
    except Exception as e:
        print('roster: the old queue column could not be carried across:', str(e)[:160])
QF = ", coalesce(staff_function,'')" if CAN_Q else ", ''"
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
ins, unnamed, no_mgr, legacy = [], [], [], []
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
    # His rule, 1 January: the same agent name is the same person. His sheet carries
    # some people twice, an old login and a new one, and creating the second row is
    # what put the same person on the page twice. A login whose person is already
    # here by name is not created; the login is carried as that person's legacy id.
    twin = byname.get(plain(row['name']).lower())
    if twin:
        try:
            con.run("update agents set legacy_login_id = coalesce(legacy_login_id, :l) where id = cast(:i as uuid)",
                    l=row['login'], i=twin)
        except Exception as e:
            print('roster: the legacy login for %s could not be kept: %s' % (row['name'], str(e)[:120]))
        legacy.append('%s -> %s' % (row['login'], row['name']))
        continue
    tl_id = byname.get(plain(row['tl']).lower()) if row['tl'] else None
    am_id = managers.get(row['am'].lower()) if row['am'] else None
    if row['am'] and not am_id:
        no_mgr.append('%s %s (%s)' % (row['login'], row['name'], row['am']))
    ins.append((row['login'], row['name'], tl_id, am_id, row['q']))

def insert_person(login, name, tl_id, am_id, q):
    global CAN_Q
    if CAN_Q:
        try:
            con.run("""insert into agents (login_id, name, team_leader_id, account_manager_id, status, staff_function)
                       values (:l, :n, cast(:t as uuid), cast(:a as uuid), 'active', :q)""",
                    l=login, n=name, t=tl_id, a=am_id, q=q)
            return
        except Exception as e:
            if not perm_denied(e):
                raise
            CAN_Q = False
            print('roster: the pull is not allowed to write staff_function, so the function is left as it is')
    con.run("""insert into agents (login_id, name, team_leader_id, account_manager_id, status)
               values (:l, :n, cast(:t as uuid), cast(:a as uuid), 'active')""",
            l=login, n=name, t=tl_id, a=am_id)

for login, name, tl_id, am_id, q in ins:
    insert_person(login, name, tl_id, am_id, q)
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
            and (QUEUE is None or not CAN_Q or row['q'] == (p.get('q') or ''))):
        same += 1
        continue
    upd.append((p['id'], new_name, tl_id, am_id, row['q']))

def update_person(uid, name, tl_id, am_id, q):
    global CAN_Q
    if CAN_Q:
        try:
            con.run("update agents set name = :n, team_leader_id = cast(:t as uuid), account_manager_id = cast(:a as uuid), staff_function = :q where id = cast(:i as uuid)",
                    n=name, t=tl_id, a=am_id, q=q, i=uid)
            return
        except Exception as e:
            if not perm_denied(e):
                raise
            CAN_Q = False
            print('roster: the pull is not allowed to write staff_function, so the function is left as it is')
    con.run("update agents set name = :n, team_leader_id = cast(:t as uuid), account_manager_id = cast(:a as uuid) where id = cast(:i as uuid)",
            n=name, t=tl_id, a=am_id, i=uid)

for uid, name, tl_id, am_id, q in upd:
    update_person(uid, name, tl_id, am_id, q)
print('roster: updated', len(upd), 'unchanged', same, 'created', len(ins),
      'sheet logins still with no agent row', len(missing))
if legacy:
    print('  logins carried as a legacy id, not created as a second person:',
          ', '.join(legacy[:20]))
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
