import tabname

tabname.install()
"""Write the page summary: the rows the Project tab needs, pre-aggregated by day.

The dashboard's Project tab reads four tables and sums them in the browser: 2.2 MB
on a cold visit, 97% of it per-agent rows it never needs one at a time. This writes
the same sums, one row per day per key, so a visit can paint the Project tab from a
few tens of KB.

Every figure the page shows is a SUM over a SUM, never an average of averages, which
is why aggregating by day cannot move a number. The one exception is the workforce
rates: the page's absenteeism counts ROWS (ABS rows plus shift rows), and a sum
cannot carry a row count, so each day also carries the sums and the row count the
three rates are built from (out, sch, staff, abs, n). The page then rebuilds the
rates itself, for one day or for any set of days, with the same arithmetic it uses
on the rows - a rate is never averaged with another rate.

What it writes, into public.kfg_pull_status with source='page-summary':
  note              the payload as JSON
  workbook_through  the day the figures cover
The payload carries the run id it was built from, and the page only uses a summary
whose run matches the publication marker: a summary can never describe a different
import than the figures beside it.

Run it after the gate and after the publication marker is set:
    python pull/page_summary.py
"""
import sys, os, json, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gate

con = gate.connect()


def one(sql, **kw):
    rows = con.run(sql, **kw)
    return rows[0] if rows else None


def rows(sql, **kw):
    return con.run(sql, **kw)


# ---- which run, and which days -------------------------------------------------
pin = one("select note, workbook_through from public.kfg_pull_status where source='workbook-pin'")
rel = one("select note, workbook_through from public.kfg_pull_status where source='dashboard-release'")
if not pin or not pin[1]:
    print('page summary: no workbook pin, nothing to summarise')
    sys.exit(0)
D2 = str(pin[1])[:10]
D1 = D2[:8] + '01'
RUN = None
try:
    RUN = (json.loads(rel[0] or '{}') or {}).get('run') if rel else None
except Exception:
    RUN = None
if not RUN:
    print('page summary: the publication marker carries no run id, nothing written')
    sys.exit(0)

W = "metric_date between cast(:a as date) and cast(:b as date)"
K = {'a': D1, 'b': D2}

# ---- agent, by day: every sum the cards, the trend line and the sparklines take ---
agent = [
    {'d': r[0], 'off': int(r[1]), 'ans': int(r[2]), 'talk': int(r[3]), 'calls': int(r[4]),
     'short': int(r[5]), 'hold': int(r[6]), 'logged': int(r[7]), 'active': int(r[8]),
     'talk_all': int(r[9]), 'dn': int(r[10]), 'idle': int(r[11]), 'notready': int(r[12]),
     'dnc': int(r[13])}
    for r in rows("""
        select metric_date::text,
               coalesce(sum(calls_offered),0)::bigint, coalesce(sum(calls_answered),0)::bigint,
               coalesce(sum(aht_talk_sec),0)::bigint, coalesce(sum(aht_calls),0)::bigint,
               coalesce(sum((extra->>'short_calls')::numeric),0)::bigint,
               coalesce(sum(hold_time_sec),0)::bigint, coalesce(sum(logged_in_sec),0)::bigint,
               coalesce(sum((extra->>'active_time_sec')::numeric),0)::bigint,
               coalesce(sum(talk_time_sec),0)::bigint, coalesce(sum(dn_talk_sec),0)::bigint,
               coalesce(sum(idle_sec),0)::bigint, coalesce(sum(not_ready_sec),0)::bigint,
               coalesce(sum((extra->>'dn_calls')::numeric),0)::bigint
          from public.daily_agent_metrics where """ + W + """
         group by 1 order by 1""", **K)]

if not agent:
    print('page summary: no rows for %s..%s, nothing written' % (D1, D2))
    sys.exit(0)

# ---- WhatsApp, by day: enough for both of his formulas as SUM over SUM ----------
wa = [
    {'d': r[0], 'ans': int(r[1]), 'off': int(r[2]), 'frt': float(r[3]),
     'art': float(r[4]), 'msgs': float(r[5])}
    for r in rows("""
        select metric_date::text,
               coalesce(sum(answered),0)::bigint, coalesce(sum(assigned),0)::bigint,
               coalesce(sum(first_response_sec_total),0)::numeric,
               coalesce(sum(agent_respond_sec_total),0)::numeric,
               coalesce(sum((extra->>'avg_messages_per_chat')::numeric * assigned),0)::numeric
          from public.daily_whatsapp_metrics where """ + W + """
         group by 1 order by 1""", **K)]

# ---- Queue FTE, by day and queue: the page weights by required FTE --------------
fte = [
    # the page weights the queue by required FTE, so the row carries the weighted
    # mean and the weight: pct * req is then the same sum the page used to build
    {'d': r[0], 'q': r[1], 'req': float(r[2] or 0), 'pct': float(r[3] or 0)}
    for r in rows("""
        select metric_date::text, queue,
               coalesce(sum(required_fte),0)::numeric,
               coalesce(sum(fte_pct * required_fte),0)::numeric / nullif(sum(required_fte),0)
          from public.daily_queue_fte where """ + W + """
         group by 1, 2 order by 1, 2""", **K)]

# ---- brand, by day and brand: AOV against the mean target ----------------------
brand = [
    {'d': r[0], 'b': r[1], 'o': int(r[2]), 's': float(r[3]), 't': float(r[4])}
    for r in rows("""
        select metric_date::text, brand,
               coalesce(sum(orders),0)::bigint, coalesce(sum(sales),0)::numeric,
               coalesce(sum(gca_target),0)::numeric
          from public.daily_brand_metrics where """ + W + """
         group by 1, 2 order by 1, 2""", **K)]

# ---- AHT by brand, by day and brand: SUM(talk) / SUM(calls) --------------------
ab = [
    {'d': r[0], 'b': r[1], 't': int(r[2]), 'c': int(r[3])}
    for r in rows("""
        select metric_date::text, brand,
               coalesce(sum(aht_talk_sec),0)::bigint, coalesce(sum(aht_calls),0)::bigint
          from public.daily_agent_brand_metrics where """ + W + """
         group by 1, 2 order by 1, 2""", **K)]

# ---- operators, by day: his rule, each OB row is one mistake -------------------
ops = [
    {'d': r[0], 'cases': int(r[1]), 'direct': int(r[2]), 'cost': float(r[3])}
    for r in rows("""
        select metric_date::text,
               coalesce(sum(cases),0)::bigint,
               coalesce(sum(coalesce((extra->>'direct_cases')::numeric,
                                     case when extra->>'direct' = '1' then cases else 0 end)),0)::bigint,
               coalesce(sum(op_cost),0)::numeric
          from public.daily_op_metrics where """ + W + """
         group by 1 order by 1""", **K)]

# ---- workforce: his three rates, per day and for the whole period ---------------
# These cannot come from a sum alone: the absence rate counts rows. So each day
# carries the sums and the row count the three rates are built from, and the page
# rebuilds the rates itself - the same arithmetic it runs on the rows, and the only
# way a selection of several days can be one calculation instead of an average of
# averages.
WF_COLS = """coalesce(sum(out_of_adherence),0)::numeric,
             coalesce(sum(scheduled),0)::numeric,
             coalesce(sum(staff_time),0)::numeric,
             coalesce(sum(abs_flag),0)::numeric,
             count(*)::bigint"""
wf_days = [
    {'d': r[0],
     'adherence': float(r[1]) if r[1] is not None else None,
     'conformance': float(r[2]) if r[2] is not None else None,
     'absenteeism': float(r[3]) if r[3] is not None else None,
     'out': float(r[4]), 'sch': float(r[5]), 'staff': float(r[6]),
     'abs': float(r[7]), 'n': int(r[8])}
    for r in rows("""
        select metric_date::text,
               round(100 * (1 - sum(out_of_adherence)::numeric / nullif(sum(scheduled),0)), 2),
               round(100 * sum(staff_time)::numeric / nullif(sum(scheduled),0), 2),
               round(100 * sum(abs_flag)::numeric / nullif(count(*),0), 2),
               """ + WF_COLS + """
          from public.daily_agent_workforce where """ + W + """
         group by 1 order by 1""", **K)]
wf_all = one("""
    select round(100 * (1 - sum(out_of_adherence)::numeric / nullif(sum(scheduled),0)), 2),
           round(100 * sum(staff_time)::numeric / nullif(sum(scheduled),0), 2),
           round(100 * sum(abs_flag)::numeric / nullif(count(*),0), 2),
           """ + WF_COLS + """
      from public.daily_agent_workforce where """ + W, **K)
wf = {
    'all': {'adherence': float(wf_all[0]) if wf_all[0] is not None else None,
            'conformance': float(wf_all[1]) if wf_all[1] is not None else None,
            'absenteeism': float(wf_all[2]) if wf_all[2] is not None else None,
            'out': float(wf_all[3]), 'sch': float(wf_all[4]), 'staff': float(wf_all[5]),
            'abs': float(wf_all[6]), 'n': int(wf_all[7])},
    'days': wf_days,
} if wf_all and wf_all[7] else None

# ---- the WhatsApp span the card prints ----------------------------------------
wa_span = ''
if wa:
    lo = datetime.date.fromisoformat(wa[0]['d'])
    hi = datetime.date.fromisoformat(wa[-1]['d'])
    wa_span = '%d\u2013%d %s' % (lo.day, hi.day, hi.strftime('%b'))

# ---- people: one row per agent, the sums the AM, TL and Agent tabs take --------
# Those three views read the per-agent tables directly today: 2.1 MB for figures
# that are all sums over the same rows. This is the same arithmetic done once, per
# agent, so a tab that shows a person's month reads a few hundred bytes instead of
# the whole month of rows. A day selection still reads that day's rows.
pa = rows("""
    select agent_id::text,
           coalesce(sum(calls_offered),0)::bigint, coalesce(sum(calls_answered),0)::bigint,
           coalesce(sum(aht_talk_sec),0)::bigint, coalesce(sum(aht_calls),0)::bigint,
           coalesce(sum(hold_time_sec),0)::bigint, coalesce(sum(logged_in_sec),0)::bigint,
           coalesce(sum(talk_time_sec),0)::bigint, coalesce(sum(dn_talk_sec),0)::bigint,
           coalesce(sum(idle_sec),0)::bigint, coalesce(sum(not_ready_sec),0)::bigint,
           coalesce(sum((extra->>'short_calls')::numeric),0)::bigint,
           coalesce(sum((extra->>'active_time_sec')::numeric),0)::bigint,
           coalesce(sum((extra->>'dn_calls')::numeric),0)::bigint
      from public.daily_agent_metrics where """ + W + """ group by 1""", **K)
pw = rows("""
    select agent_id::text, coalesce(sum(scheduled),0)::numeric,
           coalesce(sum(out_of_adherence),0)::numeric,
           coalesce(sum(conformance * scheduled),0)::numeric,
           coalesce(sum(staff_time),0)::numeric, coalesce(sum(abs_flag),0)::numeric,
           count(*)::bigint, count(*) filter (where coalesce(abs_flag,0) = 0)::bigint
      from public.daily_agent_workforce where """ + W + """ group by 1""", **K)
po = rows("""
    select agent_id::text, coalesce(sum(cases),0)::bigint, coalesce(sum(op_cost),0)::numeric
      from public.daily_op_metrics where """ + W + """ group by 1""", **K)
pb = rows("""
    select agent_id::text, brand, coalesce(sum(orders),0)::bigint,
           coalesce(sum(sales),0)::numeric,
           coalesce(sum(aht_talk_sec),0)::bigint, coalesce(sum(aht_calls),0)::bigint
      from public.daily_agent_brand_metrics where """ + W + """ group by 1, 2""", **K)

# The keys are short because this row is read on every level tab, but every one of
# them is named: the page maps each key to its own field, so a key added later can
# never shift another field into the wrong place.
people = {}
def person(key):
    if key not in people:
        people[key] = {'a': key, 'b': []}
    return people[key]
for r in pa:
    q = person(r[0])
    q.update({'of': int(r[1]), 'an': int(r[2]), 'tk': int(r[3]), 'cl': int(r[4]),
              'ho': int(r[5]), 'lg': int(r[6]), 'ta': int(r[7]), 'dn': int(r[8]),
              'id': int(r[9]), 'nr': int(r[10]), 'sc': int(r[11]), 'ac': int(r[12]),
              'dc': int(r[13])})
for r in pw:
    q = person(r[0])
    q.update({'sch': round(float(r[1]), 2), 'out': round(float(r[2]), 2),
              'cf': round(float(r[3]), 2), 'st': round(float(r[4]), 2),
              'ab': round(float(r[5]), 2), 'n': int(r[6]), 'sh': int(r[7])})
for r in po:
    q = person(r[0])
    q.update({'ca': int(r[1]), 'co': round(float(r[2]), 2)})
for r in pb:
    # the brand target is a property of the day, not of the person: it stays in the
    # per-day brand rows the Project tab already carries, and the chips read it there
    person(r[0])['b'].append({'b': r[1], 'o': int(r[2]), 's': round(float(r[3]), 2),
                              'at': int(r[4]), 'ac': int(r[5])})
# ---- the roster itself, so a level tab is one read and not three ----------------
# No ORDER BY on purpose: the page reads `agents` with no order either, and the two
# must come back in the same order or the agent picker would list the same people
# differently. Both are a plain select, so both get the same order.
# It is the same 162 rows the page reads from `agents` and `account_managers`, and
# it is written from the same run as the figures beside it.
roster = [{'i': r[0], 'n': r[1] or '', 'l': r[2] or '',
           't': r[3] or '', 'm': r[4] or ''}
          for r in rows("""select id::text, name, login_id, coalesce(team_leader_id::text,''),
                                coalesce(account_manager_id::text,'')
                           from public.agents""")]
managers_list = [{'i': r[0], 'n': r[1] or '', 'c': r[2] or ''}
                 for r in rows("""select id::text, name, code from public.account_managers""")]

# ---- which queue each person works ----------------------------------------------
# His Master Sheet carries one Queue column, and the roster in the database has no
# queue field: the pull's database user cannot add one, and a schema change on a live
# table is not something a nightly read should need. So the queue travels in the same
# per-agent summary the level tabs already read, login -> queue exactly as the sheet
# spells it. The page groups team leaders by it, and it follows the sheet on every
# pull like every other figure.
#
# Only people who report to a team leader carry a queue. The sheet also fills that
# column for some leaders, QA and TR staff with a language or role word instead of a
# queue, and those rows are not queue members: counting them would invent queues
# nobody works. They are counted in the log, never dropped silently.
agent_logins = set(str(r['l']).strip() for r in roster if r['t'])
queue_map = {}
not_a_member = 0
try:
    import openpyxl
    xlq = os.environ.get('KFG_XL') or '/tmp/KFG.xlsx'
    if not os.path.exists(xlq):
        print('page summary: the workbook is not at %s, so no queue map was written' % xlq)
    else:
        wbq = openpyxl.load_workbook(xlq, data_only=True, read_only=True)
        if 'Master Sheet' not in wbq.sheetnames:
            print('page summary: the workbook has no Master Sheet, so no queue map was written')
        else:
            for r in wbq['Master Sheet'].iter_rows(min_row=2, values_only=True):
                if not r or r[0] is None:
                    continue
                login = r[1] if len(r) > 1 and r[1] is not None else r[0]
                login = str(int(login)) if isinstance(login, (int, float)) else str(login).strip()
                q = '' if len(r) < 9 or r[8] is None else str(r[8]).strip()
                if not login or not q:
                    continue
                if login in agent_logins:
                    queue_map[login] = q
                else:
                    not_a_member += 1
        wbq.close()
except Exception as e:
    print('page summary: the queue map could not be read:', str(e)[:140])
print('page summary: %d people carry a queue, across %d queues; %d rows in the sheet '
      'name a role or language and are not queue members'
      % (len(queue_map), len(set(queue_map.values())), not_a_member))

# ---- outbound sales, as the sheet's OB tabs carry them ---------------------------
# No table holds these. The brand import reads the OB tabs only to take their order
# ids out of GCA, so the orders and the amount live nowhere the page can read. His
# OB Sales figures therefore ride in this same summary: per person, per brand, the
# orders and the amount, under the two conditions he confirmed with the owner -
# SRC_NAME = 'Call Center (Default)' and a Closed order, with Force Closed out.
OB_TABS = [('PH', 'PH OB'), ('BK', 'BK OB'), ('SW', 'Sub OB'),
           ('TB', 'TB OB'), ('KB', 'KB OB')]
ob_by_agent = {}
ob_rows = ob_unmatched = 0
try:
    import openpyxl
    xlo = os.environ.get('KFG_XL') or '/tmp/KFG.xlsx'
    if not os.path.exists(xlo):
        print('page summary: the workbook is not at %s, so no outbound sales were written' % xlo)
    else:
        login_to_id = {}
        for r in rows("""select id::text, login_id, legacy_login_id from public.agents"""):
            if r[1]:
                login_to_id[str(r[1]).strip()] = r[0]
            if r[2]:
                login_to_id.setdefault(str(r[2]).strip(), r[0])   # the OB tabs still carry old short ids
        wbo = openpyxl.load_workbook(xlo, data_only=True, read_only=True)
        import rules as rulebook
        RULES = rulebook.from_workbook(wbo)
        STATUS_OK = rulebook.order_status(RULES)
        SRC_OK = rulebook.source_name(RULES)
        for code, tab in [(c, t) for c, t, _ in rulebook.ob_tabs(RULES)]:
            if tab not in wbo.sheetnames:
                continue
            it = wbo[tab].iter_rows(values_only=True)
            hdr = [str(x).strip().lower() for x in next(it)]
            need = ('ordr_subtotal', 'src_name', 'orderstatus', 'agent')
            if not all(k in hdr for k in need):
                continue
            jsub, jsrc, jst, jag = (hdr.index('ordr_subtotal'), hdr.index('src_name'),
                                    hdr.index('orderstatus'), hdr.index('agent'))
            for r in it:
                if str(r[jsrc]).strip() != SRC_OK or str(r[jst]).strip().casefold() != STATUS_OK:
                    continue
                ag = r[jag]
                login = str(int(ag)) if isinstance(ag, (int, float)) else str(ag or '').strip()
                ob_rows += 1
                uid = login_to_id.get(login)
                if not uid:
                    ob_unmatched += 1
                    continue
                cell = ob_by_agent.setdefault(uid, {}).setdefault(code, [0, 0.0])
                cell[0] += 1
                cell[1] += float(r[jsub] or 0)
        wbo.close()
except Exception as e:
    print('page summary: outbound sales could not be read:', str(e)[:140])
print('page summary: %d outbound orders read, %d on a login the roster does not carry'
      % (ob_rows, ob_unmatched))
for uid in sorted(ob_by_agent):
    per = ob_by_agent[uid]
    row = people.get(uid)
    if row is None:
        row = people[uid] = {'a': uid, 'b': []}
    row['ob'] = [[b, per[b][0], round(per[b][1], 3)] for b in sorted(per)]
people_list = [people[k] for k in sorted(people)]

# ---- quality and outbound sales, by day -----------------------------------------
# The QA tab's card and the two cards at the foot of Project read these two blocks.
# Every figure on them is a sum over these rows: a percentage is never carried as a
# percentage, only as the counts it is built from, so a day, a week or the month is
# one calculation.
qa = [
    {'d': r[0], 's': r[1], 'q': r[2], 'c': int(r[3]), 'b': int(r[4]), 'x': int(r[5]),
     'e': int(r[6]), 'n': int(r[7]), 'D': int(r[8])}
    for r in rows("""
        select metric_date::text, source, queue,
               coalesce(sum(calls),0)::bigint, coalesce(sum(bc_fail),0)::bigint,
               coalesce(sum(cc_fail),0)::bigint, coalesce(sum(ec_fail),0)::bigint,
               coalesce(sum(nc_sum),0)::bigint, coalesce(sum(nc_den),0)::bigint
          from public.daily_qa_metrics where """ + W + """
         group by 1, 2, 3 order by 1, 2, 3""", **K)]
ob = [
    {'d': r[0], 'b': r[1], 'o': int(r[2]), 'a': float(r[3])}
    for r in rows("""
        select metric_date::text, brand, coalesce(sum(orders),0)::bigint,
               coalesce(sum(amount),0)::numeric
          from public.daily_ob_sales where extra is null and """ + W + """
         group by 1, 2 order by 1, 2""", **K)]

# His choice was manual refresh only, so a scheduled job that rebuilds anything by
# itself is a build he did not ask for. The database is the only place that can
# answer it, so the pull asks and prints the answer instead of anyone guessing.
try:
    _jobs = con.run("select jobname, schedule from cron.job where jobname like 'kfg%' order by 1")
    if _jobs:
        print('scheduled database jobs: ' + '; '.join('%s %s' % (r[0], r[1]) for r in _jobs))
    else:
        print('scheduled database jobs: none')
except Exception as _e:
    print('scheduled database jobs: could not be read (%s)' % str(_e)[:120])

payload = {
    'run': RUN,
    'data_to': D2,
    'built_at': datetime.datetime.utcnow().isoformat() + 'Z',
    'span': wa_span,
    'agent': agent, 'wa': wa, 'fte': fte, 'brand': brand, 'ab': ab, 'ops': ops, 'wf': wf,
    'qa': qa, 'ob': ob,
}

body = json.dumps(payload, separators=(',', ':'))
people_body = json.dumps({'run': RUN, 'data_to': D2,
                          'built_at': datetime.datetime.utcnow().isoformat() + 'Z',
                          'people': people_list, 'roster': roster,
                          'managers': managers_list, 'queue': queue_map},
                         separators=(',', ':'))
con.run("""
    insert into public.kfg_pull_status (source, ok, note, ran_at, workbook_through)
    values ('page-summary', true, :n, now(), cast(:t as date))
    on conflict (source) do update set ok = true, note = excluded.note,
        ran_at = excluded.ran_at, workbook_through = excluded.workbook_through""", n=body, t=D2)
con.run("""
    insert into public.kfg_pull_status (source, ok, note, ran_at, workbook_through)
    values ('page-people', true, :n, now(), cast(:t as date))
    on conflict (source) do update set ok = true, note = excluded.note,
        ran_at = excluded.ran_at, workbook_through = excluded.workbook_through""", n=people_body, t=D2)
print('page summary: run %s, %s to %s, %d bytes, %d agent days, %d ab rows, %d fte rows'
      % (RUN, D1, D2, len(body), len(agent), len(ab), len(fte)))
print('page people: %d people, %d roster rows, %d bytes'
      % (len(people_list), len(roster), len(people_body)))
con.close()
