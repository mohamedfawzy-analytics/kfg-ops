"""Write the page summary: the figures the Project tab shows, pre-aggregated.

The dashboard's Project tab used to read four tables and sum them in the browser:
2.2 MB on every cold visit, 97% of it per-agent rows the Project tab never needs
one at a time. This step writes the same figures, already summed, into one small
row, so a visit can paint the Project tab from a few KB.

Every figure here is a SUM over a SUM, never an average of averages, which is why
pre-aggregating cannot move a number. The formulas are copied from the page's own
compute()/computeWorkforce()/computeOps() in app.html, and the comparison harness
checks the rendered page cell by cell against them.

What it writes, into public.kfg_pull_status with source='page-summary':
  note             the payload as JSON
  workbook_through the day the figures cover
The payload carries the run id it was built from. The page only uses a summary
whose run matches the publication marker, so a summary can never describe a
different import than the figures next to it.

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

# ---- the per-day sums the trend charts and the cards are built from ------------
# Same eight fields the page sums per day in renderTrend() and renderSparks(), plus
# the period totals compute() needs. One GROUP BY produces both: the totals are the
# sums of these rows.
day = rows("""
    select metric_date::text as d,
           coalesce(sum(calls_offered),0)::bigint as off,
           coalesce(sum(calls_answered),0)::bigint as ans,
           coalesce(sum(aht_talk_sec),0)::bigint as talk,
           coalesce(sum(aht_calls),0)::bigint as calls,
           coalesce(sum((extra->>'short_calls')::numeric),0)::bigint as short_calls,
           coalesce(sum(hold_time_sec),0)::bigint as hold,
           coalesce(sum(logged_in_sec),0)::bigint as logged,
           coalesce(sum((extra->>'active_time_sec')::numeric),0)::bigint as active,
           coalesce(sum(talk_time_sec),0)::bigint as talk_all,
           coalesce(sum(dn_talk_sec),0)::bigint as dn_talk,
           coalesce(sum(idle_sec),0)::bigint as idle,
           coalesce(sum(not_ready_sec),0)::bigint as notready
      from public.daily_agent_metrics
     where metric_date between cast(:a as date) and cast(:b as date)
     group by 1 order by 1""", a=D1, b=D2)

if not day:
    print('page summary: no rows for %s..%s, nothing written' % (D1, D2))
    sys.exit(0)

T = {k: 0 for k in ('off', 'ans', 'talk', 'calls', 'short_calls', 'hold', 'logged', 'active', 'talk_all', 'dn_talk', 'idle', 'notready')}
for r in day:
    for i, k in enumerate(('off', 'ans', 'talk', 'calls', 'short_calls', 'hold', 'logged', 'active', 'talk_all', 'dn_talk', 'idle', 'notready'), start=1):
        T[k] += int(r[i] or 0)

aht = round(T['talk'] / (T['calls'] or 1), 2)
hold_pct = round(T['hold'] / (T['active'] or T['logged'] or 1) * 100, 2)

# ---- WhatsApp: his two formulas, SUM over SUM ----------------------------------
wa = one("""
    select coalesce(sum(answered),0)::bigint,
           coalesce(sum(assigned),0)::bigint,
           coalesce(sum(first_response_sec_total),0)::numeric,
           coalesce(sum(agent_respond_sec_total),0)::numeric,
           coalesce(sum((extra->>'avg_messages_per_chat')::numeric * assigned),0)::numeric,
           min(metric_date)::text, max(metric_date)::text
      from public.daily_whatsapp_metrics
     where metric_date between cast(:a as date) and cast(:b as date)""", a=D1, b=D2)
wa_ans = int(wa[0] or 0); wa_off = int(wa[1] or 0)
wa_first = round(float(wa[2]) / wa_ans, 2) if wa_ans else None
wa_reply = round(float(wa[3]) / float(wa[4]), 2) if wa[4] and float(wa[4]) else None


def span(lo, hi):
    if not lo or not hi:
        return ''
    return '%d\u2013%d %s' % (int(lo[8:10]), int(hi[8:10]), datetime.date.fromisoformat(hi).strftime('%b'))


wa_span = span(wa[5], wa[6])

# ---- FTE by queue: weighted by required FTE, exactly as the page does -----------
fte = {}
for q, v in rows("""
    select queue, round(sum(fte_pct * required_fte)::numeric / nullif(sum(required_fte),0), 2)
      from public.daily_queue_fte
     where metric_date between cast(:a as date) and cast(:b as date)
     group by 1""", a=D1, b=D2):
    if v is not None:
        fte[str(q)] = float(v)

# ---- GCA by brand: AOV against the mean target, over the rows that have orders ---
gca = {}
for b, v in rows("""
    select brand,
           round((sum(sales) / nullif(sum(orders),0)) / (sum(gca_target) / nullif(count(*),0)) * 100, 2)
      from public.daily_brand_metrics
     where metric_date between cast(:a as date) and cast(:b as date) and orders > 0
     group by 1""", a=D1, b=D2):
    gca[str(b)] = float(v) if v is not None else None

# ---- AHT by brand: SUM(talk)/SUM(calls); no calls means no value, never a zero ---
ahtbrand = {}
for b, v in rows("""
    select brand, round(sum(aht_talk_sec)::numeric / nullif(sum(aht_calls),0), 1)
      from public.daily_agent_brand_metrics
     where metric_date between cast(:a as date) and cast(:b as date)
     group by 1""", a=D1, b=D2):
    ahtbrand[str(b)] = float(v) if v is not None else None

# ---- workforce: his three rates ------------------------------------------------
wf = one("""
    select round(100 * (1 - sum(out_of_adherence)::numeric / nullif(sum(scheduled),0)), 2),
           round(100 * sum(staff_time)::numeric / nullif(sum(scheduled),0), 2),
           round(100 * sum(abs_flag)::numeric / nullif(count(*),0), 2),
           count(*)
      from public.daily_agent_workforce
     where metric_date between cast(:a as date) and cast(:b as date)""", a=D1, b=D2)
wf_obj = {
    'adherence': float(wf[0]) if wf and wf[0] is not None else None,
    'conformance': float(wf[1]) if wf and wf[1] is not None else None,
    'absenteeism': float(wf[2]) if wf and wf[2] is not None else None,
} if wf and wf[3] else None

# ---- operators: his rule, each OB row is one mistake --------------------------
op = one("""
    select coalesce(sum(cases),0)::bigint,
           coalesce(sum(coalesce((extra->>'direct_cases')::numeric,
                                 case when extra->>'direct' = '1' then cases else 0 end)),0)::bigint,
           coalesce(sum(op_cost),0)::numeric
      from public.daily_op_metrics
     where metric_date between cast(:a as date) and cast(:b as date)""", a=D1, b=D2)
mis = int(op[0] or 0); direct = int(op[1] or 0)
ops_obj = {'mistakes': mis, 'direct': direct, 'indirect': mis - direct, 'cost': round(float(op[2] or 0), 2)} if mis else None

payload = {
    'run': RUN,
    'data_to': D2,
    'built_at': datetime.datetime.utcnow().isoformat() + 'Z',
    'd': {
        'offered': T['off'], 'answered': T['ans'], 'aht': aht,
        'short': T['short_calls'], 'hold_pct': hold_pct,
        'talk_total': T['talk_all'] + T['dn_talk'], 'idle': T['idle'],
        'logged': T['logged'], 'notready': T['notready'],
        'wa_answered': wa_ans, 'wa_offered': wa_off,
        'wa_first': wa_first, 'wa_per_reply': wa_reply, 'wa_span': wa_span,
        'fte': fte, 'gca': gca, 'ahtbrand': ahtbrand,
    },
    'wf': wf_obj,
    'ops': ops_obj,
    # the per-day sums the trend line and the card sparklines are drawn from
    'days': [
        {'d': r[0], 'off': int(r[1]), 'ans': int(r[2]), 'talk': int(r[3]), 'calls': int(r[4]),
         'short': int(r[5]), 'hold': int(r[6]), 'logged': int(r[7]), 'active': int(r[8])}
        for r in day
    ],
}

body = json.dumps(payload, separators=(',', ':'))
con.run("""
    insert into public.kfg_pull_status (source, ok, note, ran_at, workbook_through)
    values ('page-summary', true, :n, now(), cast(:t as date))
    on conflict (source) do update set ok = true, note = excluded.note,
        ran_at = excluded.ran_at, workbook_through = excluded.workbook_through""", n=body, t=D2)
print('page summary: run %s, %s to %s, %d bytes, %d days' % (RUN, D1, D2, len(body), len(day)))
con.close()
