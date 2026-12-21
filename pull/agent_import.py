import sys, datetime; sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__))); import gate
import openpyxl, datetime, json, collections, pg8000.native as pg
import sys; sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__)))
import gate, ahtsrc
XL=__import__('os').environ.get('KFG_XL','/downloads/KFG-Raw Data-Dec 26 (1).xlsx')
wb=openpyxl.load_workbook(XL, data_only=True, read_only=True)
D1, D2 = gate.window(wb)
def secs(v):
    if v is None: return 0.0
    if isinstance(v,(int,float)): return float(v)
    s=str(v)
    if ':' in s:
        p=[float(x) for x in s.split(':')]
        while len(p)<3: p=[0]+p
        return p[0]*3600+p[1]*60+p[2]
    return 0.0
def dayof(v):
    if isinstance(v,datetime.datetime): return v.date()
    if isinstance(v,datetime.date): return v
    try: return datetime.datetime.fromisoformat(str(v)[:19]).date()
    except: return None
perf=collections.defaultdict(lambda: {'off':0,'ans':0,'short':0,'talk':0.0,'logged':0.0,'dn':0.0,'nr':0.0,'idle':0.0,'dncalls':0.0})
ws=wb['Perf']
for r in ws.iter_rows(min_row=2, values_only=True):
    d=dayof(r[1]); login=str(r[3] or '').strip()
    if not d or not login: continue
    a=perf[(d,login)]
    a['off']+=float(r[12] or 0); a['ans']+=float(r[13] or 0); a['short']+=float(r[14] or 0)
    a['talk']+=secs(r[5]); a['logged']+=secs(r[4])
    # The page's Utilization is his rule (Logged In - Not Ready) / Logged In, and its
    # Occupancy divides talk by talk + idle. Both read these three columns, so every
    # agent-day the pull writes has to carry them: when they were missing the page
    # showed 100.00% for utilization and occupancy on every new day.
    a['dn']+=secs(r[6]); a['nr']+=secs(r[7]); a['idle']+=secs(r[10])
    # DN calls, so the page can print his AHT OB = DN talk / DN calls
    a['dncalls']+=float(r[15] or 0)
hold=collections.defaultdict(float)
active=collections.defaultdict(float)
ws=wb['HOLD']
for r in ws.iter_rows(min_row=2, values_only=True):
    d=dayof(r[1]); login=str(r[3] or '').strip()
    if not d or not login: continue
    hold[(d,login)]+=secs(r[11])
    # his HOLD % divides by Active Time, not Logged In Time, so every agent-day
    # has to carry it. It rides in the extra jsonb to avoid a schema change.
    active[(d,login)]+=secs(r[8])
AHTMAP=ahtsrc.build(wb, D1, D2)
print('perf agent-days', len(perf), ' AHT agent-days', len(AHTMAP))
con=gate.connect()
SNAP=gate.snapshot(con,'daily_agent_metrics','metric_date',D1,D2,['id','metric_date','agent_id','calls_offered','calls_answered','talk_time_sec','hold_time_sec','logged_in_sec','dn_talk_sec','not_ready_sec','idle_sec','aht_talk_sec','aht_calls','extra'])

amap={str(r[0]): r[1] for r in con.run("select login_id, id::text from agents where login_id is not null")}
print('agent map', len(amap))
# Every agent-day already in the table, keyed by (date, agent). A day that exists is
# updated rather than skipped: a corrected cell in the workbook has to reach the page
# on the next pull, which is what "every number follows the pull" means. The gate
# below still compares the result with the workbook and keeps the last verified set
# if the two disagree.
have={}
for r in con.run("select metric_date::text, agent_id::text, id::text from daily_agent_metrics"):
    have[(r[0], r[1])] = r[2]
ins=0; upd=0; miss=0
upd_rows=[]
for (d,login),v in sorted(perf.items()):
    uid=amap.get(login)
    if not uid: miss+=1; continue
    extra={'short_calls': v['short'],'active_time_sec': int(active.get((d,login),0.0)),
           'dn_calls': int(v['dncalls'])}
    a2=AHTMAP.get((d,str(login)),[0,0])
    row=have.get((str(d), str(uid)))
    if row:
        upd_rows.append((row, int(v['off']), int(v['ans']), int(v['talk']), int(hold.get((d,login),0.0)),
                         int(v['logged']), int(a2[0]), int(a2[1]), json.dumps(extra),
                         int(v['dn']), int(v['nr']), int(v['idle'])))
        upd+=1
    else:
        con.run("""insert into daily_agent_metrics(metric_date, agent_id, queue, calls_offered, calls_answered,
            talk_time_sec, hold_time_sec, logged_in_sec, dn_talk_sec, not_ready_sec, idle_sec,
            aht_talk_sec, aht_calls, extra, source)
            values (cast(:d as date), cast(:a as uuid), 'ALL', :off, :ans, :talk, :hold, :logged, :dn, :nr, :idle,
            :talk2, :ans2, cast(:ex as jsonb), 'perf')""",
            d=str(d), a=uid, off=int(v['off']), ans=int(v['ans']), talk=int(v['talk']), hold=int(hold.get((d,login),0.0)),
            logged=int(v['logged']), dn=int(v['dn']), nr=int(v['nr']), idle=int(v['idle']),
            talk2=int(a2[0]), ans2=int(a2[1]), ex=json.dumps(extra))
        ins+=1
gate.batched(con, 'daily_agent_metrics',
             [('calls_offered','int'),('calls_answered','int'),('talk_time_sec','int'),('hold_time_sec','int'),
              ('logged_in_sec','int'),('aht_talk_sec','int'),('aht_calls','int'),('extra','jsonb'),
              ('dn_talk_sec','int'),('not_ready_sec','int'),('idle_sec','int')],
             upd_rows, idcast='bigint')
print('agent table: inserted', ins, 'updated', upd, 'unmatched logins', miss)
print(con.run("select min(metric_date), max(metric_date), count(*) from daily_agent_metrics"))
print(con.run("select sum(calls_offered), sum(calls_answered), round(sum(aht_talk_sec)/nullif(sum(aht_calls),0),1) from daily_agent_metrics where metric_date between '2026-12-01' and '2026-12-15'"))
note,bad=gate.finish(con,XL,D1,D2,'daily_agent_metrics','metric_date',['id','metric_date','agent_id','calls_offered','calls_answered','talk_time_sec','hold_time_sec','logged_in_sec','dn_talk_sec','not_ready_sec','idle_sec','aht_talk_sec','aht_calls','extra'],['offered','answered','aht','short_calls','hold_pct','daily_aht_*'],'perf',SNAP)
if bad: raise SystemExit(1)

# --- reconciliation gate (agent table cards) ---
con.close()
