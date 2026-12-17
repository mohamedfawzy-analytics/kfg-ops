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
perf=collections.defaultdict(lambda: {'off':0,'ans':0,'short':0,'talk':0.0,'logged':0.0})
ws=wb['Perf']
for r in ws.iter_rows(min_row=2, values_only=True):
    d=dayof(r[1]); login=str(r[3] or '').strip()
    if not d or not login: continue
    a=perf[(d,login)]
    a['off']+=float(r[12] or 0); a['ans']+=float(r[13] or 0); a['short']+=float(r[14] or 0)
    a['talk']+=secs(r[5]); a['logged']+=secs(r[4])
hold=collections.defaultdict(float)
ws=wb['HOLD']
for r in ws.iter_rows(min_row=2, values_only=True):
    d=dayof(r[1]); login=str(r[3] or '').strip()
    if not d or not login: continue
    hold[(d,login)]+=secs(r[11])
AHTMAP=ahtsrc.build(wb, D1, D2)
print('perf agent-days', len(perf), ' AHT agent-days', len(AHTMAP))
con=gate.connect()
SNAP=gate.snapshot(con,'daily_agent_metrics','metric_date',D1,D2,['id','metric_date','agent_id','calls_offered','calls_answered','talk_time_sec','hold_time_sec','logged_in_sec','aht_talk_sec','aht_calls','extra'])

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
for (d,login),v in sorted(perf.items()):
    uid=amap.get(login)
    if not uid: miss+=1; continue
    extra={'short_calls': v['short']}
    a2=AHTMAP.get((d,str(login)),[0,0])
    row=have.get((str(d), str(uid)))
    if row:
        con.run("""update daily_agent_metrics set calls_offered=:off, calls_answered=:ans, talk_time_sec=:talk,
            hold_time_sec=:hold, logged_in_sec=:logged, aht_talk_sec=:talk2, aht_calls=:ans2,
            extra=coalesce(extra,'{}'::jsonb)||cast(:ex as jsonb) where id=cast(:id as bigint)""",
            off=int(v['off']), ans=int(v['ans']), talk=int(v['talk']), hold=int(hold.get((d,login),0.0)),
            logged=int(v['logged']), talk2=int(a2[0]), ans2=int(a2[1]), ex=json.dumps(extra), id=row)
        upd+=1
    else:
        con.run("""insert into daily_agent_metrics(metric_date, agent_id, queue, calls_offered, calls_answered,
            talk_time_sec, hold_time_sec, logged_in_sec, aht_talk_sec, aht_calls, extra, source)
            values (cast(:d as date), cast(:a as uuid), 'ALL', :off, :ans, :talk, :hold, :logged, :talk2, :ans2, cast(:ex as jsonb), 'perf')""",
            d=str(d), a=uid, off=int(v['off']), ans=int(v['ans']), talk=int(v['talk']), hold=int(hold.get((d,login),0.0)),
            logged=int(v['logged']), talk2=int(a2[0]), ans2=int(a2[1]), ex=json.dumps(extra))
        ins+=1
print('agent table: inserted', ins, 'updated', upd, 'unmatched logins', miss)
print(con.run("select min(metric_date), max(metric_date), count(*) from daily_agent_metrics"))
print(con.run("select sum(calls_offered), sum(calls_answered), round(sum(aht_talk_sec)/nullif(sum(aht_calls),0),1) from daily_agent_metrics where metric_date between '2026-12-01' and '2026-12-15'"))
note,bad=gate.finish(con,XL,D1,D2,'daily_agent_metrics','metric_date',['id','metric_date','agent_id','calls_offered','calls_answered','talk_time_sec','hold_time_sec','logged_in_sec','aht_talk_sec','aht_calls','extra'],['offered','answered','aht','short_calls','hold_pct','daily_aht_*'],'perf',SNAP)
if bad: raise SystemExit(1)

# --- reconciliation gate (agent table cards) ---
con.close()
