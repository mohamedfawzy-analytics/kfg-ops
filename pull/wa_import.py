import sys, datetime; sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__))); import gate
import openpyxl, datetime, json, pg8000.native as pg
import tabname

tabname.install()

XL=__import__('os').environ.get('KFG_XL','/tmp/KFG.xlsx')

def record_private(label, text):
    """Keep a note in the private diagnostics sink, never in the public log."""
    import os, subprocess, tempfile
    try:
        path=os.path.join(tempfile.gettempdir(), 'kfg-%s.txt' % label)
        with open(path,'w',encoding='utf-8') as fh: fh.write(text)
        root=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        subprocess.run([sys.executable, os.path.join(root,'monitor','private-diagnostic.py'), label, path],
                       check=False, capture_output=True, timeout=60)
    except Exception:
        pass
wb=openpyxl.load_workbook(XL, data_only=True, read_only=True)
D1, D2 = gate.window(wb)
ws=wb['WhatsApp Data']
rows=list(ws.iter_rows(values_only=True))
hdr=[str(x).strip().lower() for x in rows[0]]
def ix(name):
    for i,h in enumerate(hdr):
        if h.startswith(name): return i
    return -1
iD=ix('date'); iConv=ix('agent id per conv'); iAsg=ix('assigned'); iAns=ix('answered')
iAb=ix('abandoned'); iTAR=ix('total agent respond'); iTFR=ix('total first respond')
iAFR=ix('avg first respond'); iAAR=ix('avg agent respond'); iM=ix('avg responed per reply')
iN=ix('avg message per chat'); iO=ix('count of agent respond')
iRay=ix('raya id')
print('cols', iD,iConv,iRay,iAsg,iAns,iAb,iTAR,iTFR,iAFR,iAAR,iM,iN,iO)
con=gate.connect()
SNAP=gate.snapshot(con,'daily_whatsapp_metrics','metric_date',D1,D2,['id','metric_date','agent_id','assigned','answered','abandoned','first_response_sec_total','avg_first_response_sec','agent_respond_sec_total','avg_agent_respond_sec','extra'])

# the workbook carries the employee's own id in the 'raya id' column, so the row is
# matched to an agent the same way every other importer does it. The conversation id
# is kept only as a fallback, because it is not stable and was the reason every row
# used to be skipped as "no agent match".
mp={}
for r in con.run("select distinct agent_id::text, extra->>'agent_id_per_conv' from daily_whatsapp_metrics where extra ? 'agent_id_per_conv'"):
    if r[1]: mp[str(r[1])]=r[0]
amap={}
if iRay >= 0:
    for r in con.run("select login_id, id::text from agents where login_id is not null"):
        amap[str(r[0]).strip()]=r[1]
print('agent map', len(mp), 'by employee id', len(amap))
# (date, agent) rows already in the table: update them, so a corrected reply time
# reaches the page on the next pull instead of being skipped for the whole day.
have={}
for r in con.run("select metric_date::text, agent_id::text, id::text from daily_whatsapp_metrics"):
    have[(r[0], r[1])] = r[2]
ins=0; upd=0; skipped=0
# His definition needs both of these on every row that is used:
#   Avg Responded Per Reply = SUM(Total Agent Respond) / SUM(Avg Message Per Chat x Assigned)
# A blank count is not a zero and not a reason to stop. He said on 31 Dec 2026
# that the row stays and the blank is simply left out of the average: the row
# imports with its own figures, and its missing count adds nothing to the
# denominator. It is stored as null, so the page's own sum skips it the same way.
# Which rows carried a blank is kept in the private diagnostics, never publicly.
blank=[]
plan_upd, plan_ins = [], []
for r in rows[1:]:
    d=r[iD]
    if isinstance(d,datetime.datetime): d=d.date()
    elif not isinstance(d,datetime.date):
        try: d=datetime.datetime.fromisoformat(str(d)[:19]).date()
        except: continue
    conv=r[iConv]
    key=str(int(conv)) if isinstance(conv,(int,float)) else (str(conv).strip() if conv is not None else '')
    ray=r[iRay] if iRay >= 0 else None
    emp=str(int(ray)) if isinstance(ray,(int,float)) else (str(ray).strip() if ray else '')
    uid=amap.get(emp) or mp.get(key)
    if not uid: skipped+=1; continue
    a=r[iAsg]; m=r[iN]
    try: a=float(a); m=float(m)
    except (TypeError,ValueError): a=m=0.0
    if a <= 0 or m <= 0:
        blank.append('%s agent %s: assigned=%r avg message per chat=%r' % (d, uid, r[iAsg], r[iN]))
    extra={'agent_id_per_conv':key,'avg_responded_per_reply':r[iM],'avg_messages_per_chat':r[iN],'count_of_agent_respond':r[iO]}
    row=have.get((str(d), str(uid)))
    if row:
        plan_upd.append((row, r[iAsg], r[iAns], r[iAb], r[iTFR], r[iAFR], r[iTAR], r[iAAR], json.dumps(extra)))
    else:
        plan_ins.append((str(d), str(uid), r[iAsg], r[iAns], r[iAb], r[iTFR], r[iAFR], r[iTAR], r[iAAR], json.dumps(extra)))
upd=len(plan_upd); ins=len(plan_ins)

# One statement per few hundred rows instead of one per row: the table is written
# across a network, so the round trips, not the work, were the cost. The extra
# column keeps its merge: a key already on the row is not dropped by the write.
CHUNK=300
def lit(v):
    if v is None: return 'null'
    if isinstance(v,bool): return 'true' if v else 'false'
    if isinstance(v,(int,float)): return repr(v)
    return "'" + str(v).replace("'","''") + "'"
for i in range(0, len(plan_upd), CHUNK):
    part=plan_upd[i:i+CHUNK]
    vals=','.join('(' + ','.join(lit(x) for x in row) + ')' for row in part)
    con.run("""update daily_whatsapp_metrics t set assigned=v.c2, answered=v.c3, abandoned=v.c4,
        first_response_sec_total=v.c5, avg_first_response_sec=v.c6, agent_respond_sec_total=v.c7,
        avg_agent_respond_sec=v.c8, extra=coalesce(t.extra,'{}'::jsonb)||v.c9::jsonb
        from (values %s) as v(id,c2,c3,c4,c5,c6,c7,c8,c9) where t.id = v.id::bigint""" % vals)
for i in range(0, len(plan_ins), CHUNK):
    part=plan_ins[i:i+CHUNK]
    vals=','.join('(' + ','.join(lit(x) for x in row) + ')' for row in part)
    con.run("""insert into daily_whatsapp_metrics(metric_date, agent_id, assigned, answered, abandoned,
        first_response_sec_total, avg_first_response_sec, agent_respond_sec_total, avg_agent_respond_sec, extra)
        values %s""" % ','.join(
            '(cast(%s as date), cast(%s as uuid), %s, %s, %s, %s, %s, %s, %s, cast(%s as jsonb))' % tuple(lit(x) for x in row)
            for row in part))
print('whatsapp table: inserted', ins, 'updated', upd, 'skipped (no agent match)', skipped, 'blank count left out of the average', len(blank))
if blank:
    record_private('wa-blank', '\n'.join(['WhatsApp import, window %s to %s' % (D1, D2),
        '%d row(s) kept with a blank Assigned or Avg Message Per Chat; the blank is left out of Avg Responded Per Reply:' % len(blank)]
        + ['  ' + x for x in blank[:100]] + ['inserted %d, updated %d' % (ins, upd)]) + '\n')
print(con.run("select min(metric_date), max(metric_date), sum(answered), sum(assigned) from daily_whatsapp_metrics"))
# --- reconciliation gate (WhatsApp card) ---
note,bad=gate.finish(con,XL,D1,D2,'daily_whatsapp_metrics','metric_date',['id','metric_date','agent_id','assigned','answered','abandoned','first_response_sec_total','avg_first_response_sec','agent_respond_sec_total','avg_agent_respond_sec','extra'],['wa_answered','wa_first','wa_per_reply','daily_wa_*'],'whatsapp',SNAP)
if bad: raise SystemExit(1)
con.close()
