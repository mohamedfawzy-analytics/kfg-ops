import sys, datetime; sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__))); import gate
XL=__import__('os').environ.get('KFG_XL','/tmp/KFG.xlsx')
import openpyxl, datetime, pg8000.native as pg
import tabname

tabname.install()

wb=openpyxl.load_workbook(XL, data_only=True, read_only=True)
D1, D2 = gate.window(wb)
ws=wb['FTE']
rows=list(ws.iter_rows(min_row=2, values_only=True))
def dayof(v):
    if isinstance(v,datetime.datetime): return v.date()
    if isinstance(v,datetime.date): return v
    try: return datetime.datetime.fromisoformat(str(v)[:19]).date()
    except: return None
QS=[('AR',3,4,5),('EN',6,7,8),('CDM',9,10,11),('OBS',12,13,14),('WA',15,16,17),('SU',18,19,20)]
data=[]
for r in rows:
    d=dayof(r[0])
    if not d: continue
    for q,ir,il,ip in QS:
        req=r[ir]; pct=r[ip]
        if req is None or pct is None: continue
        data.append((d,q,float(req),float(r[il] or 0),float(pct)))
print('rows', len(data), 'dates', min(x[0] for x in data), max(x[0] for x in data))
con=gate.connect()
SNAP=gate.snapshot(con,'daily_queue_fte','metric_date',D1,D2,['id','metric_date','queue','required_fte','logged_hours','fte_pct'])

print('cols', [c[0] for c in con.run("select column_name from information_schema.columns where table_name='daily_queue_fte' order by ordinal_position")])
# (date, queue) rows already in the table are updated, never skipped, so a corrected
# FTE block in the workbook reaches the page on the next pull.
have={}
for r in con.run("select metric_date::text, queue, id::text from daily_queue_fte"):
    have[(r[0], r[1])] = r[2]
plan_upd, plan_ins = [], []
for d,q,req,lh,pct in data:
    v=pct*100 if pct<=1.5 else pct
    row=have.get((str(d), q))
    if row:
        plan_upd.append((row, req, lh, v))
    else:
        plan_ins.append((str(d), q, req, lh, v))
upd=len(plan_upd); ins=len(plan_ins)

# One statement per few hundred rows instead of one per row: the table is written
# across a network, so the round trips, not the work, are the cost.
CHUNK=300
def lit(v):
    if v is None: return 'null'
    if isinstance(v,bool): return 'true' if v else 'false'
    if isinstance(v,(int,float)): return repr(v)
    return "'" + str(v).replace("'","''") + "'"
for i in range(0, len(plan_upd), CHUNK):
    vals=','.join('(' + ','.join(lit(x) for x in row) + ')' for row in plan_upd[i:i+CHUNK])
    con.run("""update daily_queue_fte t set required_fte=v.c2, logged_hours=v.c3, fte_pct=v.c4
               from (values %s) as v(id,c2,c3,c4) where t.id = v.id::bigint""" % vals)
for i in range(0, len(plan_ins), CHUNK):
    vals=','.join('(cast(%s as date), %s, %s, %s, %s)' % (lit(a),lit(b),lit(c),lit(d2),lit(e))
                  for a,b,c,d2,e in plan_ins[i:i+CHUNK])
    con.run("""insert into daily_queue_fte(metric_date, queue, required_fte, logged_hours, fte_pct)
               values %s""" % vals)
print('fte table: inserted', ins, 'updated', upd)
print(con.run("select min(metric_date), max(metric_date), count(*) from daily_queue_fte"))
print(con.run("select queue, round(sum(fte_pct*required_fte)/sum(required_fte),2) from daily_queue_fte group by 1 order by 1"))
# --- reconciliation gate (FTE card) ---
note,bad=gate.finish(con,XL,D1,D2,'daily_queue_fte','metric_date',['id','metric_date','queue','required_fte','logged_hours','fte_pct'],['fte_AR','fte_EN','fte_CDM','fte_OBS','fte_WA','fte_SU'],'fte',SNAP)
if bad: raise SystemExit(1)
con.close()
