import sys, datetime; sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__))); import gate
D1=datetime.date(2026,12,1); D2=datetime.date(2026,12,15)
XL=__import__('os').environ.get('KFG_XL','/downloads/KFG-Raw Data-Dec 26 (1).xlsx')
import openpyxl, datetime, pg8000.native as pg
wb=openpyxl.load_workbook('/downloads/KFG-Raw Data-Dec 26 (1).xlsx', data_only=True, read_only=True)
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
have=set(str(r[0]) for r in con.run("select distinct metric_date from daily_queue_fte"))
n=0
for d,q,req,lh,pct in data:
    if str(d) in have: continue
    con.run("""insert into daily_queue_fte(metric_date, queue, required_fte, logged_hours, fte_pct)
               values (cast(:d as date), :q, :req, :lh, :pct)""", d=str(d), q=q, req=req, lh=lh, pct=pct*100 if pct<=1.5 else pct)
    n+=1
print('inserted', n)
print(con.run("select min(metric_date), max(metric_date), count(*) from daily_queue_fte"))
print(con.run("select queue, round(sum(fte_pct*required_fte)/sum(required_fte),2) from daily_queue_fte group by 1 order by 1"))
# --- reconciliation gate (FTE card) ---
D1=datetime.date(2026,12,1); D2=datetime.date(2026,12,15)
note,bad=gate.finish(con,XL,D1,D2,'daily_queue_fte','metric_date',['id','metric_date','queue','required_fte','logged_hours','fte_pct'],['fte_AR','fte_EN','fte_CDM','fte_OBS','fte_WA','fte_SU'],'fte',SNAP)
if bad: raise SystemExit(1)
con.close()
