import sys, datetime, collections
sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__)))
import openpyxl, gate, ahtsrc
import tabname

tabname.install()

XL=__import__('os').environ.get('KFG_XL','/tmp/KFG.xlsx')
# his own skillset grouping: PH carries WS, KB carries FF, APB carries IHop,
# SB is a line of its own. The brand tabs only carry six order brands, so SB
# has an AHT line and no GCA line.
PREFIX={'PH':'PH','WS':'PH','BK':'BK','KB':'KB&FF','FF':'KB&FF','Sub':'SW','TB':'TB','SB':'SB','APB':'APB','Ihop':'APB','CDM':'CDM'}
wb=openpyxl.load_workbook(XL, data_only=True, read_only=True)
D1, D2 = gate.window(wb)
per=collections.defaultdict(lambda:[0.0,0])
for r in wb['AHT'].iter_rows(min_row=2, values_only=True):
    if not hasattr(r[1],'date'): continue
    d=r[1].date()
    if not (D1<=d<=D2): continue
    # his two CDM address-update skillsets are left out of the overall AHT and
    # reported on their own as AHT CDM, so they get a brand of their own here
    # instead of being dropped
    if str(r[2]) in ahtsrc.EXCLUDE:
        b='CDM'
    else:
        b=PREFIX.get(str(r[2]).split('_')[0])
    if not b: continue
    a=per[(d,int(r[4]),b)]; a[0]+=ahtsrc._secs(r[8]); a[1]+=int(r[5] or 0)
print('brand agent-days from the AHT tab', len(per))
con=gate.connect()
mp={r[0]:r[1] for r in con.run("select login_id, id from agents")}
COLS=['id','metric_date','agent_id','brand','aht_talk_sec','aht_calls','orders','sales','extra']
snap=gate.snapshot(con,'daily_agent_brand_metrics','metric_date',D1,D2,COLS)
con.run("drop table if exists _baht")
con.run("create temp table _baht(metric_date date, agent_id uuid, brand text, t numeric, c integer)")
vals=[]; skipped=0
for (d,login,b),(t,c) in per.items():
    aid=mp.get(str(login))
    if not aid: skipped+=1; continue
    vals.append("('%s','%s','%s',%d,%d)" % (d,aid,b,int(t),int(c)))
for i in range(0,len(vals),400):
    con.run("insert into _baht values "+",".join(vals[i:i+400]))
up=con.run("""update daily_agent_brand_metrics m set aht_talk_sec=v.t, aht_calls=v.c
              from _baht v where v.metric_date=m.metric_date and v.agent_id=m.agent_id and v.brand=m.brand
              returning m.id""")
ins=con.run("""insert into daily_agent_brand_metrics(metric_date, agent_id, brand, aht_talk_sec, aht_calls)
               select v.metric_date, v.agent_id, v.brand, v.t, v.c from _baht v
               where not exists (select 1 from daily_agent_brand_metrics m
                 where m.metric_date=v.metric_date and m.agent_id=v.agent_id and m.brand=v.brand)
               returning id""")
print('updated', len(up), 'inserted', len(ins), 'unmatched logins', skipped)
# --- gate: AHT by brand, per brand, against the AHT tab ---
book=collections.defaultdict(lambda:[0.0,0])
for (d,login,b),(t,c) in per.items():
    a=book[b]; a[0]+=t; a[1]+=c
db={r[0]:[float(r[1]),int(r[2])] for r in con.run("select brand, sum(aht_talk_sec), sum(aht_calls) from daily_agent_brand_metrics where metric_date between cast(:a as date) and cast(:b as date) group by 1", a=str(D1), b=str(D2))}
bad=[]
for b in sorted(book):
    bt,bc=book[b]; dt,dc=db.get(b,[0.0,0])
    baht=bt/bc if bc else None; daht=dt/dc if dc else None
    ok = bc==dc and baht is not None and daht is not None and abs(baht-daht)<=0.05
    print('  %-6s book %d calls %.2f | page %d calls %.2f | %s' % (b, bc, baht or 0, dc, daht or 0, 'match' if ok else 'MISMATCH'))
    if not ok: bad.append('aht_brand_'+b)
if bad:
    back=gate.restore(con,'daily_agent_brand_metrics','metric_date',D1,D2,snap,COLS)
    note='gate failed: %s - last verified set kept (%d rows)' % (', '.join(bad), back)
    gate.log(con, False, note, 'brand-aht'); print(note); raise SystemExit(1)
# the per-day cells the AHT by brand panel prints, from the same rows
drows, dbad = gate.run(XL, D1, D2, con=con, cards=['daily_ahtbrand_*'])
if dbad:
    back=gate.restore(con,'daily_agent_brand_metrics','metric_date',D1,D2,snap,COLS)
    note='gate failed: %s - last verified set kept (%d rows)' % (gate.summary(drows, dbad), back)
    gate.log(con, False, note, 'brand-aht'); print(note); raise SystemExit(1)
gate.log(con, True, 'gate ok: AHT by brand %d brands match; %d daily cells match' % (len(book), len(drows)), 'brand-aht')
print('gate ok: AHT by brand matches on %d brands, %d daily cells' % (len(book), len(drows)))
con.close()
