import openpyxl, datetime, collections, sys, pg8000.native as pg
sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__)))
import gate
XL=''+__import__('sys').argv[1] if len(__import__('sys').argv)>1 else '/downloads/KFG-Raw Data-Dec 26.xlsx'+''
wb=openpyxl.load_workbook(XL, data_only=True, read_only=True)
sheets={'PH':'Pizza Hut','BK':'Burger King','SW':'Subway','TB':'Taco Bell','KB&FF':'Kababji & FleyFley ','APB':'APB'}
# His GCA rule: an order that also appears in the brand's OB tab is a sales order,
# not a call-centre order, so it is not counted in GCA. The OB tab carries the same
# 'orders' id column as the brand tab, which is what the two are matched on.
OB={'PH':'PH OB','BK':'BK OB','SW':'Sub OB','TB':'TB OB','KB&FF':'KB OB'}
def load(sn):
    ws=wb[sn]; rows=list(ws.iter_rows(values_only=True))
    hdr=[str(x).strip().lower() for x in rows[0]]
    keys=['dob','ordr_subtotal','src_name','orderstatus','orders']
    if 'agent' in hdr: keys.append('agent')
    idx={k:hdr.index(k) for k in keys}
    out=[]
    for r in rows[1:]:
        v=r[idx['dob']]
        if not isinstance(v,(datetime.datetime,datetime.date)): continue
        d=v.date() if isinstance(v,datetime.datetime) else v
        ag=r[idx['agent']] if 'agent' in idx else None
        login=(str(int(ag)) if isinstance(ag,(int,float)) else str(ag or '').strip())
        out.append((d,float(r[idx['ordr_subtotal']] or 0),str(r[idx['src_name']]),str(r[idx['orderstatus']]),login,r[idx['orders']]))
    return out
def ob_orders(sn):
    """The order ids the brand's OB tab carries. Empty when the tab is absent, so a
    workbook without OB tabs behaves exactly as before."""
    if not sn or sn not in wb.sheetnames: return set()
    rows=wb[sn].iter_rows(values_only=True)
    hdr=[str(x).strip().lower() for x in next(rows)]
    if 'orders' not in hdr: return set()
    j=hdr.index('orders')
    return {r[j] for r in rows if r[j] is not None}
# targets from the workbook's own GCA Target sheet
tgt={}
ws=wb['GCA Target']
hdr=[str(x).strip() for x in next(ws.iter_rows(min_row=1,max_row=1,values_only=True))]
for r in ws.iter_rows(min_row=2,values_only=True):
    d=r[0]
    if not isinstance(d,(datetime.datetime,datetime.date)): continue
    d=d.date() if isinstance(d,datetime.datetime) else d
    for i,h in enumerate(hdr[1:],start=1):
        name=h.replace('GCA (','').replace(')','').strip()
        code={'BK':'BK','PH':'PH','KB & FF':'KB&FF','TB':'TB','SW':'SW','APB':'APB'}.get(name)
        if code and isinstance(r[i],(int,float)): tgt[(d,code)]=float(r[i])
print('targets', len(tgt), sorted({str(k[0])[5:] for k in tgt})[:3])
# His DAX (G.C.A BK): AVERAGEX over the DISTINCT order ids of the brand tab, minus
# the ids the brand's OB tab carries, taking MAX(ORDR_SUBTOTAL) per order under
# SRC_NAME = 'Call Center (Default)' and ORDERSTATUS = 'Closed'. So one order is one
# order even when the tab carries more than one row for it, and the value taken is
# that order's maximum subtotal, not the sum of its rows.
agg={}; raw={}; agentagg={}; ob_dropped=0
per_order=collections.defaultdict(dict)      # (day, brand) -> {order id: max subtotal}
order_agent={}                               # (day, brand, order id) -> login
for code,sn in sheets.items():
    for d,s,src,st,login,oid in load(sn):
        if st=='Closed' and src=='Call Center (Default)':
            k=(d,code)
            per_order[k][oid]=max(per_order[k].get(oid,0.0), s)
            if login and oid not in order_agent: order_agent[(d,code,oid)]=login
for (d,code),orders in per_order.items():
    ob=ob_orders(OB.get(code,''))
    a=raw.setdefault((d,code),[0,0.0]); a[0]+=len(orders); a[1]+=sum(orders.values())
    kept={o:v for o,v in orders.items() if o not in ob}
    ob_dropped+=len(orders)-len(kept)
    b=agg.setdefault((d,code),[0,0.0]); b[0]+=len(kept); b[1]+=sum(kept.values())
    for o in kept:
        lg=order_agent.get((d,code,o))
        if lg:
            c=agentagg.setdefault((d,lg,code),[0,0.0]); c[0]+=1; c[1]+=kept[o]
print('brand-days', len(agg), 'agent-brand-days', len(agentagg), 'OB orders removed', ob_dropped)
con=gate.connect()
before={}
for r in con.run("select brand, round(sum(sales)/sum(orders)/avg(gca_target)*100,2) from daily_brand_metrics where orders is not null and orders>0 group by 1"): before[r[0]]=r[1]
print('before GCA', before)
n=0; ins=0
# --- reconciliation gate: keep the last verified set if the pull disagrees ---
D1=min(d for (d,c) in agg); D2=max(d for (d,c) in agg)
GCOLS=['id','metric_date','brand','orders','sales','gca_actual','gca_target','gca_pct','extra']
snap=gate.snapshot(con,'daily_brand_metrics','metric_date',D1,D2,GCOLS)
have={}
for r in con.run("select metric_date::text, brand, id::text from daily_brand_metrics where metric_date between cast(:a as date) and cast(:b as date)", a=str(D1), b=str(D2)):
    have[(r[0], r[1])] = r[2]
for (d,code),(cnt,sales) in sorted(agg.items()):
    t=tgt.get((d,code))
    if not t:
        row=con.run("select gca_target from daily_brand_metrics where metric_date=cast(:d as date) and brand=:b", d=str(d), b=code)
        t=float(row[0][0]) if row and row[0][0] is not None else None
    aov=(sales/cnt) if cnt else None
    act=round(aov,3) if aov else None
    pct=round(aov/t*100,2) if (aov and t) else None
    rc=raw.get((d,code),[cnt,sales])
    ex={'orders_raw':rc[0],'sales_raw':round(rc[1],3),'ob_removed':rc[0]-cnt,'gca_rule':'closed + call centre, OB orders removed'}
    exj=__import__('json').dumps(ex)
    if (str(d),code) in have:
        con.run("update daily_brand_metrics set orders=:n, sales=:s, gca_actual=:a, gca_target=coalesce(:t,gca_target), gca_pct=:p, extra=coalesce(extra,'{}'::jsonb)||cast(:ex as jsonb) where id=cast(:id as bigint)",
            n=cnt, s=str(round(sales,3)), a=str(act) if act else None, t=str(t) if t else None, p=str(pct) if pct else None, ex=exj, id=have[(str(d),code)])
        n+=1
    else:
        # a day the workbook carries but the table does not yet: create it, so the
        # page follows the workbook instead of freezing on the last day that existed
        con.run("""insert into daily_brand_metrics(metric_date, brand, orders, sales, gca_actual, gca_target, gca_pct, extra)
                   values (cast(:d as date), :b, :n, :s, :a, :t, :p, cast(:ex as jsonb))""",
            d=str(d), b=code, n=cnt, s=str(round(sales,3)), a=str(act) if act else None, t=str(t) if t else None, p=str(pct) if pct else None, ex=exj)
        ins+=1
# A brand-day already in the table whose GCA orders are now all OB orders keeps no
# GCA: zero it, or the page keeps counting orders the workbook no longer has (TB
# 10 Dec held 9 OB-only orders and pulled the TB total down to 87.38).
zeroed=0
aggkeys={(str(d),c) for (d,c) in agg}
for (ds,br),rid in have.items():
    if (ds,br) in aggkeys: continue
    con.run("update daily_brand_metrics set orders=0, sales=0, gca_actual=null, gca_pct=null where id=cast(:id as bigint)", id=rid)
    zeroed+=1
print('updated brand-days', n, 'inserted brand-days', ins, 'zeroed brand-days', zeroed)
after=con.run("select brand, sum(orders), round(sum(sales),2), round(sum(sales)/sum(orders)/avg(gca_target)*100,2) from daily_brand_metrics where orders is not null and orders>0 group by 1 order by 1")
print('after (brand, orders, sales, GCA%)')
for r in after: print('  ',r)
# --- per-agent brand orders, so the per-agent GCA on the AM, TL and Agent tabs
#     follows the pull instead of a table someone built once by hand ----------
amap={}
for _r in con.run("select login_id, legacy_login_id, id::text from agents"):
    if _r[0]: amap[str(_r[0]).strip()] = _r[2]
    if _r[1]: amap.setdefault(str(_r[1]).strip(), _r[2])   # the brand tabs still carry some employees' old short ids
have={}
for r in con.run("select metric_date::text, agent_id::text, brand, id::text from daily_agent_brand_metrics"):
    have[(r[0], r[1], r[2])] = r[3]
upd_rows=[]; ins_rows=[]; skipped=0
for (d,login,code),(cnt,sales) in sorted(agentagg.items()):
    uid=amap.get(login)
    if not uid: skipped+=1; continue
    row=have.get((str(d), uid, code))
    if row: upd_rows.append((row, cnt, round(sales,3)))
    else: ins_rows.append((str(d), uid, code, cnt, round(sales,3)))
gate.batched(con, 'daily_agent_brand_metrics', [('orders','int'),('sales','numeric')], upd_rows, idcast='bigint')
# A day that has orders but no AHT row yet is created here with its orders; the AHT
# import runs after this job and fills the AHT on every row it finds, so nothing is
# left half written.
for d,uid,code,cnt,sales in ins_rows:
    con.run("insert into daily_agent_brand_metrics(metric_date, agent_id, brand, orders, sales) values (cast(:d as date), cast(:a as uuid), :b, :n, :s)",
            d=d, a=uid, b=code, n=cnt, s=str(sales))
print('agent-brand orders: updated', len(upd_rows), 'inserted', len(ins_rows), 'unmatched logins', skipped)
# An order the workbook no longer counts has to leave the per-agent table as well. The
# AM, TL and Agent tabs read this table for their GCA per brand, and a row left behind
# by an earlier run keeps counting orders the brand totals have already dropped: the OB
# orders (TB 10 Dec carried 9 per agent against 0 in the brand totals) and the duplicate
# order ids his DAX collapses. Only agents this run actually matched are touched, so an
# agent missing from the roster keeps whatever the table already holds for them. Rows
# are zeroed, not deleted, so their AHT cells survive.
kept={(str(d), amap.get(login), code) for (d,login,code) in agentagg}
seen={amap[login] for (d,login,code) in agentagg if login in amap}
stale=[r[0] for r in con.run("select id, metric_date::text, agent_id::text, brand from daily_agent_brand_metrics "
                             "where metric_date between cast(:a as date) and cast(:b as date) "
                             "and coalesce(orders,0) > 0", a=str(D1), b=str(D2))
       if (r[1], r[2], r[3]) not in kept and r[2] in seen]
if stale:
    gate.batched(con, 'daily_agent_brand_metrics', [('orders','int'),('sales','numeric')],
                 [(i, 0, 0) for i in stale], idcast='bigint')
print('agent-brand rows whose orders left the workbook, zeroed:', len(stale))

# --- gate: every GCA card must equal the workbook's own GCA Target maths ----
gcards=['gca_'+c for c in sheets]+['daily_gca_*','daily_orders_*']
rows,bad=gate.run(XL, D1, D2, con=con, cards=gcards)
note=gate.summary(rows,bad)
print(note)
if bad:
    back=gate.restore(con,'daily_brand_metrics','metric_date',D1,D2,snap,GCOLS)
    note+=' - last verified set kept (%d rows)' % back
    print('restored %d rows; the page keeps the last verified set' % back)
    gate.log(con, False, note, 'action', through=D2)
    raise SystemExit(1)
# leave a trace the page can read, so a background pull shows up there too
try:
    gate.log(con, True, ('%d brand-days, %d new; ' % (n+ins, ins))+note, 'action', through=D2)
except Exception as e:
    print('could not write the pull log:', str(e)[:120])
con.close()
