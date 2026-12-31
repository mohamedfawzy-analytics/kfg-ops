import sys, datetime, json, collections
sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__)))
import openpyxl, gate
import tabname

tabname.install()

XL=__import__('os').environ.get('KFG_XL','/tmp/KFG.xlsx')
wb=openpyxl.load_workbook(XL, data_only=True, read_only=True)
D1, D2 = gate.window(wb)
if not tabname.has(wb, 'OP_Mistak'):
    print('no OP_Mistak sheet in the workbook: no data, nothing to import'); raise SystemExit(0)
rows=list(wb['OP_Mistak'].iter_rows(values_only=True))[1:]
per=collections.defaultdict(lambda: {'cases':0,'cost':0.0,'brands':collections.Counter(),'valid':0,'vblank':0,'direct':0})
for r in rows:
    d=r[0]
    if not isinstance(d,datetime.datetime): continue
    d=d.date()
    if not (D1<=d<=D2): continue
    if r[1] is None: continue
    a=per[(d,int(r[1]))]
    a['cases']+=1
    c=r[15]
    a['cost']+=float(c) if isinstance(c,(int,float)) else 0.0
    b=str(r[14] or '').strip()
    if b: a['brands'][b]+=1
    v=str(r[16] or '').strip().lower()
    if v=='valid': a['valid']+=1
    if not v: a['vblank']+=1
    # 'Op Direct' (column 18) marks a direct operator mistake; the page splits its
    # Operators card on this flag, so every row has to carry it, not just old ones
    if str(r[17]).strip() in ('1','1.0','True','true'): a['direct']+=1
print('OP agent-days in sheet', len(per), (min(k[0] for k in per), max(k[0] for k in per)) if per else None)
con=gate.connect()
COLS=['id','metric_date','agent_id','operators','op_cost','cases','extra']
snap=gate.snapshot(con,'daily_op_metrics','metric_date',D1,D2,COLS)
# the sheet carries some employees' old short login ids, so both ids are matched
mp={}
for _r in con.run("select login_id, legacy_login_id, id from agents"):
    if _r[0]: mp[str(_r[0]).strip()] = _r[2]
    if _r[1]: mp.setdefault(str(_r[1]).strip(), _r[2])
# (date, agent) rows already in the table are updated, never skipped, so a corrected
# mistake or cost in the workbook reaches the page on the next pull.
have={}
for r in con.run("select metric_date::text, agent_id::text, id::text from daily_op_metrics"):
    have[(r[0], r[1])] = r[2]
ins=0; upd=0; skipped=0; keep=set()
for (d,login),v in sorted(per.items()):
    aid=mp.get(str(login))
    if not aid: skipped+=1; print('  no agent for login', login, d); continue
    keep.add((str(d), str(aid)))
    # his split: the OB rows whose Op Direct column carries 1 are direct, the rest
    # are indirect. direct_cases is that count, so the card can print it; the
    # older direct flag stays for rows written before this ran.
    extra={'valid':v['valid'],'brands':dict(v['brands']),'validation_blank':v['vblank'],
           'direct':1 if v['direct'] else 0,'direct_cases':v['direct']}
    row=have.get((str(d), str(aid)))
    if row:
        con.run("""update daily_op_metrics set operators=:op, op_cost=:c, cases=:n,
                   extra=coalesce(extra,'{}'::jsonb)||cast(:ex as jsonb) where id=cast(:id as bigint)""",
            op=1 if v['cost']>0 else 0, c=str(round(v['cost'],3)), n=v['cases'], ex=json.dumps(extra), id=row)
        upd+=1
    else:
        con.run("""insert into daily_op_metrics(metric_date, agent_id, operators, op_cost, cases, extra)
                   values (cast(:d as date), cast(:a as uuid), :op, :c, :n, cast(:ex as jsonb))""",
            d=str(d), a=str(aid), op=1 if v['cost']>0 else 0, c=str(round(v['cost'],3)), n=v['cases'], ex=json.dumps(extra))
        ins+=1
# a case that was taken off the sheet has to leave the table too, otherwise the page
# keeps counting a mistake the workbook no longer has
dele=0
for r in con.run("select id, metric_date::text, agent_id::text from daily_op_metrics where metric_date between cast(:a as date) and cast(:b as date)", a=str(D1), b=str(D2)):
    if (r[1], r[2]) not in keep:
        con.run("delete from daily_op_metrics where id=:i", i=r[0]); dele+=1
print('operators table: inserted', ins, 'updated', upd, 'deleted (no longer in the sheet)', dele, 'unmatched logins', skipped)
# --- gate: Operators and Cost cards ---
book_ops=sum(v['cases'] for v in per.values())
book_cost=sum(v['cost'] for v in per.values())
db_ops,db_cost,db_rows=con.run("select sum(cases), sum(op_cost), count(*) from daily_op_metrics where metric_date between cast(:a as date) and cast(:b as date)", a=str(D1), b=str(D2))[0]
print('operators  book %s  page %s' % (book_ops, db_ops))
print('cost       book %.3f  page %s' % (book_cost, db_cost))
print('cases      book %d  page %s' % (len(per), db_rows))
bad=[]
if abs(float(db_ops or 0)-book_ops)>0.5: bad.append('operators')
if abs(float(db_cost or 0)-book_cost)>0.01: bad.append('cost')
if int(db_rows or 0)!=len(per): bad.append('cases')
if bad:
    back=gate.restore(con,'daily_op_metrics','metric_date',D1,D2,snap,COLS)
    note='gate failed: %s' % '; '.join('%s workbook %s, page %s' % (c,
        book_ops if c=='operators' else (round(book_cost,3) if c=='cost' else len(per)),
        db_ops if c=='operators' else (db_cost if c=='cost' else db_rows)) for c in bad)
    note+=' - last verified set kept (%d rows)' % back
    gate.log(con, False, note, 'operators', through=D2)
    print(note); raise SystemExit(1)
gate.log(con, True, 'gate ok: 3 cards match (operators %s, cost %.2f, cases %d)' % (book_ops, book_cost, len(per)), 'operators', through=D2)
print('gate ok: operators, cost and cases match')
con.close()
