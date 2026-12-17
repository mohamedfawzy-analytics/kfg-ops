import sys, datetime; sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__))); import gate
import openpyxl, datetime, json, pg8000.native as pg
XL=__import__('os').environ.get('KFG_XL','/downloads/KFG-Raw Data-Dec 26 (1).xlsx')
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
print('cols', iD,iConv,iAsg,iAns,iAb,iTAR,iTFR,iAFR,iAAR,iM,iN,iO)
con=gate.connect()
SNAP=gate.snapshot(con,'daily_whatsapp_metrics','metric_date',D1,D2,['id','metric_date','agent_id','assigned','answered','abandoned','first_response_sec_total','avg_first_response_sec','agent_respond_sec_total','avg_agent_respond_sec','extra'])

mp={}
for r in con.run("select distinct agent_id::text, extra->>'agent_id_per_conv' from daily_whatsapp_metrics where extra ? 'agent_id_per_conv'"):
    if r[1]: mp[str(r[1])]=r[0]
print('agent map', len(mp))
# (date, agent) rows already in the table: update them, so a corrected reply time
# reaches the page on the next pull instead of being skipped for the whole day.
have={}
for r in con.run("select metric_date::text, agent_id::text, id::text from daily_whatsapp_metrics"):
    have[(r[0], r[1])] = r[2]
ins=0; upd=0; skipped=0
for r in rows[1:]:
    d=r[iD]
    if isinstance(d,datetime.datetime): d=d.date()
    elif not isinstance(d,datetime.date):
        try: d=datetime.datetime.fromisoformat(str(d)[:19]).date()
        except: continue
    conv=r[iConv]
    if conv is None: continue
    key=str(int(conv)) if isinstance(conv,(int,float)) else str(conv).strip()
    uid=mp.get(key)
    if not uid: skipped+=1; continue
    extra={'agent_id_per_conv':key,'avg_responded_per_reply':r[iM],'avg_messages_per_chat':r[iN],'count_of_agent_respond':r[iO]}
    row=have.get((str(d), str(uid)))
    if row:
        con.run("""update daily_whatsapp_metrics set assigned=:asg, answered=:ans, abandoned=:ab,
            first_response_sec_total=:frt, avg_first_response_sec=:afr, agent_respond_sec_total=:art,
            avg_agent_respond_sec=:aar, extra=coalesce(extra,'{}'::jsonb)||cast(:ex as jsonb)
            where id=cast(:id as bigint)""",
            asg=r[iAsg], ans=r[iAns], ab=r[iAb], frt=r[iTFR], afr=r[iAFR], art=r[iTAR], aar=r[iAAR],
            ex=json.dumps(extra), id=row)
        upd+=1
    else:
        con.run("""insert into daily_whatsapp_metrics(metric_date, agent_id, assigned, answered, abandoned,
            first_response_sec_total, avg_first_response_sec, agent_respond_sec_total, avg_agent_respond_sec, extra)
            values (cast(:d as date), cast(:a as uuid), :asg, :ans, :ab, :frt, :afr, :art, :aar, cast(:ex as jsonb))""",
            d=str(d), a=uid, asg=r[iAsg], ans=r[iAns], ab=r[iAb], frt=r[iTFR], afr=r[iAFR], art=r[iTAR], aar=r[iAAR], ex=json.dumps(extra))
        ins+=1
print('whatsapp table: inserted', ins, 'updated', upd, 'skipped (no agent match)', skipped)
print(con.run("select min(metric_date), max(metric_date), sum(answered), sum(assigned) from daily_whatsapp_metrics"))
# --- reconciliation gate (WhatsApp card) ---
note,bad=gate.finish(con,XL,D1,D2,'daily_whatsapp_metrics','metric_date',['id','metric_date','agent_id','assigned','answered','abandoned','first_response_sec_total','avg_first_response_sec','agent_respond_sec_total','avg_agent_respond_sec','extra'],['wa_answered','wa_first','wa_per_reply','daily_wa_*'],'whatsapp',SNAP)
if bad: raise SystemExit(1)
con.close()
