"""Reconciliation gate: every card's figure recomputed from the workbook's own
sheets must match the figure the page reads from the database.

Rule (from the user, via main):
  * a sheet or block genuinely absent from the workbook -> "no data in the
    workbook": the pull passes.
  * a sheet present but our figure differs from the workbook's own cells above
    rounding -> real mismatch: the pull is marked failed, the last verified set
    stays on the page, and the banner names the card and both numbers.
"""
import datetime, json, collections
import openpyxl
import tabname

tabname.install()

import pg8000.native as pg
import ahtsrc

DB = dict(user='postgres.lwoysbznsqjebkwpwjvb', host='aws-0-eu-west-1.pooler.supabase.com',
          port=5432, database='postgres')  # session pooler: the transaction pooler (6543) drops pg8000's prepared statements once jobs run in parallel

def batched(con, table, cols, rows, idcast='bigint', chunk=300):
    """Apply many row updates in a few statements instead of one per row.

    One statement per row is what made the agent and workforce steps take longer
    than the workflow's own limit. cols is [(column, cast), ...] in the order the
    values appear in each row; rows is [(row_id, v1, v2, ...), ...]. Every column
    is cast explicitly so a batch that starts with a null cannot be inferred as
    text and then fail against a numeric column.
    """
    def lit(v):
        if v is None: return 'null'
        if isinstance(v, bool): return 'true' if v else 'false'
        if isinstance(v, (int, float)): return repr(v)
        return "'" + str(v).replace("'", "''") + "'"
    done = 0
    for i in range(0, len(rows), chunk):
        part = rows[i:i + chunk]
        names = ", ".join("c%d" % (j + 1) for j in range(len(cols)))
        vals = ",".join("(" + ",".join(lit(x) for x in r) + ")" for r in part)
        sets = ", ".join("%s = v.c%d::%s" % (c, j + 1, cast) for j, (c, cast) in enumerate(cols))
        con.run("update %s t set %s from (values %s) as v(id, %s) where t.id = v.id::%s"
                % (table, sets, vals, names, idcast))
        done += len(part)
    return done


def connect():
    """Read the workflow database credentials from the environment (KFG_DB_USER / KFG_DB_PASSWORD / KFG_DB_HOST)."""
    import os
    pw = os.environ.get('KFG_DB_PASSWORD')
    if not pw:
        raise RuntimeError('KFG_DB_PASSWORD is not configured')
    return pg.Connection(user=os.environ.get('KFG_DB_USER', DB['user']),
                         host=os.environ.get('KFG_DB_HOST', DB['host']),
                         port=DB['port'], database=DB['database'],
                         password=pw, timeout=30)

def secs(v):
    if v is None: return 0.0
    if isinstance(v, (int, float)): return float(v)
    s = str(v)
    if ':' in s:
        p = [float(x) for x in s.split(':')]
        while len(p) < 3: p = [0] + p
        return p[0]*3600 + p[1]*60 + p[2]
    return 0.0

def dayof(v):
    if isinstance(v, datetime.datetime): return v.date()
    if isinstance(v, datetime.date): return v
    try: return datetime.datetime.fromisoformat(str(v)[:19]).date()
    except Exception: return None

BRANDS = {'PH':'Pizza Hut','BK':'Burger King','SW':'Subway','TB':'Taco Bell',
          'KB&FF':'Kababji & FleyFley ','APB':'APB'}
# The brand's OB tab carries the same 'orders' id column as its main tab. An order in
# both is a sales order, not a call-centre order, so GCA leaves it out (his rule).
OB_TABS = {'PH':'PH OB','BK':'BK OB','SW':'Sub OB','TB':'TB OB','KB&FF':'KB OB'}

def ob_ids(rows):
    """Order ids from an OB tab's rows, or an empty set when the tab is absent."""
    if not rows: return set()
    hh = [str(x).strip().lower() for x in rows[0]]
    if 'orders' not in hh: return set()
    j = hh.index('orders')
    return {r[j] for r in rows[1:] if r[j] is not None}
QUEUES = [('AR',3,5),('EN',6,8),('CDM',9,11),('OBS',12,14),('WA',15,17),('SU',18,20)]
TOL = {'operators':0.5,'op_cost':0.01,'offered':0.5,'answered':0.5,'aht':0.5,'short_calls':0.5,'hold_pct':0.02,
       'wa_answered':0.5,'wa_first':0.05,'wa_per_reply':0.05,
       'adherence':0.02,'conformance':0.02,'absenteeism':0.02}
TOL_FTE = 0.05
TOL_GCA = 0.05

# ---------------------------------------------------------------- workbook side
def compute_book(path, d1, d2):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    # the brands, their tabs and the order rule come from his Targets tab, read
    # from the same workbook this gate is checking; a tab that says nothing leaves
    # the pairs the dashboard has always used
    import rules as rulebook
    RULES = rulebook.from_workbook(wb)
    BRANDS = rulebook.brand_tabs(RULES)
    OB_TABS = {code: tab for code, tab, _ in rulebook.ob_tabs(RULES)}
    STATUS_OK = rulebook.order_status(RULES)
    SRC_OK = rulebook.source_name(RULES)
    def inr(d): return d and d1 <= d <= d2
    def rows(sheet):
        return list(wb[sheet].iter_rows(values_only=True)) if tabname.has(wb, sheet) else None
    book = {}; missing = []
    # per-day figures for the daily detail panels, accumulated in the same pass
    daily = {'aht': {}, 'ahtbrand': {}, 'gca': {}, 'orders': {}, 'wf': {}, 'wa': {}}
    p = rows('Perf')
    if p:
        off = ans = short = talk = 0.0
        for r in p[1:]:
            d = dayof(r[1])
            if not inr(d): continue
            off += float(r[12] or 0); ans += float(r[13] or 0); short += float(r[14] or 0); talk += secs(r[5])
        book['offered'], book['answered'], book['short_calls'] = off, ans, short
    else: missing += ['offered','answered','aht','short_calls']
    # AHT: his definition, from the AHT tab, CDM address-update rows excluded
    try:
        am = ahtsrc.build(wb, d1, d2)
        book['aht'] = ahtsrc.pooled(am)[0]
        for (dd, _login), (tk, ca) in am.items():
            a = daily['aht'].setdefault(str(dd), [0.0, 0])
            a[0] += tk; a[1] += int(ca)
    except KeyError:
        missing.append('aht')
    # AHT by brand: same tab, grouped by skillset prefix; only the brands the app carries
    try:
        import collections as _c
        # his grouping: PH carries WS, KB carries FF, APB carries IHop, SB alone
        PREFIX={'PH':'PH','WS':'PH','BK':'BK','KB':'KB&FF','FF':'KB&FF','Sub':'SW','TB':'TB','SB':'SB','APB':'APB','Ihop':'APB','CDM':'CDM'}
        ab=_c.defaultdict(lambda:[0.0,0])
        for r in wb['AHT'].iter_rows(min_row=2, values_only=True):
            if not hasattr(r[1],'date'): continue
            dd=r[1].date()
            if not (d1<=dd<=d2): continue
            # the two CDM address-update skillsets are his AHT CDM line
            if str(r[2]) in ahtsrc.EXCLUDE:
                b='CDM'
            else:
                b=PREFIX.get(str(r[2]).split('_')[0])
            if not b: continue
            a=ab[b]; a[0]+=ahtsrc._secs(r[8]); a[1]+=int(r[5] or 0)
            x=daily['ahtbrand'].setdefault((str(dd), b), [0.0, 0])
            x[0]+=ahtsrc._secs(r[8]); x[1]+=int(r[5] or 0)
        book['ahtbrand']={b:(v[0]/v[1] if v[1] else None) for b,v in ab.items()}
        book['_ahtbrand_calls']={b:v[1] for b,v in ab.items()}
    except KeyError:
        pass
    # operators and cost: his OP_Mistak sheet, one row per case
    op = rows('OP_Mistak')
    if op:
        # his rule: each OB row is one mistake and carries its cost, so the figure
        # the card prints is the number of OB rows (cases), not the number of
        # people who made one.
        cases = 0; cost = 0.0
        for r in op[1:]:
            dd = dayof(r[0])
            if not inr(dd) or r[1] is None: continue
            cases += 1
            c = r[15]
            cost += float(c) if isinstance(c, (int,float)) else 0.0
        book['operators'] = float(cases); book['op_cost'] = cost
    else:
        missing += ['operators','op_cost']
    h = rows('HOLD')
    if h:
        # his HOLD %: SUM(Hold Time) / SUM(Active Time), both on the HOLD tab.
        # Logged In Time is not the denominator - that reads 0.13% where he reads 0.74%.
        hh = ha = 0.0
        for r in h[1:]:
            d = dayof(r[1])
            if not inr(d): continue
            ha += secs(r[8]); hh += secs(r[11])
        book['hold_pct'] = (hh/ha*100) if ha else None
    else: missing += ['hold_pct']
    w = rows('WhatsApp Data')
    if w:
        wa = collections.Counter(); tar = tfr = wpr = 0.0
        for r in w[1:]:
            d = dayof(r[0])
            if not inr(d): continue
            wa['ans'] += float(r[5] or 0); wa['asg'] += float(r[4] or 0)
            tar += float(r[8] or 0); tfr += float(r[9] or 0)
            # his definition, verbatim: Avg Responded Per Reply is
            # SUM(Total Agent Respond) / SUM(Avg Message Per Chat x Assigned).
            # The reply count is not rebuilt from the seconds any more, and a row
            # with a blank or zero count is not patched with a 1: the import refuses
            # that workbook instead (pull/wa_import.py).
            m = float(r[13] or 0); asg_row = float(r[4] or 0)
            wpr += m * asg_row
            v = daily['wa'].setdefault(str(d), [0.0, 0.0, 0.0, 0.0])
            v[0] += float(r[5] or 0); v[1] += float(r[9] or 0); v[2] += float(r[8] or 0)
            v[3] += m * asg_row
        book['wa_answered'], book['wa_offered'] = wa['ans'], wa['asg']
        book['wa_first'] = (tfr/wa['ans']) if wa['ans'] else None
        book['wa_per_reply'] = (tar/wpr) if wpr else None
    else: missing += ['wa_answered','wa_first','wa_per_reply']
    f = rows('FTE')
    if f:
        fte = {}
        for r in f[1:]:
            d = dayof(r[0])
            if not inr(d): continue
            for q, ir, ip in QUEUES:
                if r[ir] is None or r[ip] is None: continue
                a = fte.setdefault(q,[0.0,0.0]); a[0] += float(r[ip])*float(r[ir]); a[1] += float(r[ir])
        book['fte'] = {q:(v[0]/v[1]*100 if v[1] else None) for q,v in fte.items()}
    else: missing += ['fte']
    ad = rows('Addh')
    if ad:
        ah = [str(x).strip() for x in ad[0]]
        iD, iO, iS = ah.index('Date'), ah.index('Total Out of adherence'), ah.index('Sch')
        iC, iB = ah.index('Conformance%'), ah.index('count ABS')
        sch = out = conf = 0.0; n = 0; absn = 0
        for r in ad[1:]:
            d = dayof(r[iD])
            if not inr(d): continue
            s = r[iS]
            sch += float(s or 0)
            out += float(r[iO] or 0)
            conf += float(r[iC] or 0) * float(s or 0)
            absn += int(float(r[iB] or 0))
            n += 1
            w = daily['wf'].setdefault(str(d), [0.0, 0.0, 0.0, 0, 0])
            w[0] += float(s or 0); w[1] += float(r[iO] or 0)
            w[2] += float(r[iC] or 0) * float(s or 0); w[3] += int(float(r[iB] or 0)); w[4] += 1
        book['adherence'] = (100 * (1 - out / sch)) if sch else None
        book['conformance'] = (100 * conf / sch) if sch else None
        book['absenteeism'] = (100 * absn / n) if n else None
    else:
        missing += ['adherence','conformance','absenteeism']
    gt = rows('GCA Target'); tgt = {}
    if gt:
        hdr = [str(x) for x in gt[0]]; idx = {}
        for i, x in enumerate(hdr):
            m = x.replace('GCA (','').replace(')','').strip()
            c = {'BK':'BK','PH':'PH','KB & FF':'KB&FF','TB':'TB','SW':'SW','APB':'APB'}.get(m)
            if c: idx[c] = i
        for r in gt[1:]:
            d = dayof(r[0])
            if not inr(d): continue
            for c, i in idx.items():
                if isinstance(r[i],(int,float)): tgt[(d,c)] = float(r[i])
    agg = {}; per_order = {}
    for code, name in BRANDS.items():
        sh = rows(name)
        if not sh: continue
        hh = [str(x).strip().lower() for x in sh[0]]
        iD = hh.index('dob'); iS = hh.index('ordr_subtotal')
        iSrc = hh.index('src_name'); iSt = hh.index('orderstatus')
        iO = hh.index('orders') if 'orders' in hh else None
        ob = ob_ids(rows(OB_TABS.get(code, ''))) if iO is not None else set()
        for r in sh[1:]:
            d = dayof(r[iD])
            if not inr(d): continue
            if str(r[iSt]).strip().casefold() != STATUS_OK or str(r[iSrc]).strip() != SRC_OK: continue
            oid = r[iO] if iO is not None else id(r)
            if oid in ob: continue                           # OB order: sales, not GCA
            # one order is one order: his DAX averages over distinct order ids and
            # takes MAX(ORDR_SUBTOTAL) for each, so duplicate rows collapse
            m = per_order.setdefault((d,code), {})
            m[oid] = max(m.get(oid, 0.0), float(r[iS] or 0))
    for (d,code),m in per_order.items():
        a = agg.setdefault((d,code), [0, 0.0]); a[0] += len(m); a[1] += sum(m.values())
    gca = {}
    for (d,code),(n,s) in agg.items():
        daily['orders'][(str(d),code)] = int(n)
        t = tgt.get((d,code))
        if not t: continue
        a = gca.setdefault(code,[0.0,0.0]); a[0] += s; a[1] += n*t
        if n: daily['gca'][(str(d),code)] = s/(n*t)*100
    book['gca'] = {c:(v[0]/v[1]*100 if v[1] else None) for c,v in gca.items()}
    book['_missing'] = missing
    book['_raw'] = {'brand_days': len(agg)}
    # turn the accumulators into the figures the panels print
    book['_daily'] = {
        'aht': {k: ((v[0]/v[1] if v[1] else None), v[1]) for k, v in daily['aht'].items()},
        'ahtbrand': {k: ((v[0]/v[1] if v[1] else None), v[1]) for k, v in daily['ahtbrand'].items()},
        'gca': daily['gca'],
        'orders': daily['orders'],
        'wf': {k: ((100*(1-v[1]/v[0]) if v[0] else None),
                   (100*v[2]/v[0] if v[0] else None),
                   (100*v[3]/v[4] if v[4] else None)) for k, v in daily['wf'].items()},
        'wa': {k: (v[0], (v[1]/v[0] if v[0] else None), (v[2]/v[3] if v[3] else None))
               for k, v in daily['wa'].items()},
    }
    return book

# ---------------------------------------------------------------- database side
def compute_db_daily(con, d1, d2):
    """The same per-day figures, read from the tables the page reads."""
    W = "metric_date between '%s' and '%s'" % (d1, d2)
    out = {'aht': {}, 'ahtbrand': {}, 'gca': {}, 'orders': {}, 'wf': {}, 'wa': {}}
    for d, t, c in con.run(f"select metric_date::text as d, sum(aht_talk_sec) as talk, sum(aht_calls) as calls from daily_agent_metrics where {W} group by 1"):
        out['aht'][d] = ((float(t)/float(c) if c else None), int(c or 0))
    for d, b, t, c in con.run(f"select metric_date::text as d, brand as b, sum(aht_talk_sec) as talk, sum(aht_calls) as calls from daily_agent_brand_metrics where {W} group by 1,2"):
        out['ahtbrand'][(d, b)] = ((float(t)/float(c) if c else None), int(c or 0))
    for d, b, o, s, t in con.run(f"select metric_date::text as d, brand as b, sum(orders) as orders, sum(sales) as sales, avg(gca_target) as tgt from daily_brand_metrics where {W} and orders is not null and orders>0 group by 1,2"):
        out['orders'][(d, b)] = int(o)
        if t: out['gca'][(d, b)] = float(s)/float(o)/float(t)*100
    for d, adh, cf, ab in con.run(f"select metric_date::text as d, round(100*(1-sum(out_of_adherence)/nullif(sum(scheduled),0)),4) as adh, "
                                  f"round(100*sum(conformance*scheduled)/nullif(sum(scheduled),0),4) as conf, round(100*avg(abs_flag),4) as absn "
                                  f"from daily_agent_workforce where {W} group by 1"):
        out['wf'][d] = (float(adh) if adh is not None else None,
                        float(cf) if cf is not None else None,
                        float(ab) if ab is not None else None)
    for d, ans, frt, art, den in con.run(f"select metric_date::text as d, sum(answered) as ans, sum(first_response_sec_total) as frt, "
                                         f"sum(agent_respond_sec_total) as art, "
                                         f"sum((extra->>'avg_messages_per_chat')::numeric * assigned) as den "
                                         f"from daily_whatsapp_metrics where {W} group by 1"):
        a = float(ans or 0)
        out['wa'][d] = (a, (float(frt or 0)/a if a else None), (float(art or 0)/float(den) if den else None))
    return out


def compute_db(con, d1, d2):
    W = "metric_date between '%s' and '%s'" % (d1, d2)
    db = {}
    r = con.run(f"select sum(calls_offered) as offered, sum(calls_answered) as answered, round(sum(aht_talk_sec)/nullif(sum(aht_calls),0),2) as aht, sum((extra->>'short_calls')::numeric) as short_calls from daily_agent_metrics where {W}")[0]
    db['offered'], db['answered'], db['aht'], db['short_calls'] = [float(x) if x is not None else None for x in r]
    r = con.run(f"select round(sum(hold_time_sec)::numeric/nullif(sum((extra->>'active_time_sec')::numeric),0)::numeric*100,2) as hold_pct from daily_agent_metrics where {W}")[0]
    db['hold_pct'] = float(r[0]) if r[0] is not None else None
    r = con.run(f"select sum(answered) as answered, sum(assigned) as assigned, round(sum(first_response_sec_total)/nullif(sum(answered),0),2) as wa_first, round(sum(agent_respond_sec_total)/nullif(sum((extra->>'avg_messages_per_chat')::numeric * assigned),0),2) as wa_per_reply from daily_whatsapp_metrics where {W}")[0]
    db['wa_answered'], db['wa_offered'], db['wa_first'], db['wa_per_reply'] = [float(x) if x is not None else None for x in r]
    db['fte'] = {q: float(p) for q,p in con.run(f"select queue, round(sum(fte_pct*required_fte)/nullif(sum(required_fte),0),2) from daily_queue_fte where {W} group by 1")}
    db['gca'] = {b: float(p) for b,p in con.run(f"select brand, round(sum(sales)/sum(orders)/avg(gca_target)*100,2) from daily_brand_metrics where {W} and orders is not null and orders>0 group by 1")}
    try:
        r = con.run(f"select sum(cases) as operators, sum(op_cost) as op_cost from daily_op_metrics where {W}")[0]
        db['operators'] = float(r[0]) if r[0] is not None else None
        db['op_cost'] = float(r[1]) if r[1] is not None else None
    except Exception:
        pass
    try:
        r = con.run(f"select round(100*(1-sum(out_of_adherence)/nullif(sum(scheduled),0)),2) as adherence, "
                    f"round(100*sum(conformance*scheduled)/nullif(sum(scheduled),0),2) as conformance, "
                    f"round(100*avg(abs_flag),2) as absenteeism from daily_agent_workforce where {W}")[0]
        db['adherence'], db['conformance'], db['absenteeism'] = [float(x) if x is not None else None for x in r]
    except Exception:
        pass
    db['ahtbrand'] = {b: float(p) for b,p in con.run(f"select brand, round(sum(aht_talk_sec)::numeric/nullif(sum(aht_calls),0),2) from daily_agent_brand_metrics where {W} group by 1")}
    db['_ahtbrand_calls'] = {b: int(c) for b,c in con.run(f"select brand, sum(aht_calls) from daily_agent_brand_metrics where {W} group by 1")}
    db['_daily'] = compute_db_daily(con, d1, d2)
    return db

# ---------------------------------------------------------------------- compare
def compare(book, db):
    """Returns (rows, bad). rows: (card, workbook, page, status)."""
    out = []; bad = []
    for k in ['offered','answered','aht','short_calls','hold_pct','wa_answered','wa_first','wa_per_reply','operators','op_cost',
              'adherence','conformance','absenteeism']:
        b = book.get(k); d = db.get(k)
        if b is None and k in book.get('_missing', []):
            out.append((k, None, d, 'no data in the workbook')); continue
        ok = (b is not None and d is not None and abs(b-d) <= TOL[k])
        out.append((k, b, d, 'match' if ok else 'MISMATCH'))
        if not ok: bad.append(k)
    for q in sorted(set(book.get('fte',{})) | set(db.get('fte',{}))):
        b = book['fte'].get(q); d = db['fte'].get(q)
        ok = (b is not None and d is not None and abs(b-d) <= TOL_FTE)
        out.append(('fte_'+q, b, d, 'match' if ok else 'MISMATCH'))
        if not ok: bad.append('fte_'+q)
    for c in sorted(set(book.get('gca',{})) | set(db.get('gca',{}))):
        b = book['gca'].get(c); d = db.get('gca').get(c)
        if b is None:
            out.append(('gca_'+c, None, d, 'no workbook target')); continue
        ok = (d is not None and abs(b-d) <= TOL_GCA)
        out.append(('gca_'+c, b, d, 'match' if ok else 'MISMATCH'))
        if not ok: bad.append('gca_'+c)
    for b in sorted(set(book.get('ahtbrand',{})) | set(db.get('ahtbrand',{}))):
        bb = book['ahtbrand'].get(b); d2 = db['ahtbrand'].get(b)
        if bb is None:
            out.append(('ahtbrand_'+b, None, d2, 'no workbook target')); continue
        bc = book.get('_ahtbrand_calls',{}).get(b); dc = db.get('_ahtbrand_calls',{}).get(b)
        ok = (d2 is not None and bc == dc and abs(bb-d2) <= TOL_GCA)
        out.append(('ahtbrand_'+b, bb, d2, 'match' if ok else 'MISMATCH'))
        if not ok: bad.append('ahtbrand_'+b)
    return out, bad

# ------------------------------------------------- per-day (panel) compare
DTOL = {'aht': 0.05, 'ahtbrand': 0.05, 'gca': 0.05, 'orders': 0.0, 'wf': 0.02, 'wa_ans': 0.0, 'wa_fr': 0.05, 'wa_rp': 0.05}

def _close(a, b, tol):
    if a is None and b is None: return True
    if a is None or b is None: return False
    return abs(float(a) - float(b)) <= tol

def compare_daily(book_d, db_d):
    """Every cell the daily detail panels print, workbook side against page side.
    Returns (rows, bad) in the same shape as compare()."""
    out = []; bad = []
    def put(name, b, d, ok):
        # the workbook has no figure for this cell and the table holds nothing
        # either: there is nothing to disagree about, so it is not a failure.
        if b is None and (d is None or (isinstance(d, (int, float)) and float(d) == 0)):
            out.append((name, b, d, 'no data in the workbook'))
            return
        out.append((name, b, d, 'match' if ok else 'MISMATCH'))
        if not ok: bad.append(name)

    for day in sorted(set(book_d.get('aht', {})) | set(db_d.get('aht', {}))):
        b = book_d['aht'].get(day); d = db_d['aht'].get(day)
        put('daily_aht_' + day, b[0] if b else None, d[0] if d else None,
            b is not None and d is not None and _close(b[0], d[0], DTOL['aht']))
        put('daily_calls_' + day, b[1] if b else None, d[1] if d else None,
            b is not None and d is not None and b[1] == d[1])

    for key in sorted(set(book_d.get('ahtbrand', {})) | set(db_d.get('ahtbrand', {}))):
        b = book_d['ahtbrand'].get(key); d = db_d['ahtbrand'].get(key)
        put('daily_ahtbrand_%s_%s' % (key[1], key[0]), b[0] if b else None, d[0] if d else None,
            b is not None and d is not None and _close(b[0], d[0], DTOL['ahtbrand']))
        put('daily_ahtbrand_calls_%s_%s' % (key[1], key[0]), b[1] if b else None, d[1] if d else None,
            b is not None and d is not None and b[1] == d[1])

    for key in sorted(set(book_d.get('gca', {})) | set(db_d.get('gca', {}))):
        b = book_d['gca'].get(key); d = db_d['gca'].get(key)
        if b is None:
            # a brand with orders but no GCA target in the workbook: the card shows a
            # dash for it, so there is nothing to disagree with
            out.append(('daily_gca_%s_%s' % (key[1], key[0]), None, d, 'no workbook target'))
            continue
        put('daily_gca_%s_%s' % (key[1], key[0]), b, d, _close(b, d, DTOL['gca']))

    for key in sorted(set(book_d.get('orders', {})) | set(db_d.get('orders', {}))):
        b = book_d['orders'].get(key); d = db_d['orders'].get(key)
        put('daily_orders_%s_%s' % (key[1], key[0]), b, d, _close(b, d, DTOL['orders']))

    for day in sorted(set(book_d.get('wf', {})) | set(db_d.get('wf', {}))):
        b = book_d['wf'].get(day); d = db_d['wf'].get(day)
        for i, col in enumerate(('adh', 'conf', 'abs')):
            put('daily_wf_%s_%s' % (col, day), b[i] if b else None, d[i] if d else None,
                b is not None and d is not None and _close(b[i], d[i], DTOL['wf']))

    for day in sorted(set(book_d.get('wa', {})) | set(db_d.get('wa', {}))):
        b = book_d['wa'].get(day); d = db_d['wa'].get(day)
        for i, (col, tol) in enumerate((('ans', 'wa_ans'), ('fr', 'wa_fr'), ('rp', 'wa_rp'))):
            put('daily_wa_%s_%s' % (col, day), b[i] if b else None, d[i] if d else None,
                b is not None and d is not None and _close(b[i], d[i], DTOL[tol]))
    return out, bad

def _want(name, cards):
    """A card name, or a prefix ending in '*' for a whole family (daily_aht_*)."""
    for c in cards:
        if c.endswith('*'):
            if name.startswith(c[:-1]): return True
        elif name == c:
            return True
    return False

def _fmt(v):
    if v is None: return 'none'
    return ('%.2f' % v) if isinstance(v, float) else str(v)

def summary(rows, bad, limit=3):
    """One short line naming the card and both numbers, for the banner."""
    if not bad: return 'gate ok: %d cards match' % sum(1 for r in rows if r[3].startswith('match'))
    parts = []
    for name in bad[:limit]:
        r = next(x for x in rows if x[0] == name)
        parts.append('%s workbook %s, page %s' % (name, _fmt(r[1]), _fmt(r[2])))
    more = '' if len(bad) <= limit else ' (+%d more)' % (len(bad)-limit)
    return 'gate failed: ' + '; '.join(parts) + more

def run(path, d1, d2, con=None, cards=None):
    own = con is None
    con = con or connect()
    try:
        book = compute_book(path, d1, d2)
        db = compute_db(con, d1, d2)
        rows, bad = compare(book, db)
        drows, dbad = compare_daily(book.get('_daily') or {}, db.get('_daily') or {})
        rows = rows + drows; bad = bad + dbad
        if cards is not None:
            rows = [r for r in rows if _want(r[0], cards)]
            bad = [b for b in bad if _want(b, cards)]
        return rows, bad
    finally:
        if own: con.close()

# ------------------------------------------------------- snapshot / restore
def snapshot(con, table, date_col, d1, d2, cols):
    return con.run(f"select {','.join(cols)} from {table} where {date_col} between cast(:a as date) and cast(:b as date) order by 1",
                   a=str(d1), b=str(d2))

def restore(con, table, date_col, d1, d2, snap, cols, key='id'):
    """Put the last verified rows back after a failed pull."""
    ki = cols.index(key)
    keep = {r[ki] for r in snap}
    there = set()
    for row in con.run(f"select {key} from {table} where {date_col} between cast(:a as date) and cast(:b as date)",
                       a=str(d1), b=str(d2)):
        if row[0] not in keep:
            con.run(f"delete from {table} where {key}=:k", k=row[0])
        else:
            there.add(row[0])
    for row in snap:
        sets = ','.join(('%s=cast(:%s as jsonb)' % (c, c)) if isinstance(v, (dict, list)) else ('%s=:%s' % (c, c))
                        for c, v in zip(cols, row) if c != key)
        params = {}
        for c, v in zip(cols, row):
            if c == key: continue
            params[c] = json.dumps(v) if isinstance(v, (dict, list)) else v
        con.run(f"update {table} set {sets} where {key}=:k_", k_=row[ki], **params)
    # a row the failed pull deleted cannot be brought back by an update, so put it
    # back explicitly; without this the last verified set loses a row and the gate
    # reports success on a table that is one row short.
    for row in snap:
        if row[ki] in there:
            continue
        names = ','.join(c for c in cols)
        vals = ','.join(('cast(:%s as jsonb)' % c) if isinstance(v, (dict, list)) else (':%s' % c)
                        for c, v in zip(cols, row))
        params = {}
        for c, v in zip(cols, row):
            params[c] = json.dumps(v) if isinstance(v, (dict, list)) else v
        con.run(f"insert into {table}({names}) values ({vals})", **params)
    return len(snap)

def log(con, ok, note, source, rows=None, bad=None, through=None):
    con.run("insert into kfg_pull_log(ok, note, source) values (:ok, :n, :s)",
            ok=ok, n=note[:400], s=source)
    # The same verdict, in the one row per table the page reads to say how current
    # its figures are and whether the workbook runs ahead of them. Additive: if the
    # table is not there the pull still logs exactly as before.
    try:
        con.run("""insert into kfg_pull_status(source, ran_at, ok, workbook_through, note)
                   values (:s, now(), :ok, cast(:t as date), :n)
                   on conflict (source) do update set ran_at=now(), ok=:ok,
                     workbook_through=coalesce(cast(:t as date), kfg_pull_status.workbook_through), note=:n""",
                s=source, ok=ok, t=str(through) if through else None, n=note[:400])
    except Exception as e:
        print('could not write the pull status:', str(e)[:120])

def finish(con, xl, d1, d2, table, date_col, cols, cards, source, snap, quiet=False):
    """Run the gate for one importer's cards, restore that table on a real
    mismatch, and leave the row the page's banner reads. Returns the note."""
    rows, bad = run(xl, d1, d2, con=con, cards=cards)
    note = summary(rows, bad)
    if bad:
        back = restore(con, table, date_col, d1, d2, snap, cols)
        note += ' - last verified set kept (%d rows)' % back
        log(con, False, note, source, through=d2)
    else:
        log(con, True, note, source, through=d2)
    if not quiet:
        print(note)
    return note, bad

DATE_HEADERS = ('date', 'dob')

def window(wb):
    """Rolling window, read from the workbook itself: first day of the month of
    the newest day it carries, through that day. Nothing is hard-coded.

    Only the day column each sheet is imported from counts: the header named
    Date, or DOB on the brand tabs. Scanning every cell for a date is wrong,
    because the brand tabs also carry the order's time (20 Dec 00:02 on an
    order dated 19 Dec), and that made the page claim the workbook ran a day
    ahead of the figures when it did not.
    """
    today = datetime.date.today()
    # His rule, stated plainly: the period is calculated up to the last date that
    # exists in the GCA tab. That date ends the month's window, even when another
    # tab carries a newer day - those newer rows are left out rather than silently
    # stretching the window past the GCA he reports.
    gca_best = None
    gca_sheet = 'GCA Target' if tabname.has(wb, 'GCA Target') else None
    if gca_sheet:
        for row in wb[gca_sheet].iter_rows(values_only=True):
            v = row[0] if row else None
            d = v.date() if isinstance(v, datetime.datetime) else (v if isinstance(v, datetime.date) else None)
            if d and d <= today and (gca_best is None or d > gca_best):
                gca_best = d
    if gca_best is not None:
        return gca_best.replace(day=1), gca_best
    best = None
    for ws in wb.worksheets:
        rows = ws.iter_rows(values_only=True)
        try:
            hdr = next(rows)
        except StopIteration:
            continue
        cols = [n for n, h in enumerate(hdr) if str(h).strip().lower() in DATE_HEADERS]
        if not cols:
            continue
        for row in rows:
            for n in cols:
                if n >= len(row):
                    continue
                v = row[n]
                d = None
                if isinstance(v, datetime.datetime):
                    d = v.date()
                elif isinstance(v, datetime.date):
                    d = v
                if d and d <= today and (best is None or d > best):
                    best = d
    if best is None:
        best = today
    return best.replace(day=1), best
