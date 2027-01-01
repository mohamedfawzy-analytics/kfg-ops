"""His rules, as tests.

Every rule Mohamed has stated for this work is one check in this file, named in
his own terms, so a failure tells him which rule broke and not which assertion
failed. The pull workflow runs this before any importer: when a rule breaks the
run stops and nothing is published.

The rules come from what he said, not from what contact-centre metrics usually
mean:
  * every sheet is joined on Login ID, never on a name;
  * GCA counts one order once, at its MAX subtotal, only for Closed orders from
    Call Center (Default), and leaves out any order that also sits in the brand's
    OB tab (those are sales orders);
  * AHT is sum(TalkTime)/sum(Calls Answered) from the AHT tab with the CDM
    address-update skillsets removed, in seconds, and 150 counts as met;
  * FTE is per queue, 1 - L.H/(Required x 8), target 99, with no combined figure;
  * lower is better for AHT and for both WhatsApp reply times, higher is better
    for GCA, FTE, adherence and conformance;
  * GCA belongs to a brand: there is no overall GCA, on a card or in a table;
  * and the figures the page publishes must still equal the numbers he sent.

Run:  python pull/rules_test.py /tmp/KFG.xlsx
Exit: 0 every rule holds, 1 at least one rule broke.
"""
import collections
import datetime
import json
import os
import re
import sys

import openpyxl
import tabname

tabname.install()


sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gate
import rules

# Keep the fixed comparison window, but never ship the owner's figures in source.
REF_WINDOW = (datetime.date(2026, 12, 1), datetime.date(2026, 12, 19))
REFERENCE = REF_AHT_FAMILIES = None

BRAND_TABS = {'PH': 'Pizza Hut', 'BK': 'Burger King', 'SW': 'Subway', 'TB': 'Taco Bell',
              'KB&FF': 'Kababji & FleyFley ', 'APB': 'APB'}
OB_TABS = {'PH': 'PH OB', 'BK': 'BK OB', 'SW': 'Sub OB', 'TB': 'TB OB', 'KB&FF': 'KB OB'}
# Skillset family -> the prefix its rows carry in the AHT tab.
FAMILY = {'PH': 'PH', 'WS': 'WS', 'BK': 'BK', 'KB': 'KB', 'FF': 'FF', 'TB': 'TB',
          'SW': 'Sub', 'SB': 'SB', 'APB': 'APB', 'IHOP': 'Ihop', 'CDM': 'CDM'}
CDM_SKILLSETS = {'CDM_Address_update_AR', 'CDM_Address_update_EN'}
FTE_QUEUES = [('AR', 3, 5), ('EN', 6, 8), ('CDM', 9, 11), ('OBS', 12, 14), ('WA', 15, 17), ('SU', 18, 20)]
TARGETS = {'aht': 150, 'fte': 99, 'gca': 100}


# ------------------------------------------------------------------ plumbing
class Rule(object):
    def __init__(self, name):
        self.name = name
        self.failures = []
        self.notes = []

    def fail(self, text):
        self.failures.append(text)

    def need(self, ok, text):
        if not ok:
            self.fail(text)
        return ok

    def note(self, text):
        self.notes.append(text)


RESULTS = []


def rule(name):
    def wrap(fn):
        RESULTS.append((name, fn))
        return fn
    return wrap


def dayof(v):
    return gate.dayof(v)


def secs(v):
    return gate.secs(v)


def rows_of(wb, sheet):
    if not tabname.has(wb, sheet):
        return None
    return list(wb[sheet].iter_rows(values_only=True))


def header_index(rows, *names):
    hdr = [str(x).strip().lower() for x in rows[0]]
    out = {}
    for n in names:
        key = n.strip().lower()
        if key not in hdr:
            raise KeyError('no column %r in %r' % (n, hdr))
        out[n] = hdr.index(key)
    return out


def in_window(d, w):
    return d is not None and w[0] <= d <= w[1]


# ------------------------------------------------------- what the workbook says
def gca_from_workbook(wb, window):
    """GCA recomputed independently of the importer: his rule, written out."""
    per_day = {}
    dropped = collections.Counter()
    rows_off_filter = 0
    duplicates = 0
    for code, sheet in BRAND_TABS.items():
        rows = rows_of(wb, sheet)
        if not rows:
            continue
        ix = header_index(rows, 'DOB', 'ORDR_SUBTOTAL', 'SRC_NAME', 'ORDERSTATUS', 'ORDERS')
        iD, iS, iSrc, iSt, iO = ix['DOB'], ix['ORDR_SUBTOTAL'], ix['SRC_NAME'], ix['ORDERSTATUS'], ix['ORDERS']
        ob = set()
        obrows = rows_of(wb, OB_TABS.get(code, ''))
        if obrows:
            j = header_index(obrows, 'ORDERS')['ORDERS']
            ob = {r[j] for r in obrows[1:] if r[j] is not None}
        orders = {}
        for r in rows[1:]:
            d = dayof(r[iD])
            if not in_window(d, window):
                continue
            if str(r[iSt]) != 'Closed' or str(r[iSrc]) != 'Call Center (Default)':
                rows_off_filter += 1
                continue
            oid = r[iO]
            cell = orders.setdefault((d, code), {})
            if oid in cell:
                duplicates += 1
            cell[oid] = max(cell.get(oid, 0.0), float(r[iS] or 0))
        for (d, code2), cell in orders.items():
            kept = {o: v for o, v in cell.items() if o not in ob}
            dropped[(d, code2)] += len(cell) - len(kept)
            per_day[(d, code2)] = (len(kept), sum(kept.values()))
    return per_day, dropped, rows_off_filter, duplicates


def fte_from_workbook(wb, window):
    rows = rows_of(wb, 'FTE')
    if not rows:
        return {}
    acc = {}
    for r in rows[1:]:
        d = dayof(r[0])
        if not in_window(d, window):
            continue
        for q, ir, ip in FTE_QUEUES:
            if r[ir] is None or r[ip] is None:
                continue
            a = acc.setdefault(q, [0.0, 0.0])
            a[0] += float(r[ip]) * float(r[ir])
            a[1] += float(r[ir])
    return {q: (v[0] / v[1] * 100 if v[1] else None) for q, v in acc.items()}


def aht_totals(wb, window):
    """{family: [talk_sec, calls]} from the AHT tab, one pass."""
    rows = rows_of(wb, 'AHT')
    if not rows:
        return {}
    acc = collections.defaultdict(lambda: [0.0, 0])
    for r in rows[1:]:
        d = dayof(r[1])
        if not in_window(d, window):
            continue
        fam = str(r[2]).split('_')[0]
        a = acc[fam]
        a[0] += secs(r[8])
        a[1] += int(r[5] or 0)
    return dict(acc)


def aht_families(wb, window):
    return {f: (v[0] / v[1] if v[1] else None) for f, v in aht_totals(wb, window).items()}


# ------------------------------------------------------------------- database
def db(con, sql, **kw):
    return con.run(sql, **kw)


def imported_through(con, table):
    """The newest day the table already carries. A workbook that runs ahead of the
    tables is normal on the first run of a new day: those days are not compared,
    they are the ones about to be written."""
    try:
        v = db(con, "select max(metric_date) from " + table)[0][0]
    except Exception:
        return None
    return v


# ----------------------------------------------------------------- the checks
@rule('Every sheet is joined on Login ID, never on a name')
def check_login_join(ctx):
    r, wb = ctx['rule'], ctx['wb']
    master = rows_of(wb, 'Master Sheet')
    if not master:
        r.fail('the workbook has no Master Sheet, so nothing can be joined')
        return
    ix = header_index(master, 'Login ID', 'New Avaya Login')
    roster = set()
    per_row = []
    for row in master[1:]:
        mine = set()
        for k in ('Login ID', 'New Avaya Login'):
            v = row[ix[k]]
            if v is None:
                continue
            login = str(int(v)) if isinstance(v, (int, float)) else str(v).strip()
            if login:
                mine.add(login)
        roster |= mine
        if mine:
            per_row.append((row[ix['Login ID']], mine))
    holders = collections.Counter()
    for _ident, mine in per_row:
        for login in mine:
            holders[login] += 1
    dupes = sorted(k for k, n in holders.items() if n > 1)
    if dupes:
        r.fail('two people share a login id, so their numbers merge: %s' % ', '.join(dupes[:8]))
    used = collections.Counter()
    sources = []
    perf = rows_of(wb, 'Perf')
    if perf:
        sources.append(('Perf', [row[3] for row in perf[1:]]))
    addh = rows_of(wb, 'Addh')
    if addh:
        j = header_index(addh, 'Login ID')['Login ID']
        sources.append(('Addh', [row[j] for row in addh[1:]]))
    op = rows_of(wb, 'OP_Mistak')
    if op:
        sources.append(('OP_Mistak', [row[1] for row in op[1:]]))
    wa = rows_of(wb, 'WhatsApp Data')
    if wa:
        j = header_index(wa, 'Raya ID')['Raya ID']
        sources.append(('WhatsApp', [row[j] for row in wa[1:]]))
    for code, sheet in BRAND_TABS.items():
        rows = rows_of(wb, sheet)
        if rows and 'agent' in [str(x).strip().lower() for x in rows[0]]:
            j = header_index(rows, 'agent')['agent']
            sources.append((sheet, [row[j] for row in rows[1:]]))
    missing = collections.defaultdict(set)
    for name, values in sources:
        for v in values:
            if v is None:
                continue
            login = str(int(v)) if isinstance(v, (int, float)) else str(v).strip()
            if not login:
                continue
            used[login] += 1
            if login not in roster:
                missing[name].add(login)
    # A login with data but no roster row is a gap in his Master Sheet, not a
    # broken rule: his own figures drop those rows the same way, so it is named
    # in the run log every time instead of stopping the pull.
    if missing:
        parts = ['%s: %s' % (k, ', '.join(sorted(v)[:6])) for k, v in sorted(missing.items())]
        r.note('logins with data but no Master Sheet row (their rows join to nobody): %s' % '; '.join(parts))
    r.note('%d logins in the roster, %d in use' % (len(roster), len(used)))
    con = ctx['con']
    if con is None:
        return
    # the join itself: no agent may hold a login two people share, and every
    # agent-day in the tables has to sit on a login the Perf sheet actually carries
    # that day. A row matched on a name would show up here as a login the sheet
    # never had.
    db_dupes = db(con, "select login_id, count(*) from agents where login_id is not null group by 1 having count(*) > 1")
    if db_dupes:
        r.fail('two agents share a login id in the roster table: %s'
               % ', '.join(str(x[0]) for x in db_dupes[:6]))
    perf = rows_of(wb, 'Perf')
    if not perf:
        return
    sheet_logins = collections.defaultdict(set)
    for row in perf[1:]:
        d = dayof(row[1])
        v = row[3]
        if d is None or v is None:
            continue
        login = str(int(v)) if isinstance(v, (int, float)) else str(v).strip()
        if login:
            sheet_logins[str(d)].add(login)
    a, b = str(ctx['window'][0]), str(ctx['window'][1])
    pairs = db(con, "select m.metric_date::text, a.login_id::text from daily_agent_metrics m join agents a on a.id = m.agent_id "
                    "where m.metric_date between cast(:a as date) and cast(:b as date)", a=a, b=b)
    strays = sorted({(d, l) for d, l in pairs if l and l not in sheet_logins.get(d, set())})
    if strays:
        r.fail('%d agent-days are attributed to a login the Perf sheet does not carry that day, so they were not joined on Login ID: %s'
               % (len(strays), ', '.join('%s/%s' % (d, l) for d, l in strays[:6])))


@rule('GCA leaves out any order that also sits in the brand OB tab')
def check_gca_ob(ctx):
    r, wb, window = ctx['rule'], ctx['wb'], ctx['window']
    per_day, dropped, _, _ = gca_from_workbook(wb, window)
    ob_found = sum(dropped.values())
    if ob_found == 0:
        r.note('no OB order falls in this window')
    con = ctx['con']
    if con is None:
        r.note('database not checked (no connection)')
        return
    upto = imported_through(con, 'daily_brand_metrics')
    bad = []
    for (d, code), (n, s) in sorted(per_day.items()):
        if upto is not None and d > upto:
            continue
        got = db(con, "select orders from daily_brand_metrics where metric_date = cast(:d as date) and brand = :b",
                 d=str(d), b=code)
        if not got:
            bad.append('%s %s is missing from the table' % (code, d))
            continue
        if int(got[0][0] or 0) != n:
            bad.append('%s %s: his rule gives %d orders, the page has %s' % (code, d, n, got[0][0]))
    if bad:
        r.fail('; '.join(bad[:6]) + ('' if len(bad) <= 6 else ' (+%d more)' % (len(bad) - 6)))
    r.note('%d brand-days recomputed, %d OB orders removed' % (len(per_day), ob_found))


@rule('GCA counts only Closed orders from Call Center (Default)')
def check_gca_filters(ctx):
    r, wb, window = ctx['rule'], ctx['wb'], ctx['window']
    per_day, _, off_filter, _ = gca_from_workbook(wb, window)
    if off_filter == 0:
        r.note('no rows outside the two filters in this window')
    else:
        r.note('%d rows outside Closed / Call Center (Default) were left out' % off_filter)
    con = ctx['con']
    if con is None:
        return
    # a row from another source or status must never move the figure: the table
    # has to equal the filtered count, and differ from the unfiltered one.
    unfiltered = 0
    for code, sheet in BRAND_TABS.items():
        rows = rows_of(wb, sheet)
        if not rows:
            continue
        ix = header_index(rows, 'DOB', 'ORDERS')
        seen = set()
        for row in rows[1:]:
            d = dayof(row[ix['DOB']])
            if in_window(d, window):
                seen.add((d, row[ix['ORDERS']]))
        unfiltered += len(seen)
    filtered = sum(n for (n, _s) in per_day.values())
    if unfiltered != filtered:
        got = db(con, "select coalesce(sum(orders),0) from daily_brand_metrics where metric_date between cast(:a as date) and cast(:b as date)",
                 a=str(window[0]), b=str(window[1]))[0][0]
        if int(got or 0) == unfiltered:
            r.fail('the page counts every order in the brand tab (%d); his rule keeps only Closed / Call Center (Default) (%d)'
                   % (unfiltered, filtered))


@rule('GCA counts one order once, at its highest subtotal')
def check_gca_duplicates(ctx):
    r, wb, window = ctx['rule'], ctx['wb'], ctx['window']
    per_day, _, _, duplicates = gca_from_workbook(wb, window)
    if duplicates == 0:
        r.note('no order id repeats in this window, so nothing to collapse')
        return
    con = ctx['con']
    if con is None:
        r.note('%d repeated order ids; database not checked' % duplicates)
        return
    upto = imported_through(con, 'daily_brand_metrics')
    bad = []
    for (d, code), (n, s) in sorted(per_day.items()):
        if upto is not None and d > upto:
            continue
        got = db(con, "select sales from daily_brand_metrics where metric_date = cast(:d as date) and brand = :b",
                 d=str(d), b=code)
        if not got:
            continue
        if abs(float(got[0][0] or 0) - s) > 0.05:
            bad.append('%s %s: his rule gives %.2f, the page has %s' % (code, d, s, got[0][0]))
    if bad:
        r.fail('; '.join(bad[:6]) + ('' if len(bad) <= 6 else ' (+%d more)' % (len(bad) - 6)))
    r.note('%d repeated order ids collapsed' % duplicates)


@rule('AHT leaves CDM out of the numerator and the denominator')
def check_aht_cdm(ctx):
    r, wb = ctx['rule'], ctx['wb']
    window = REF_WINDOW
    fams = aht_families(wb, window)
    if not fams:
        r.fail('the workbook has no AHT tab, so AHT cannot be checked')
        return
    rows = rows_of(wb, 'AHT')
    no_cdm = [0.0, 0]
    all_rows = [0.0, 0]
    for row in rows[1:]:
        d = dayof(row[1])
        if not in_window(d, window):
            continue
        all_rows[0] += secs(row[8])
        all_rows[1] += int(row[5] or 0)
        if str(row[2]) in CDM_SKILLSETS:
            continue
        no_cdm[0] += secs(row[8])
        no_cdm[1] += int(row[5] or 0)
    want = no_cdm[0] / no_cdm[1] if no_cdm[1] else None
    with_cdm = all_rows[0] / all_rows[1] if all_rows[1] else None
    if want is None:
        r.fail('the AHT tab has no calls outside CDM in this window')
        return
    con = ctx['con']
    if con is None:
        r.note('CDM removed gives %.2f, kept gives %.2f; database not checked' % (want, with_cdm))
        return
    got = db(con, "select round(sum(aht_talk_sec)::numeric / nullif(sum(aht_calls),0), 2) from daily_agent_metrics "
                  "where metric_date between cast(:a as date) and cast(:b as date)",
             a=str(window[0]), b=str(window[1]))[0][0]
    if got is None:
        r.fail('the page has no AHT at all for 1-19 Dec')
        return
    if abs(float(got) - want) > 0.05:
        r.fail('with CDM removed his rule gives %.2f s, the page shows %.2f s%s'
               % (want, float(got),
                  ' (that is the figure with CDM left in)' if with_cdm and abs(float(got) - with_cdm) <= 0.05 else ''))
    r.note('CDM removed %.2f s, with CDM %.2f s' % (want, with_cdm))


@rule('AHT per skillset family still matches his own figures')
def check_aht_families(ctx):
    r, wb = ctx['rule'], ctx['wb']
    totals = aht_totals(wb, REF_WINDOW)
    if not totals:
        r.fail('the workbook has no AHT tab')
        return
    for name, want in sorted(REF_AHT_FAMILIES.items()):
        prefixes = [FAMILY[p] for p in name.split('+') if p in FAMILY]
        talk = sum(totals.get(p, [0.0, 0])[0] for p in prefixes)
        calls = sum(totals.get(p, [0.0, 0])[1] for p in prefixes)
        got = talk / calls if calls else None
        if got is None:
            r.fail('%s has no calls in this window' % name)
            continue
        if abs(got - want) > 0.6:
            r.fail('%s: his figure is %d s, the workbook gives %.2f s' % (name, want, got))
    r.note('%d families checked against his sheet' % len(REF_AHT_FAMILIES))


@rule('FTE is per queue, 1 - L.H / (Required x 8), with no combined figure')
def check_fte(ctx):
    r, wb, window = ctx['rule'], ctx['wb'], ctx['window']
    want = fte_from_workbook(wb, window)
    if not want:
        r.fail('the workbook has no FTE tab, so FTE cannot be checked')
        return
    app = ctx['app']
    if app is None:
        r.fail('app.html was not found, so the per-queue FTE target cannot be checked')
    else:
        # His rule, 1 January: no figure and no target of the page's own. A typed
        # default list coming back is the failure, whatever it holds.
        if re.search(r'DEFAULT_TARGETS', app):
            r.fail('the page carries a typed default target list again; his Targets row must be the only source')
        if 'thresholds = end.targets;' not in app or "'Target ' + thresholds.fte + '% each" not in app:
            r.fail('the FTE card must show the verified target separately for each queue')
    expected = [q for q, _, _ in FTE_QUEUES]
    con = ctx['con']
    if con is None:
        r.note('%d queues in the workbook; database not checked' % len(want))
        return
    upto = imported_through(con, 'daily_queue_fte')
    top = min(window[1], upto) if upto is not None else window[1]
    got = {q: p for q, p in db(con, "select queue, round(sum(fte_pct * required_fte) / nullif(sum(required_fte),0), 2) "
                                   "from daily_queue_fte where metric_date between cast(:a as date) and cast(:b as date) group by 1",
                               a=str(window[0]), b=str(top))}
    if upto is not None and upto < window[1]:
        want = fte_from_workbook(wb, (window[0], upto))
    extra = sorted(set(got) - set(expected))
    if extra:
        r.fail('the table carries queues his rule has no target for: %s (a combined or made-up queue row)' % ', '.join(extra))
    for q in expected:
        if q not in got:
            r.fail('queue %s is missing from the table' % q)
            continue
        if want.get(q) is None:
            continue
        if abs(float(got[q]) - float(want[q])) > 0.05:
            r.fail('queue %s: 1 - L.H/(Required x 8) gives %.2f%%, the page shows %.2f%%' % (q, want[q], float(got[q])))
    r.note('%d queues' % len(want))


@rule('GCA is per brand, never one overall figure')
def check_gca_per_brand(ctx):
    """He has said this more than once: GCA belongs to a brand. No card, no cell and
    no column may lead with one figure for all brands together - only the brands,
    each with its own value, each printed as a chip that carries the brand's name
    beside its number.

    This used to also demand exactly three `>GCA<` cards, one per level. That count
    was our condition, not his: the AM level was redesigned with his approval into
    the comparison table, which carries the brands as chips instead of a card, so a
    card count would have failed a layout he asked for. What is checked now is what
    he actually asked for, and it is stricter than the count was: no overall figure
    anywhere, every GCA number printed by a chip that names its brand, and every chip
    value taken from the brand map rather than from a scalar."""
    r = ctx['rule']
    app = ctx['app']
    if app is None:
        r.fail('app.html was not found, so the GCA rule cannot be checked')
        return
    if 'p2(d.gca)' in app:
        r.fail('a card prints one overall GCA figure; GCA is per brand only')
    if 'gtot' in app:
        r.fail('the GCA by brand column leads with one overall figure; GCA is per brand only')
    # every GCA percentage is printed by a chip that names its brand
    for fn, label in (('function gcaChip(', 'gcaChip'), ('function amChip(', 'amChip')):
        if fn not in app:
            r.fail('%s is gone, so a GCA figure is no longer printed as a brand chip' % label)
            continue
        start = app.index(fn)
        body = app[start:start + 900]
        cut = body.find('\n  }')
        if cut > 0:
            body = body[:cut]
        if 'brandName(' not in body:
            r.fail('%s prints a GCA figure without the brand name beside it' % label)
        if 'p2(' not in body:
            r.fail('%s prints no GCA percentage' % label)
    # and every chip value comes from the brand map, never from a single figure
    if 'gcaChip(keys[i], g.brands[keys[i]])' not in app:
        r.fail('the inline GCA chips no longer read their value from the brand map')
    if 'amChip(k, g[k])' not in app:
        r.fail('the table GCA chips no longer read their value from the brand map')
    con = ctx['con']
    if con is None:
        r.note('database not checked (no connection)')
        return
    a = str(ctx['window'][0])
    b = str(ctx['window'][1])
    brands = sorted({str(x) for (x,) in db(
        con, "select distinct brand from daily_brand_metrics "
             "where metric_date between cast(:a as date) and cast(:b as date)", a=a, b=b) if x})
    unnamed = [x for x in brands
               if ("'%s'" % x) not in app and ('"%s"' % x) not in app]
    if unnamed:
        r.fail('brands that carry GCA in the data and the page cannot name: %s'
               % ', '.join(unnamed[:6]))
    r.note('no overall GCA anywhere; %d brands carry GCA in the data and every one of '
           'them is named by a chip' % len(brands))


@rule('A brand with no calls on a day shows a dash, never the previous day\u2019s number')
def check_no_carried_brand_aht(ctx):
    """The reconciliation caught this on 17 Dec: APB had no calls that day, and the
    AHT by brand bar kept 16 Dec's 177.3s. A brand missing from the day's figures
    must clear its bar and print a dash, the same as a brand with no value."""
    r = ctx['rule']
    app = ctx['app']
    if app is None:
        r.fail('app.html was not found, so the carried-number rule cannot be checked')
        return
    if 'if(a === undefined) continue;' in app:
        r.fail('the AHT by brand bars skip a brand with no rows that day, so the bar '
               'keeps the previous day\u2019s number')
    if 'if(a === undefined) a = null;' not in app:
        r.fail('the AHT by brand bars no longer clear an absent brand to a dash')
    r.note('an absent brand clears to a dash')


@rule('AHT by brand follows his skillset grouping: PH carries WS, KB carries FF, APB carries IHop, SB is its own line')
def check_brand_grouping(ctx):
    """His DAX groups the AHT tab by skillset: PH & WS together, KB & FF
    together, APB & IHop together, and SB on its own. A brand that loses its
    skillsets, or a skillset that lands under the wrong brand, moves the bar
    without anyone noticing."""
    r = ctx['rule']
    app = ctx['app']
    want = {'PH': 'PH', 'WS': 'PH', 'BK': 'BK', 'KB': 'KB&FF', 'FF': 'KB&FF',
            'Sub': 'SW', 'TB': 'TB', 'SB': 'SB', 'APB': 'APB', 'Ihop': 'APB',
            'CDM': 'CDM'}
    got = None
    try:
        import io, os, re as _re2
        here = os.path.dirname(os.path.abspath(__file__))
        src = io.open(os.path.join(here, 'brand_aht_import.py'), encoding='utf-8').read()
        m2 = _re2.search(r'PREFIX\s*=\s*\{([^}]*)\}', src)
        if m2:
            got = {}
            for part in m2.group(1).split(','):
                if ':' in part:
                    k, v = part.split(':', 1)
                    got[k.strip().strip("'\"")] = v.strip().strip("'\"")
    except Exception:
        got = None
    if got is None:
        r.fail('the brand grouping in the AHT importer could not be read')
    elif got != want:
        diff = ['%s->%s' % (k, got.get(k)) for k in sorted(set(want) | set(got)) if got.get(k) != want.get(k)]
        r.fail('the AHT importer groups skillsets differently from his measures: %s' % ', '.join(diff))
    if app is None:
        r.fail('app.html was not found, so the chart cannot be checked')
        return
    # His labels, in his order, with CDM as a row of its own. The rows are built
    # from his rules file now, so the check reads that file and the page's builder:
    # a chart written into the markup again is the failure, whatever it says.
    import rules_file as _rf
    rr = _rf.load() or {}
    labels = rr.get('brand_labels') or {}
    order = list(labels.values())
    if 'buildAhtRows' not in app:
        r.fail('the AHT by brand chart is no longer built from his rules file')
        return
    if not order:
        r.fail('his rules carry no brand_labels rows (%s), so the chart has no wording or order from him'
               % rules.source_line())
        return
    # Only the AHT card's own builder is checked: the GCA card names its brands the
    # way his sheet does, and that is another card's wording, not this one's. The
    # check used to read the whole page, so the GCA card's own names failed it on
    # every run.
    m3 = re.search(r'function buildAhtRows\(\)\{(.*?)\n\}', app, re.S)
    if not m3 or not m3.group(1).strip():
        r.fail('the AHT by brand builder could not be read out of the page')
        return
    if 'PH & WS' in m3.group(1) or 'APB & IHOP' in m3.group(1):
        r.fail('the AHT card still writes a brand label itself; his rules file is the only source')
    r.note('from his rules: ' + ', '.join(order))


@rule('Lower is better for AHT and the WhatsApp reply times, higher for GCA and FTE')
def check_direction(ctx):
    r = ctx['rule']
    app = ctx['app']
    if app is None:
        r.fail('app.html was not found, so the direction of each metric cannot be checked')
        return
    checks = [
        ('AHT', 'd.aht > thresholds.aht ? BAD : OK', 'AHT above 150 is a miss, and 150 itself is met'),
        ('AHT by brand', 'ok = a <= thresholds.aht', 'AHT by brand above 150 is a miss'),
        ('GCA', 'good = g >= thresholds.gca', 'GCA below 100 is a miss'),
        ('FTE', 'met = v >= thresholds.fte', 'FTE below the target is a miss'),
        ('Avg first respond', 'd.wa_first > thresholds.wa_first ? BAD : OK', 'first respond above 30 s is a miss, 30 itself is met'),
        ('Avg responded per reply', 'd.wa_per_reply > thresholds.wa_reply ? BAD : OK', 'per reply above 100 s is a miss'),
        ('Absenteeism', 'i === 2 ? v <= tgt : v >= tgt', 'absenteeism is the one where lower is better'),
    ]
    for name, needle, text in checks:
        if needle not in app:
            r.fail('%s: the page no longer applies "%s" (%s)' % (name, needle, text))
    r.note('%d direction rules checked' % len(checks))


@rule('The published figures still equal the numbers he sent')
def check_reference(ctx):
    r = ctx['rule']
    con = ctx['con']
    if con is None:
        r.note('database not checked (no connection)')
        return
    a, b = str(REF_WINDOW[0]), str(REF_WINDOW[1])
    got = {brand: float(p) for brand, p in db(
        con, "select brand, round(sum(sales) / sum(orders) / avg(gca_target) * 100, 2) from daily_brand_metrics "
             "where metric_date between cast(:a as date) and cast(:b as date) and orders is not null and orders > 0 "
             "group by 1", a=a, b=b)}
    for brand, want in REFERENCE['gca'].items():
        if brand not in got:
            r.fail('GCA for %s is missing' % brand)
        elif abs(got[brand] - want) > 0.05:
            r.fail('GCA %s: he sent %.2f, the page shows %.2f' % (brand, want, got[brand]))
    aht = db(con, "select round(sum(aht_talk_sec)::numeric / nullif(sum(aht_calls),0), 2) from daily_agent_metrics "
                  "where metric_date between cast(:a as date) and cast(:b as date)", a=a, b=b)[0][0]
    if aht is None or abs(float(aht) - REFERENCE['aht_total']) > 0.05:
        r.fail('AHT total: he sent %.2f, the page shows %s' % (REFERENCE['aht_total'], aht))
    answered = db(con, "select sum(calls_answered) from daily_agent_metrics where metric_date between cast(:a as date) and cast(:b as date)", a=a, b=b)[0][0]
    if int(answered or 0) != REFERENCE['acd_answered']:
        r.fail('ACD calls: he sent %d, the page shows %s' % (REFERENCE['acd_answered'], answered))
    short = db(con, "select sum((extra->>'short_calls')::numeric) from daily_agent_metrics where metric_date between cast(:a as date) and cast(:b as date)", a=a, b=b)[0][0]
    if short is None or abs(float(short) - REFERENCE['short_calls']) > 0.5:
        r.fail('short calls: he sent %d, the page shows %s' % (REFERENCE['short_calls'], short))


@rule('The client overall is its own figure, never the sum of the agent rows')
def check_client_overall_independent(ctx):
    """His rule, 31 December: "الاجمالى مالوش علاقة بالايجنت".

    The KFG CLIENT block is one calculation over every client evaluation. It is
    never derived from the per-agent table, and no change to that table can move
    it. Two checks, both of them vetoes: the block must equal the whole-period
    client computation, and it must equal the figures he confirmed.
    """
    r, con = ctx['rule'], ctx['con']
    if con is None:
        r.note('database not checked (no connection)')
        return
    tot = db(con, "select coalesce(sum(calls),0), coalesce(sum(bc_fail),0), coalesce(sum(cc_fail),0), "
                  "coalesce(sum(ec_fail),0), coalesce(sum(nc_sum),0), coalesce(sum(nc_den),0) "
                  "from daily_qa_metrics where source = 'kfg'")[0]
    calls, bc, cc, ec, nc, den = (float(x or 0) for x in tot)
    if not calls or not den:
        r.fail('the client side carries no evaluations, so the block cannot be checked')
        return
    got = (round(100 * (1 - bc / calls), 2), round(100 * (1 - cc / calls), 2),
           round(100 * (1 - ec / calls), 2), round(100 * (1 - nc / den), 2))
    want = (84.02, 99.70, 89.64, 91.88)
    for name, g, w in zip(('BC', 'CC', 'EC', 'NC'), got, want):
        if abs(g - w) > 0.05:
            r.fail('client %s: the block must read %.2f, the data gives %.2f' % (name, w, g))
    # and it must not be reachable from the agent rows: the per-agent client sums
    # are the same rows, but the block is defined over every row, not over people
    per_agent = db(con, "select coalesce(sum(calls),0) from daily_qa_metrics where source = 'kfg' "
                        "and login_id is not null")[0][0]
    if int(per_agent or 0) != int(calls):
        r.fail('the client block reads %d calls while the agent rows carry %d: the block is not '
               'being computed from the same rows' % (int(calls), int(per_agent or 0)))
    r.note('client block %.2f / %.2f / %.2f / %.2f over %d calls' % (got + (int(calls),)))


@rule('The OP figures come from the Drive workbook and add up')
def check_op_sanity(ctx):
    """His instruction, 31 December: the Drive workbook is the source of truth.

    So OP is no longer compared with a number he quoted a week ago — that check
    compared a 1-to-19 December window against a month of data and turned red when
    his sheet moved. What is checked now is the data itself: it exists, and the
    split adds up. No remembered value anywhere.
    """
    r, con = ctx['rule'], ctx['con']
    if con is None:
        r.note('database not checked (no connection)')
        return
    row = db(con, "select coalesce(sum(cases),0), "
                  "coalesce(sum(coalesce((extra->>'direct_cases')::int, "
                  "case when (extra->>'direct')::int = 1 then cases else 0 end)),0), "
                  "coalesce(sum(op_cost),0), count(*) "
                  "from daily_op_metrics")[0]
    cases, direct, cost, n = int(row[0]), int(row[1]), float(row[2]), int(row[3])
    if n == 0:
        r.fail('the OP table is empty, so the Operators card has nothing to show')
        return
    if cases <= 0:
        r.fail('the OP table carries no mistakes at all, which cannot be right for a month with rows in it')
    if direct < 0 or direct > cases:
        r.fail('OP direct is %d against %d total mistakes: the split cannot be larger than the total'
               % (direct, cases))
    if cost < 0:
        r.fail('OP cost is negative: %.2f' % cost)
    r.note('OP %d mistakes, %d direct, %d indirect, %.2f KWD over %d agent-days'
           % (cases, direct, cases - direct, cost, n))


@rule('No agent or team leader carries orders the brand total does not have')
def check_per_agent_orders(ctx):
    r, wb, window = ctx['rule'], ctx['wb'], ctx['window']
    con = ctx['con']
    if con is None:
        r.note('database not checked (no connection)')
        return
    upto = imported_through(con, 'daily_brand_metrics')
    b = str(min(window[1], upto) if upto is not None else window[1])
    a = str(window[0])
    proj = {(d, brand): int(n or 0) for d, brand, n in db(
        con, "select metric_date::text, brand, orders from daily_brand_metrics "
             "where metric_date between cast(:a as date) and cast(:b as date)", a=a, b=b)}
    agent = {}
    for d, brand, n in db(con, "select metric_date::text, brand, sum(orders) from daily_agent_brand_metrics "
                               "where metric_date between cast(:a as date) and cast(:b as date) group by 1,2", a=a, b=b):
        agent[(d, brand)] = int(n or 0)
    bad = []
    for key, n in sorted(agent.items()):
        p = proj.get(key, 0)
        if n > p:
            bad.append('%s %s: %d orders per person against %d in the brand total' % (key[1], key[0], n, p))
    if bad:
        r.fail('; '.join(bad[:6]) + ('' if len(bad) <= 6 else ' (+%d more)' % (len(bad) - 6)))
    r.note('%d brand-days compared' % len(agent))


@rule('The page says whether his rules came from the month tab or from the rules file')
def check_rules_source_on_page(ctx):
    """He decides where the rules live, and he changes month to month, so the page
    has to say which place this run read them from: his own workbook's Rules tab or
    the rules file. Without that line he cannot tell whether the month's own tab is
    being used without opening the workbook and the code."""
    r = ctx['rule']
    app = ctx['app']
    if app is None:
        r.fail('app.html was not found, so the page cannot be checked')
        return
    for needle, text in (
            ('rules from his month tab', 'the page no longer says the rules came from his month tab'),
            ('rules from KFG-Rules.xlsx', 'the page no longer says the rules came from the rules file'),
            ("indexOf('from:')", 'the page no longer reads the source of the rules out of the pull status')):
        if needle not in app:
            r.fail(text)
    r.note('the header names the source of the rules')


@rule('A tab name with a stray space on the end still finds its tab')
def check_tab_names(ctx):
    """His tabs are typed by hand, so one can carry a space on the end. The sheet
    he calls "Kababji & FleyFley" is stored as "Kababji & FleyFley ", and a lookup
    on the exact text used to stop a whole run over that one character."""
    r = ctx['rule']
    import openpyxl
    probe = openpyxl.Workbook()
    probe.active.title = 'Kababji & FleyFley '
    probe.create_sheet('Perf ')
    for want in ('Kababji & FleyFley', ' Kababji & FleyFley  ', 'kababji & fleyfley'):
        got = tabname.sheet(probe, want)
        if got != 'Kababji & FleyFley ':
            r.fail('%r did not find the tab stored as %r' % (want, 'Kababji & FleyFley '))
    if tabname.sheet(probe, 'Nope') is not None:
        r.fail('a tab that is not in the workbook was reported as there')
    try:
        ws = probe['Perf']
    except KeyError:
        r.fail('wb["Perf"] missed the tab stored as "Perf "')
    else:
        if ws.title != 'Perf ':
            r.fail('wb["Perf"] opened the wrong tab')
    wb = ctx.get('wb')
    if wb is not None:
        rb = rules.from_workbook(wb)
        for code, tab in rules.brand_tabs(rb).items():
            if not tabname.has(wb, tab):
                r.fail('the brand tab for %s (%r) is not in his workbook' % (code, tab))
        for brand, tab, _comp in rules.ob_tabs(rb):
            if tab and not tabname.has(wb, tab):
                r.fail('the outbound tab for %s (%r) is not in his workbook' % (brand, tab))



# ---------------------------------------------------------------------- runner
def main():
    global REFERENCE, REF_AHT_FAMILIES
    try:
        with open(os.environ.get('KFG_REFERENCE_JSON', '/tmp/KFG_rules_private.json'), encoding='utf-8') as handle:
            benchmarks = json.load(handle)
        REFERENCE = benchmarks['REFERENCE']
        REF_AHT_FAMILIES = benchmarks['REF_AHT_FAMILIES']
    except (OSError, ValueError, KeyError, TypeError):
        print('RULES FAILED: the private reference fixture is unavailable or invalid.')
        return 1
    xl = sys.argv[1] if len(sys.argv) > 1 else os.environ.get('KFG_XL', '/tmp/KFG.xlsx')
    # The workbook named on the command line is the workbook whose rules are
    # checked: a run pointed at a copy must read that copy's Rules tab, not the
    # one the environment happened to name.
    os.environ['KFG_XL'] = xl
    allow_no_db = '--no-db' in sys.argv
    if not os.path.exists(xl):
        print('RULES FAILED: the workbook is not at %s, so no rule could be checked' % xl)
        return 1
    wb = openpyxl.load_workbook(xl, data_only=True, read_only=True)
    con = None
    try:
        con = gate.connect()
    except Exception as e:
        if not allow_no_db:
            print('RULES FAILED: could not reach the database, so the published figures were not checked (%s)' % str(e)[:120])
            return 1
    app_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'app.html')
    app = open(app_path, encoding='utf-8').read() if os.path.exists(app_path) else None
    # An absent target tab leaves those cards with no target, which the page says
    # in words; an invalid present tab fails before any importer runs, rather than
    # silently retaining old values.
    try:
        import targets
        targets.read(wb)
    except ValueError as exc:
        if con is not None:
            gate.log(con, False, 'invalid dashboard targets: ' + str(exc), 'rules')
        print('RULES FAILED: ' + str(exc))
        return 1
    window = gate.window(wb)
    ctx = {'wb': wb, 'con': con, 'app': app, 'window': window}
    # The rules are read from his workbook's own Rules tab when it has one, and
    # from KFG-Rules.xlsx when it does not. Read once here, so a broken tab or a
    # broken file is named before any check runs, and so every note below says
    # which of the two this run used.
    try:
        import rules_file as _rf
        _rf.load()
        src = _rf.source_line()
    except SystemExit as exc:
        if con is not None:
            gate.log(con, False, 'rules failed: %s' % str(exc)[:200], 'rules')
        print('RULES FAILED: %s' % exc)
        return 1
    print('Checking his rules against %s' % os.path.basename(xl))
    print('Rules read from %s' % src)
    step_summary = os.environ.get('GITHUB_STEP_SUMMARY')
    if step_summary:
        try:
            with open(step_summary, 'a', encoding='utf-8') as fh:
                fh.write('Rules read from %s\n' % src)
        except OSError:
            pass
    print('Window: %s to %s' % (window[0], window[1]))
    print('')
    broken = 0
    for name, fn in RESULTS:
        r = Rule(name)
        ctx['rule'] = r
        try:
            fn(ctx)
        except Exception as e:
            r.fail('the check itself could not run: %s: %s' % (type(e).__name__, str(e)[:160]))
        if r.failures:
            broken += 1
            print('FAIL  %s' % name)
            for f in r.failures:
                print('        %s' % f)
        else:
            print('ok    %s%s' % (name, ('  (' + '; '.join(r.notes) + ')') if r.notes else ''))
    print('')
    if broken:
        print('RULES FAILED: %d of %d rules broke. Nothing was published.' % (broken, len(RESULTS)))
        if con is not None:
            try:
                gate.log(con, False, 'rules failed: %d of %d \u00b7 from: %s'
                         % (broken, len(RESULTS), src), 'rules')
            except Exception:
                pass
        return 1
    print('Every rule holds (%d checked).' % len(RESULTS))
    if con is not None:
        try:
            gate.log(con, True, 'rules ok: %d checked \u00b7 from: %s' % (len(RESULTS), src), 'rules')
        except Exception:
            pass
    return 0


if __name__ == '__main__':
    sys.exit(main())
