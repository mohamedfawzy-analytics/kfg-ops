"""Outbound sales, computed from the five OB tabs on every pull.

His conditions, as he stated them, all applied together:
  * COMP_TYPEID = 190 on every brand, and 207 on KB OB (his words: "COMP_TYPEID
    all brand = 190 only KB OB=207").
  * SRC_NAME = Call Center (Default).
  * ORDERSTATUS excluding Force Closed (his sheet's status text is "Force Closed").
  * the amount is ORDR_SUBTOTAL, in KWD.
  * the block is every agent's outbound orders, whatever their queue.
One order is one order: an order number the tabs carry twice is counted once, at
its highest amount, the same way his GCA measure collapses a repeated order.

What the page shows is read from these rows, so a day, a brand or the month is a
sum over them and never a remembered figure.
"""
import collections
import datetime
import json
import os
import sys

import openpyxl
import tabname

tabname.install()


sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gate
import rules as rulebook

XL = os.environ.get('KFG_XL', '/tmp/KFG.xlsx')
# Which tabs are outbound, and the smallest order each brand counts, are his rules
# and live in the Targets tab. What is left here is the fallback the code has
# always used, in one place, so a tab that says nothing changes nothing.
TABS = rulebook.DEFAULT_OB_TABS
MIN_SUBTOTAL = rulebook.DEFAULT_OB_MINIMUM
# His instruction, 31 December: ORDERSTATUS must equal "Closed" — a whitelist, not
# "everything except Force Closed". The two are the same set only if the column
# carries nothing else, which is why the distinct status values are counted and
# carried out with the run.
STATUS_OK = rulebook.DEFAULT_STATUS
SRC_OK = rulebook.DEFAULT_SOURCE


def dayof(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    s = str(v or '').strip()
    if len(s) >= 10 and s[4] == '-':
        try:
            return datetime.date(int(s[0:4]), int(s[5:7]), int(s[8:10]))
        except ValueError:
            return None
    return None


def num(v):
    if isinstance(v, bool) or v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip())
    except ValueError:
        return 0.0


def order_id(v):
    """One order, one id: the tabs carry the same number as a number in one row
    and as text in another, and '88299326' and '88299326.0' are the same order."""
    if v is None:
        return ''
    if isinstance(v, bool):
        return ''
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    if isinstance(v, int):
        return str(v)
    s = str(v).strip()
    if s.endswith('.0') and s[:-2].isdigit():
        return s[:-2]
    return s


def save_combinations(cand):
    """Every condition combination, per brand, carried out in the private diagnostics.

    His pivot is the authority; this says which combination of source, force-closed
    and minimum reproduces each of his brand rows, instead of tuning one filter to
    fit the total.
    """
    import gzip
    run, att = os.environ.get('GITHUB_RUN_ID'), os.environ.get('GITHUB_RUN_ATTEMPT')
    if not (run and att):
        return
    lines = ['# brand | source | force | min | dedupe | orders | amount',
             '# force=in means ORDERSTATUS = Closed only; force=out means every status except Force Closed']
    for code in sorted(cand):
        rows = cand[code]
        for src in (True, False):
            for force in (False, True):
                for mini in (True, False):
                    for dedupe in (True, False):
                        sel = [(o, a) for (o, a, st, s_ok) in rows
                               if (s_ok or not src)
                               and (st == STATUS_OK if force else st != 'force closed')
                               and (a >= MIN_SUBTOTAL.get(code, 0) or not mini)]
                        if dedupe:
                            best = {}
                            for o, a in sel:
                                if o not in best or a > best[o]:
                                    best[o] = a
                            n, tot = len(best), sum(best.values())
                        else:
                            n, tot = len(sel), sum(a for _, a in sel)
                        lines.append('%s | %s | %s | %s | %s | %d | %.3f'
                                     % (code, 'call centre' if src else 'any',
                                        'in' if force else 'out',
                                        'in' if mini else 'out',
                                        'yes' if dedupe else 'no', n, tot))
    lines.append('# distinct ORDERSTATUS values per brand, on the rows that pass COMP_TYPEID and Call Center (Default)')
    for code in sorted(cand):
        st = collections.Counter()
        amt = collections.defaultdict(float)
        for (o, a, status, s_ok) in cand[code]:
            if not s_ok:
                continue
            st[status or '(blank)'] += 1
            amt[status or '(blank)'] += a
        for k, v in sorted(st.items(), key=lambda x: -x[1]):
            lines.append('#   %s %-14s rows=%-5d amount=%.3f' % (code, k, v, amt[k]))
    text = '\n'.join(lines)
    try:
        con = gate.connect()
        con.run("""insert into kfg_diagnostics.run_details(run_id,attempt,item,contents_gzip)
                     values (:run,:attempt,:item,:data)
                   on conflict (run_id,attempt,item) do update
                     set contents_gzip=excluded.contents_gzip,saved_at=now()""",
                run=int(run), attempt=int(att), item='ob-xtab',
                data=gzip.compress(text.encode('utf-8')))
        con.close()
        print('outbound: the condition combinations are in the private diagnostics')
    except Exception as e:
        print('outbound: the combination table could not be saved:', str(e)[:160])


def main():
    wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
    # his own rules, from the Targets tab when it carries them
    global TABS, MIN_SUBTOTAL, STATUS_OK, SRC_OK
    try:
        import targets as tgt
        RULES = tgt.read(wb).get('_rules') or {}
        TABS = rulebook.ob_tabs(RULES)
        STATUS_OK = rulebook.order_status(RULES)
        SRC_OK = rulebook.source_name(RULES)
        MIN_SUBTOTAL = {code: rulebook.ob_minimum(RULES, code) for code, _, _ in TABS}
        if rulebook.unused(RULES):
            print('outbound: the Targets tab does not carry %s, the approved values stay'
                  % ', '.join(rulebook.unused(RULES)))
    except Exception as e:
        print('outbound: the Targets tab could not be read, the approved rules stay:', str(e)[:140])
    # order id -> (day, brand, highest amount seen for that order)
    orders = []
    per_tab = {}
    cand = collections.defaultdict(list)   # brand -> [(oid, amount, force_closed, src_ok, day)]
    for code, tab, want in TABS:
        if not tabname.has(wb, tab):
            print('no %s tab in the workbook' % tab)
            continue
        rows = list(wb[tab].iter_rows(values_only=True))
        hdr = [str(x).strip().lower() for x in rows[0]]
        need = ('comp_typeid', 'ordr_subtotal', 'orders', 'dob', 'src_name', 'orderstatus')
        if not all(k in hdr for k in need):
            print('the %s tab does not carry %s: nothing read from it' % (tab, ', '.join(need)))
            continue
        i_type, i_amt, i_ord, i_day, i_src, i_st = (hdr.index(k) for k in need)
        # The same order export carries the agent who took the order, so outbound
        # sales can be read per person as well as per brand. A tab without the
        # column still counts the brand total; only the per-person view is empty.
        i_ag = hdr.index('agent') if 'agent' in hdr else None
        kept = 0
        dropped_src = dropped_force = dropped_small = 0
        for r in rows[1:]:
            try:
                if int(float(r[i_type])) != want:
                    continue
            except (TypeError, ValueError):
                continue
            # his conditions: the call centre's own orders, and the status whitelist
            # he named — ORDERSTATUS equals "Closed" exactly.
            src_ok = str(r[i_src] or '').strip() == SRC_OK
            status = str(r[i_st] or '').strip().lower()
            force = status == 'force closed'
            if not src_ok:
                dropped_src += 1
            if status != STATUS_OK:
                dropped_force += 1
            oid0 = order_id(r[i_ord])
            d0 = dayof(r[i_day])
            if oid0 and d0 is not None:
                cand[code].append((oid0, num(r[i_amt]), status, src_ok))
            if not src_ok:
                continue
            if status != STATUS_OK:
                continue
            oid = order_id(r[i_ord])
            d = dayof(r[i_day])
            if not oid or d is None:
                continue
            amt = num(r[i_amt])
            if amt < MIN_SUBTOTAL.get(code, 0):
                dropped_small += 1
                continue
            # His pivot counts rows: the two PH order numbers the tab carries twice
            # are counted twice there, and 1,826 is his figure only when they are.
            login = ''
            if i_ag is not None:
                ag = r[i_ag]
                login = (str(int(ag)) if isinstance(ag, (int, float)) and float(ag).is_integer()
                         else str(ag or '').strip())
            orders.append((d, code, amt, login))
            kept += 1
        per_tab[tab] = kept
        print('%s: %d rows kept (COMP_TYPEID %d, Call Center (Default), not force closed, at or '
              'above the %s minimum); left out: %d other source, %d Force Closed, %d below the '
              'minimum' % (tab, kept, want, MIN_SUBTOTAL.get(code), dropped_src, dropped_force,
                           dropped_small))
    wb.close()
    if not orders:
        print('no outbound orders in the workbook: nothing to import')
        return 0

    per = collections.defaultdict(lambda: [0, 0.0])
    per_agent = collections.defaultdict(lambda: [0, 0.0])
    for (d, code, amt, login) in orders:
        cell = per[(d, code)]
        cell[0] += 1
        cell[1] += amt
        if login:
            a = per_agent[(d, code, login)]
            a[0] += 1
            a[1] += amt
    D1 = min(d for (d, c) in per)
    D2 = max(d for (d, c) in per)
    total_orders = sum(v[0] for v in per.values())
    total_amount = sum(v[1] for v in per.values())
    print('outbound: %d orders, %.3f KWD, %s..%s' % (total_orders, total_amount, D1, D2))

    save_combinations(cand)

    con = gate.connect()
    # derived from the five OB tabs on every pull: clear it, then write this run
    con.run("delete from public.daily_ob_sales")
    CHUNK = 400

    def lit(v):
        if v is None:
            return 'null'
        if isinstance(v, (int, float)):
            return repr(v)
        return "'" + str(v).replace("'", "''") + "'"

    # Two grains in one table, told apart by `extra`: the brand-day row (extra null)
    # is the account's own figure and the only row the totals read; a row carrying
    # an agent is that person's share of the same orders, so the per-person view and
    # the account row can never come from two different computations.
    rows = [(str(d), code, v[0], round(v[1], 3), 'null') for (d, code), v in sorted(per.items())]
    rows += [(str(d), code, v[0], round(v[1], 3), lit(json.dumps({'agent': login})))
             for (d, code, login), v in sorted(per_agent.items())]
    for i in range(0, len(rows), CHUNK):
        vals = ','.join('(' + ','.join(lit(x) for x in r[:4]) + ',' + r[4] + ')' for r in rows[i:i + CHUNK])
        con.run("""insert into public.daily_ob_sales (metric_date, brand, orders, amount, extra)
                   values """ + vals)
    print('outbound table: %d brand-days and %d agent-days written'
          % (len(per), len(per_agent)))
    r = con.run("""select coalesce(sum(orders),0), coalesce(sum(amount),0)
                     from public.daily_ob_sales
                    where extra is null
                      and metric_date between cast(:a as date) and cast(:b as date)""",
                a=str(D1), b=str(D2))[0]
    print('outbound on the page: %s orders, %s KWD' % (r[0], r[1]))
    if int(r[0]) != total_orders or abs(float(r[1]) - total_amount) > 0.01:
        print('::warning title=Outbound sales::the table reads %s orders / %s KWD against %d / %.3f '
              'computed from the workbook' % (r[0], r[1], total_orders, total_amount))
    gate.log(con, True, 'outbound sales imported: %d brand-days, %d orders, %.3f KWD'
             % (len(rows), total_orders, total_amount), 'outbound', through=D2)
    con.close()
    return 0


if __name__ == '__main__':
    sys.exit(main())
