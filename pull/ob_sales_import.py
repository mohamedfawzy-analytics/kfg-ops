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

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gate

XL = os.environ.get('KFG_XL', '/tmp/KFG.xlsx')
TABS = [('PH', 'PH OB', 190), ('BK', 'BK OB', 190), ('KB', 'KB OB', 207),
        ('TB', 'TB OB', 190), ('SW', 'Sub OB', 190)]
# His minimum order value per brand: an order below it is not one of his outbound
# sales. The number itself counts, so the test is at or above.
MIN_SUBTOTAL = {'PH': 6.5, 'BK': 4.5, 'SW': 4.0, 'TB': 3.5, 'KB': 3.0}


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


def main():
    wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
    # order id -> (day, brand, highest amount seen for that order)
    orders = {}
    per_tab = {}
    for code, tab, want in TABS:
        if tab not in wb.sheetnames:
            print('no %s tab in the workbook' % tab)
            continue
        rows = list(wb[tab].iter_rows(values_only=True))
        hdr = [str(x).strip().lower() for x in rows[0]]
        need = ('comp_typeid', 'ordr_subtotal', 'orders', 'dob', 'src_name', 'orderstatus')
        if not all(k in hdr for k in need):
            print('the %s tab does not carry %s: nothing read from it' % (tab, ', '.join(need)))
            continue
        i_type, i_amt, i_ord, i_day, i_src, i_st = (hdr.index(k) for k in need)
        kept = 0
        dropped_src = dropped_force = dropped_small = 0
        for r in rows[1:]:
            try:
                if int(float(r[i_type])) != want:
                    continue
            except (TypeError, ValueError):
                continue
            # his two conditions, always both: the call centre's own orders, and no
            # order he force-closed. The status text in his sheet is 'Force Closed'.
            if str(r[i_src] or '').strip() != 'Call Center (Default)':
                dropped_src += 1
                continue
            if str(r[i_st] or '').strip().lower() == 'force closed':
                dropped_force += 1
                continue
            oid = order_id(r[i_ord])
            d = dayof(r[i_day])
            if not oid or d is None:
                continue
            amt = num(r[i_amt])
            if amt < MIN_SUBTOTAL.get(code, 0):
                dropped_small += 1
                continue
            prev = orders.get(oid)
            if prev is None or amt > prev[2]:
                orders[oid] = (d, code, amt)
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
    for oid, (d, code, amt) in orders.items():
        cell = per[(d, code)]
        cell[0] += 1
        cell[1] += amt
    D1 = min(d for (d, c) in per)
    D2 = max(d for (d, c) in per)
    total_orders = sum(v[0] for v in per.values())
    total_amount = sum(v[1] for v in per.values())
    print('outbound: %d distinct orders, %.3f KWD, %s..%s' % (total_orders, total_amount, D1, D2))

    con = gate.connect()
    con.run("delete from public.daily_ob_sales where metric_date between cast(:a as date) and cast(:b as date)",
            a=str(D1), b=str(D2))
    CHUNK = 400

    def lit(v):
        if v is None:
            return 'null'
        if isinstance(v, (int, float)):
            return repr(v)
        return "'" + str(v).replace("'", "''") + "'"

    rows = [(str(d), code, v[0], round(v[1], 3)) for (d, code), v in sorted(per.items())]
    for i in range(0, len(rows), CHUNK):
        vals = ','.join('(' + ','.join(lit(x) for x in r) + ')' for r in rows[i:i + CHUNK])
        con.run("""insert into public.daily_ob_sales (metric_date, brand, orders, amount)
                   values """ + vals)
    print('outbound table: %d brand-days written' % len(rows))
    r = con.run("""select coalesce(sum(orders),0), coalesce(sum(amount),0)
                     from public.daily_ob_sales
                    where metric_date between cast(:a as date) and cast(:b as date)""",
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
