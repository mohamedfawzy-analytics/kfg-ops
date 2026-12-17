"""Workforce table: adherence, conformance and absenteeism per agent-day.

Source: the workbook's 'Addh' sheet, one row per agent per day in the window.
Every column is copied from that sheet; nothing is derived or typed here, so the
three figures on the Workforce card can be recomputed from the same rows and
checked by the reconciliation gate.

Column mapping (Addh -> daily_agent_workforce):
  Date                    -> metric_date
  Login ID                -> login_id        (agent_id resolved through agents)
  Sch                     -> scheduled        minutes scheduled
  Total Out of adherence  -> out_of_adherence minutes out
  Adherence%              -> adherence       fraction
  Conformance%            -> conformance     fraction
  Staff Time              -> staff_time      minutes staffed
  count ABS               -> abs_flag        1 when the day counts as absent
"""
import datetime
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
import gate

XL = os.environ.get('KFG_XL', '/downloads/KFG-Raw Data-Dec 26 (1).xlsx')
COLS = ['id', 'metric_date', 'agent_id', 'login_id', 'adherence', 'conformance',
        'out_of_adherence', 'scheduled', 'staff_time', 'abs_flag', 'extra']


def num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip())
    except Exception:
        return None


def main():
    wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
    D1, D2 = gate.window(wb)
    if 'Addh' not in wb.sheetnames:
        print('no Addh sheet in the workbook: nothing to import')
        return
    rows = list(wb['Addh'].iter_rows(values_only=True))
    hdr = [str(x).strip() for x in rows[0]]
    iD, iL = hdr.index('Date'), hdr.index('Login ID')
    iO, iS = hdr.index('Total Out of adherence'), hdr.index('Sch')
    iA, iC = hdr.index('Adherence%'), hdr.index('Conformance%')
    iT, iB = hdr.index('Staff Time'), hdr.index('count ABS')

    con = gate.connect()
    SNAP = gate.snapshot(con, 'daily_agent_workforce', 'metric_date', D1, D2, COLS)
    amap = {str(r[0]): r[1] for r in con.run("select login_id, id::text from agents where login_id is not null")}
    have = set(str(r[0]) for r in con.run("select distinct metric_date from daily_agent_workforce"))

    n = 0
    miss = 0
    for r in rows[1:]:
        d = gate.dayof(r[iD])
        if not d or not (D1 <= d <= D2):
            continue
        login = str(r[iL]).strip() if r[iL] is not None else ''
        if not login:
            continue
        uid = amap.get(login)
        if not uid:
            miss += 1
            continue
        if str(d) in have:
            continue
        con.run("""insert into daily_agent_workforce(metric_date, agent_id, login_id, adherence, conformance,
                    out_of_adherence, scheduled, staff_time, abs_flag)
                   values (cast(:d as date), cast(:a as uuid), :l, :ad, :cf, :out, :sch, :st, :ab)""",
                d=str(d), a=uid, l=login, ad=num(r[iA]), cf=num(r[iC]), out=num(r[iO]),
                sch=num(r[iS]), st=num(r[iT]), ab=int(num(r[iB]) or 0))
        n += 1

    print('workforce: inserted', n, 'unmatched logins', miss)
    print(con.run("select count(*), min(metric_date), max(metric_date) from daily_agent_workforce"))

    note, bad = gate.finish(con, XL, D1, D2, 'daily_agent_workforce', 'metric_date', COLS,
                            ['adherence', 'conformance', 'absenteeism'], 'workforce', SNAP)
    con.close()
    if bad:
        raise SystemExit(1)


if __name__ == '__main__':
    main()
