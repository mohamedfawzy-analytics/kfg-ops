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
import tabname

tabname.install()

import gate

XL = os.environ.get('KFG_XL', '/tmp/KFG.xlsx')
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
    if not tabname.has(wb, 'Addh'):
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
    # (date, agent) rows already in the table are updated, never skipped, so a corrected
    # adherence, conformance or absence cell in the workbook reaches the page on the
    # next pull. The gate below still recomputes the three card figures and the per-day
    # panel from the workbook and keeps the last verified set if the two disagree.
    have = {}
    for r in con.run("select metric_date::text, agent_id::text, id::text from daily_agent_workforce"):
        have[(r[0], r[1])] = r[2]

    n = 0
    upd = 0
    miss = 0
    upd_rows = []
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
        row = have.get((str(d), str(uid)))
        if row:
            upd_rows.append((row, login, num(r[iA]), num(r[iC]), num(r[iO]),
                             num(r[iS]), num(r[iT]), int(num(r[iB]) or 0)))
            upd += 1
        else:
            con.run("""insert into daily_agent_workforce(metric_date, agent_id, login_id, adherence, conformance,
                        out_of_adherence, scheduled, staff_time, abs_flag)
                       values (cast(:d as date), cast(:a as uuid), :l, :ad, :cf, :out, :sch, :st, :ab)""",
                    d=str(d), a=uid, l=login, ad=num(r[iA]), cf=num(r[iC]), out=num(r[iO]),
                    sch=num(r[iS]), st=num(r[iT]), ab=int(num(r[iB]) or 0))
            n += 1

    gate.batched(con, 'daily_agent_workforce',
                 [('login_id','text'),('adherence','numeric'),('conformance','numeric'),
                  ('out_of_adherence','numeric'),('scheduled','numeric'),('staff_time','numeric'),
                  ('abs_flag','int')],
                 upd_rows, idcast='uuid')
    print('workforce: inserted', n, 'updated', upd, 'unmatched logins', miss)
    print(con.run("select count(*), min(metric_date), max(metric_date) from daily_agent_workforce"))

    note, bad = gate.finish(con, XL, D1, D2, 'daily_agent_workforce', 'metric_date', COLS,
                            ['adherence', 'conformance', 'absenteeism', 'daily_wf_*'], 'workforce', SNAP)
    con.close()
    if bad:
        raise SystemExit(1)


if __name__ == '__main__':
    main()
