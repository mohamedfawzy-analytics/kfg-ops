"""Look at one tab of his workbook without keeping the workbook.

He named a tab, "KPIS TL", and asked whether the team-leader level should read from
it. This reads that tab inside the pull run - the runner fetches the workbook, reads
it, and it goes away with the runner - and writes what it found into the private
diagnostics table so it can be read back without a copy of the file anywhere.

It never writes a table the page reads.
"""
import gzip
import json
import os
import sys

import openpyxl
import tabname

tabname.install()


sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gate

XL = os.environ.get('KFG_XL', '/tmp/KFG.xlsx')
WANT = os.environ.get('KFG_TAB', 'TL KPIs, AM KPIs')


def find_tab(names, want):
    w = ' '.join(want.split()).casefold()
    for n in names:
        if ' '.join(str(n).split()).casefold() == w:
            return n
    for n in names:
        if w in ' '.join(str(n).split()).casefold():
            return n
    return None


def look(wb, want):
    tab = find_tab(wb.sheetnames, want)
    got = {'wanted': want, 'matched': tab}
    if not tab:
        return got
    rows = []
    for i, r in enumerate(wb[tab].iter_rows(values_only=True)):
        rows.append([None if v is None else str(v)[:60] for v in r])
        if i >= 14:
            break
    ws = wb[tab]
    got['rows'] = getattr(ws, 'max_row', None)
    got['cols'] = getattr(ws, 'max_column', None)
    got['head'] = rows
    return got


def main():
    wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
    out = {'wanted': WANT, 'sheets': list(wb.sheetnames), 'tabs': []}
    for want in [w.strip() for w in WANT.split(',') if w.strip()]:
        out['tabs'].append(look(wb, want))
    if tabname.has(wb, 'Master Sheet'):
        for r in wb['Master Sheet'].iter_rows(max_row=1, values_only=True):
            out['master_header'] = [None if v is None else str(v) for v in r]
            break
    wb.close()
    text = json.dumps(out, ensure_ascii=False)
    print(text[:4000])
    try:
        con = gate.connect()
        con.run("""insert into kfg_diagnostics.run_details(run_id, attempt, item, contents_gzip)
                     values ('inspect-tab', 1, :item, :data)
                   on conflict (run_id, attempt, item) do update
                     set contents_gzip = excluded.contents_gzip, saved_at = now()""",
                item='kpis-tl', data=gzip.compress(text.encode('utf-8')))
        print('written to diagnostics as inspect-tab/kpis-tl')
    except Exception as e:
        print('diagnostics write failed:', str(e)[:200])


if __name__ == '__main__':
    main()
