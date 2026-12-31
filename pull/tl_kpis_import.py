"""His TL KPIs tab is the KPI list, the weights and the targets - not people.

The tab has one row per KPI and no team leader anywhere in it: the people a
team-leader page shows come from the Master Sheet, joined on Login ID, and the
KPIs come from here. This imports the tab exactly as it stands, in its own order,
so the page reads its KPI list, weights and targets from the workbook rather than
from anything typed into the page.
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl, gate
import tabname

tabname.install()


XL = os.environ.get('KFG_XL', '/tmp/KFG.xlsx')
SHEET = 'TL KPIs'

def txt(v):
    return '' if v is None else ' '.join(str(v).replace('\u00a0', ' ').split())

def num(v):
    try:
        return float(str(v).strip())
    except Exception:
        return None

wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
if SHEET not in wb.sheetnames:
    # a sheet that is not there is not a mismatch: the page says there is no data
    print('the workbook has no %s tab' % SHEET)
    sys.exit(0)

rows = [r for r in wb[SHEET].iter_rows(values_only=True)]
if not rows:
    print('the %s tab is empty' % SHEET)
    sys.exit(0)

head = [' '.join(str(c).replace('\u00a0', ' ').split()).lower() if c is not None else '' for c in rows[0]]
want = {'block': ('type',), 'objective': ('objective',), 'item': ('item', 'kpi'),
        'weightage': ('weightage', 'weight'), 'target': ('target',), 'remarks': ('remarks', 'comment')}
col = {}
for key, names in want.items():
    for i, h in enumerate(head):
        if h in names:
            col[key] = i
            break
if 'item' not in col:
    print('the %s tab does not name an Item column: %s' % (SHEET, head))
    sys.exit(1)

def cell(r, key):
    i = col.get(key)
    return r[i] if i is not None and i < len(r) else None

out, block, objective = [], '', ''
for r in rows[1:]:
    if not r:
        continue
    # the sheet writes the block and the objective once and leaves the cells below
    # them empty; carrying the last one down is how the sheet reads
    b, o = txt(cell(r, 'block')), txt(cell(r, 'objective'))
    if b:
        block = b
    if o:
        objective = o
    item = txt(cell(r, 'item'))
    if not item:
        continue
    out.append((block, objective, item, num(cell(r, 'weightage')),
                txt(cell(r, 'target')), txt(cell(r, 'remarks'))))

con = gate.connect()
con.run('delete from public.tl_kpis')
for i, (b, o, item, w, t, rem) in enumerate(out):
    con.run("""insert into public.tl_kpis (block, objective, item, weightage, target, remarks, sort)
               values (:b, :o, :i, :w, :t, :r, :s)""",
            b=b or None, o=o or None, i=item, w=w, t=t or None, r=rem or None, s=i)
note = 'TL KPIs imported: %d KPIs from his sheet, weights and targets as he states them' % len(out)
gate.log(con, True, note, 'tl-kpis')
print(note)
