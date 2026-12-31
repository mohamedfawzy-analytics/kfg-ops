import tabname

tabname.install()
"""AHT as the user defines it: sum(TalkTime)/sum(Calls Answered) from the AHT
tab, excluding the two CDM address-update skillsets."""
import collections
EXCLUDE = {'CDM_Address_update_AR', 'CDM_Address_update_EN'}

def _secs(v):
    if v is None: return 0.0
    if isinstance(v, (int, float)): return float(v)
    s = str(v)
    if ':' in s:
        p = [float(x) for x in s.split(':')]
        while len(p) < 3: p = [0] + p
        return p[0]*3600 + p[1]*60 + p[2]
    return 0.0

def build(wb, d1=None, d2=None):
    """{(date, login): [talk_sec, answered]} from the AHT tab, CDM rows dropped."""
    ws = wb['AHT']
    out = collections.defaultdict(lambda: [0.0, 0])
    for r in ws.iter_rows(min_row=2, values_only=True):
        d = r[1]
        if not hasattr(d, 'date'): continue
        d = d.date()
        if d1 and not (d1 <= d <= d2): continue
        if d2 and d > d2: continue
        if str(r[2]) in EXCLUDE: continue
        a = out[(d, str(int(r[4])))]
        a[0] += _secs(r[8]); a[1] += int(r[5] or 0)
    return out

def pooled(m):
    t = sum(v[0] for v in m.values()); a = sum(v[1] for v in m.values())
    return (t/a if a else None), t, a
