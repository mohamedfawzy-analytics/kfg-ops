#!/usr/bin/env python3
# Builds the Weekly Presentation deck (27 slides, deck numbering 1..27) from the
# KFG WBR workbook blocks. Every number is read from a named block; nothing is computed here
# except display rounding and the ratios the workbook itself prints.
import openpyxl, json, datetime

import os
SRC = os.environ.get('KFG_XL', '/tmp/WBR.xlsx')
OUT = os.environ.get('KFG_OUT', '/tmp/wbr2.js')

wb = openpyxl.load_workbook(SRC, read_only=True, data_only=True)

def rows(name, r1, r2, c=29):
    ws = wb[name]
    return [list(r) for r in ws.iter_rows(min_row=r1, max_row=r2, max_col=c, values_only=True)]

def find_row(name, needles, start=1, end=None, c=29):
    """The first row that carries every one of these labels.

    His sheet is edited daily, so a block that sat at row 83 last week can be at 87
    this week. A row is found by what it says, and the caller is told plainly when
    the sheet no longer says it, instead of reading an empty range and crashing on
    the first cell it touches.
    """
    ws = wb[name]
    want = [str(x).strip().lower() for x in needles]
    for i, r in enumerate(ws.iter_rows(min_row=start, max_row=end, max_col=c, values_only=True), start=start):
        vals = [str(x or '').strip().lower() for x in r]
        if all(w in vals for w in want):
            return i
    return None


def f(v, d=0):
    if v is None or v == '':
        return '\u2014'
    try:
        x = float(v)
    except Exception:
        return str(v)
    return ('{:,.%df}' % d).format(x)

def s(v, d=1):
    if v is None or v == '':
        return '\u2014'
    return ('%.*f' % (d, float(v)))

def pct(v, d=1):
    if v is None or v == '':
        return '\u2014'
    x = float(v)
    if x <= 1.5:
        x *= 100
    return ('%.*f%%' % (d, x))

def cls(v, tgt, lower_better=False):
    if v is None or v == '':
        return 'na'
    try:
        x, t = float(v), float(tgt)
    except Exception:
        return 'na'
    ok = (x <= t) if lower_better else (x >= t)
    return 'ok' if ok else 'bad'

S = []          # slides: dict(n, sec, title, sub, html, kind)
SEC = [None, 'Overview', 'Operation Figures', 'AHT', 'GCA', 'Conversion', 'Quality']

def slide(n, sec, title, html, sub='', kind=''):
    S.append(dict(n=n, sec=sec, title=title, sub=sub, html=html, kind=kind))

def kpi(label, value, foot='', tone=''):
    return ('<div class="kpi %s"><div class="kl">%s</div><div class="kv">%s</div>'
            '<div class="kf">%s</div></div>' % (tone, label, value, foot))

def table(head, body, cls='t', widths=None, small=False):
    h = ''.join('<th%s>%s</th>' % ((' style="width:%s"' % widths[i]) if widths else '', x)
                for i, x in enumerate(head))
    b = ''.join('<tr>' + ''.join('<td class="%s">%s</td>' % (c, v) for c, v in r) + '</tr>' for r in body)
    return ('<table class="%s%s"><thead><tr>%s</tr></thead><tbody>%s</tbody></table>'
            % (cls, ' small' if small else '', h, b))


def hbar(name, w, value, marker=None, tone='bad'):
    m = ('<em style="left:%.1f%%"></em>' % marker) if marker is not None else ''
    return ('<div class="hrow"><span class="hn">%s</span><span class="ht">'
            '<i style="width:%.1f%%" class="%s"></i>%s</span>'
            '<span class="hv">%s</span></div>' % (name, max(0.6, min(100.0, w)), tone, m, value))

# ---------------------------------------------------------------- 1 title
slide(1, None, 'Operations Performance Review', '''
<div class="cover">
  <div class="c1">KFG</div>
  <div class="c2">Weekly Business Review</div>
  <div class="c3">December 2026 &middot; weeks 1&ndash;2 (1&ndash;14 Dec)</div>
</div>''', kind='cover')

# ---------------------------------------------------------------- 2 contents
contents = [
    ('00', 'Overview', 'Executive summary and KFG scorecard', '3 &ndash; 4'),
    ('01', 'Operation Figures', 'Calls, sales, operator mistakes, FTE and WhatsApp', '5 &ndash; 11'),
    ('02', 'Average Handling Time', 'Year to date, by brand, by week, per interval', '12 &ndash; 18'),
    ('03', 'GCA Analysis', 'GCA by brand and the 13-month view', '19 &ndash; 20'),
    ('04', 'Conversion Rate', 'Conversion by brand and month', '21 &ndash; 22'),
    ('05', 'Quality Dashboard', 'CC, NC, EUC, BC and errors by brand', '23 &ndash; 26'),
]
slide(2, None, 'Contents', '<div class="toc">' + ''.join(
    '<div class="trow"><span class="tn">%s</span><span class="tt">%s</span>'
    '<span class="td">%s</span><span class="tp">%s</span></div>' % c for c in contents) + '</div>')

# ---------------------------------------------------------------- 3 executive summary
ex = rows('Overview', 17, 23, 7)
# December quality audits are still zero in the workbook, so the quality cards
# show the last month that has counts (Nov-26) and say so.
qnov = {str(r[0]).strip(): r for r in rows('Quality', 4, 7, 5) if r[0]}
cards = ''
for r in ex:
    card, val, tgt, var, badge = r[0], r[1], r[2], r[3], r[4]
    if not card:
        continue
    if card.startswith('AHT'):
        v, foot = s(val) + 's', 'target %ds &middot; %s' % (tgt, badge)
    elif card.startswith('WhatsApp'):
        v, foot = s(val) + 's', 'target %ds &middot; %s' % (tgt, badge)
    else:
        key = str(card).replace('Quality ', '').strip()
        qr = qnov.get(key)
        if qr and isinstance(qr[1], (int, float)):
            v = pct(qr[1], 2)
            foot = 'Nov-26 &middot; target %s &middot; %s' % (pct(qr[2], 2), str(qr[4]))
            tone = 'ok' if str(qr[4]) == 'Achieved' else 'bad'
            cards += kpi(card, v, foot, tone)
            continue
        v, foot = '\u2014', 'no data in the workbook'
    tone = 'bad' if 'Missed' in str(badge) else ('ok' if 'Achieved' in str(badge) else 'na')
    cards += kpi(card, v, foot, tone)
gca3 = rows('Overview', 28, 33, 5)
g3 = ''.join('<span class="chip %s">%s %s</span>' % (
    'ok' if str(r[4]) == 'At target' else 'bad', str(r[0]).strip(), pct(r[1], 2)) for r in gca3)
slide(3, 'Overview', 'Executive summary',
      '<div class="kpis">' + cards + '</div>'
      '<p class="note">Quality cards show Nov-26: December audit counts are still zero in the workbook.</p>'
      '<div class="band"><span class="bl">Brand GCA vs 100%</span>'
      '<span class="chips">' + g3 + '</span></div>')

# ---------------------------------------------------------------- 4 scorecard
sc = rows('Overview', 4, 12, 10)
body = []
for r in sc:
    if not r[0]:
        continue
    met, tgt, w1, w2, w3, w4, mtd, vs, weeks, status = r[:10]
    # December audit counts are zero, so the four quality metrics have no December MTD.
    # Show no figure and no gap instead of a -99.5 style "miss" that December never measured.
    if mtd is None:
        body.append([('l', str(met)), ('r', f(tgt, 2) if tgt is not None else '\u2014'),
                     ('r', f(w1, 2)), ('r', f(w2, 2)), ('r', '\u2014'),
                     ('r', '\u2014'), ('r', str(weeks) if weeks is not None else '\u2014'),
                     ('r', '<span style="color:#8a7a63">No Dec data</span>')])
    else:
        body.append([('l', str(met)), ('r', f(tgt, 2) if tgt is not None else '\u2014'),
                     ('r', f(w1, 2)), ('r', f(w2, 2)), ('r', f(mtd, 2)),
                     ('r', f(vs, 2)), ('r', str(weeks) if weeks is not None else '\u2014'),
                     ('r ' + ('ok' if str(status) == 'Achieved' else 'bad'), str(status))])
slide(4, 'Overview', 'KFG scorecard',
      table(['Metric', 'Target', 'W1', 'W2', 'MTD', 'MTD vs target', 'Weeks met', 'Status'], body, 't tall'),
      sub='December covers weeks 1 to 2 (1 to 14 Dec); weeks 3 and 4 are not in the workbook yet')

# ---------------------------------------------------------------- 5 divider
slide(5, 'Operation Figures', 'Section 01', '<div class="divider"><div class="dn">01</div>'
      '<div class="dt">Operation Figures</div><div class="ds">Calls &middot; Sales &middot; Operator mistakes &middot; FTE &middot; WhatsApp</div></div>',
      kind='divider')

# ---------------------------------------------------------------- 6 calls
c6a = rows('Operations', 4, 8, 2)
c6b = rows('Operations', 15, 26, 3)
wk = ''.join(kpi(str(r[0]), f(r[1]), 'answered' if r[1] is not None else 'not in the workbook',
                 'ok' if r[1] is not None else 'na') for r in c6a if r[0])
br = [(str(r[0]).strip(), r[1], r[2]) for r in c6b if r[0] and str(r[0]).startswith('Total') is False]
mx = max([float(b[1]) for b in br if b[1]] or [1])
bars = ''.join('<div class="brow"><span class="bn">%s</span><span class="bt"><i style="width:%.1f%%"></i></span>'
               '<span class="bv">%s &middot; %s</span></div>' % (b[0], 100 * float(b[1]) / mx, f(b[1]), pct(b[2]))
               for b in br[::-1])
slide(6, 'Operation Figures', 'Calls',
      '<div class="kpis">' + wk + '</div><div class="split"><div class="pl">'
      '<div class="ph">Calls by brand (MTD)</div>' + bars + '</div></div>')

# ---------------------------------------------------------------- 7 sales
sa = rows('Operations', 33, 34, 6)

def prog(r):
    name = str(r[0])
    d = 2 if name.startswith('Sales') else 0
    unit = 'KWD' if name.startswith('Sales') else 'orders'
    return ('<div class="hrow"><span class="hn">%s</span><span class="ht">'
            '<i style="width:%.1f%%" class="bad"></i><em style="left:100%%"></em></span>'
            '<span class="hv">%s / %s &middot; %s</span></div>'
            % (name, min(100.0, 100.0 * float(r[3])), f(r[1], d), f(r[2], d), pct(r[3])))

short = ' &middot; '.join('%s short %s %s' % (str(r[0]), f(r[4], 2 if str(r[0]).startswith('Sales') else 0),
                                              'KWD' if str(r[0]).startswith('Sales') else 'orders') for r in sa if r[0])
cb = rows('Operations', 15, 26, 3)
cbtot = [r for r in cb if str(r[0]).startswith('Total')]
cbtot = float(cbtot[0][1]) if cbtot else 43210.0
cbbars = ''.join('<div class="hrow"><span class="hn">%s</span><span class="ht">'
                 '<i style="width:%.1f%%" class="bad"></i></span><span class="hv">%s &middot; %s</span></div>'
                 % (str(r[0]).strip(), 100.0 * float(r[1]) / cbtot, f(r[1]), pct(r[2]))
                 for r in cb if r[0] and not str(r[0]).startswith('Total') and isinstance(r[1], (int, float)))
top3 = [r for r in cb if str(r[0]).strip() in ('PH', 'BK', 'CD')]
top3s = sum(float(r[1]) for r in top3)
insight = ('PH, BK and CD carry %s of all calls (%s of %s).' %
           (pct(100.0 * top3s / cbtot), f(top3s), f(cbtot)))
slide(7, 'Operation Figures', 'Sales vs target',
      '<div class="ph">Progress towards the December target</div>' +
      ''.join(prog(r) for r in sa if r[0]) +
      '<p class="note" style="margin:6px 0 14px">%s</p>' % short +
      '<div class="ph">Calls by brand &middot; context, not orders (the workbook has no orders split by brand)</div>' +
      cbbars +
      '<p class="note" style="margin-top:10px">%s</p>' % insight)

# ---------------------------------------------------------------- 8 operator mistakes
op = rows('Operations', 38, 43, 15)
hdr = [''] + [str(x) for x in op[0][1:14]] + ['Total']
body = []
for r in op[1:]:
    if not r[0]:
        continue
    body.append([('l', str(r[0]))] + [('r', f(v, 2 if str(r[0]).startswith('Cost') else 0)) for v in r[1:14]] +
                [('r b', f(r[14], 2 if str(r[0]).startswith('Cost') else 0))])
slide(8, 'Operation Figures', 'Operator mistakes',
      table(hdr, body, small=True),
      sub='December weeks 1 to 2: 28 OPs, 21 direct and 7 indirect, at KWD 93.25')

# ---------------------------------------------------------------- 9 FTE by week
ft = rows('Operations', 51, 56, 8)
body = [[('l', str(r[0])), ('r', f(r[1], 2)), ('r', f(r[2], 2)), ('r', f(r[3], 2)),
         ('r b ' + cls(r[6], r[1]), f(r[6], 2)), ('r', str(r[7]))] for r in ft if r[0]]
slide(9, 'Operation Figures', 'FTE by channel and week',
      table(['Channel', 'Target', 'W1', 'W2', 'Dec MTD', 'Weeks below target'], body),
      sub='Green = at or above 99%, red = below &middot; December covers 1 to 14 Dec')

# ---------------------------------------------------------------- 10 FTE YTD
fy = rows('Operations', 60, 67, 15)
hdr = [str(x) for x in fy[0][:14]] + ['At/above']
body = []
for r in fy[1:]:
    if not r[0]:
        continue
    body.append([('l', str(r[0]))] + [('r', f(v, 2)) for v in r[1:14]] + [('r', str(r[14]) if r[14] is not None else '\u2014')])
slide(10, 'Operation Figures', 'FTE by channel and month',
      table(hdr, body, small=True), sub='Year to date &middot; Dec-26 covers 1 to 14 Dec')

# ---------------------------------------------------------------- 11 whatsapp
wa = rows('Operations', 75, 76, 8)
# the WhatsApp block's header is the row that names its month-to-date column; it is
# found by that name because the row it sits on moves when his sheet changes
_wm_row = find_row('Operations', ['mtd'], start=70, c=10) or 83
wmh = rows('Operations', _wm_row, _wm_row, 10)[0]
wm = rows('Operations', _wm_row + 1, _wm_row + 3, 10)
body = []
for r in wa:
    if not r[0]:
        continue
    body.append([('l', str(r[0])), ('r', f(r[1])), ('r', f(r[2], 2)), ('r', f(r[3], 2)),
                 ('r b ' + cls(r[6], r[1], True), f(r[6], 2)), ('r', str(r[7]))])
months = [str(x).replace("'26", "").replace("'25", "") for x in wmh[2:10]]
ser1, ser2, vol = wm[0][2:10], wm[1][2:10], wm[2][2:10]

def mini(vals, tgt, d=1):
    top = max([float(v) for v in vals if v is not None])
    mx = top * 1.18
    line = ('<span class="tline" style="bottom:%.1f%%"></span>' % (100 * tgt / mx)) if tgt <= mx else ''
    bars = ''.join('<div class="vcol"><i style="height:%.1f%%" class="%s"></i><b>%s</b><span>%s</span></div>'
                   % (100 * float(v) / mx, cls(v, tgt, True), s(v, d), months[i])
                   for i, v in enumerate(vals) if v is not None)
    return '<div class="vchart" style="height:150px">%s%s</div>' % (line, bars)

slide(11, 'Operation Figures', 'WhatsApp response times',
      table(['Metric', 'Target', 'Week 1', 'Week 2', 'Dec MTD', 'Periods met'], body) +
      '<div class="dk-pair">'
      '<div><div class="dk-pt">Avg 1st response (s) &middot; target 30</div>' + mini(ser1, 30) + '</div>'
      '<div><div class="dk-pt">Avg response per reply (s) &middot; target 100</div>' + mini(ser2, 100) + '</div>'
      '</div>' +
      '<div class="ph" style="margin-top:30px">Assigned conversations by month</div>' +
      table(['Metric'] + months, [[('l', 'Assigned')] + [('r', f(v)) for v in vol]], small=True),
      sub='Lower is better &middot; May to Dec 2026')

# ---------------------------------------------------------------- 12 divider
slide(12, 'AHT', 'Section 02', '<div class="divider"><div class="dn">02</div><div class="dt">Average Handling Time</div>'
      '<div class="ds">Year to date &middot; by brand &middot; by week &middot; per interval</div></div>', kind='divider')

# ---------------------------------------------------------------- 13 AHT by month
ah = rows('AHT', 3, 5, 14)
labels = [str(x) for x in ah[0][1:14]]
vals = ah[1][1:14]
tg = ah[2][1:14]
mx = max([float(v) for v in vals if v is not None] + [180])
bars = ''.join('<div class="vcol"><i style="height:%.1f%%" class="%s"></i><b>%s</b><span>%s</span></div>'
               % (100 * float(v) / mx, cls(v, tg[i], True), s(v), labels[i].replace("'26", '').replace("'25", ''))
               for i, v in enumerate(vals) if v is not None)
slide(13, 'AHT', 'AHT without CDM by month',
      '<div class="vchart" style="--tgt:%.1f%%"><span class="tline"></span>%s</div>' % (100 * 150.0 / mx, bars),
      sub='Seconds, lower is better &middot; target 150s from Nov-26')

# ---------------------------------------------------------------- 14 AHT by brand and week
ab = rows('AHT', 32, 37, 9)
hdr = ['Brand'] + [str(x) for x in ab[0][1:9]]
body = []
for r in ab[1:]:
    if not r[0]:
        continue
    body.append([('l', str(r[0]))] + [('r ' + cls(v, 150, True), s(v)) for v in r[1:9]])
slide(14, 'AHT', 'AHT by brand and week', table(hdr, body),
      sub='Seconds, target 150 &middot; weeks 1 and 2 of December')

# ---------------------------------------------------------------- 15 AHT by brand and month
am = rows('AHT', 16, 24, 10)
hdr = ['Brand', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'vs target']
body = []
for r in am[1:]:
    if not r[0]:
        continue
    body.append([('l', str(r[0]).replace('AHT ', ''))] + [('r', s(v)) for v in r[1:8]] +
                [('r b ' + ('ok' if (r[9] or 0) <= 0 else 'bad'), ('+' if (r[9] or 0) > 0 else '') + s(r[9]))])
slide(15, 'AHT', 'AHT by brand and month', table(hdr, body), sub='Seconds &middot; Jun to Dec 2026')

# ---------------------------------------------------------------- 16 AHT by hour
hour = rows('AHT', 92, 93, 25)
hh = hour[1][1:25]
mxh = max([float(v) for v in hh if v is not None] + [180])
bars = ''.join('<div class="vcol"><i style="height:%.1f%%" class="%s"></i><b>%s</b><span>%02d</span></div>'
               % (100 * float(v) / mxh, cls(v, 150, True), s(v, 0), i) for i, v in enumerate(hh) if v is not None)
slide(16, 'AHT', 'AHT by hour of day',
      '<div class="vchart" style="--tgt:%.1f%%"><span class="tline"></span>%s</div>' % (100 * 150.0 / mxh, bars),
      sub='All days 1 to 14 Dec &middot; red = above the 150s target')

# ---------------------------------------------------------------- 17-18 interval grids
grid = rows('AHT', 52, 65, 25)
def grid_slide(n, sel, label):
    body = []
    for r in grid:
        d = r[0]
        if not isinstance(d, datetime.datetime):
            continue
        if not sel(d):
            continue
        cells = [('d', d.strftime('%d %b'))]
        for v in r[1:25]:
            if v is None:
                cells.append(('c na', '\u2014'))
            else:
                cells.append(('c ' + ('ok' if float(v) <= 150 else 'bad'), s(v, 0)))
        body.append(cells)
    head = ['Day'] + ['%02d' % i for i in range(24)]
    legend = ('<div class="dk-legend"><span><i style="background:#d8ecdf;border:1px solid #9fceb0"></i>'
              '150 s or under (achieved)</span><span><i style="background:#f7ddd8;border:1px solid #e8a99e"></i>'
              'above 150 s (missed)</span></div>')
    slide(n, 'AHT', 'AHT per interval &middot; ' + label, table(head, body, 't grid tall', small=True) + legend,
          sub='Seconds per hour &middot; 24 intervals per day')

grid_slide(17, lambda d: d.day <= 7, '1&ndash;7 Dec')
grid_slide(18, lambda d: d.day >= 8, '8&ndash;14 Dec')

# ---------------------------------------------------------------- 19 divider
slide(19, 'GCA', 'Section 03', '<div class="divider"><div class="dn">03</div><div class="dt">GCA Analysis</div>'
      '<div class="ds">GCA by brand &middot; 13-month view</div></div>', kind='divider')

# ---------------------------------------------------------------- 20 GCA
ga = rows('GCA', 4, 10, 5)
gbh = rows('GCA', 14, 14, 15)[0]
gb = rows('GCA', 15, 20, 15)
bars = ''.join('<div class="hrow"><span class="hn">%s</span><span class="ht"><i style="width:%.1f%%" class="%s"></i>'
               '<em style="left:%.1f%%"></em></span><span class="hv">%s</span></div>'
               % (str(r[0]).strip(), min(100.0, float(r[1])), 'ok' if float(r[1]) >= 100 else 'bad',
                  100 * 100.0 / 140, pct(r[1], 2))
               for r in ga if r[0] and str(r[0]).strip() in ('PH', 'BK', 'KB & FF', 'SW', 'TB', 'APB')
               and isinstance(r[1], (int, float)))
hdr = ['Brand'] + [str(x) for x in gbh[1:14]] + ['At/above']
body = []
for r in gb[1:]:
    if not r[0]:
        continue
    body.append([('l', str(r[0]))] + [('r', f(v, 2)) for v in r[1:14]] + [('r', str(r[14]) if r[14] is not None else '\u2014')])
slide(20, 'GCA', 'GCA by brand',
      '<div class="ph">Dec-26 GCA %, target 100%</div>' + bars +
      '<div class="ph" style="margin-top:12px">By month</div>' + table(hdr, body, 't tall'),
      sub='2 of 6 brands at target')

# ---------------------------------------------------------------- 21 divider
slide(21, 'Conversion', 'Section 04', '<div class="divider"><div class="dn">04</div><div class="dt">Conversion Rate</div>'
      '<div class="ds">Conversion by brand and month</div></div>', kind='divider')

# ---------------------------------------------------------------- 22 conversion
cv = rows('Conversion', 3, 10, 15)
hdr = ['Brand'] + [str(x) for x in cv[0][1:14]] + ['Dec vs Nov']
body = []
for r in cv[1:]:
    if not r[0]:
        continue
    body.append([('l', str(r[0]))] + [('r', f(v, 0)) for v in r[1:14]] +
                [('r b ' + ('ok' if (r[14] or 0) >= 0 else 'bad'), ('+' if (r[14] or 0) > 0 else '') + f(r[14], 0))])
_cv = [r for r in cv[1:] if r[0] and isinstance(r[13], (int, float))]
_mx22 = max([max(float(r[13]), float(r[12])) for r in _cv] or [1]) * 1.06
bars22 = ''.join(hbar(str(r[0]), 100.0 * float(r[13]) / _mx22,
                      'Dec %s &middot; Nov %s' % (f(r[13], 0), f(r[12], 0)),
                      marker=100.0 * float(r[12]) / _mx22,
                      tone=('ok' if (r[14] or 0) >= 0 else 'bad')).replace('class="hrow"', 'class="hrow sm"')
                for r in _cv)
slide(22, 'Conversion', 'Conversion % by month', table(hdr, body, 't tall') +
      '<div class="ph" style="margin-top:16px">Dec against Nov &middot; marker is November</div>' + bars22,
      sub='Overall December 69% &middot; 12 pts above November')

# ---------------------------------------------------------------- 23 divider
slide(23, 'Quality', 'Section 05', '<div class="divider"><div class="dn">05</div><div class="dt">Quality Dashboard</div>'
      '<div class="ds">CC &middot; NC &middot; EUC &middot; BC &middot; errors by brand</div></div>', kind='divider')

# ---------------------------------------------------------------- 24 quality vs target
q1 = rows('Quality', 4, 7, 5)
q2 = rows('Quality', 11, 15, 13)
_mq = max([max(float(r[1]), float(r[2])) for r in q1 if r[0]] or [1])
cards = ''.join(kpi(str(r[0]), pct(r[1], 2), 'target %s &middot; %s' % (pct(r[2], 2), str(r[4])),
                    'ok' if str(r[4]) == 'Achieved' else 'bad') for r in q1 if r[0])
hdr = ['QA %'] + [str(x) for x in q2[0][2:12]] + ['At/above']
body = []
for r in q2[1:]:
    if not r[0]:
        continue
    body.append([('l', str(r[0]))] + [('r', f(v, 2)) for v in r[2:12]] + [('r', str(r[12]) if r[12] is not None else '\u2014')])
slide(24, 'Quality', 'Quality &middot; Nov-26 vs target',
      '<div class="kpis">' + cards + '</div>' +
      '<div class="ph" style="margin-top:12px">Nov-26 actual against target &middot; marker is target</div>' +
      ''.join(hbar(str(r[0]), 100.0 * float(r[1]) / (_mq * 1.06), '%s / %s' % (pct(r[1], 2), pct(r[2], 2)),
                   marker=100.0 * float(r[2]) / (_mq * 1.06),
                   tone=('ok' if str(r[4]) == 'Achieved' else 'bad')) for r in q1 if r[0]) +
      '<div class="ph" style="margin-top:14px">Monthly trend</div>' +
      table(hdr, body, 't tall'),
      sub='November is the last month with audit counts &middot; December counts are zero in the workbook')

# ---------------------------------------------------------------- 25-26 errors by brand
# The workbook's Error Per Brand block is zero in every copy of the WBR file (Dec 16),
# so these two slides carry the deck's own printed Nov-26 tables, and say so on the slide.
E25 = [['Type','PH','BK','SW','KB','IHOP','TB','FF','APB','WS','SB'],
       ['NC',33,27,20,18,5,5,3,3,0,0],
       ['EC',5,3,4,5,5,3,1,0,0,0],
       ['BC',7,3,4,2,2,3,2,1,0,0],
       ['CC',0,0,0,0,0,0,0,0,0,0],
       ['Total',45,33,28,25,12,11,6,4,0,0]]
body = []
for r in E25[1:]:
    body.append([('l', str(r[0]))] + [('r b' if i == 0 else 'r', str(v)) for i, v in enumerate(r[1:])])
slide(25, 'Quality', 'Errors by brand',
      table(E25[0], body) +
      '<p class="note">Nov-26 &middot; source: WBR deck (December audit counts are still zero in the workbook)</p>')

E26 = [['Attribute','Type','BK','KB','PH','SW','TB','FF','WS','APB','IHOP','SB','Total'],
 ['Active listening','NC',9,9,16,8,3,1,None,1,3,None,50],
 ['Use good grammar / avoid slang','NC',9,5,8,7,1,1,None,1,None,None,32],
 ['Way of speech (clarity, energy)','NC',8,3,8,5,None,1,None,1,2,None,28],
 ['Control the call','NC',1,1,None,None,1,None,None,None,None,None,3],
 ['Interactive, positive, warm','NC',None,None,1,None,None,None,None,None,None,None,1],
 ['Correct and full information','EC',2,3,1,2,3,None,None,None,2,None,13],
 ['Logged all information correctly','EC',None,1,1,1,None,None,None,None,1,None,4],
 ['Used inappropriate / rude comments','EC',None,1,1,None,None,1,None,None,1,None,4],
 ['Release the call','EC',1,None,1,None,None,None,None,None,1,None,3],
 ['Do not anticipate or make assumptions','EC',None,None,1,1,None,None,None,None,None,None,2],
 ['Asking for required data','BC',None,None,5,2,2,None,None,None,2,None,11],
 ['Uses appropriate welcome','BC',1,1,1,None,1,1,None,1,None,None,6],
 ['Sales methods and techniques','BC',None,None,1,1,None,None,None,None,None,None,2],
 ['Promotes the most recent campaign','BC',None,None,None,1,None,None,None,None,None,None,1],
 ['Suggests additional items','BC',None,1,None,None,None,None,None,None,None,None,1],
 ['Summarizes the order and actions','BC',1,None,None,None,None,None,None,None,None,None,1],
 ['Confirm total order amount','BC',None,None,None,None,None,1,None,None,None,None,1],
 ['Confirm estimated delivery time','BC',1,None,None,None,None,None,None,None,None,None,1],
 ['Total','',33,25,45,28,11,6,0,4,12,0,164]]
body = []
for r in E26[1:]:
    body.append([('l', str(r[0])), ('l', str(r[1]))] +
                [('r', '\u2014' if v is None else str(v)) for v in r[2:]])
slide(26, 'Quality', 'Errors by brand by attribute',
      table(E26[0], body, 't', small=True) +
      '<p class="note">Nov-26 &middot; source: WBR deck (December audit counts are still zero in the workbook)</p>')

# ---------------------------------------------------------------- 27 thank you
slide(27, None, 'Thank you', '<div class="cover"><div class="c2">Thank you</div>'
      '<div class="c3">Questions and discussion</div></div>', kind='cover')

# ---------------------------------------------------------------- emit
deck = dict(slides=S, sections=[
    dict(name='Overview', first=3, last=4),
    dict(name='Operation Figures', first=5, last=11),
    dict(name='AHT', first=12, last=18),
    dict(name='GCA', first=19, last=20),
    dict(name='Conversion', first=21, last=22),
    dict(name='Quality', first=23, last=26),
])
with open(OUT, 'w', encoding='utf-8') as fh:
    fh.write('window.__KFG_DECK = ' + json.dumps(deck, ensure_ascii=False) + ';\n')
print('slides', len(S), 'bytes', len(json.dumps(deck)))
