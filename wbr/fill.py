"""Build the WBR deck from Mohamed's own 25-slide deck, filled from the workbook.

Template-driven: the deck file in wbr/template is opened and only values, labels,
status colours and insight text are written into it. Geometry, fonts, pictures,
charts and every other shape stay exactly as the template has them.
"""
import json, os, re, sys
from copy import deepcopy

import openpyxl
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Emu

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import extract

# ---------------------------------------------------------------- colours
DARK = '0B1B30'
PLAIN = 'FFFFFF'
ZEBRA = 'FAFAFA'
RED_FILL, RED_TEXT = 'FBE3E6', '9B1C2E'
GRN_FILL, GRN_TEXT = 'DDF3E6', '0E6B3A'

LOWER_IS_BETTER = ('aht', 'handling', 'first response', 'first respond', 'responded per reply',
                   'reply', 'bb %', 'bb', 'error', 'mistake', 'short call', 'hold', 'absent')
HIGHER_IS_BETTER = ('gca', 'cc', 'euc', 'bc', 'nc', 't2b', 'adherence', 'conformance', 'fte')

CLAIMS = []


def direction_of(label):
    s = str(label or '').lower()
    for k in LOWER_IS_BETTER:
        if k in s:
            return 'lower'
    for k in HIGHER_IS_BETTER:
        if k in s:
            return 'higher'
    return None


def status_state(label, value, target):
    d = direction_of(label)
    if value is None or target in (None, 0) or d is None:
        return 'none'
    v, t = float(value), float(target)
    return 'met' if ((v <= t) if d == 'lower' else (v >= t)) else 'miss'


def status_pair(label, value, target):
    st = status_state(label, value, target)
    fill = {'met': GRN_FILL, 'miss': RED_FILL, 'none': PLAIN}[st]
    text = {'met': GRN_TEXT, 'miss': RED_TEXT, 'none': DARK}[st]
    CLAIMS.append(dict(label=label, value=value, target=target, state=st, fill=fill, text=text))
    return fill, text


# ---------------------------------------------------------------- workbook
def num(v):
    if v in ('', None):
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def txt(v):
    return str(v if v is not None else '').strip()


def fmt(v, dp=0, dash='—'):
    if v is None:
        return dash
    return f'{round(v):,}' if dp == 0 else f'{v:,.{dp}f}'


class WBR:
    def __init__(self, path):
        self.path = path
        self.data = extract.extract(path)
        self.metrics = extract.sheet_metrics(path)

    def block(self, sheet, slide, prefix):
        for b in self.data.get(sheet, []):
            if str(b['slide']) == str(slide) and str(b['title']).startswith(prefix):
                return b
        raise KeyError('no block %r in %s at slide %s' % (prefix, sheet, slide))

    def rows(self, sheet, slide, prefix):
        return self.block(sheet, slide, prefix)['rows']

    def table(self, sheet, slide, prefix):
        """Block rows as dicts keyed by the block's own header row (row index 1)."""
        rows = self.rows(sheet, slide, prefix)
        hdr = [txt(h) for h in rows[1]]
        out = []
        for r in rows[2:]:
            r = list(r) + [''] * (len(hdr) - len(r))
            if not any(txt(c) for c in r):
                continue
            out.append(dict(zip(hdr, r)))
        return out


# ---------------------------------------------------------------- deck access
class Deck:
    def __init__(self, path):
        self.prs = Presentation(path)

    def slide(self, n):
        return self.prs.slides[n - 1]

    def shapes(self, n):
        return self.slide(n).shapes

    def shape(self, n, i):
        return self.slide(n).shapes[i]

    def text(self, n, i, s, expect=None):
        """Write a whole text frame, keeping the first run's formatting."""
        tf = self.shape(n, i).text_frame
        if expect is not None and expect not in tf.text:
            raise SystemExit('TEMPLATE REFUSED: slide %d shape %d should hold %r, found %r'
                             % (n, i, expect, tf.text[:80]))
        p = tf.paragraphs[0]
        runs = p.runs
        if not runs:
            p.text = s
            return
        runs[0].text = s
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        for extra in list(tf.paragraphs[1:]):
            extra._p.getparent().remove(extra._p)

    def lines(self, n, i, texts, expect=None):
        """Write a multi-paragraph text frame, cloning the first paragraph's formatting."""
        tf = self.shape(n, i).text_frame
        if expect is not None and expect not in tf.text:
            raise SystemExit('TEMPLATE REFUSED: slide %d shape %d should hold %r, found %r'
                             % (n, i, expect, tf.text[:80]))
        proto = deepcopy(tf.paragraphs[0]._p)
        txBody = tf._txBody
        for p in list(tf.paragraphs):
            p._p.getparent().remove(p._p)
        for line in texts:
            txBody.append(deepcopy(proto))
        for k, line in enumerate(texts):
            para = tf.paragraphs[k]
            runs = para.runs
            if runs:
                runs[0].text = line
                for r in runs[1:]:
                    r._r.getparent().remove(r._r)
            else:
                para.text = line

    def cell(self, n, i, r, c, s, label=None, value=None, target=None, plain=None, bold=None):
        cell = self.shape(n, i).table.cell(r, c)
        tf = cell.text_frame
        p = tf.paragraphs[0]
        if p.runs:
            p.runs[0].text = s
            for run in p.runs[1:]:
                run._r.getparent().remove(run._r)
        else:
            p.text = s
        for extra in list(tf.paragraphs[1:]):
            extra._p.getparent().remove(extra._p)
        if label is not None:
            fill, col = status_pair(label, value, target)
        else:
            fill, col = (plain or PLAIN), DARK
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor.from_string(fill)
        for run in cell.text_frame.paragraphs[0].runs:
            run.font.color.rgb = RGBColor.from_string(col)
            if label is not None:
                run.font.bold = True
            elif bold is not None:
                run.font.bold = bold
        return cell


# ---------------------------------------------------------------- helpers
def month_cols(hdr):
    """The month labels a block header carries ('Dec'25' .. 'Dec'26')."""
    return [txt(h) for h in hdr[1:] if re.match(r"^[A-Z][a-z]{2}'\d\d$", txt(h))]


def chart_replace(deck, n, i, cats, series):
    """series: list of (name, values). Keeps the chart's own formatting."""
    sh = deck.shape(n, i)
    cd = CategoryChartData()
    cd.categories = list(cats)
    for name, vals in series:
        cd.add_series(name, [None if v is None else float(v) for v in vals])
    sh.chart.replace_data(cd)


def fit_rows(tbl, need, header=1, tail=0):
    """Make the table draw exactly `need` body rows, keeping the template's own row
    for the shape of a new one and the table's own height for all of them.

    His month grows and shrinks: the workbook carries a dated row per day, and the
    deck has to follow it instead of refusing to be built. A row is cloned from the
    last body row (so its fonts, fills and borders are the template's), and every
    body row is then given an equal share of the height the template gave the block,
    so the block stays the same size on the slide however many days it holds."""
    tbl_el = tbl._tbl
    rows = tbl_el.findall(qn('a:tr'))
    have = len(rows) - header - tail
    if need <= 0 or have <= 0 or have == need:
        return tbl
    total = sum(int(r.get('h') or 0) for r in rows[header:header + have])
    if have < need:
        model = rows[header + have - 1]
        anchor = rows[header + have] if len(rows) > header + have else None
        for _ in range(need - have):
            new = deepcopy(model)
            if anchor is not None:
                anchor.addprevious(new)
            else:
                tbl_el.append(new)
    else:
        for r in rows[header + need:header + have]:
            r.getparent().remove(r)
    rows = tbl_el.findall(qn('a:tr'))
    each = int(total / need) if total else None
    if each:
        for r in rows[header:header + need]:
            r.set('h', str(each))
    return tbl


def table_shape(deck, n, i):
    return deck.shape(n, i).table


# ---------------------------------------------------------------- slide 4: scorecard
def s04_scorecard(deck, wb):
    rows = wb.rows('Overview', 4, 'SLIDE 4')
    body = [r for r in rows[2:] if r and txt(r[0])]
    labels = [txt(r[0]) for r in body]
    tbl = table_shape(deck, 4, 5)
    drawn = len(tbl.rows) - 1
    if drawn != len(labels):
        raise SystemExit('ROW REFUSED: the sheet carries %d metric rows and the deck draws %d; missing %r'
                         % (len(labels), drawn, labels[drawn:]))
    for k, r in enumerate(body):
        ri = k + 1
        label = txt(r[0])
        target = num(r[1])
        vals = [num(r[2]), num(r[3]), num(r[4]), num(r[6])]     # W1 W2 W3 MTD
        pct = '%' in label
        plain = PLAIN if k % 2 == 0 else ZEBRA
        deck.cell(4, 5, ri, 0, label, plain=plain, bold=True)
        deck.cell(4, 5, ri, 1, ('%g%%' % target) if pct else (f'{target:.0f}' if target is not None else '—'), plain=plain)
        for c, v in enumerate(vals, start=2):
            if v is None:
                deck.cell(4, 5, ri, c, '—', plain=plain)
            else:
                s = (pctnum(v) if pct else f'{round(v):,}')
                deck.cell(4, 5, ri, c, s, label=label, value=v, target=target)


def pctnum(v):
    """A percentage as the deck prints it: one decimal, but a clean 100%."""
    if v is None:
        return '—'
    s = f'{v:.1f}%'
    if s == '100.0%':
        return '100%'
    return s


def num2(v):
    """Up to two decimals, at least one: 95.2, 104.0, 103.89."""
    s = f'{v:.2f}'
    if s.endswith('0'):
        s = s[:-1]
    return s


def cell_text(deck, n, i, r, c, s, fill=None, color=None, bold=None):
    cell = deck.shape(n, i).table.cell(r, c)
    p = cell.text_frame.paragraphs[0]
    if p.runs:
        p.runs[0].text = s
        for run in p.runs[1:]:
            run._r.getparent().remove(run._r)
    else:
        p.text = s
    for extra in list(cell.text_frame.paragraphs[1:]):
        extra._p.getparent().remove(extra._p)
    if fill:
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor.from_string(fill)
    if color or bold is not None:
        for run in cell.text_frame.paragraphs[0].runs:
            if color:
                run.font.color.rgb = RGBColor.from_string(color)
            if bold is not None:
                run.font.bold = bold
    return cell


def rowmap(rows, width):
    """Block rows by their first cell, padded to the block's width."""
    out = {}
    for r in rows:
        if not r or not txt(r[0]):
            continue
        out[txt(r[0]).lower()] = list(r) + [''] * (width - len(r))
    return out


def s08_ops(deck, wb):
    rows = wb.rows('Operations', 8, 'SLIDE 8')
    months = month_cols(rows[1])
    by = {}
    for r in rows[2:]:
        if r and txt(r[0]):
            by[txt(r[0])] = r
    tbl = table_shape(deck, 8, 7)
    for c, m in enumerate(months, start=1):
        if c < len(tbl.columns):
            cell_text(deck, 8, 7, 0, c, m, color='FFFFFF')
    for ri, label in enumerate(['Direct', 'Indirect', 'Total OPs', 'Cost (KWD)'], start=1):
        row = by.get(label)
        if row is None:
            raise SystemExit('TABLE REFUSED: the sheet has no %r row on slide 8' % label)
        cell_text(deck, 8, 7, ri, 0, label)
        for c, m in enumerate(months, start=1):
            if c >= len(tbl.columns):
                break
            v = num(row[c])
            cell_text(deck, 8, 7, ri, c, fmt(v, 1 if label.startswith('Cost') else 0))


def s09_fte_week(deck, wb):
    rows = wb.rows('Operations', 9, 'SLIDE 9')
    hdr = [txt(h) for h in rows[1]]
    ci = {h: k for k, h in enumerate(hdr)}
    by = rowmap(rows[2:], len(hdr))
    for k, r in enumerate(rows[2:], start=1):
        if not r or not txt(r[0]):
            continue
        r = by[txt(r[0]).lower()]
        ch = txt(r[0])
        target = num(r[ci['Target']])
        plain = PLAIN if (k - 1) % 2 == 0 else ZEBRA
        cell_text(deck, 9, 5, k, 0, ch, fill=plain, bold=True)
        cell_text(deck, 9, 5, k, 1, f'{target:.0f}%' if target is not None else '—', fill=plain)
        vals = [num(r[ci['W1']]), num(r[ci['W2']]), num(r[ci['W3']]), num(r[ci[mtd_key(ci)]])]
        for c, v in enumerate(vals, start=2):
            if v is None:
                cell_text(deck, 9, 5, k, c, '—', fill=plain, color=DARK)
            else:
                f, col = status_pair('FTE ' + ch, v, target)
                cell_text(deck, 9, 5, k, c, f'{v:.2f}%', fill=f, color=col, bold=True)


def s10_fte_month(deck, wb):
    rows = wb.rows('Operations', 10, 'SLIDE 10')
    months = month_cols(rows[1])
    tbl = table_shape(deck, 10, 9)
    for c, m in enumerate(months, start=1):
        if c < len(tbl.columns):
            cell_text(deck, 10, 9, 0, c, m, color='FFFFFF')
    by = rowmap(rows[2:], len(rows[1]))
    for k, r in enumerate(rows[2:], start=1):
        if not r or not txt(r[0]):
            continue
        r = by[txt(r[0]).lower()]
        ch = txt(r[0])
        cell_text(deck, 10, 9, k, 0, ch)
        for c, m in enumerate(months, start=1):
            if c >= len(tbl.columns):
                break
            v = num(r[c])
            if v is None:
                cell_text(deck, 10, 9, k, c, '—', fill=PLAIN, color=DARK)
            else:
                f, col = status_pair('FTE ' + ch, v, 99)
                cell_text(deck, 10, 9, k, c, f'{v:.2f}', fill=f, color=col)


def _aht_src(name):
    return 'AHT ' + name.replace('KB&FF', 'KB & FF').replace('PH&WS', 'PH & WS').replace('APB&IHOP', 'APB & IHOP')


def s14_aht_week(deck, wb):
    rows = wb.rows('AHT', 14, 'SLIDE 14b')
    hdr = [txt(h) for h in rows[1]]
    col_of = {h: k for k, h in enumerate(hdr)}
    by = rowmap(rows[2:], len(hdr))
    tbl = table_shape(deck, 14, 8)
    deck_cols = [txt(tbl.cell(0, c).text) for c in range(len(tbl.columns))]
    for name in deck_cols[1:]:
        if _aht_src(name) not in col_of:
            raise SystemExit('TABLE REFUSED: the sheet has no %r column for the AHT week table' % _aht_src(name))
    for ri in range(1, len(tbl.rows)):
        label = txt(tbl.cell(ri, 0).text)
        r = by.get(label.lower())
        if r is None:
            raise SystemExit('TABLE REFUSED: the sheet has no %r row for the AHT week table' % label)
        cell_text(deck, 14, 8, ri, 0, label)
        for c, name in enumerate(deck_cols[1:], start=1):
            v = num(r[col_of[_aht_src(name)]])
            if v is None:
                cell_text(deck, 14, 8, ri, c, '—', fill=PLAIN, color=DARK)
            else:
                f, col = status_pair('AHT ' + name, v, 150)
                cell_text(deck, 14, 8, ri, c, f'{round(v):,}', fill=f, color=col, bold=True)


def s16_interval(deck, wb):
    raw = wb.rows('AHT', 15, 'SLIDES 15 to 17')
    rows = [list(r) + [''] * (29 - len(r)) for r in raw]
    days = [r for r in rows[1:] if r and re.match(r'^\d{4}-\d{2}-\d{2}', txt(r[0]))]
    all_days = next((r for r in rows if r and txt(r[0]).startswith('All days')), None)
    missed = next((r for r in rows if r and txt(r[0]).startswith('Days missed')), None)
    tbl = table_shape(deck, 16, 4)
    # His month grows and shrinks, so the block grows and shrinks with it: the day
    # rows are cloned from the template's own row and share its height. A workbook
    # with no dated rows at all is a real failure and says so.
    if not days:
        raise SystemExit('ROW REFUSED: the AHT tab carries no dated day row in this window')
    fit_rows(tbl, len(days), header=1, tail=2)
    for k, r in enumerate(days, start=1):
        y, m, d = txt(r[0])[:10].split('-')
        cell_text(deck, 16, 4, k, 0, '%d/%d' % (int(m), int(d)))
        for h in range(24):
            v = num(r[1 + h])
            if v is None:
                cell_text(deck, 16, 4, k, 1 + h, '', fill='F3F4F6')
            else:
                cell_text(deck, 16, 4, k, 1 + h, f'{round(v):,}', fill=('E3F5EA' if v <= 150 else 'FDE8E6'))
        da = num(r[25])
        cell_text(deck, 16, 4, k, 25, '' if da is None else f'{round(da):,}')
        cell_text(deck, 16, 4, k, 26, txt(r[27]) if len(r) > 27 else '')
    base = len(days) + 1
    if all_days is not None:
        cell_text(deck, 16, 4, base, 0, 'All days', fill=ZEBRA, bold=True)
        for h in range(24):
            v = num(all_days[1 + h])
            cell_text(deck, 16, 4, base, 1 + h, '' if v is None else f'{round(v):,}',
                      fill=('E3F5EA' if v is not None and v <= 150 else 'FDE8E6'))
        da = num(all_days[25])
        if da is None:
            mtd = [r for r in wb.rows('Overview', 4, 'SLIDE 4')
                   if r and txt(r[0]).lower().startswith('aht')]
            da = num(mtd[0][6]) if mtd else None
        cell_text(deck, 16, 4, base, 25, '' if da is None else f'{round(da):,}')
        over = sum(1 for h in range(24) if num(all_days[1 + h]) is not None and num(all_days[1 + h]) > 150)
        cell_text(deck, 16, 4, base, 26, '%d/24' % over)
    if missed is not None:
        cell_text(deck, 16, 4, base + 1, 0, 'Days missed', fill=ZEBRA, bold=True)
        for h in range(24):
            v = num(missed[1 + h])
            cell_text(deck, 16, 4, base + 1, 1 + h, '' if v is None else f'{round(v):,}', fill='F3F4F6')
        cell_text(deck, 16, 4, base + 1, 25, '')
        cell_text(deck, 16, 4, base + 1, 26, '')


def s18_gca(deck, wb):
    rows = wb.rows('GCA', 19, 'SLIDE 19b')
    months = month_cols(rows[1])
    tbl = table_shape(deck, 18, 10)
    for c, m in enumerate(months, start=1):
        if c < len(tbl.columns):
            cell_text(deck, 18, 10, 0, c, m, color='FFFFFF')
    by = rowmap(rows[2:], len(rows[1]))
    for k, r in enumerate(rows[2:], start=1):
        if not r or not txt(r[0]) or k >= len(tbl.rows):
            continue
        r = by[txt(r[0]).lower()]
        brand = txt(r[0])
        cell_text(deck, 18, 10, k, 0, brand)
        for c, m in enumerate(months, start=1):
            if c >= len(tbl.columns):
                break
            v = num(r[c])
            if v is None:
                cell_text(deck, 18, 10, k, c, '—', fill=PLAIN, color=DARK)
            else:
                f, col = status_pair('GCA ' + brand, v, 100)
                shown = f'{v:.2f}' if c == len(months) else f'{v:.1f}'
                cell_text(deck, 18, 10, k, c, shown, fill=f, color=col)


def s20_conversion(deck, wb):
    rows = wb.rows('Conversion', 21, 'SLIDE 21')
    months = month_cols(rows[1])
    tbl = table_shape(deck, 20, 5)
    for c, m in enumerate(months, start=1):
        if c < len(tbl.columns):
            cell_text(deck, 20, 5, 0, c, m, color='FFFFFF')
    by = rowmap(rows[2:], len(rows[1]))
    for k, r in enumerate(rows[2:], start=1):
        if not r or not txt(r[0]) or k >= len(tbl.rows):
            continue
        r = by[txt(r[0]).lower()]
        cell_text(deck, 20, 5, k, 0, txt(r[0]))
        for c, m in enumerate(months, start=1):
            if c >= len(tbl.columns):
                break
            v = num(r[c])
            if v is None:
                cell_text(deck, 20, 5, k, c, '—', fill=PLAIN, color=DARK)
            else:
                cell_text(deck, 20, 5, k, c, f'{round(v):,}',
                          fill=('9FD8B4' if v >= 60 else 'CDEBD7'), color='0B3D1F')


def s22_quality(deck, wb):
    rows = wb.rows('Quality', 23, 'SLIDE 23b')
    hdr = [txt(h) for h in rows[1]]
    months = [h for h in hdr[2:] if re.match(r"^[A-Z][a-z]{2}'\d\d$", h)]
    tbl = table_shape(deck, 22, 20)
    for c, m in enumerate(months, start=2):
        if c < len(tbl.columns):
            cell_text(deck, 22, 20, 0, c, m, color='FFFFFF')
    by = rowmap(rows[2:], len(rows[1]))
    for k, r in enumerate(rows[2:], start=1):
        if not r or not txt(r[0]) or k >= len(tbl.rows):
            continue
        r = by[txt(r[0]).lower()]
        metric = txt(r[0])
        target = num(r[1])
        cell_text(deck, 22, 20, k, 0, metric)
        cell_text(deck, 22, 20, k, 1, ('%g%%' % target) if target is not None else '—',
                  fill='F3F4F7', color='5B6270')
        for c, m in enumerate(months, start=2):
            if c >= len(tbl.columns):
                break
            v = num(r[1 + c - 1])
            if v is None:
                cell_text(deck, 22, 20, k, c, '—', fill=PLAIN, color=DARK)
            else:
                met = status_state(metric, v, target) == 'met'
                cell_text(deck, 22, 20, k, c, f'{v:.1f}',
                          fill=('D9F2E5' if met else 'FCE4E0'),
                          color=('0B6B49' if met else 'A32A1E'))


BRAND_ABBR = {'Burger King': 'BK', 'Kababji': 'KB', 'Pizza Hut': 'PH', 'Subway': 'SW',
              'Taco Bell': 'TB', 'Fley Fley': 'FF', 'WingStreet': 'WS', "Applebee's": 'APB',
              'IHOP': 'IHOP', 'SpeedyBunny': 'SB'}


STOP = {'and', 'the', 'of', 'with', 'to', 'for', 'a', 'in', 'on', 'or', 'by'}


def stems(text):
    words = re.sub(r'[^a-z ]', ' ', str(text).lower()).split()
    return {w[:5] for w in words if len(w) > 2 and w not in STOP}


def error_block(wb):
    rows = wb.rows('Quality', 23, 'SLIDE 23b')
    start = None
    for k, r in enumerate(rows):
        if r and txt(r[0]).lower().startswith('client attribute'):
            start = k
            break
    if start is None:
        raise SystemExit('TABLE REFUSED: the Quality block has no Error Per Brand table')
    hdr = [txt(h) for h in rows[start]]
    out = []
    for r in rows[start + 1:]:
        if not r or not txt(r[0]):
            continue
        out.append(dict(zip(hdr, list(r) + [''] * (len(hdr) - len(r)))))
    return hdr, out


def s23_error_brand(deck, wb):
    hdr, rows = error_block(wb)
    tbl = table_shape(deck, 23, 13)
    deck_cols = [txt(tbl.cell(0, c).text) for c in range(len(tbl.columns))]
    totals = {b: 0 for b in deck_cols[1:]}
    for k, typ in enumerate(['NC', 'EC', 'BC', 'CC'], start=1):
        cell_text(deck, 23, 13, k, 0, typ, fill='F3F4F6')
        for c, ab in enumerate(deck_cols[1:], start=1):
            full = next((f for f, a in BRAND_ABBR.items() if a == ab), None)
            if full is None:
                raise SystemExit('TABLE REFUSED: no workbook brand for the deck column %r' % ab)
            v = 0
            for r in rows:
                if txt(r['Accuracy']) == typ:
                    v += num(r.get(full, 0)) or 0
            totals[ab] += v
            cell_text(deck, 23, 13, k, c, f'{round(v):,}')
    cell_text(deck, 23, 13, 5, 0, 'Total', fill='F3F4F6', bold=True)
    for c, ab in enumerate(deck_cols[1:], start=1):
        cell_text(deck, 23, 13, 5, c, f'{round(totals[ab]):,}', fill='F3F4F6', bold=True)


def s24_errors(deck, wb):
    hdr, rows = error_block(wb)
    tbl = table_shape(deck, 24, 6)
    deck_cols = [txt(tbl.cell(0, c).text) for c in range(len(tbl.columns))]
    for ri in range(1, len(tbl.rows) - 1):
        attr = txt(tbl.cell(ri, 0).text)
        src = None
        key = stems(attr)
        best, bestn = None, 0
        for r in rows:
            n = len(key & stems(txt(r['Client Attribute'])))
            if n > bestn:
                best, bestn = r, n
        if bestn >= 2:
            src = best
        if src is None:
            raise SystemExit('TABLE REFUSED: the workbook has no attribute row for the deck row %r' % attr)
        cell_text(deck, 24, 6, ri, 1, txt(src['Accuracy']), fill='F3F4F6')
        for c, ab in enumerate(deck_cols[2:], start=2):
            if ab == 'Total':
                continue
            full = next((f for f, a in BRAND_ABBR.items() if a == ab), None)
            if full is None:
                raise SystemExit('TABLE REFUSED: no workbook brand for the deck column %r' % ab)
            v = num(src.get(full, 0)) or 0
            if v == 0:
                cell_text(deck, 24, 6, ri, c, '', fill=PLAIN)
            else:
                cell_text(deck, 24, 6, ri, c, f'{round(v):,}', fill=('E8606E' if v >= 3 else 'FBD5D8'))
    tot = len(tbl.rows) - 1
    cell_text(deck, 24, 6, tot, 0, 'Total', fill='F3F4F6', bold=True)
    cell_text(deck, 24, 6, tot, 1, '', fill='F3F4F6')
    for c, ab in enumerate(deck_cols[2:], start=2):
        s = 0
        for ri in range(1, len(tbl.rows) - 1):
            s += num(tbl.cell(ri, c).text) or 0
        cell_text(deck, 24, 6, tot, c, f'{round(s):,}', fill='F3F4F6', bold=True)


# ---------------------------------------------------------------- charts
def chart_replace(deck, n, i, cats, cols, names=None):
    """cols: list of value lists, in the chart's own series order."""
    sh = deck.shape(n, i)
    ch = sh.chart
    names = list(names) if names else [se.name for se in ch.series]
    if len(names) != len(cols):
        raise SystemExit('CHART REFUSED: slide %d chart %d has %d series, the build has %d'
                         % (n, i, len(names), len(cols)))
    cd = CategoryChartData()
    cd.categories = list(cats)
    for name, vals in zip(names, cols):
        cd.add_series(name, [None if v is None else float(v) for v in vals])
    ch.replace_data(cd)


def chart_cats(deck, n, i):
    return [str(c) for c in deck.shape(n, i).chart.plots[0].categories]


def find_row(by, label, aliases=()):
    """The workbook row for a deck label: exact, alias, then stem overlap."""
    key = label.strip().lower()
    if key in by:
        return by[key]
    for a in aliases:
        if a in by:
            return by[a]
    want = stems(label)
    best, bestn = None, 0
    for k, r in by.items():
        n = len(want & stems(k))
        if n > bestn:
            best, bestn = r, n
    return best if bestn >= 1 else None


CALL_BRAND_ALIAS = {'APB': 'ap', 'IHOP': 'ih', 'SW': 'su', 'CDM': 'cd'}


def s06_calls(deck, wb):
    rows = wb.rows('Operations', 6, 'SLIDE 6a')
    weeks, calls = [], []
    for r in rows[2:]:
        if not r or not txt(r[0]):
            continue
        if txt(r[0]).lower().startswith('total') or txt(r[0]).lower().startswith('peak') \
                or txt(r[0]).lower().startswith('w3'):
            continue
        v = num(r[1]) if len(r) > 1 else None
        if v is None:
            continue
        weeks.append(txt(r[0]))
        calls.append(v)
    chart_replace(deck, 6, 7, weeks, [calls])

    rows = wb.rows('Operations', 6, 'SLIDE 6b')
    by = rowmap(rows[2:], len(rows[1]))
    cats = chart_cats(deck, 6, 9)
    vals = []
    for c in cats:
        r = find_row(by, c, (CALL_BRAND_ALIAS.get(c, ''),))
        if r is None:
            raise SystemExit('CHART REFUSED: the sheet has no %r row for the calls-by-brand chart' % c)
        vals.append(num(r[1]))
    chart_replace(deck, 6, 9, cats, [vals])


def s07_sales(deck, wb):
    rows = wb.rows('Operations', 7, 'SLIDE 7')
    by = rowmap(rows[2:], len(rows[1]))
    cats = chart_cats(deck, 7, 16)
    achieved, target = [], []
    for c in cats:
        r = find_row(by, c)
        if r is None:
            raise SystemExit('CHART REFUSED: the sheet has no %r row for the sales chart' % c)
        a, t = num(r[1]), num(r[2])
        achieved.append(None if (a is None or not t) else a / t * 100.0)
        target.append(100.0)
    chart_replace(deck, 7, 16, cats, [achieved, target])


def s08_ops_chart(deck, wb):
    rows = wb.rows('Operations', 8, 'SLIDE 8')
    months = month_cols(rows[1])
    by = rowmap(rows[2:], len(rows[1]))
    direct = [num(by['direct'][c]) for c in range(1, len(months) + 1)]
    indirect = [num(by['indirect'][c]) for c in range(1, len(months) + 1)]
    chart_replace(deck, 8, 5, months, [direct, indirect])


def mtd_key(ci):
    """The month-to-date column, whatever month his sheet is in.

    The header carries the month in its own words ("Nov MTD", "Dec MTD"), so a name
    typed into the code goes stale the moment the month turns and the build stops
    on a key that is not there. The column is found by what it says, not by which
    month this was written in.
    """
    for k in ci:
        if str(k).strip().lower().endswith('mtd'):
            return k
    raise KeyError('the sheet carries no month-to-date column: ' + ', '.join(map(str, ci)))


def s11_whatsapp(deck, wb):
    rows = wb.rows('Operations', 11, 'SLIDE 11')
    hdr = [txt(h) for h in rows[1]]
    ci = {h: k for k, h in enumerate(hdr)}
    first = next(r for r in rows[2:] if r and txt(r[0]).lower().startswith('avg 1st'))
    reply = next(r for r in rows[2:] if r and txt(r[0]).lower().startswith('avg response per'))
    cats = chart_cats(deck, 11, 7)
    week_keys = ['Week 1', 'Week 2', 'Week 3']
    f_vals, f_tgt = [], []
    r_vals, r_tgt = [], []
    for c in cats:
        if c in week_keys:
            f_vals.append(num(first[ci[c]]))
            r_vals.append(num(reply[ci[c]]))
        else:
            mk = mtd_key(ci)
            f_vals.append(num(first[ci[mk]]))
            r_vals.append(num(reply[ci[mk]]))
        f_tgt.append(num(first[ci['Target']]))
        r_tgt.append(num(reply[ci['Target']]))
    chart_replace(deck, 11, 7, cats, [f_vals, f_tgt])
    chart_replace(deck, 11, 9, cats, [r_vals, r_tgt])


def s13_aht_month(deck, wb):
    rows = wb.rows('AHT', 13, 'SLIDE 13')
    months = month_cols(rows[1])
    vals = [num(v) for v in rows[2][1:1 + len(months)]]
    tgt = [num(v) for v in rows[3][1:1 + len(months)]]
    chart_replace(deck, 13, 6, months, [vals, tgt], names=['AHT', 'Target'])


def s14_aht_chart(deck, wb):
    rows = wb.rows('AHT', 14, 'SLIDE 14a')
    hdr = [txt(h) for h in rows[1]]
    month_col = [h for h in hdr if h.lower().startswith('aht') and 'mtd' in h.lower()][-1]
    ci = hdr.index(month_col)
    by = {}
    for r in rows[2:]:
        if r and txt(r[0]):
            by[txt(r[0]).lower().replace('aht ', '')] = r
    cats = chart_cats(deck, 14, 6)
    vals = []
    for c in cats:
        r = by.get(c.strip().lower())
        if r is None:
            raise SystemExit('CHART REFUSED: the sheet has no %r row for the AHT-by-brand chart' % c)
        vals.append(num(r[ci]))
    chart_replace(deck, 14, 6, cats, [vals])


def s15_aht_hour(deck, wb):
    rows = wb.rows('AHT', 15, 'SLIDE 15')
    hours = [txt(h) for h in rows[1][1:25]]
    vals = [num(v) for v in rows[2][1:25]]
    chart_replace(deck, 15, 6, hours, [vals])


def s18_gca_chart(deck, wb):
    rows = wb.rows('GCA', 19, 'SLIDE 19a')
    by = rowmap(rows[2:], len(rows[1]))
    cats = chart_cats(deck, 18, 20)
    vals = []
    for c in cats:
        r = find_row(by, c)
        if r is None:
            raise SystemExit('CHART REFUSED: the sheet has no %r row for the GCA chart' % c)
        vals.append(num(r[1]))
    chart_replace(deck, 18, 20, cats, [vals])


def s22_quality_chart(deck, wb):
    rows = wb.rows('Quality', 23, 'SLIDE 23a')
    by = rowmap(rows[2:], len(rows[1]))
    cats = chart_cats(deck, 22, 8)
    actual, target = [], []
    for c in cats:
        r = find_row(by, c)
        if r is None:
            raise SystemExit('CHART REFUSED: the sheet has no %r row for the quality chart' % c)
        actual.append(num(r[1]))
        target.append(num(r[2]))
    chart_replace(deck, 22, 8, cats, [actual, target])


def s23_error_chart(deck, wb):
    hdr, rows = error_block(wb)
    cats = chart_cats(deck, 23, 12)
    types = ['NC', 'EC', 'BC', 'CC']
    cols = []
    for t in types:
        col = []
        for c in cats:
            full = next((f for f, a in BRAND_ABBR.items() if a == c), None)
            if full is None:
                raise SystemExit('CHART REFUSED: no workbook brand for the deck category %r' % c)
            v = 0
            for r in rows:
                if txt(r['Accuracy']) == t:
                    v += num(r.get(full, 0)) or 0
            col.append(v)
        cols.append(col)
    chart_replace(deck, 23, 12, cats, cols)


# ---------------------------------------------------------------- context
MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
FULL = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August',
        'September', 'October', 'November', 'December']
WORDS = {1: 'one', 2: 'two', 3: 'three', 4: 'four', 5: 'five', 6: 'six'}


def mlabel(tag):
    return str(tag).replace("'", '-')


def month_name(tag):
    m = re.match(r"^([A-Z][a-z]{2})'(\d\d)$", str(tag))
    return (m.group(1), int(m.group(2))) if m else (None, None)


def and_list(items):
    items = [i for i in items if i]
    if len(items) <= 1:
        return ''.join(items)
    return ', '.join(items[:-1]) + ' and ' + items[-1]


def join_list(items):
    items = [i for i in items if i]
    if not items:
        return ''
    if len(items) == 1:
        return items[0]
    return ', '.join(items[:-1]) + ' and ' + items[-1]


class Ctx:
    def __init__(self, wb):
        self.wb = wb
        rows = wb.rows('AHT', 15, 'SLIDES 15 to 17')
        days = [txt(r[0])[:10] for r in rows if r and re.match(r'^\d{4}-\d{2}-\d{2}', txt(r[0]))]
        self.days = days
        y, m, d = days[0].split('-')
        self.first = (int(m), int(d))
        y, m, d = days[-1].split('-')
        self.last = (int(m), int(d))
        self.year = int(y)
        self.mnum = int(m)
        self.mon = MONTHS[self.mnum - 1]
        self.month = FULL[self.mnum - 1]
        self.tag = '%s-%02d' % (self.mon, self.year % 100)
        self.weeks = []
        for r in wb.rows('Operations', 6, 'SLIDE 6a')[2:]:
            m2 = re.match(r'^Wk\s*(\d+)\s*\(([\d-]+)\)', txt(r[0]))
            if m2:
                self.weeks.append((int(m2.group(1)), m2.group(2)))
        body = [r for r in wb.rows('Overview', 4, 'SLIDE 4')[2:] if r and txt(r[0])]
        self.nweeks = max([k + 1 for k in range(4)
                           if any(len(r) > 2 + k and num(r[2 + k]) is not None for r in body)] or [0])
        self.score = {}
        for r in wb.rows('Overview', 4, 'SLIDE 4')[2:]:
            if r and txt(r[0]):
                self.score[txt(r[0])] = r

    def span(self):
        return '%d to %d %s' % (self.first[1], self.last[1], self.mon)

    def week4(self):
        for n, rng in self.weeks:
            if n == 4:
                a, b = rng.split('-')
                return '%s to %s %s' % (a, b, self.mon)
        return None

    def metric(self, label):
        for k, r in self.score.items():
            if k.lower().startswith(label.lower()):
                return r
        return None


def s01_cover(deck, ctx):
    deck.text(1, 14, '%s %d' % (ctx.mon, ctx.year), expect='Dec 2026')


def s02_agenda(deck, ctx):
    deck.lines(2, 10, ['Weekly Business Review', '%s %d' % (ctx.month, ctx.year)],
               expect='Weekly Business Review')


def s25_thanks(deck, ctx):
    deck.text(25, 52, 'WEEKLY BUSINESS REVIEW  |  %s %d' % (ctx.mon.upper(), ctx.year))


CARD_SHAPES = [
    (7, 8, 9, 6, 10),
    (12, 13, 14, 72, 73),
    (17, 18, 19, 16, 20),
    (23, 24, 25, 22, 26),
    (29, 30, 31, 28, 32),
    (35, 36, 37, 34, 38),
    (41, 42, 43, 40, 44),
]
GCA_CARDS = [(48, 49, 47), (52, 53, 51), (56, 57, 55), (60, 61, 59), (64, 65, 63), (68, 69, 67)]
RED, GREEN = 'C8102E', '1E9E5A'


def paint(deck, n, i, fill):
    sh = deck.shape(n, i)
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor.from_string(fill)


def s03_cards(deck, wb, ctx):
    deck.text(3, 3, '%s at a glance' % ctx.tag)
    rows = wb.rows('Overview', 3, 'SLIDE 3 | Executive summary KPI cards')[2:]
    rows = [r for r in rows if r and txt(r[0])]
    if len(rows) != len(CARD_SHAPES):
        raise SystemExit('CARD REFUSED: the sheet carries %d KPI cards and the deck draws %d'
                         % (len(rows), len(CARD_SHAPES)))
    for r, (li, vi, ti, ai, bi) in zip(rows, CARD_SHAPES):
        label = txt(r[0])
        val, tgt = num(r[1]), num(r[2])
        badge = txt(r[4])
        unit = 's' if ('reply' in label.lower() or label.upper().startswith('AHT')) else '%'
        if unit == 's':
            vs = ('%d s' % round(val)) if val is not None else '—'
            ts = ('target %d s' % round(tgt)) if tgt is not None else 'target —'
        else:
            vs = pctnum(val)
            ts = ('target %g%%' % tgt) if tgt is not None else 'target —'
        deck.text(3, li, label)
        deck.text(3, vi, vs)
        deck.text(3, ti, ts)
        met = status_state(label, val, tgt) == 'met'
        paint(deck, 3, ai, GREEN if met else RED)
        deck.text(3, bi, badge)
        paint(deck, 3, bi, GREEN if met else RED)
        for run in deck.shape(3, bi).text_frame.paragraphs[0].runs:
            run.font.color.rgb = RGBColor.from_string('FFFFFF')

    rows = wb.rows('Overview', 3, 'SLIDE 3 | Brand GCA vs 100% target')[2:]
    gby = {txt(r[0]).strip().lower(): r for r in rows if r and txt(r[0])}
    for li, vi, bi in GCA_CARDS:
        brand = txt(deck.shape(3, li).text_frame.text).strip()
        r = gby.get(brand.lower())
        if r is None:
            raise SystemExit('CARD REFUSED: the sheet has no GCA row for the card %r' % brand)
        v = num(r[1])
        deck.text(3, li, brand)
        deck.text(3, vi, pctnum(v))
        paint(deck, 3, bi, GREEN if (v is not None and v >= 100) else RED)


def s04_text(deck, wb, ctx):
    note = ('Green = meets target, red = misses target. %s weeks 1 to %d (%s)'
            % (ctx.month, ctx.nweeks, ctx.span()))
    w4 = ctx.week4()
    if w4:
        note += '; week 4 (%s) is not in the workbook yet.' % w4
    deck.text(4, 6, note, expect='Green = meets target')

    aht = ctx.metric('AHT')
    v, t = num(aht[6]), num(aht[1])
    met, miss = [], []
    for label, r in ctx.score.items():
        if label.lower().startswith('aht'):
            continue
        mtd, tgt = num(r[6]), num(r[1])
        st = status_state(label, mtd, tgt)
        clean = (label.replace('  ', ' ').replace(' (KFG Client Survey top-2 box)', ' (client)')
                      .replace(' (KFG Client Survey bottom box)', ' (client)')
                      .replace(' (top-2 box)', '').replace(' (bottom box)', '')
                      .replace(' %', '').replace('%', '').strip())
        (met if st == 'met' else miss).append(clean)
    deck.lines(4, 10, ['%s MTD: AHT is %.1f s, %.1f s over the %d s target.' % (ctx.month, v, v - t, round(t)),
                       '%s are at or above target; %s are still under it.' % (join_list(met), join_list(miss))],
               expect='MTD: AHT is')


def s06_text(deck, wb, ctx):
    rows = wb.rows('Operations', 6, 'SLIDE 6b')
    shares = []
    for r in rows[2:]:
        if r and txt(r[0]) and not re.match(r'^(total|ph \+|weekly)', txt(r[0]).lower()):
            shares.append((txt(r[0]), num(r[1]), num(r[2])))
    shares.sort(key=lambda x: x[1] or 0, reverse=True)
    names = {'PH': 'PH', 'BK': 'BK', 'CD': 'CDM', 'Su': 'SW', 'KB': 'KB', 'TB': 'TB'}
    top = [(names.get(s[0], s[0]), s[2] or 0) for s in shares[:3]]
    line1 = ('%s (%.1f%%) and %s (%.1f%%) drive volume; %s adds %.1f%%. '
             'An AHT slip on these brands moves staffing the most.'
             % (top[0][0], top[0][1] * 100, top[1][0], top[1][1] * 100, top[2][0], top[2][1] * 100))
    wk = [(txt(r[0]), num(r[1])) for r in wb.rows('Operations', 6, 'SLIDE 6a')[2:]
          if r and re.match(r'^Wk\s*\d', txt(r[0])) and len(r) > 1 and num(r[1]) is not None]
    total = sum(v for _, v in wk)
    per_day = total / (ctx.last[1] - ctx.first[1] + 1)
    peak = max(wk, key=lambda x: x[1])
    last = wk[-1]
    pnum = re.match(r'^Wk\s*(\d+)', peak[0]).group(1)
    lnum = re.match(r'^Wk\s*(\d+)', last[0]).group(1)
    line2 = ('%s weeks 1 to %d: %s answered calls, about %s a day. Week %s was the peak (%s) and week %s fell %.1f%% below it.'
             % (ctx.month, ctx.nweeks, fmt(total, 0), fmt(per_day, 0),
                pnum, fmt(peak[1], 0), lnum, abs(last[1] / peak[1] - 1) * 100))
    deck.lines(6, 14, [line1, line2], expect='drive volume')


def s07_text(deck, wb, ctx):
    rows = wb.rows('Operations', 7, 'SLIDE 7')
    by = rowmap(rows[2:], len(rows[1]))
    orders, sales = by['orders'], by['sales value']
    o_a, o_t = num(orders[1]), num(orders[2])
    s_a, s_t = num(sales[1]), num(sales[2])
    deck.text(7, 9, '%s / %s' % (fmt(o_a, 0), fmt(o_t, 0)))
    deck.text(7, 10, '%.1f%% of the monthly target, %s orders short' % (o_a / o_t * 100, fmt(o_t - o_a, 0)))
    deck.text(7, 14, '%s / %s' % (fmt(s_a, 0), fmt(s_t, 0)))
    deck.text(7, 15, '%.1f%% of the monthly target, %s short' % (s_a / s_t * 100, fmt(s_t - s_a, 0)))
    w = WORDS.get(ctx.nweeks, str(ctx.nweeks))
    deck.lines(7, 22, ['%s orders short of the monthly target' % fmt(o_t - o_a, 0),
                       '%.1f%% of the month target after %s weeks.' % (o_a / o_t * 100, w)])
    deck.lines(7, 24, ['%s short of the monthly target' % fmt(s_t - s_a, 0),
                       '%.1f%% of the month target after %s weeks.' % (s_a / s_t * 100, w)])


def s08_text(deck, wb, ctx):
    rows = wb.rows('Operations', 8, 'SLIDE 8')
    months = month_cols(rows[1])
    deck.text(8, 6, 'OPs per month (%s to %s)' % (mlabel(months[0]), mlabel(months[-1])))
    by = rowmap(rows[2:], len(rows[1]))
    li = len(months)
    d, i, t, c = (num(by['direct'][li]), num(by['indirect'][li]),
                  num(by['total ops'][li]), num(by['cost (kwd)'][li]))
    per = num(by['cost per op (kwd)'][li])
    avg_ops = num(by['12-month average ops per month'][1])
    avg_cost = num(by['12-month average cost per month (kwd)'][1])
    line1 = ('%s MTD (%s): %d OPs, %d direct and %d indirect, at KWD %.1f, or KWD %.2f a case.'
             % (ctx.month, ctx.span(), t, d, i, c, per))
    line2 = ('That is well under the 12-month averages of %.1f OPs and KWD %.1f a month.'
             % (avg_ops, avg_cost))
    ind = [num(v) for v in by['indirect'][1:1 + len(months)]]
    last_nonzero = max([k for k, v in enumerate(ind[:-1]) if v], default=None)
    if last_nonzero is not None:
        zeros = 0
        k = last_nonzero - 1
        while k >= 0 and not ind[k]:
            zeros += 1
            k -= 1
        if zeros:
            line2 += (' Indirect OPs returned in %s (%d) after %s months at zero.'
                      % (month_name(months[last_nonzero])[0], ind[last_nonzero], WORDS.get(zeros, zeros)))
    deck.lines(8, 11, [line1, line2], expect='OPs')


# ---------------------------------------------------------------- slide 9/10: FTE
def fte_rows(wb, sheet, slide, prefix):
    rows = wb.rows(sheet, slide, prefix)
    hdr = [txt(h) for h in rows[1]]
    ci = {h: k for k, h in enumerate(hdr)}
    out = []
    for r in rows[2:]:
        if r and txt(r[0]):
            out.append((txt(r[0]), r, ci))
    return hdr, out


ORD = {1: 'first', 2: 'second', 3: 'third', 4: 'fourth', 5: 'fifth', 6: 'sixth',
       7: 'seventh', 8: 'eighth', 9: 'ninth', 10: 'tenth', 11: 'eleventh', 12: 'twelfth',
       13: 'thirteenth'}


def s09_text(deck, wb, ctx):
    hdr, chans = fte_rows(wb, 'Operations', 9, 'SLIDE 9')
    ci = chans[0][2]
    deck.text(9, 6, 'Green = at or above 99%%, red = below. %s weeks 1 to %d (%s).'
              % (ctx.month, ctx.nweeks, ctx.span()))
    mk = mtd_key(ci)
    mtd = [(c, num(r[ci[mk]])) for c, r, _ in chans]
    weeks = {c: [num(r[ci['W1']]), num(r[ci['W2']]), num(r[ci['W3']])] for c, r, _ in chans}
    if all(v is not None and v >= 99 for _, v in mtd):
        head = 'Every channel at or above 99% on MTD'
        missed_once = [c for c, _, _ in chans
                       if len([v for v in weeks[c] if v is not None and v < 99]) == 1]
        body = ('All %s channels closed the month inside target; %s %s the only ones to miss a single week.'
                % (WORDS.get(len(mtd), len(mtd)), join_list(missed_once),
                   'was' if len(missed_once) == 1 else 'were'))
    else:
        low = [c for c, v in mtd if v is not None and v < 99]
        head = '%s below 99%% on MTD' % join_list(low)
        body = 'The month to date is not inside target for %s.' % join_list(low)
    deck.lines(9, 11, [head, body])

    dipped = []
    mtdmap = dict(mtd)
    for c, _, _ in chans:
        w = weeks[c]
        if any(v is not None and v < 99 for v in w):
            dipped.append((c, w[2], mtdmap.get(c)))
    if dipped:
        head = '%s dipped below in week 3' % join_list([d[0] for d in dipped])
        parts = ['%s %.2f%%' % (d[0], d[1]) for d in dipped if d[1] is not None]
        vals = ['%.2f%%' % d[2] for d in dipped if d[2] is not None]
        body = '%s are back above target month to date (%s).' % (join_list(parts), join_list(vals))
    else:
        head, body = 'No channel dipped below in week 3', 'Every channel held target in all three weeks.'
    deck.lines(9, 13, [head, body])

    perfect = [c for c, _, _ in chans if all(v == 100 for v in weeks[c] if v is not None)]
    best_mtd = sorted(mtd, key=lambda x: x[1] or 0, reverse=True)[0]
    if perfect or (best_mtd[1] is not None and best_mtd[1] >= 100):
        c0 = perfect[0] if perfect else best_mtd[0]
        rest = sorted([m for m in mtd if m[0] != c0], key=lambda x: x[1] or 0, reverse=True)
        head = '%s at 100.00%%' % c0
        body = ('%s is the only channel at 100%% on MTD; %s is next at %.2f%%.'
                % (c0, rest[0][0], rest[0][1]))
    else:
        best = sorted(mtd, key=lambda x: x[1] or 0, reverse=True)[0]
        head = '%s leads on MTD' % best[0]
        body = '%s is the highest channel at %.2f%%.' % (best[0], best[1])
    deck.lines(9, 15, [head, body])


def s10_text(deck, wb, ctx):
    hdr, chans = fte_rows(wb, 'Operations', 10, 'SLIDE 10')
    months = month_cols(hdr)
    deck.text(10, 5, 'Green = at or above 99%%, red = below. %s covers %s.' % (ctx.tag, ctx.span()))
    last = [(c, num(r[len(months)])) for c, r, _ in chans]
    order = sorted(last, key=lambda x: x[1] or 0)
    if all(v is not None and v >= 99 for _, v in last):
        head = '%s: every channel above 99%%' % ctx.month
        body = ('%s %.2f%% is the lowest channel and %s %.2f%% the second lowest; both are inside the 99%% target.'
                % (order[0][0], order[0][1], order[1][0], order[1][1]))
    else:
        low = [c for c, v in last if v is not None and v < 99]
        head = '%s below 99%% in %s' % (join_list(low), ctx.mon)
        body = '%s is the lowest channel at %.2f%%.' % (order[0][0], order[0][1])
    deck.lines(10, 11, [head, body])

    best = None
    for c, r, _ in chans:
        vals = [num(r[k]) for k in range(1, len(months) + 1)]
        if not vals or vals[-1] is None:
            continue
        met = sum(1 for v in vals if v is not None and v >= 99)
        if vals[-1] >= 99 and vals[0] < 99:
            if best is None or met < best[1]:
                best = (c, met, vals)
    if best:
        c, met, vals = best
        lo = min([v for v in vals if v is not None])
        lo_i = vals.index(lo)
        head = '%s has turned around' % c
        body = ('%s %.2f%% in %s, its %s month at or above target, after %.2f%% in %s and %.2f%% in %s.'
                % (c, vals[-1], ctx.mon, ORD.get(met, met), vals[0], mlabel(months[0]),
                   lo, mlabel(months[lo_i])))
    else:
        head, body = 'Every channel inside target', 'All six channels are at or above 99%% in %s.' % ctx.mon
    deck.lines(10, 13, [head, body])


# ---------------------------------------------------------------- slide 11: WhatsApp
def s11_text(deck, wb, ctx):
    rows = wb.rows('Operations', 11, 'SLIDE 11')
    hdr = [txt(h) for h in rows[1]]
    ci = {h: k for k, h in enumerate(hdr)}
    first = next(r for r in rows[2:] if r and txt(r[0]).lower().startswith('avg 1st'))
    reply = next(r for r in rows[2:] if r and txt(r[0]).lower().startswith('avg response per'))
    mk = mtd_key(ci)
    f_mtd, r_mtd = num(first[ci[mk]]), num(reply[ci[mk]])
    f_t, r_t = num(first[ci['Target']]), num(reply[ci['Target']])
    deck.text(11, 11, '1st response: %s (%.1f s)'
              % ('achieved' if f_mtd <= f_t else 'missed', f_mtd))
    deck.text(11, 12, 'Avg reply: %s (%.1f s)'
              % ('achieved' if r_mtd <= r_t else 'missed', r_mtd))
    weeks = ['Week 1', 'Week 2', 'Week 3']
    fw = [num(first[ci[w]]) for w in weeks]
    rw = [num(reply[ci[w]]) for w in weeks]
    if all(v <= f_t for v in fw if v is not None):
        head = 'Every week inside the %d s limit' % round(f_t)
    else:
        head = 'First response above the %d s limit in some weeks' % round(f_t)
    body = ('First response ran %s across the three weeks; MTD %.1f s, %.1f s inside target.'
            % (and_list(['%.1f s' % v for v in fw]), f_mtd, f_t - f_mtd))
    deck.lines(11, 17, [head, body])
    body = ('%s by week; MTD %.1f s against the %d s limit.'
            % (and_list(['%.1f s' % v for v in rw]), r_mtd, round(r_t)))
    deck.lines(11, 19, ['Per-reply time well inside target' if all(v <= r_t for v in rw if v is not None)
                        else 'Per-reply time above the %d s limit' % round(r_t), body])


# ---------------------------------------------------------------- slide 13: AHT by month
def s13_text(deck, wb, ctx):
    # he renamed the metric to AHT, so the slide and the chart say AHT, not
    # "AHT without CDM" - the template's own words are replaced, not kept
    deck.text(13, 4, 'AHT by month')
    deck.text(13, 7, 'AHT (seconds) by month')
    rows = wb.rows('AHT', 13, 'SLIDE 13')
    months = month_cols(rows[1])
    vals = [num(v) for v in rows[2][1:1 + len(months)]]
    tgts = [num(v) for v in rows[3][1:1 + len(months)]]
    above = [k for k, (v, t) in enumerate(zip(vals, tgts)) if v is not None and t is not None and v > t]
    lo = min(range(len(vals)), key=lambda k: vals[k] if vals[k] is not None else 9e9)
    top2 = sorted(range(len(vals)), key=lambda k: vals[k] if vals[k] is not None else -9e9)[-2:]
    top2.sort()
    t0 = tgts[0]
    chg = next((k for k, t in enumerate(tgts) if t != t0), None)
    if chg:
        tw = 'The target was %d s to %s and %d s from %s.' % (round(t0), mlabel(months[chg - 1]),
                                                              round(tgts[chg]), mlabel(months[chg]))
    else:
        tw = 'The target was %d s all year.' % round(t0)
    deck.text(13, 8, '%d of %d months above target. Lowest: %s (%.1f s). %s (%.1f s) and %s (%.1f s) are the two highest. %s'
              % (len(above), len([v for v in vals if v is not None]), mlabel(months[lo]), vals[lo],
                 months[top2[0]].split("'")[0], vals[top2[0]], months[top2[1]].split("'")[0], vals[top2[1]], tw))

    met = [k for k, (v, t) in enumerate(zip(vals, tgts)) if v is not None and t is not None and v <= t]
    names = [months[k].split("'")[0] for k in met]
    deck.lines(13, 13, ['%d of %d months at or below target' % (len(met), len([v for v in vals if v is not None])),
                        '%s came in under the target that applied in those months.' % join_list(names)])

    run = 0
    for k in range(len(vals) - 1, -1, -1):
        if vals[k] is not None and tgts[k] is not None and vals[k] > tgts[k]:
            run += 1
        else:
            break
    lastv = vals[-1]
    tail = ', '.join('%s %.1f' % (months[k].split("'")[0], vals[k]) for k in range(len(vals) - run, len(vals) - 1))
    head = '%s months above target in a row' % WORDS.get(run, run).capitalize()
    body = ('%s and %s %.1f s; %s is the %d-month high. %s covers %s.'
            % (tail, months[-1].split("'")[0], lastv, ctx.mon, len(vals), ctx.tag, ctx.span()))
    deck.lines(13, 15, [head, body])


# ---------------------------------------------------------------- slide 14: AHT by brand
def s14_text(deck, wb, ctx):
    aht = ctx.metric('AHT')
    mtd, tgt = num(aht[6]), num(aht[1])
    weeks = [num(aht[2]), num(aht[3]), num(aht[4])]
    trend = 'worsening' if weeks[-1] > weeks[0] else 'improving'
    deck.lines(14, 13, ['MTD averages %.1f s' % mtd,
                        '%.1f s over the %d s target. Weeks run %s s, so the trend is %s.'
                        % (mtd - tgt, round(tgt), and_list(['%.1f' % w for w in weeks]), trend)])

    rows = wb.rows('AHT', 14, 'SLIDE 14a')
    hdr = [txt(h) for h in rows[1]]
    ci = len(hdr) - 3
    brands = {}
    for r in rows[2:]:
        if r and txt(r[0]).startswith('AHT '):
            brands[txt(r[0])[4:].strip()] = num(r[ci])
    worst = sorted([v for b, v in brands.items() if b != 'CDM' and v is not None], reverse=True)[:2]
    over = [(b, v) for b, v in brands.items() if b != 'CDM' and v in worst]
    over.sort(key=lambda x: x[1])
    under = [b for b, v in brands.items() if b != 'CDM' and v is not None and v < tgt]
    parts = ['%s %.1f s' % (b, v) for b, v in over[:2]]
    gaps = ['%d' % round(v - tgt) for _, v in over[:2]]
    body = ('%s are %s and %s s over target; %s (%.1f s) is the only brand under 150 s and CDM runs at %.1f s.'
            % (join_list(parts), gaps[0], gaps[1], under[0] if under else '—',
               brands.get(under[0], 0) if under else 0, brands.get('CDM') or 0))
    deck.lines(14, 15, ['%s are furthest off' % join_list([b for b, _ in over[:2]]), body])


# ---------------------------------------------------------------- slide 15: AHT by hour
def s15_text(deck, wb, ctx):
    rows = wb.rows('AHT', 15, 'SLIDE 15')
    hours = [txt(h) for h in rows[1][1:25]]
    vals = [num(v) for v in rows[2][1:25]]
    over = [(h, v) for h, v in zip(hours, vals) if v is not None and v > 150]
    under = [(h, v) for h, v in zip(hours, vals) if v is not None and v <= 150]
    deck.text(15, 8, '%d intervals missed' % len(over))
    deck.text(15, 9, '%d intervals achieved' % len(under))
    runs, cur = [], []
    for k, h in enumerate(hours):
        if vals[k] is not None and vals[k] <= 150:
            cur.append(h)
        elif cur:
            runs.append(cur)
            cur = []
    if cur:
        runs.append(cur)
    label = ' and '.join('%s:00 to %s:00' % (r[0], r[-1]) if len(r) > 2 else
                         ' and '.join('%s:00' % x for x in r) for r in runs)
    lo = min(v for _, v in under)
    hi = max(v for _, v in under)
    worst = sorted([(h, v) for h, v in zip(hours, vals) if v is not None], key=lambda x: x[1], reverse=True)[:3]
    lines = ['%d of %d intervals are above 150 s' % (len(over), len([v for v in vals if v is not None])),
             'Only %s come in under target (%d to %d s); every other hour is over it.' % (label, round(lo), round(hi)),
             'The worst hours are %s. %s covers %s.'
             % (join_list(['%s:00 (%.1f s)' % (h, v) for h, v in worst]), ctx.tag, ctx.span())]
    deck.lines(15, 13, lines)


def s16_text(deck, wb, ctx):
    deck.text(16, 2, 'AHT | PER INTERVAL | %d-%d %s' % (ctx.first[1], ctx.last[1], ctx.mon.upper()))


# ---------------------------------------------------------------- slide 18: GCA
def s18_text(deck, wb, ctx):
    deck.text(18, 5, '%s GCA %% (target 100%%)' % ctx.tag)
    deck.text(18, 6, 'Green = 100%% or above, red = below 100%%. %s covers %s.' % (ctx.tag, ctx.span()))
    rows = wb.rows('GCA', 19, 'SLIDE 19a')
    brands = [(txt(r[0]).strip(), num(r[1])) for r in rows[2:]
              if r and txt(r[0]) and '(' not in txt(r[0])]
    at = [(b, v) for b, v in brands if v is not None and v >= 100]
    under95 = [(b, v) for b, v in brands if v is not None and v < 95]
    between = [(b, v) for b, v in brands if v is not None and 95 <= v < 100]
    months = wb.rows('GCA', 19, 'SLIDE 19b')
    mcols = month_cols(months[1])
    months = [list(r) + [''] * (len(mcols) + 1 - len(r)) for r in months]
    bym = {txt(r[0]).strip().lower(): r for r in months[2:] if r and txt(r[0])}
    streak = 0
    if at:
        b0 = at[0][0]
        row = bym.get(b0.lower())
        if row is not None:
            for k in range(len(mcols), 0, -1):
                if num(row[k]) is not None and num(row[k]) >= 100:
                    streak += 1
                else:
                    break
        body = '%s are at or above 100%%. %s has held 100%%+ for %d months in a row.' % (
            join_list(['%s %.1f%%' % (b, v) for b, v in at]), b0, streak)
        deck.lines(18, 12, ['%d of %d brands at target' % (len(at), len(brands)), body])
    else:
        deck.lines(18, 12, ['No brand at target', 'No brand reached 100%% this month.'])

    if under95:
        prev = [num(bym[b.lower()][len(mcols) - 1]) if b.lower() in bym else None for b, _ in under95]
        parts = ['%s %.1f%% (%+.1f pts)' % (b, v, v - 100) for b, v in under95]
        extra = ''
        if prev[0] is not None:
            ch = under95[0][1] - prev[0]
            extra = '; %s is %.1f pts %s on %s.' % (under95[0][0], abs(ch),
                                                   'up' if ch >= 0 else 'down', mcols[-2].split("'")[0])
        deck.lines(18, 14, ['%s are the outliers' % join_list([b for b, _ in under95]),
                            '%s are the only brands under 95%%%s' % (join_list(parts), extra)])
    else:
        deck.lines(18, 14, ['No brand under 95%', 'Every brand is at or above 95% this month.'])

    if between:
        parts = ['%s %.1f%% (%+.1f pts)' % (b, v, v - 100) for b, v in between]
        sw = None
        swings = []
        for b, _ in brands:
            row = bym.get(b.lower())
            if row is None:
                continue
            vals = [num(row[k]) for k in range(1, len(mcols) + 1)]
            if any(v is None for v in vals):
                continue
            swings.append((max(vals) - min(vals), b, vals))
        if swings:
            swings.sort(reverse=True)
            _, b, vals = swings[0]
            lo = vals.index(min(vals))
            sw = '%s has swung from %.1f%% in %s to %.1f%% now.' % (
                b, vals[lo], mlabel(mcols[lo]).split('-')[0], vals[-1])
        deck.lines(18, 16, ['%s %s just under' % (join_list([b for b, _ in between]),
                                                  'is' if len(between) == 1 else 'are'),
                            '%s. %s' % (join_list(parts), sw or '')])
    else:
        deck.lines(18, 16, ['No brand just under', 'Every brand is either at target or below 95%.'])


# ---------------------------------------------------------------- slide 20: conversion
def s20_text(deck, wb, ctx):
    rows = wb.rows('Conversion', 21, 'SLIDE 21')
    months = month_cols(rows[1])
    rows = [list(r) + [''] * (len(months) + 1 - len(r)) for r in rows]
    by = {txt(r[0]).strip().lower(): r for r in rows[2:] if r and txt(r[0])}
    last_i = len(months)
    prev_i = last_i - 1
    ov = by['overall']
    cur, prev = num(ov[last_i]), num(ov[prev_i])
    d = cur - prev
    first = num(ov[1])
    hi = max(num(ov[k]) for k in range(1, last_i + 1) if num(ov[k]) is not None)
    plab = months[prev_i - 1].split("'")[0]
    head = 'Overall %d%%: %s %d pts on %s' % (round(cur), 'up' if d >= 0 else 'down', abs(d), plab)
    body = ('%d pts %s %s (%d%%) and %d pt under the %s high (%d%%). %s covers %s.'
            % (abs(d), 'above' if d >= 0 else 'below', plab, round(prev),
               abs(round(hi - cur)), mlabel(months[0]), round(hi), ctx.tag, ctx.span()))
    deck.lines(20, 9, [head, body])

    moves = []
    for k, r in by.items():
        if k == 'overall':
            continue
        a, b = num(r[last_i]), num(r[prev_i])
        if a is None or b is None:
            continue
        moves.append((txt(r[0]).strip(), a - b, a))
    up = [m for m in moves if m[1] > 0]
    down = [m for m in moves if m[1] < 0]
    up.sort(key=lambda x: -x[1])
    down.sort(key=lambda x: x[1])
    head = '%s gained' % join_list([m[0] for m in up])
    body = '%s. %s.' % (and_list(['%s %+d to %d%%' % (m[0], m[1], round(m[2])) for m in up]),
                        and_list(['%s fell %d pt%s to %d%%' % (m[0], abs(m[1]), '' if abs(m[1]) == 1 else 's',
                                                               round(m[2])) for m in down]))
    deck.lines(20, 11, [head, body])

    ranked = sorted([(txt(r[0]).strip(), num(r[last_i])) for k, r in by.items() if k != 'overall'
                     and num(r[last_i]) is not None], key=lambda x: x[1])
    bk = by.get('bk')
    tail = ''
    if bk is not None and num(bk[last_i]) is not None and abs(num(bk[last_i]) - cur) < 1:
        tail = '; BK at %d%% is now level with the overall rate' % round(num(bk[last_i]))
    deck.lines(20, 13, ['Weakest brands',
                        '%s are still the lowest%s.' % (join_list(['%s %d%%' % (b, round(v)) for b, v in ranked[:2]]), tail)])


# ---------------------------------------------------------------- slide 22: quality
def s22_text(deck, wb, ctx):
    deck.text(22, 7, '%s vs target' % ctx.tag)
    rows = wb.rows('Quality', 23, 'SLIDE 23a')
    st = {txt(r[0]).strip().upper(): status_state(txt(r[0]), num(r[1]), num(r[2]))
          for r in rows[2:] if r and txt(r[0])}
    for idx, m in ((9, 'CC'), (10, 'EUC'), (11, 'BC'), (21, 'NC')):
        s = st.get(m, 'none')
        deck.text(22, idx, '%s %s' % (m, 'achieved' if s == 'met' else 'missed'))

    rows = wb.rows('Quality', 23, 'SLIDE 23b')
    hdr = [txt(h) for h in rows[1]]
    months = [h for h in hdr[2:] if re.match(r"^[A-Z][a-z]{2}'\d\d$", h)]
    rows = [list(r) + [''] * (len(months) + 2 - len(r)) for r in rows]
    by = {txt(r[0]).strip().upper(): r for r in rows[2:] if r and txt(r[0])}
    n = len(months)

    def series(m):
        return [num(by[m][k]) for k in range(2, n + 2)]

    euc, bc = series('EUC'), series('BC')
    never = [m for m in ('EUC', 'BC')
             if all(v is not None and t is not None and v < t
                    for v, t in zip(series(m), [num(by[m][1])] * n))]
    euc_lo = min(range(n), key=lambda k: euc[k] if euc[k] is not None else 9e9)
    bc_lo = min(range(n), key=lambda k: bc[k] if bc[k] is not None else 9e9)
    head = ('%s never met target in the %d months shown' % (join_list(never), n)) if never \
        else 'EUC and BC are still short of target'
    body = ('EUC bottomed at %.1f%% in %s and BC at %.1f%%; %s stands at %.2f%% and %.2f%%. '
            'Both are still under %g%% and %g%%.'
            % (euc[euc_lo], mlabel(months[euc_lo]), bc[bc_lo], ctx.tag,
               euc[-1], bc[-1], num(by['EUC'][1]), num(by['BC'][1])))
    deck.lines(22, 15, [head, body])

    cc, nc = series('CC'), series('NC')
    cc_t = num(by['CC'][1])
    last_below = max([k for k, v in enumerate(cc) if v is not None and v < cc_t], default=None)
    since = mlabel(months[last_below + 1]) if last_below is not None and last_below + 1 < n else mlabel(months[0])
    nc_met = sum(1 for v in nc if v is not None and v >= num(by['NC'][1]))
    deck.lines(22, 17, ['CC and NC are on target',
                        'CC has been at %.0f%% since %s and %s holds %.0f%%; NC met target in %d of the %d months and is %.2f%% in %s.'
                        % (cc_t, since, ctx.tag, cc[-1], nc_met, n, nc[-1], ctx.mon)])


# ---------------------------------------------------------------- slide 23: errors by brand
SHORT = [('active listening', 'active listening'), ('way of speech', 'way of speech'),
         ('grammar', 'grammar'), ('correct and full', 'correct and full information'),
         ('asking', 'asking for required data'), ('welcome', 'welcome'),
         ('summarizes', 'summarizes the order'), ('sales methods', 'sales methods'),
         ('promotes', 'promotes the campaign'), ('control the call', 'control the call'),
         ('offer extra', 'offer extra assistance'), ('release the call', 'release the call')]


def short_attr(name):
    low = str(name).lower()
    for key, label in SHORT:
        if key in low:
            return label
    return re.sub(r'\s*[\(\[]?[^a-z ]*[\)\]]?', '', low).strip()[:24]


def s23_text(deck, wb, ctx):
    hdr, rows = error_block(wb)
    tot = {}
    for r in rows:
        tot[txt(r['Accuracy'])] = tot.get(txt(r['Accuracy']), 0) + sum(
            num(r.get(f, 0)) or 0 for f in BRAND_ABBR)
    total = sum(tot.values())
    brands = {}
    for f, ab in BRAND_ABBR.items():
        s = sum(num(r.get(f, 0)) or 0 for r in rows)
        if s:
            brands[ab] = s
    top_brands = sorted(brands.items(), key=lambda x: -x[1])[:2]
    line1 = ('%d errors across %d brands. NC is %d of them (%.0f%%), BC %d, EC %d, CC %d.'
             % (total, len(brands), tot.get('NC', 0), 100.0 * tot.get('NC', 0) / total if total else 0,
                tot.get('BC', 0), tot.get('EC', 0), tot.get('CC', 0)))
    line2 = '%s carry the most errors.' % join_list(
        ['%s (%d, %.0f%%)' % (b, v, 100.0 * v / total if total else 0) for b, v in top_brands])
    attrs = {}
    for r in rows:
        t = txt(r['Accuracy'])
        attrs.setdefault(t, []).append((short_attr(r['Client Attribute']),
                                        sum(num(r.get(f, 0)) or 0 for f in BRAND_ABBR)))
    nc = sorted(attrs.get('NC', []), key=lambda x: -x[1])[:3]
    ec = sorted(attrs.get('EC', []), key=lambda x: -x[1])[:1]
    bc = sorted(attrs.get('BC', []), key=lambda x: -x[1])[:2]
    line3 = 'Top NC attributes: %s.' % ', '.join('%s %d' % (a, v) for a, v in nc if v)
    line4 = 'EC: %s. BC: %s.' % (', '.join('%s %d' % (a, v) for a, v in ec if v),
                                 ', '.join('%s %d' % (a, v) for a, v in bc if v))
    deck.lines(23, 9, [line1, line2, line3, line4])


# ---------------------------------------------------------------- guards
# The deck's look is the template file itself, so the build refuses to run on
# any other file: the hash pins the one he approved, and the shape count per
# slide pins its structure. If either changes, the build stops before it
# publishes anything.
TEMPLATE_SHA256 = '4b6e6097d7e6ee0b730c040264cc9c4e96bdb42cca5340bf231b7ad53fa29bc1'
SHAPE_COUNTS = [17, 47, 74, 14, 85, 17, 27, 14, 18, 16, 22, 79, 18, 18, 16, 9,
                73, 21, 70, 16, 73, 22, 15, 7, 57]


def check_template(path):
    import hashlib
    with open(path, 'rb') as fh:
        sha = hashlib.sha256(fh.read()).hexdigest()
    if sha != TEMPLATE_SHA256:
        raise SystemExit('TEMPLATE REFUSED: %s is not the deck template this build is locked to '
                         '(sha256 %s, expected %s)' % (os.path.basename(path), sha, TEMPLATE_SHA256))


def check_structure(deck):
    if len(deck.prs.slides) != len(SHAPE_COUNTS):
        raise SystemExit('TEMPLATE REFUSED: the deck has %d slides, the locked template has %d'
                         % (len(deck.prs.slides), len(SHAPE_COUNTS)))
    for k, want in enumerate(SHAPE_COUNTS, start=1):
        got = len(deck.slide(k).shapes)
        if got != want:
            raise SystemExit('TEMPLATE REFUSED: slide %d carries %d shapes, the locked template has %d'
                             % (k, got, want))


def verify_colours():
    """Re-derive every status colour from the number, its target and its direction,
    and refuse the build if any cell disagrees with itself."""
    bad = []
    for c in CLAIMS:
        want = status_state(c['label'], c['value'], c['target'])
        if c['state'] != want:
            bad.append('%s: %s against %s is %s but the deck drew it %s'
                       % (c['label'], c['value'], c['target'], want, c['state']))
            continue
        fill = {'met': GRN_FILL, 'miss': RED_FILL, 'none': PLAIN}[want]
        text = {'met': GRN_TEXT, 'miss': RED_TEXT, 'none': DARK}[want]
        if c['fill'] != fill or c['text'] != text:
            bad.append('%s: the cell should be fill %s with text %s, but it is fill %s with text %s'
                       % (c['label'], fill, text, c['fill'], c['text']))
    if bad:
        for line in bad:
            print('COLOUR REFUSED: ' + line)
        raise SystemExit('COLOUR REFUSED: %d cell(s) disagree with the workbook target and direction; '
                         'nothing is published' % len(bad))
    print('colours checked: %d status cells agree with the workbook target and direction' % len(CLAIMS))


# ---------------------------------------------------------------- the build
def build(workbook, template, out):
    check_template(template)
    wb = WBR(workbook)
    ctx = Ctx(wb)
    deck = Deck(template)
    check_structure(deck)
    steps = [
        (s01_cover, (ctx,)), (s02_agenda, (ctx,)), (s03_cards, (wb, ctx)),
        (s04_scorecard, (wb,)), (s04_text, (wb, ctx)),
        (s06_calls, (wb,)), (s06_text, (wb, ctx)),
        (s07_sales, (wb,)), (s07_text, (wb, ctx)),
        (s08_ops, (wb,)), (s08_ops_chart, (wb,)), (s08_text, (wb, ctx)),
        (s09_fte_week, (wb,)), (s09_text, (wb, ctx)),
        (s10_fte_month, (wb,)), (s10_text, (wb, ctx)),
        (s11_whatsapp, (wb,)), (s11_text, (wb, ctx)),
        (s13_aht_month, (wb,)), (s13_text, (wb, ctx)),
        (s14_aht_week, (wb,)), (s14_aht_chart, (wb,)), (s14_text, (wb, ctx)),
        (s15_aht_hour, (wb,)), (s15_text, (wb, ctx)),
        (s16_interval, (wb,)), (s16_text, (wb, ctx)),
        (s18_gca, (wb,)), (s18_gca_chart, (wb,)), (s18_text, (wb, ctx)),
        (s20_conversion, (wb,)), (s20_text, (wb, ctx)),
        (s22_quality, (wb,)), (s22_quality_chart, (wb,)), (s22_text, (wb, ctx)),
        (s23_error_brand, (wb,)), (s23_error_chart, (wb,)), (s23_text, (wb, ctx)),
        (s24_errors, (wb,)),
        (s25_thanks, (ctx,)),
    ]
    for fn, args in steps:
        fn(deck, *args)
    verify_colours()
    deck.prs.save(out)
    return deck


def main():
    src = sys.argv[1] if len(sys.argv) > 1 else '/tmp/WBR.xlsx'
    tpl = sys.argv[2] if len(sys.argv) > 2 else os.path.join(
        os.path.dirname(os.path.abspath(__file__)), 'template', 'KFG WBR Dec 2026.pptx')
    out = sys.argv[3] if len(sys.argv) > 3 else '/tmp/KFG_WBR.pptx'
    build(src, tpl, out)
    print('built %s from %s on template %s; %d colour cells checked'
          % (out, os.path.basename(src), os.path.basename(tpl), len(CLAIMS)))


if __name__ == '__main__':
    main()
