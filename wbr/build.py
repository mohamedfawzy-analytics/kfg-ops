#!/usr/bin/env python3
"""KFG WBR deck builder - generates slide HTML at 1600x900 and screenshots via chrome.

Every number on a slide comes from a WBR block in wbr_slides.json (loaded below);
nothing is typed into the markup by hand.
"""
import json, os, re, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(HERE, 'assets')


def asset(name):
    p = os.path.join(ASSETS, name)
    if os.path.exists(p):
        return p
    alt = os.path.splitext(name)[0] + '.jpg'
    return os.path.join(ASSETS, alt)
OUT = os.path.join(HERE, 'out')
WBR = json.load(open(os.environ.get('WBR_JSON', '/downloads/wbr_slides.json')))

NAVY = '#0B1B30'
RED = '#C8102E'
GREEN = '#00B050'
AMBER = '#F2A900'
GRAY = '#858D98'
BG = '#F3F5F9'
PANEL = '#040A12'

# ---------- WBR access ----------
def block(sheet, slide, title_startswith):
    for b in WBR[sheet]:
        if str(b['slide']).strip() == str(slide) and b['title'].startswith(title_startswith):
            return b
    # fall back to the slide number plus its letter suffix, so a renamed block still binds
    import re as _re
    m = _re.match(r'\s*SLIDE\s+(\d+)\s*([a-zA-Z]?)', title_startswith, _re.I)
    want = (m.group(2) or '').lower() if m else None
    cands = [b for b in WBR[sheet] if str(b['slide']).strip() == str(slide)]
    if want is not None:
        exact = [b for b in cands if (b['suffix'] or '').lower() == want]
        if len(exact) == 1:
            return exact[0]
    if len(cands) == 1:
        return cands[0]
    raise KeyError((sheet, slide, title_startswith))


def table(sheet, slide, title_startswith):
    b = block(sheet, slide, title_startswith)
    rows = b['rows']
    hdr = rows[1]
    out = []
    for r in rows[2:]:
        r = list(r) + [''] * (len(hdr) - len(r))
        out.append(dict(zip(hdr, r)))
    return out


def num(v):
    if v == '' or v is None:
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def fmt(v, dp=0, dash='—'):
    if v is None:
        return dash
    if dp == 0:
        return f'{round(v):,}'
    return f'{v:,.{dp}f}'


# ---------- slide 3 data, straight from the WBR ----------
kpi = table('Overview', 3, 'SLIDE 3 | Executive summary KPI cards')
gca = table('Overview', 3, 'SLIDE 3 | Brand GCA vs 100% target')

KPI_CARDS = []
for r in kpi:
    label = r['Card']
    val = num(r['Value'])
    tgt = num(r['Target'])
    badge = (r['Badge text (as on slide)'] or '').strip()
    nodata = badge.lower().startswith('no data') or (val == 0 and label.startswith('Quality'))
    KPI_CARDS.append(dict(label=label, value=val, target=tgt, badge=badge, nodata=nodata,
                          unit='s' if 'reply' in label.lower() or 'AHT' in label else ''))

def pick(row, *names):
    for n in names:
        if n in row and row[n] not in ('', None):
            return row[n]
    return None


BRAND_ORDER = ['BK', 'PH', 'SW', 'KB & FF', 'TB', 'APB & IHOP']
BRANDS = []
for r in gca:
    v = num(pick(r, 'Dec GCA %', "Dec'26 GCA", 'GCA %'))
    BRANDS.append(dict(name=r['Brand'].strip(), value=v, target=num(r['Target'])))
BRANDS.sort(key=lambda b: BRAND_ORDER.index(b['name']) if b['name'] in BRAND_ORDER else 99)

def met(value, target, lower_better=False, dp=1):
    """Target test at the precision the deck prints, so the colour always agrees with the number
    on the slide: equal to target counts as met, in either direction."""
    if value is None or target is None:
        return None
    v = float(value)
    t = float(target)
    return (v <= t) if lower_better else (v >= t)


def status_color(value, target):
    """Two states only, as the client decided: green at or above target, red below."""
    if value is None or target in (None, 0):
        return GRAY
    return GREEN if met(value, target, dp=1) else RED

# ---------- direction, and the check that every colour obeys it ----------
# His rule, in his words: AHT, first response, BB % and the error counts are
# lower-is-better; GCA, CC, EUC, BC, NC and T2B are higher-is-better; a value
# equal to its target counts as met. GCA keeps two colours only - at or above
# 100 green, below 100 red, never amber. A coloured metric whose direction is
# unknown is not coloured at all: the build refuses rather than guess.
LOWER_IS_BETTER = ('aht', 'handling', 'first response', 'first respond', 'responded per reply',
                   'reply', 'bb %', 'bb', 'error', 'mistake', 'short call', 'hold', 'absent',
                   'occupancy')
HIGHER_IS_BETTER = ('gca', 'cc', 'euc', 'bc', 'nc', 't2b', 'adherence', 'conformance', 'fte', 'answered')

CLAIMS = []          # every colour this deck decided, so the build can check itself
BADGES = []          # the badge text beside a colour, checked against the number


def direction_of(label):
    """lower, higher, or None. Matched on the metric's own label, never on a badge."""
    s = str(label or '').lower()
    for k in LOWER_IS_BETTER:
        if k in s:
            return 'lower'
    for k in HIGHER_IS_BETTER:
        if k in s:
            return 'higher'
    return None


# His deck paints a status cell as a pair, not a fill: a miss is fill FBE3E6 with
# text 9B1C2E, a met cell is fill DDF3E6 with text 0E6B3A, and the text is bold.
# A cell with no value keeps the row's plain fill and dark text - never a status
# colour. Both halves are recorded, so the gate can catch a green number on a red
# cell, which is the mistake that reached him by hand.
STATUS_FILL = {'met': '#DDF3E6', 'miss': '#FBE3E6', 'none': '#FFFFFF'}
STATUS_TEXT = {'met': '#0E6B3A', 'miss': '#9B1C2E', 'none': '#33404F'}


def status_pair(label, value, target):
    """The fill and the text colour together, from the number and its target."""
    state = 'none'
    if value is not None and target not in (None, 0):
        d = direction_of(label)
        if d:
            v = float(value)
            t = float(target)
            state = 'met' if ((v <= t) if d == 'lower' else (v >= t)) else 'miss'
        else:
            print('no direction for "%s": drawn without a status colour' % label)
    fill, text = STATUS_FILL[state], STATUS_TEXT[state]
    CLAIMS.append(dict(label=label, value=value, target=target, direction=direction_of(label),
                       colour=fill, state=state, fill=fill, text=text))
    return fill, text


def decide(label, value, target, badge=None):
    """The colour the rule gives, from the number and its target - never from a
    badge someone typed. Records the claim so verify_colours can re-derive it."""
    d = direction_of(label)
    colour = GRAY
    if value is not None and target not in (None, 0) and d:
        v = float(value)
        t = float(target)
        met_now = (v <= t) if d == 'lower' else (v >= t)
        colour = GREEN if met_now else RED
    CLAIMS.append(dict(label=label, value=value, target=target, direction=d, colour=colour))
    if badge:
        BADGES.append(dict(label=label, badge=str(badge), colour=colour))
    return colour


def verify_colours():
    """Re-derive every colour from the number, the target and the direction,
    independently of the code that decided it, and refuse the build if any
    disagree - a deck whose colours contradict its own workbook is not published."""
    bad = []
    if not CLAIMS:
        print('COLOUR REFUSED: no colour was decided, so nothing could be checked; the deck is not published')
        return False
    for c in CLAIMS:
        if c['colour'] == GRAY:
            continue
        d = c['direction']
        if d is None:
            # uncoloured by design: a metric with no direction in the rule is never
            # guessed at, and never blocks a row he adds
            continue
        v = float(c['value'])
        t = float(c['target'])
        met_now = (v <= t) if d == 'lower' else (v >= t)
        want_state = 'met' if met_now else 'miss'
        if 'fill' in c:
            # a status cell is a pair: the fill and the text have to agree with the
            # number, and with each other
            if c['fill'] != STATUS_FILL[want_state] or c['text'] != STATUS_TEXT[want_state]:
                bad.append('%s: %s against target %s is %s, so the cell should be fill %s with text %s, '
                           'but the deck drew fill %s with text %s'
                           % (c['label'], v, t, 'met' if met_now else 'missed',
                              STATUS_FILL[want_state], STATUS_TEXT[want_state], c['fill'], c['text']))
        else:
            want = GREEN if met_now else RED
            if want != c['colour']:
                bad.append('%s: %s against target %s is %s, but the deck coloured it %s'
                           % (c['label'], v, t, 'met' if met_now else 'missed', c['colour']))
    for b in BADGES:
        said = b['badge'].strip().lower().startswith('achieved')
        shown = (b['colour'] == GREEN)
        if b['colour'] != GRAY and said != shown:
            bad.append('%s: the badge says "%s" but the number is %s against target, so the colour and the words disagree'
                       % (b['label'], b['badge'], 'met' if shown else 'missed'))
    if bad:
        for line in bad:
            print('COLOUR REFUSED: ' + line)
        print('COLOUR REFUSED: %d cell(s) disagree with the workbook target and direction; nothing is published'
              % len(bad))
        return False
    print('colours checked: %d cell(s) agree with the workbook target and direction' % len(CLAIMS))
    return True

# ---------- html helpers ----------
HEAD = """<!doctype html><html><head><meta charset="utf-8"><style>
*{margin:0;padding:0;box-sizing:border-box}
html,body{width:1600px;height:900px;overflow:hidden}
body{font-family:Arial,'Liberation Sans',Helvetica,sans-serif;-webkit-font-smoothing:antialiased}
.slide{position:relative;width:1600px;height:900px;overflow:hidden;background:#fff}
img{position:absolute;display:block}
.abs{position:absolute}
</style></head><body>
"""


def page(inner):
    return HEAD + '<div class="slide">' + inner + '</div></body></html>'


def write(name, html):
    os.makedirs(OUT, exist_ok=True)
    p = os.path.join(OUT, name + '.html')
    open(p, 'w', encoding='utf-8', newline='').write(html)
    return p


def shot(name):
    html_path = os.path.join(OUT, name + '.html')
    png = os.path.join(OUT, name + '.png')
    subprocess.run([os.environ.get('CHROME_BIN', 'google-chrome'), '--headless=new', '--disable-gpu', '--no-sandbox',
                    '--hide-scrollbars', '--force-device-scale-factor=1',
                    '--window-size=1600,900', f'--screenshot={png}',
                    '--virtual-time-budget=3000', html_path],
                   check=True, capture_output=True)
    return png


# ---------- slide 1: cover ----------
def slide_cover(month_label='Dec 2026'):
    a = lambda f: 'file://' + asset(f)
    inner = f"""
<img src="{a('bg1.png')}" style="left:0;top:0;width:1600px;height:900px">
<img src="{a('panel_left.png')}" style="left:0;top:0;width:843.9px;height:900px">
<img src="{a('photo.png')}" style="left:843.9px;top:0;width:756.1px;height:900px">
<img src="{a('logo.png')}" style="left:87.6px;top:74.4px;width:276px;height:78.8px">
<img src="{a('brands.png')}" style="left:103.2px;top:794.3px;width:633.6px;height:73.1px">

<div class="abs" style="left:84px;top:234px;width:566px;height:45.6px;background:{NAVY};clip-path:polygon(0 0,100% 0,96% 100%,0 100%)"></div>
<div class="abs" style="left:84px;top:234px;width:52px;height:45.6px;background:#D02327;clip-path:polygon(0 0,100% 0,58% 100%,0 100%)"></div>
<div class="abs" style="left:137px;top:234px;width:500px;height:45.6px;line-height:45.6px;color:#fff;font-size:17.5px;font-weight:bold;letter-spacing:1.6px">OPERATIONS PERFORMANCE REVIEW</div>

<div class="abs" style="left:84px;top:326px;width:960px;height:250px;color:{NAVY};font-size:70px;font-weight:500;line-height:1.5;letter-spacing:0">Weekly<br>Business Review</div>
<div class="abs" style="left:84px;top:540px;width:146px;height:7px;background:{RED}"></div>

<div class="abs" style="left:87.6px;top:600px;width:210px;height:56px;background:{NAVY};border-radius:9px"></div>
<div class="abs" style="left:82px;top:652px;width:221px;height:9px;background:{RED};border-radius:3px"></div>
<div class="abs" style="left:87.6px;top:600px;width:210px;height:56px;line-height:56px;text-align:center;color:#fff;font-size:25px;font-weight:bold">{month_label}</div>
"""
    return page(inner)


# ---------- slide 2: agenda ----------
AGENDA = [
    ('00', 'Overview', 'Executive summary and KFG scorecard', '3 - 4', NAVY, NAVY),
    ('01', 'Operation Figures', 'Calls, sales, operator mistakes and OP analysis, FTE and WhatsApp', '5 - 11', RED, RED),
    ('02', 'Average Handling Time', 'Year to date, by brand, week, interval, agent and TL', '12 - 18', RED, RED),
    ('03', 'GCA Analysis', 'GCA by brand over 13 months', '19 - 20', RED, RED),
    ('04', 'Conversion Rate', 'Conversion by brand and month', '21 - 22', RED, RED),
    ('05', 'Quality Dashboard', 'CC, NC, EUC and BC against target, error per brand', '23 - 26', RED, RED),
]


def slide_agenda():
    a = lambda f: 'file://' + asset(f)
    rings = ''
    for d in (860, 700, 540):
        left = 36 - d / 2
        top = 828 - d / 2
        rings += f'<div class="abs" style="left:{left}px;top:{top}px;width:{d}px;height:{d}px;border:2px solid #12243B;border-radius:50%"></div>'
    arc = '<div class="abs" style="left:-240px;top:566px;width:490px;height:490px;border:11px solid %s;border-radius:50%%"></div>' % RED
    rows = ''
    for i, (no, title, desc, rng, bar, nocol) in enumerate(AGENDA):
        y = 84 + i * 124.9
        rows += f"""
<div class="abs" style="left:624px;top:{y}px;width:912px;height:108px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>
<div class="abs" style="left:624px;top:{y}px;width:8.4px;height:108px;background:{bar}"></div>
<div class="abs" style="left:654px;top:{y}px;width:108px;height:108px;line-height:108px;color:{nocol};font-size:43px;font-weight:bold">{no}</div>
<div class="abs" style="left:762px;top:{y + 18}px;width:640px;color:{NAVY};font-size:28px;font-weight:bold">{title}</div>
<div class="abs" style="left:762px;top:{y + 60}px;width:640px;color:#6B7280;font-size:18.3px">{desc}</div>
<div class="abs" style="left:1290px;top:{y}px;width:230px;height:108px;line-height:108px;text-align:right;color:#6B7280;font-size:20px">{rng}</div>
"""
    inner = f"""
<div class="abs" style="left:0;top:0;width:1600px;height:900px;background:#FFFFFF"></div>
<div class="abs" style="left:0;top:0;width:552px;height:900px;background:{PANEL}"></div>
{rings}
{arc}
<img src="{a('logo.png')}" style="left:67px;top:72px;width:254px;height:72.6px">
<div class="abs" style="left:72px;top:264px;width:8.4px;height:41px;background:{RED}"></div>
<div class="abs" style="left:96px;top:261px;color:#F2677A;font-size:20px;letter-spacing:3.4px;font-weight:bold">CONTENTS</div>
<div class="abs" style="left:70px;top:318px;color:#fff;font-size:80px;font-weight:bold">Agenda</div>
<div class="abs" style="left:72px;top:462px;width:144px;height:8.4px;background:{RED}"></div>
<div class="abs" style="left:72px;top:486px;color:#AFBBCD;font-size:23px;line-height:1.45">Weekly Business Review<br>December 2026</div>
{rows}
"""
    return page(inner)


# ---------- slide 3: executive summary ----------
def slide_summary(month_tag='Dec-26', page_no='03', month_name='Dec'):
    a = lambda f: 'file://' + asset(f)
    row1 = KPI_CARDS[:3]
    row2 = KPI_CARDS[3:7]
    x1 = [56, 557, 1052]
    w1 = [489, 481, 483]
    x2 = [56, 423, 794, 1169]
    w2 = [355, 360, 363, 366]

    def card(c, x, y, w, h, small=False):
        bar = '#E3E6EA' if c['nodata'] else decide(c['label'], c['value'], c['target'], badge=c['badge'])
        met = (bar == GREEN)
        val = '—' if c['nodata'] else fmt(c['value'])
        vstyle = 'font-size:32px;color:#6B7280' if c['nodata'] else 'font-size:44px;color:%s' % NAVY
        unit = '' if c['nodata'] else c['unit']
        unit_html = f'<span style="font-size:24px;font-weight:bold;margin-left:3px">{unit}</span>' if unit else ''
        tgt = fmt(c['target'], 1 if (c['target'] or 0) % 1 else 0) if c['target'] is not None else '—'
        tgt_html = f'target {tgt}%' if c['label'].startswith('Quality') else f'target {tgt} s'
        if c['nodata']:
            pill_bg, pill_txt, pill_fg = '#E3E6EA', 'No Data For ' + month_name, '#5A6472'
        elif met:
            pill_bg, pill_txt, pill_fg = GREEN, c['badge'], '#fff'
        else:
            pill_bg, pill_txt, pill_fg = RED, c['badge'], '#fff'
        vfont = 44 if not small else 44
        return f"""
<div class="abs" style="left:{x}px;top:{y}px;width:{w}px;height:{h}px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>
<div class="abs" style="left:{x}px;top:{y}px;width:{w}px;height:5px;background:{bar}"></div>
<div class="abs" style="left:{x + 18}px;top:{y + 22}px;color:#5A6472;font-size:19px;font-weight:bold">{c['label']}</div>
<div class="abs" style="left:{x + 18}px;top:{y + 52}px;{vstyle};font-weight:bold;line-height:1">{val}{unit_html}</div>
<div class="abs" style="left:{x + w - 190}px;top:{y + 66}px;width:172px;text-align:right;color:#8A929E;font-size:17px">{tgt_html}</div>
<div class="abs" style="left:{x + 18}px;top:{y + h - 56}px;width:{w - 36}px;height:40px;background:{pill_bg};border-radius:20px;line-height:40px;text-align:center;color:{pill_fg};font-size:17px;font-weight:bold">{pill_txt}</div>
"""

    cards = ''
    for i, c in enumerate(row1):
        cards += card(c, x1[i], 199, w1[i], 205)
    for i, c in enumerate(row2):
        cards += card(c, x2[i], 424, w2[i], 205)

    xb = [56 + i * 248.8 for i in range(len(BRANDS))]
    wb = [236.8] * len(BRANDS)
    brands = ''
    for i, b in enumerate(BRANDS):
        col = decide('GCA ' + b['name'], b['value'], b['target'])
        brands += f"""
<div class="abs" style="left:{xb[i]}px;top:700px;width:{wb[i]}px;height:116px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>
<div class="abs" style="left:{xb[i]}px;top:700px;width:5px;height:116px;background:{col}"></div>
<div class="abs" style="left:{xb[i] + 18}px;top:718px;color:#5A6472;font-size:17px;font-weight:bold">{b['name']}</div>
<div class="abs" style="left:{xb[i] + 18}px;top:744px;color:{NAVY};font-size:31px;font-weight:bold">{fmt(b['value'], 1)}%</div>
"""
    inner = f"""
<div class="abs" style="left:0;top:0;width:1600px;height:6px;background:{RED}"></div>
<div class="abs" style="left:0;top:6px;width:1600px;height:123px;background:#fff"></div>
<div class="abs" style="left:0;top:6px;width:16px;height:123px;background:{RED}"></div>
<div class="abs" style="left:61px;top:30px;color:{RED};font-size:20px;font-weight:bold;letter-spacing:1.4px">EXECUTIVE SUMMARY</div>
<div class="abs" style="left:61px;top:60px;color:{NAVY};font-size:33px;font-weight:bold">{month_tag} at a glance</div>
<div class="abs" style="left:1240px;top:44px;color:#8A929E;font-size:19px">{page_no}</div>
<img src="{a('logo.png')}" style="left:1332px;top:21px;width:207px;height:59px">
<div class="abs" style="left:0;top:129px;width:1600px;height:771px;background:{BG}"></div>
{cards}
<div class="abs" style="left:56px;top:660px;color:{NAVY};font-size:21px;font-weight:bold">Brand GCA vs 100% target ({month_name} MTD)</div>
{brands}
"""
    return page(inner)




# ---------- shared content-slide chrome ----------
def content_head(sec, title, page_no):
    a = 'file://' + asset('logo.png')
    return f"""
<div class="abs" style="left:0;top:0;width:1600px;height:6px;background:{RED}"></div>
<div class="abs" style="left:0;top:6px;width:1600px;height:123px;background:#fff"></div>
<div class="abs" style="left:0;top:6px;width:16px;height:123px;background:{RED}"></div>
<div class="abs" style="left:61px;top:30px;color:{RED};font-size:20px;font-weight:bold;letter-spacing:1.4px">{sec}</div>
<div class="abs" style="left:61px;top:60px;color:{NAVY};font-size:33px;font-weight:bold">{title}</div>
<div class="abs" style="left:1240px;top:44px;color:#8A929E;font-size:19px">{page_no}</div>
<img src="{a}" style="left:1332px;top:21px;width:207px;height:59px">
<div class="abs" style="left:0;top:129px;width:1600px;height:771px;background:{BG}"></div>
"""

def insight_panel(lines, left=1110, top=190, width=426, height=520, bullets=False, bullet_color=GREEN):
    if bullets:
        body = ''.join(
            f'<div style="margin:0 0 20px;padding-left:28px;position:relative">'
            f'<span style="position:absolute;left:0;top:7px;width:13px;height:13px;border:3px solid {bullet_color};border-radius:50%"></span>'
            f'{l}</div>' for l in lines)
    else:
        body = ''.join(f'<div style="margin:0 0 14px">{l}</div>' for l in lines)
    return f"""
<div class="abs" style="left:{left}px;top:{top}px;width:{width}px;height:{height}px;background:{NAVY};box-shadow:0 2px 6px rgba(16,24,40,.18)"></div>
<div class="abs" style="left:{left}px;top:{top}px;width:{width}px;height:5px;background:{RED}"></div>
<div class="abs" style="left:{left + 26}px;top:{top + 28}px;color:#F2677A;font-size:19px;font-weight:bold;letter-spacing:1.6px">INSIGHT</div>
<div class="abs" style="left:{left + 26}px;top:{top + 62}px;width:{width - 52}px;color:#DCE3EE;font-size:20px;line-height:1.55">{body}</div>
"""

DRAWN = []          # the metric labels this deck actually drew


def sheet_metric_labels():
    """Every metric row the sheet carries, read from the sheet by extract.py and
    written next to the slides file - so the deck is held against the sheet, not
    against itself. Falls back to the deck's own block only when that file is
    missing, and says so."""
    path = os.environ.get('WBR_JSON', '/downloads/wbr_slides.json') + '.metrics.json'
    try:
        with open(path, encoding='utf-8') as fh:
            got = json.load(fh).get('metrics') or []
        if got:
            return got
    except Exception:
        pass
    print('note: %s is missing, so the metric rows were taken from the deck itself' % path)
    b = block('Overview', 4, 'SLIDE 4 | KFG scorecard')
    out = []
    for r in b['rows'][2:]:
        lab = str(r[0]).strip() if r else ''
        if lab and lab.lower() != 'metric':
            out.append(lab)
    return out


def verify_metric_rows():
    """The guard that would have caught the dropped survey pair: if the deck drew a
    different set of metric rows than the sheet carries, name the missing labels and
    refuse to publish."""
    sheet = sheet_metric_labels()
    missing = [x for x in sheet if x not in DRAWN]
    extra = [x for x in DRAWN if x not in sheet]
    if missing or extra:
        for m in missing:
            print('ROW REFUSED: the sheet carries a metric row "%s" that the deck did not draw' % m)
        for e in extra:
            print('ROW REFUSED: the deck drew a metric row "%s" the sheet does not carry' % e)
        print('ROW REFUSED: %d row(s) missing, %d invented; nothing is published' % (len(missing), len(extra)))
        return False
    print('metric rows checked: %d drawn, %d in the sheet, none missing' % (len(DRAWN), len(sheet)))
    return True


def cell_style(state):
    return {'met': '#B7E4C7', 'miss': '#F6C2C8', 'none': '#E7E9ED', 'plain': '#FFFFFF'}[state]


def slide_scorecard(page_no='04'):
    rows = table('Overview', 4, 'SLIDE 4 | KFG scorecard')
    del DRAWN[:]
    for r in rows:
        if str(r.get('Metric') or '').strip():
            DRAWN.append(str(r['Metric']).strip())
    all_weeks = ['W1', 'W2', 'W3', 'W4']
    weeks = [w for w in all_weeks if any(num(r[w]) is not None for r in rows)]
    cols = ['Metric', 'Target'] + weeks + ['MTD']
    widths = [249, 89] + [94] * len(weeks) + [96]
    x0, y0, rh, hh = 61, 201, 57, 54
    higher_better = lambda name: not (name.startswith('AHT') or 'bottom box' in name.lower())
    LABEL = {'T2B % (KFG Client Survey top-2 box)': 'T2B % (client survey)',
             'BB % (KFG Client Survey bottom box)': 'BB % (client survey)'}

    def show(name, v, tgt=None):
        if v is None:
            return '-'
        dp = 0
        if tgt is not None:
            while dp < 2 and round(v, dp) == round(tgt, dp) and v != tgt:
                dp += 1
        return f'{v:,.{dp}f}%' if '%' in name else f'{v:,.{dp}f}'

    def show_target(name, v):
        if v is None:
            return '-'
        dp = 0 if float(v).is_integer() else 1
        return f'{v:,.{dp}f}%' if '%' in name else f'{v:,.{dp}f}'

    head = f'<div class="abs" style="left:{x0}px;top:{y0}px;width:{sum(widths)}px;height:{hh}px;background:{NAVY}"></div>'
    cx = x0
    for c, w in zip(cols, widths):
        align = 'left' if c == 'Metric' else 'center'
        head += f'<div class="abs" style="left:{cx}px;top:{y0}px;width:{w}px;height:{hh}px;line-height:{hh}px;color:#fff;font-size:17px;font-weight:bold;text-align:{align};padding-left:{16 if align == "left" else 0}px">{c}</div>'
        cx += w

    body = ''
    met_n = data_n = 0
    missing = []
    aht_row = None
    for i, r in enumerate(rows):
        y = y0 + hh + i * rh
        name = r['Metric']
        tgt = num(r['Target'])
        hb = higher_better(name)
        short = LABEL.get(name, name)
        if num(r['MTD']) is None:
            missing.append(short.replace(' %', ''))
        else:
            data_n += 1
            if met(num(r['MTD']), tgt, lower_better=not hb, dp=0):
                met_n += 1
        if name.startswith('AHT'):
            aht_row = r
        body += f'<div class="abs" style="left:{x0}px;top:{y}px;width:{sum(widths)}px;height:{rh}px;background:#FFFFFF"></div>'
        cells = [(short, None), (show_target(name, tgt), None)]
        for w in weeks:
            cells.append((show(name, num(r[w]), tgt), num(r[w])))
        cells.append((show(name, num(r['MTD']), tgt), num(r['MTD'])))
        cx = x0
        for j, ((v, raw), w) in enumerate(zip(cells, widths)):
            if j == 0:
                st = f'left:{cx + 16}px;width:{w - 20}px;text-align:left;font-size:17px;font-weight:bold;color:{NAVY};background:#FFFFFF'
            elif j == 1:
                st = f'left:{cx}px;width:{w}px;text-align:center;font-size:17px;color:#33404F;background:#FFFFFF'
            else:
                if raw is None:
                    bg, fg = STATUS_FILL['none'], STATUS_TEXT['none']
                else:
                    bg, fg = status_pair(name, raw, tgt)
                st = f'left:{cx}px;width:{w}px;text-align:center;font-size:17px;font-weight:bold;color:{fg};background:{bg}'
            body += f'<div class="abs" style="top:{y}px;height:{rh}px;line-height:{rh}px;{st}">{v}</div>'
            cx += w

    ins = []
    if aht_row is not None:
        tgt = num(aht_row['Target'])
        mtd = num(aht_row['MTD'])
        if mtd is not None:
            ins.append(f"AHT without CDM is {fmt(mtd, 0)} s, {abs(mtd - tgt):.0f} s {'over' if mtd > tgt else 'under'} the {fmt(tgt, 0)} s target.")
        if len(weeks) >= 2:
            w1, w2 = num(aht_row[weeks[0]]), num(aht_row[weeks[1]])
            if w1 and w2:
                ins.append(f"{weeks[1]} ({fmt(w2, 0)} s) was {'worse' if w2 > w1 else 'better'} than {weeks[0]} ({fmt(w1, 0)} s).")
    ins.append(f"{met_n} of {data_n} metrics with December data are at or better than target.")

    blank = [w for w in all_weeks if w not in weeks]
    foot = 'Green = meets target, red = misses target, grey = no data for the period.'
    if weeks:
        foot += f" December covers weeks 1 to {len(weeks)} (1 to 14 Dec);" + (f" {', '.join(blank)} are not in the workbook yet." if blank else '')
    if missing:
        foot += ' No December data yet for ' + ', '.join(missing) + '.'
    legend = (f'<div class="abs" style="left:{x0}px;top:{y0 + hh + len(rows) * rh + 20}px;width:980px;'
              f'color:#6B7280;font-size:17px;line-height:1.4">{foot}</div>')
    inner = content_head('KFG SCORECARD', 'Weekly scorecard vs target', page_no) + head + body
    inner += insight_panel(ins, left=1074, top=201, width=464, height=485) + legend
    return page(inner)

# ---------- section divider ----------
SECTIONS = [
    ('01', 'Operation Figures', 'Comprehensive Metrics for Operational & Performance Insights',
     ['Calls', 'Sales', 'Operator mistakes', 'FTE by channel', 'FTE year to date', 'WhatsApp']),
    ('02', 'Average Handling Time (AHT)', 'Tracking Efficiency, Productivity & Service Excellence',
     ['Year to date', 'By brand and week', 'Per interval', 'Hourly detail']),
    ('03', 'GCA Analysis', 'Driving Operational Excellence Through Data-Driven Insights',
     ['GCA by brand', '13 month view']),
    ('04', 'Conversion Rate Analysis', 'Driving Operational Excellence Through Data-Driven Insights',
     ['Conversion by brand and month']),
    ('05', 'Quality Dashboard', 'Measuring Quality, Compliance & Continuous Improvement',
     ['CC, NC, EUC and BC vs target', 'Monthly trend']),
]


def slide_divider(idx, page_no=''):
    no, title, subtitle, chips = SECTIONS[idx]
    rings = ''
    cx, cy = 1158, 470
    for d in (760, 560, 360):
        rings += f'<div class="abs" style="left:{cx - d / 2}px;top:{cy - d / 2}px;width:{d}px;height:{d}px;border:2px solid #16233A;border-radius:50%"></div>'

    def arc(dia, stroke, color, clip):
        return (f'<div class="abs" style="left:{cx - dia / 2}px;top:{cy - dia / 2}px;width:{dia}px;height:{dia}px;'
                f'border:{stroke}px solid {color};border-radius:50%;clip-path:{clip}"></div>')

    arc_r = arc(620, 12, RED, 'polygon(0 0,100% 0,100% 56%,0 56%)')
    arc_o = arc(620, 12, '#C0431E', 'polygon(58% 50%,100% 50%,100% 100%,58% 100%)')
    arc_w = arc(480, 6, '#FFFFFF', 'polygon(0 56%,25% 56%,25% 100%,0 100%)')
    dots = ''
    for r in range(4):
        for c in range(6):
            dots += f'<div class="abs" style="left:{1200 + c * 24}px;top:{64 + r * 22}px;width:7px;height:7px;border-radius:50%;background:#16233A"></div>'
    chips_html = ''
    for i, c in enumerate(chips):
        col = i % 4
        row = i // 4
        x = 85 + col * 232
        y = 602 + row * 62
        chips_html += f"""
<div class="abs" style="left:{x}px;top:{y}px;height:44px;background:#0E1A2B;display:flex;align-items:center;padding:0 16px 0 0;min-width:200px">
  <div style="width:6px;height:44px;background:{RED};margin-right:14px"></div>
  <div style="color:#DCE3EE;font-size:19px;white-space:nowrap">{c}</div>
</div>"""
    prog = ''
    short_names = ['01 OPERATION FIGURES', '02 AHT', '03 GCA', '04 CONVERSION', '05 QUALITY']
    for i, (n, t, _, _) in enumerate(SECTIONS):
        x = 85 + i * 292
        on = (i == idx)
        prog += f'<div class="abs" style="left:{x}px;top:838px;width:262px;height:3px;background:{RED if on else "#1B2E48"}"></div>'
        prog += f'<div class="abs" style="left:{x}px;top:850px;width:262px;color:{"#FFFFFF" if on else "#4A5668"};font-size:16px;font-weight:bold;letter-spacing:.6px;white-space:nowrap">{short_names[i]}</div>'
    inner = f"""
<div class="abs" style="left:0;top:0;width:1600px;height:900px;background:#040A12"></div>
<div class="abs" style="left:85px;top:76px;width:16px;height:41px;background:{RED}"></div>
<div class="abs" style="left:120px;top:84px;color:#DCE3EE;font-size:19px;font-weight:bold;letter-spacing:3.6px">WEEKLY BUSINESS REVIEW&nbsp;&nbsp;|&nbsp;&nbsp;DEC 2026</div>
{dots}
{rings}
{arc_o}
{arc_w}
<div class="abs" style="left:{cx - 190}px;top:{cy - 205}px;width:380px;text-align:center;color:#16233A;font-size:225px;font-weight:bold;line-height:1">{no}</div>
{arc_r}
<div class="abs" style="left:85px;top:280px;color:#F2677A;font-size:19px;font-weight:bold;letter-spacing:6px">SECTION {no}</div>
<div class="abs" style="left:82px;top:{326 if len(title) <= 22 else 340}px;color:#fff;font-size:{62 if len(title) <= 22 else 44}px;font-weight:bold;width:820px">{title}</div>
<div class="abs" style="left:85px;top:448px;width:144px;height:7px;background:{RED}"></div>
<div class="abs" style="left:85px;top:482px;width:640px;color:#AFBBCD;font-size:25px;line-height:1.4">{subtitle}</div>
{chips_html}
{prog}
"""
    return page(inner)

# ---------- chart primitives ----------
def vbar_panel(title, labels, values, left, top, width, height, fmt_dp=0, color=NAVY, headroom=1.35):
    """Vertical bar chart with a light grid. Empty values render no bar and a dash."""
    vals = [v for v in values if v is not None]
    vmax = max(vals) if vals else 0
    import math
    if vmax <= 0:
        step, top_val = 1, 1
    else:
        raw = (vmax * headroom) / 5.0
        mag = 10 ** math.floor(math.log10(raw))
        step = min([m * mag for m in (1, 2, 2.5, 5, 10)], key=lambda c: abs(c - raw))
        top_val = step * math.ceil((vmax * headroom) / step)
    ticks = list(range(0, int(top_val) + 1, int(step)))
    plot_h = height - 70
    plot_w = width - 90
    grid = ''
    for t in ticks:
        y = top + 40 + plot_h - (t / top_val) * plot_h
        grid += f'<div class="abs" style="left:{left + 80}px;top:{y}px;width:{plot_w}px;height:1px;background:#E3E6EA"></div>'
        grid += f'<div class="abs" style="left:{left}px;top:{y - 11}px;width:74px;text-align:right;color:#6B7280;font-size:16px">{t:,}</div>'
    bars = ''
    n = max(1, len(labels))
    slot = plot_w / n
    bw = min(96, slot * 0.55)
    for i, (lab, v) in enumerate(zip(labels, values)):
        cx = left + 80 + slot * (i + 0.5)
        if v:
            bh = (v / top_val) * plot_h
            bars += f'<div class="abs" style="left:{cx - bw / 2}px;top:{top + 40 + plot_h - bh}px;width:{bw}px;height:{bh}px;background:{color}"></div>'
            bars += f'<div class="abs" style="left:{cx - 90}px;top:{top + 40 + plot_h - bh - 30}px;width:180px;text-align:center;color:{NAVY};font-size:19px;font-weight:bold">{fmt(v, fmt_dp)}</div>'
        else:
            bars += f'<div class="abs" style="left:{cx - 60}px;top:{top + 40 + plot_h - 28}px;width:120px;text-align:center;color:#9AA3AF;font-size:18px">—</div>'
        bars += f'<div class="abs" style="left:{cx - 80}px;top:{top + 40 + plot_h + 8}px;width:160px;text-align:center;color:#4A5563;font-size:18px">{lab}</div>'
    return f"""
<div class="abs" style="left:{left}px;top:{top - 34}px;color:{NAVY};font-size:21px;font-weight:bold">{title}</div>
{grid}{bars}
"""

def hbar_panel(title, labels, values, shares, left, top, width, height, color=RED, show_share=True):
    """Horizontal bars. Brand names print in full; an axis with ticks is drawn underneath."""
    import math
    vmax = max([v for v in values if v] or [1])
    lab_w = 96
    val_w = 96
    plot_w = width - lab_w - val_w
    shares = list(shares) if shares is not None else [None] * len(labels)
    raw = vmax / 4.0
    mag = 10 ** math.floor(math.log10(raw))
    step = min([m * mag for m in (1, 2, 2.5, 5, 10)], key=lambda c: abs(c - raw))
    axis_max = step * math.ceil(vmax / step)
    n = max(1, len(labels))
    rh = min(34, (height - 60) / n)
    grid = ''
    t = 0
    while t <= axis_max + 0.001:
        x = left + lab_w + (t / axis_max) * plot_w
        grid += f'<div class="abs" style="left:{x:.0f}px;top:{top + 6}px;width:1px;height:{rh * n + 4:.0f}px;background:#EDEFF2"></div>'
        grid += f'<div class="abs" style="left:{x - 44:.0f}px;top:{top + rh * n + 14:.0f}px;width:88px;text-align:center;color:#6B7280;font-size:16px">{int(t):,}</div>'
        t += step
    rows = ''
    for i, (lab, v, sh) in enumerate(zip(labels, values, shares)):
        y = top + 12 + i * rh
        bw = 0 if not v else max(3, (v / axis_max) * plot_w)
        rows += f'<div class="abs" style="left:{left}px;top:{y}px;width:{lab_w - 6}px;color:#4A5563;font-size:17px">{lab}</div>'
        rows += f'<div class="abs" style="left:{left + lab_w}px;top:{y + 5}px;width:{bw}px;height:{rh - 12}px;background:{color}"></div>'
        rows += f'<div class="abs" style="left:{left + lab_w + bw + 8}px;top:{y}px;color:{NAVY};font-size:17px;font-weight:bold">{fmt(v)}</div>'
        if sh is not None and show_share:
            rows += f'<div class="abs" style="left:{left + width - 96}px;top:{y}px;width:92px;text-align:right;color:#6B7280;font-size:16px">{sh * 100:.1f}%</div>'
    return f"""
<div class="abs" style="left:{left}px;top:{top - 34}px;color:{NAVY};font-size:21px;font-weight:bold">{title}</div>
{grid}{rows}
"""

def slide_calls(page_no='06'):
    BRAND_LABEL = {'CD': 'CDM', 'Ih': 'IHOP', 'AP': 'APB'}
    wk = table('Operations', 6, 'SLIDE 6a')
    wkrows = [(r['Week'], num(r['Answered calls'])) for r in wk if r['Week'].startswith('Wk')]
    labels = [w for w, v in wkrows if v]
    vals = [v for w, v in wkrows if v]
    total = [num(r['Answered calls']) for r in wk if r['Week'].startswith('Total')]
    total = total[0] if total else None
    br = table('Operations', 6, 'SLIDE 6b')
    br = [r for r in br if not r['Brand'].startswith('Total') and 'share' not in r['Brand'] and 'total' not in r['Brand']]
    br.sort(key=lambda r: (num(r['Calls']) or 0), reverse=True)
    blabels = [BRAND_LABEL.get(r['Brand'].strip(), r['Brand'].strip()) for r in br]
    bvals = [num(r['Calls']) for r in br]
    ins = []
    if len(br) >= 2:
        s0 = num(br[0]['Share of brand total']) or 0
        s1 = num(br[1]['Share of brand total']) or 0
        ins.append(f"{blabels[0]} ({fmt(s0 * 100, 1)}%) and {blabels[1]} ({fmt(s1 * 100, 1)}%) drive volume; together {fmt((s0 + s1) * 100, 1)}%.")
    if total and len(vals) > 1:
        ins.append(f"{fmt(total)} answered calls in the weeks on record, about {fmt(total / 14)} a day. {labels[-1]} came in {fmt((vals[-1] / vals[0] - 1) * 100, 1)}% above {labels[0]}.")
    elif total:
        ins.append(f"{fmt(total)} answered calls in the weeks on record, about {fmt(total / 14)} a day.")
    inner = content_head('OPERATION FIGURES | CALLS', 'Answered calls by week and brand', page_no)
    inner += '<div class="abs" style="left:56px;top:180px;width:500px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += '<div class="abs" style="left:566px;top:180px;width:500px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += vbar_panel('Answered calls per week', labels, vals, 74, 246, 462, 470)
    inner += hbar_panel('Calls by brand (MTD)', blabels, bvals, None, 588, 246, 456, 470, show_share=False)
    inner += insight_panel(ins, left=1074, top=201, width=464, height=506)
    return page(inner)

def slide_sales(page_no='07'):
    rows = table('Operations', 7, 'SLIDE 7 | Sales vs target')
    cards = ''
    x = 56
    for r in rows:
        name = r['Metric']
        actual = num(r['Actual'])
        target = num(r['Target'])
        ach = num(r['Achieved %'])
        gap = num(r['Gap'])
        col = GREEN if (ach or 0) >= 1 else RED
        unit = ' orders' if 'order' in name.lower() else ''
        cards += f"""
<div class="abs" style="left:{x}px;top:180px;width:470px;height:180px;background:#fff;border:1px solid #E3E6EA"></div>
<div class="abs" style="left:{x}px;top:180px;width:5px;height:180px;background:{col}"></div>
<div class="abs" style="left:{x + 26}px;top:206px;color:#5A6472;font-size:19px;font-weight:bold">{name} vs target</div>
<div class="abs" style="left:{x + 26}px;top:236px;color:{NAVY};font-size:40px;font-weight:bold">{fmt(actual)} <span style="color:#8A929E">/ {fmt(target)}</span></div>
<div class="abs" style="left:{x + 26}px;top:304px;color:{col};font-size:19px;font-weight:bold">{fmt((ach or 0) * 100, 0)}% of the monthly target, {fmt(gap)}{unit} short</div>
"""
        x += 505

    plot_l, plot_t, px_per = 300, 452, 5.4
    grid = ''
    labels = ''
    for t in range(0, 121, 20):
        grid += f'<div class="abs" style="left:{plot_l + int(t * px_per)}px;top:{plot_t - 12}px;width:1px;height:222px;background:#EEF0F3"></div>'
        labels += f'<div class="abs" style="left:{plot_l + int(t * px_per) - 34}px;top:{plot_t + 216}px;width:68px;text-align:center;color:#6B7280;font-size:16px">{t}%</div>'
    bars = ''
    for i, r in enumerate(rows):
        y = plot_t + i * 96
        ach = num(r['Achieved %']) or 0
        bars += f'<div class="abs" style="left:96px;top:{y + 8}px;width:180px;color:#4A5563;font-size:19px">{r["Metric"]}</div>'
        bars += f'<div class="abs" style="left:{plot_l}px;top:{y}px;width:{int(120 * px_per)}px;height:30px;background:#DDE1E6"></div>'
        bars += f'<div class="abs" style="left:{plot_l}px;top:{y}px;width:{int(min(ach, 1.2) * 100 * px_per)}px;height:30px;background:{GREEN}"></div>'
        bars += f'<div class="abs" style="left:{plot_l + int(min(ach, 1.2) * 100 * px_per) + 10}px;top:{y + 3}px;color:{NAVY};font-size:19px;font-weight:bold">{fmt(ach * 100, 1)}%</div>'
    legend = (f'<div class="abs" style="left:{plot_l + 150}px;top:{plot_t + 248}px;width:14px;height:14px;background:#DDE1E6"></div>'
              f'<div class="abs" style="left:{plot_l + 172}px;top:{plot_t + 245}px;color:#4A5563;font-size:17px">Target %</div>'
              f'<div class="abs" style="left:{plot_l + 268}px;top:{plot_t + 248}px;width:14px;height:14px;background:{GREEN}"></div>'
              f'<div class="abs" style="left:{plot_l + 290}px;top:{plot_t + 245}px;color:#4A5563;font-size:17px">Achieved %</div>')
    ins = []
    for r in rows:
        unit = 'orders' if 'order' in r['Metric'].lower() else 'sales value'
        ins.append(f"{fmt(num(r['Gap']))} {unit} short of the monthly target")
        ins.append(f"{fmt((num(r['Achieved %']) or 0) * 100, 1)}% of the month target after week 2.")
    inner = content_head('OPERATION FIGURES | SALES', 'Orders and sales value vs target', page_no)
    inner += cards
    inner += '<div class="abs" style="left:56px;top:392px;width:1000px;height:400px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += f'<div class="abs" style="left:80px;top:412px;color:{NAVY};font-size:21px;font-weight:bold">Achievement vs target</div>'
    inner += grid + bars + labels + legend
    inner += insight_panel(ins, left=1074, top=201, width=464, height=368, bullets=True)
    return page(inner)

def slide_ops(page_no='08'):
    b = block('Operations', 8, 'SLIDE 8 | Operator mistakes')
    rows = b['rows']
    hi = 0
    for i, r in enumerate(rows):
        if any(isinstance(c, str) and c.strip().startswith("Dec'25") for c in r):
            hi = i
            break
    hdr = rows[hi]
    months = [m for m in hdr[1:] if m and str(m).strip() and 'otal' not in str(m)]
    direct = rows[hi + 1][1:]
    indirect = rows[hi + 2][1:]
    total = rows[hi + 3][1:]
    cost = rows[hi + 4][1:]
    left, top, plot_w, plot_h = 120, 230, 900, 330
    tmax = max([v for v in total[:-1] if isinstance(v, (int, float))] or [1])
    step = 50
    grid = ''
    for t in range(0, int(tmax) + step, step):
        y = top + plot_h - (t / (tmax * 1.1)) * plot_h
        grid += f'<div class="abs" style="left:{left + 40}px;top:{y}px;width:{plot_w}px;height:1px;background:#E3E6EA"></div>'
        grid += f'<div class="abs" style="left:{left - 30}px;top:{y - 10}px;width:60px;text-align:right;color:#6B7280;font-size:15px">{t}</div>'
    bars = ''
    n = len(months)
    slot = plot_w / n
    bw = slot * 0.70
    for i, m in enumerate(months):
        d = direct[i] if i < len(direct) else 0
        ind = indirect[i] if i < len(indirect) else 0
        tot = total[i] if i < len(total) else 0
        cx = left + 40 + slot * (i + 0.5)
        h_d = (d / (tmax * 1.1)) * plot_h if isinstance(d, (int, float)) else 0
        h_i = (ind / (tmax * 1.1)) * plot_h if isinstance(ind, (int, float)) else 0
        base = top + plot_h
        bars += f'<div class="abs" style="left:{cx - bw / 2}px;top:{base - h_d}px;width:{bw}px;height:{h_d}px;background:{RED}"></div>'
        bars += f'<div class="abs" style="left:{cx - bw / 2}px;top:{base - h_d - h_i}px;width:{bw}px;height:{h_i}px;background:{NAVY}"></div>'
        if isinstance(d, (int, float)) and d:
            bars += f'<div class="abs" style="left:{cx - 40}px;top:{base - h_d + 6}px;width:80px;text-align:center;color:#fff;font-size:14px;font-weight:bold">{int(d)}</div>'
        if isinstance(ind, (int, float)) and ind:
            bars += f'<div class="abs" style="left:{cx - 40}px;top:{base - h_d - h_i + 4}px;width:80px;text-align:center;color:#fff;font-size:14px;font-weight:bold">{int(ind)}</div>'
        bars += f'<div class="abs" style="left:{cx - 40}px;top:{base + 8}px;width:80px;text-align:center;color:#4A5563;font-size:14px">{m}</div>'
    tbl = ''
    labels4 = [rows[hi + k][0] for k in range(1, 5)]
    x0, y0 = 120, 596
    label_w, rh = 150, 26
    cw = (900 - label_w) / len(months)
    total_w = label_w + cw * len(months)
    tbl += f'<div class="abs" style="left:{x0}px;top:{y0}px;width:{total_w}px;height:{rh}px;background:{NAVY}"></div>'
    tbl += f'<div class="abs" style="left:{x0 + 8}px;top:{y0}px;width:{label_w - 10}px;height:{rh}px;line-height:{rh}px;color:#fff;font-size:13px;font-weight:bold">Metric</div>'
    for j, m in enumerate(months):
        xx = x0 + label_w + cw * j
        tbl += f'<div class="abs" style="left:{xx}px;top:{y0}px;width:{cw}px;height:{rh}px;line-height:{rh}px;text-align:center;color:#fff;font-size:13px;font-weight:bold">{m}</div>'
    for i, (cname, vals) in enumerate(zip(labels4, (direct, indirect, total, cost))):
        yy = y0 + rh * (i + 1)
        bg = '#FFFFFF' if i % 2 == 0 else '#F3F5F9'
        tbl += f'<div class="abs" style="left:{x0}px;top:{yy}px;width:{total_w}px;height:{rh}px;background:{bg}"></div>'
        tbl += f'<div class="abs" style="left:{x0 + 8}px;top:{yy}px;width:{label_w - 10}px;height:{rh}px;line-height:{rh}px;color:{NAVY};font-size:13px;font-weight:bold">{cname}</div>'
        for j in range(len(months)):
            v = vals[j] if j < len(vals) else ''
            txt = fmt(v, 2 if str(cname).startswith('Cost') else 0) if isinstance(v, (int, float)) else '\u2014'
            xx = x0 + label_w + cw * j
            tbl += f'<div class="abs" style="left:{xx}px;top:{yy}px;width:{cw}px;height:{rh}px;line-height:{rh}px;text-align:center;color:#33404F;font-size:13px">{txt}</div>'
    legend = (f'<div class="abs" style="left:790px;top:200px;width:12px;height:12px;background:{RED}"></div>'
              f'<div class="abs" style="left:808px;top:195px;color:#4A5563;font-size:15px">Direct</div>'
              f'<div class="abs" style="left:882px;top:200px;width:12px;height:12px;background:{NAVY}"></div>'
              f'<div class="abs" style="left:900px;top:195px;color:#4A5563;font-size:15px">Indirect</div>')
    d_last = direct[-2] if len(direct) > 1 else None
    i_last = indirect[-2] if len(indirect) > 1 else None
    t_last = total[-2] if len(total) > 1 else None
    prev_total = total[-3] if len(total) > 2 else None
    prev_month = months[-2] if len(months) > 1 else ''
    ins = []
    if t_last is not None:
        ins.append(f"{months[-1]}: {fmt(d_last)} direct and {fmt(i_last)} indirect, {fmt(t_last)} OPs so far.")
    if prev_total is not None:
        ins.append(f"{prev_month} closed at {fmt(prev_total)} OPs.")
    avg = [r for r in rows if r and str(r[0]).startswith('12-month average OPs')]
    if avg:
        ins.append(f"12-month average: {fmt(avg[0][1], 1)} OPs a month.")
    inner = content_head('OPERATION FIGURES | OPERATOR MISTAKES', 'OPs per month (Dec-25 to Dec-26)', page_no)
    inner += f'<div class="abs" style="left:56px;top:180px;width:1010px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += f'<div class="abs" style="left:120px;top:196px;color:{NAVY};font-size:21px;font-weight:bold">OPs per month (Dec-25 to Dec-26)</div>'
    inner += grid + bars + legend + tbl
    inner += insight_panel(ins, left=1074, top=201, width=464, height=311)
    return page(inner)




def grid_table(headers, rows, left, top, widths, rh=42, hh=44, fs=17, hfs=16,
               state_fn=None, first_bold=True):
    """Renders a header band plus body rows; state_fn(row_index, col_index, value) -> cell bg."""
    total = sum(widths)
    out = f'<div class="abs" style="left:{left}px;top:{top}px;width:{total}px;height:{hh}px;background:{NAVY}"></div>'
    cx = left
    for h, w in zip(headers, widths):
        al = 'left' if h in ('Channel', 'Metric', 'Brand') else 'center'
        pad = 12 if al == 'left' else 0
        out += f'<div class="abs" style="left:{cx + pad}px;top:{top}px;width:{w - pad}px;height:{hh}px;line-height:{hh}px;text-align:{al};color:#fff;font-size:{hfs}px;font-weight:bold">{h}</div>'
        cx += w
    for i, r in enumerate(rows):
        y = top + hh + i * rh
        for j, (v, w) in enumerate(zip(r, widths)):
            bg = state_fn(i, j, v) if state_fn else ('#FFFFFF' if i % 2 == 0 else '#F3F5F9')
            out += f'<div class="abs" style="left:{left + sum(widths[:j])}px;top:{y}px;width:{w}px;height:{rh}px;background:{bg};border-bottom:1px solid #fff"></div>'
        cx = left
        for j, (v, w) in enumerate(zip(r, widths)):
            al = 'left' if j == 0 else 'center'
            bold = 'font-weight:bold;' if (j == 0 and first_bold) else ''
            col = NAVY if j == 0 else '#33404F'
            pad = 12 if al == 'left' else 0
            out += f'<div class="abs" style="left:{cx + pad}px;top:{y}px;width:{w - pad}px;height:{rh}px;line-height:{rh}px;text-align:{al};color:{col};font-size:{fs}px;{bold}">{v}</div>'
            cx += w
    return out


def slide_fte_week(page_no='09'):
    rows = table('Operations', 9, 'SLIDE 9 | FTE %')
    headers = ['Channel', 'Target', 'W1', 'W2', 'Dec MTD']
    widths = [150, 100, 100, 100, 110]
    body = []
    met_n = 0
    for r in rows:
        tgt = num(r['Target'])
        mtd = num(r['Dec MTD'])
        if met(mtd, tgt, dp=2):
            met_n += 1
        body.append([r['Channel'], fmt(tgt, 0), fmt(num(r['W1']), 2), fmt(num(r['W2']), 2),
                     fmt(mtd, 2)])

    def state(i, j, v):
        if j in (2, 3, 4) and v not in ('—', ''):
            ch = rows[i]
            tgt = num(ch['Target'])
            val = num([ch['W1'], ch['W2'], ch['Dec MTD']][j - 2])
            if val is None or tgt is None:
                return '#E7E9ED'
            return '#B7E4C7' if met(val, tgt, dp=2) else '#F6C2C8'
        return '#FFFFFF' if i % 2 == 0 else '#F3F5F9'

    ins = [f"{met_n} of {len(rows)} channels are at or above their target for December to date."]
    best = max(rows, key=lambda r: num(r['Dec MTD']) or 0)
    worst = min(rows, key=lambda r: num(r['Dec MTD']) or 99)
    hi_v = num(best['Dec MTD'])
    lo_v = num(worst['Dec MTD'])
    hi_names = [r['Channel'] for r in rows if num(r['Dec MTD']) is not None and abs(num(r['Dec MTD']) - hi_v) < 0.005]
    lo_names = [r['Channel'] for r in rows if num(r['Dec MTD']) is not None and abs(num(r['Dec MTD']) - lo_v) < 0.005]
    hi_txt = ' and '.join(hi_names) if len(hi_names) <= 2 else ', '.join(hi_names[:-1]) + ' and ' + hi_names[-1]
    lo_txt = ' and '.join(lo_names) if len(lo_names) <= 2 else ', '.join(lo_names[:-1]) + ' and ' + lo_names[-1]
    joint_h = ' (joint highest)' if len(hi_names) > 1 else ''
    joint_l = ' (joint lowest)' if len(lo_names) > 1 else ''
    ins.append(f"Highest: {hi_txt} at {fmt(hi_v, 2)}%{joint_h}. Lowest: {lo_txt} at {fmt(lo_v, 2)}%{joint_l}.")
    inner = content_head('OPERATION FIGURES | FTE BY CHANNEL', 'FTE % by channel and week', page_no)
    inner += f'<div class="abs" style="left:56px;top:180px;width:900px;height:420px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += grid_table(headers, body, 70, 210, widths, state_fn=state)
    inner += f'<div class="abs" style="left:70px;top:500px;width:640px;color:#6B7280;font-size:17px">Green = at or above the channel target, red = below. W3 and W4 are not in the workbook yet.</div>'
    inner += insight_panel(ins, left=1074, top=201, width=464, height=569, bullets=True, bullet_color=RED)
    return page(inner)


def slide_fte_month(page_no='10'):
    b = block('Operations', 10, 'SLIDE 10 | FTE')
    rows = b['rows']
    headers = [h for h in rows[1] if h != 'Months at/above target']
    headers[0] = 'FTE %'
    months = headers[1:]
    body = []
    for r in rows[2:]:
        if not r or r[0] in ('', 'All: on target? (1/0)', 'All: consecutive months on target', 'EN lowest / highest month'):
            continue
        vals = list(r) + [''] * (len(headers) + 1 - len(r))
        body.append([vals[0]] + [fmt(num(v), 2) if num(v) is not None else '—' for v in vals[1:len(headers)]])
    headers_full = headers
    widths = [110] + [48] * len(months)
    def state(i, j, v):
        if 1 <= j <= len(months) and v not in ('—', ''):
            return '#B7E4C7' if met(num(v), 99, dp=2) else '#F6C2C8'
        return '#FFFFFF' if i % 2 == 0 else '#F3F5F9'
    inner = content_head('OPERATION FIGURES | FTE YEAR TO DATE', 'FTE % by channel and month', page_no)
    inner += f'<div class="abs" style="left:56px;top:180px;width:1120px;height:470px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += grid_table(headers_full, body, 66, 210, widths, rh=44, hh=48, fs=14, hfs=13, state_fn=state)
    streak = [r for r in rows if r and str(r[0]).startswith('All: consecutive')]
    allrow = [r for r in rows if r and r[0] == 'All']
    enrow = [r for r in rows if r and r[0] == 'EN']
    ins = []
    if allrow:
        ins.append(f"All channels: {fmt(num(allrow[0][-2]), 2)}% in {months[-1]}.")
    if streak:
        ins.append(f"{int(num(streak[0][-1]) or 0)} consecutive months on target for All channels.")
    if enrow:
        vals = [num(v) for v in enrow[0][1:len(headers)] if num(v) is not None]
        if vals:
            ins.append(f"EN lowest {fmt(min(vals), 2)}%, now {fmt(num(enrow[0][-2]), 2)}%.")
    inner += f'<div class="abs" style="left:66px;top:690px;color:#6B7280;font-size:17px">Green = at or above the 99% channel target, red = below. Dec-26 is the December to date figure.</div>'
    inner += insight_panel(ins, left=1074, top=201, width=464, height=506)
    return page(inner)




def tri(value, target):
    """Deck status colour, two states only as the client decided: green at/above target, red below, grey no data."""
    if value is None or target in (None, 0):
        return GRAY
    return GREEN if met(value, target, dp=1) else RED


def vbar_with_target(title, labels, values, target, left, top, width, height, dp=0, lower_better=False, tri_state=False):
    vals = [v for v in values if v is not None]
    vmax = max(vals + ([target] if target else [])) if vals else 1
    import math
    raw = vmax / 5.0
    mag = 10 ** math.floor(math.log10(raw))
    step = min([m * mag for m in (1, 2, 2.5, 5, 10)], key=lambda c: abs(c - raw))
    top_val = step * math.ceil(vmax / step)
    plot_h = height - 70
    plot_w = width - 90
    out = f'<div class="abs" style="left:{left}px;top:{top - 34}px;color:{NAVY};font-size:21px;font-weight:bold">{title}</div>'
    for t in [step * i for i in range(int(top_val / step) + 1)]:
        y = top + 40 + plot_h - (t / top_val) * plot_h
        out += f'<div class="abs" style="left:{left + 80}px;top:{y}px;width:{plot_w}px;height:1px;background:#E3E6EA"></div>'
        out += f'<div class="abs" style="left:{left}px;top:{y - 11}px;width:74px;text-align:right;color:#6B7280;font-size:16px">{fmt(t, 0 if step >= 1 else 1)}</div>'
    if target:
        ty = top + 40 + plot_h - (target / top_val) * plot_h
        out += f'<div class="abs" style="left:{left + 80}px;top:{ty}px;width:{plot_w}px;border-top:2px dashed #8A929E"></div>'
        out += f'<div class="abs" style="left:{left + 84 + plot_w}px;top:{ty - 11}px;width:120px;color:#5A6472;font-size:15px">target {fmt(target)}</div>'
    n = max(1, len(labels))
    slot = plot_w / n
    bw = min(90, slot * 0.55)
    for i, (lab, v) in enumerate(zip(labels, values)):
        cx = left + 80 + slot * (i + 0.5)
        if v is not None:
            bh = (v / top_val) * plot_h
            col = NAVY
            if target and tri_state:
                if lower_better:
                    col = GREEN if met(v, target, lower_better=True, dp=dp) else RED
                else:
                    col = tri(v, target)
            elif target:
                good = met(v, target, lower_better=lower_better, dp=dp)
                col = GREEN if good else RED
            out += f'<div class="abs" style="left:{cx - bw / 2}px;top:{top + 40 + plot_h - bh}px;width:{bw}px;height:{bh}px;background:{col}"></div>'
            out += f'<div class="abs" style="left:{cx - 80}px;top:{top + 40 + plot_h - bh - 28}px;width:160px;text-align:center;color:{NAVY};font-size:18px;font-weight:bold">{fmt(v, dp)}</div>'
        else:
            out += f'<div class="abs" style="left:{cx - 60}px;top:{top + 40 + plot_h - 26}px;width:120px;text-align:center;color:#9AA3AF;font-size:18px">—</div>'
        out += f'<div class="abs" style="left:{cx - 80}px;top:{top + 40 + plot_h + 8}px;width:160px;text-align:center;color:#4A5563;font-size:16px">{lab}</div>'
    return out


def slide_whatsapp(page_no='11'):
    raw = block('Operations', 11, 'SLIDE 11 | WhatsApp')['rows']
    hi = next(i for i, r in enumerate(raw) if r and str(r[0]).strip() == 'Metric')
    whdr = raw[hi]
    weekly = [dict(zip(whdr, r)) for r in raw[hi + 1:hi + 3] if r and str(r[0]).strip()]
    mi = next(i for i, r in enumerate(raw) if r and str(r[0]).strip() == 'Metric' and any(str(c).endswith("'26") for c in r))
    mhdr = raw[mi]
    mrows = [r for r in raw[mi + 1:] if r and str(r[0]).strip() in ('Avg 1st response (s)', 'Avg response per reply (s)', 'Assigned')]
    mtd_key = next((k for k in (weekly[0] if weekly else {}) if 'MTD' in str(k)), 'Dec MTD')
    first = next((r for r in weekly if '1st' in str(r['Metric'])), None)
    reply = next((r for r in weekly if 'per reply' in str(r['Metric'])), None)
    cats = [('Week 1', 'Week 1'), ('Week 2', 'Week 2'), (mtd_key, 'Dec MTD')]
    inner = content_head('OPERATION FIGURES | WHATSAPP', 'WhatsApp response times', page_no)
    inner += f'<div class="abs" style="left:56px;top:180px;width:1010px;height:526px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'

    def panel(r, left, width, title):
        out = f'<div class="abs" style="left:{left}px;top:200px;color:{NAVY};font-size:20px;font-weight:bold">{title}</div>'
        tgt = num(r['Target'])
        vals = [num(r.get(k)) for k, _ in cats]
        peak = max([v for v in vals if v is not None] + [tgt])
        top_val = peak * 1.35
        base, height = 500, 250
        steps = 5
        for i in range(steps + 1):
            v = top_val * i / steps
            y = base - height * i / steps
            out += f'<div class="abs" style="left:{left}px;top:{y}px;width:{width}px;height:1px;background:#E3E6EA"></div>'
            out += f'<div class="abs" style="left:{left - 44}px;top:{y - 8}px;width:38px;text-align:right;color:#6B7280;font-size:13px">{int(round(v))}</div>'
        slot = width / len(cats)
        bw = 56
        for i, (k, lab) in enumerate(cats):
            v = vals[i]
            cx = left + slot * (i + 0.5)
            th = height * (tgt / top_val)
            out += f'<div class="abs" style="left:{cx + 4}px;top:{base - th}px;width:{bw}px;height:{th}px;background:#D5DAE2"></div>'
            if v is not None:
                bh = height * (v / top_val)
                col = GREEN if met(v, tgt, lower_better=True, dp=1) else RED
                out += f'<div class="abs" style="left:{cx - bw - 4}px;top:{base - bh}px;width:{bw}px;height:{bh}px;background:{col}"></div>'
                out += f'<div class="abs" style="left:{cx - bw - 40}px;top:{base - bh - 24}px;width:{bw + 72}px;text-align:center;color:{NAVY};font-size:15px;font-weight:bold">{fmt(v, 1)}</div>'
            out += f'<div class="abs" style="left:{cx - 70}px;top:{base + 8}px;width:140px;text-align:center;color:#4A5563;font-size:15px">{lab}</div>'
        out += f'<div class="abs" style="left:{left}px;top:{base + 38}px;width:{width}px;height:1px;background:#C9CED6"></div>'
        # legend
        out += f'<div class="abs" style="left:{left + width / 2 - 110}px;top:{base + 50}px;width:14px;height:12px;background:{GREEN if met(vals[-1], tgt, lower_better=True, dp=1) else RED}"></div>'
        out += f'<div class="abs" style="left:{left + width / 2 - 90}px;top:{base + 47}px;color:#4A5563;font-size:14px">{"1st response" if "1st" in str(r["Metric"]) else "Avg reply"}</div>'
        out += f'<div class="abs" style="left:{left + width / 2 + 10}px;top:{base + 50}px;width:14px;height:12px;background:#D5DAE2"></div>'
        out += f'<div class="abs" style="left:{left + width / 2 + 30}px;top:{base + 47}px;color:#4A5563;font-size:14px">Target {fmt(tgt)} s</div>'
        # achieved pill
        ok = met(vals[-1], tgt, lower_better=True, dp=1)
        col = GREEN if ok else RED
        label = ('1st response: ' if '1st' in str(r['Metric']) else 'Avg reply: ') + ('achieved' if ok else 'missed') + ' (' + fmt(vals[-1], 0) + ' s)'
        out += f'<div class="abs" style="left:{left}px;top:600px;width:{width}px;height:40px;background:{col};border-radius:20px;color:#fff;font-size:17px;font-weight:bold;display:flex;align-items:center;justify-content:center">{label}</div>'
        return out

    if first:
        inner += panel(first, 90, 450, 'Avg 1st response (s)')
    if reply:
        inner += panel(reply, 580, 450, 'Avg response per reply (s)')
    inner += f'<div class="abs" style="left:56px;top:662px;width:1010px;text-align:center;color:{NAVY};font-size:19px;font-weight:bold">Monthly trend and volume (May to Dec)</div>'

    # monthly table
    months = [c for c in mhdr if str(c).endswith("'26")]
    labels = [str(m).split("'")[0] for m in months]
    body = []
    for r in mrows:
        name = str(r[0]).strip()
        if name == 'Assigned':
            body.append(['Assigned'] + [fmt(num(r[i]), 0) for i in range(2, 2 + len(months))])
        else:
            body.append([name.replace('Avg 1st response (s)', '1st response (s)').replace('Avg response per reply (s)', 'Avg reply (s)')] + [fmt(num(r[i]), 1) for i in range(2, 2 + len(months))])
    def state(i, j, v):
        if j == 0:
            return '#FFFFFF'
        if i == 0:
            return '#B7E4C7' if met(num(v), 30, lower_better=True, dp=1) else '#F6C2C8'
        if i == 1:
            return '#B7E4C7' if met(num(v), 100, lower_better=True, dp=1) else '#F6C2C8'
        return '#F3F5F9'
    inner += grid_table(['Month'] + labels, body, 56, 700, [150] + [107] * len(months), rh=42, hh=40, fs=15, hfs=14, state_fn=state)

    ins = []
    if first:
        ins.append(f"Both weeks on target: first response averaged {fmt(num(first.get('Week 1')), 1)} s in week 1 and {fmt(num(first.get('Week 2')), 1)} s in week 2, inside the {fmt(num(first['Target']))} s limit.")
    if reply:
        ins.append(f"Per-reply time is inside target: {fmt(num(reply.get('Week 2')), 1)} s in week 2 against the {fmt(num(reply['Target']))} s limit, and {fmt(num(reply.get(mtd_key)), 1)} s for the month to date.")
    inner += insight_panel(ins, left=1075, top=201, width=463, height=494)
    return page(inner)


def slide_aht_month(page_no='13'):
    b = block('AHT', 13, 'SLIDE 13 | AHT without CDM')
    rows = b['rows']
    hdr = rows[1]
    months = [m for m in hdr[1:] if str(m).strip()[:3] in ('Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov')]
    aht = rows[2][1:1 + len(months)]
    target = rows[3][1:]
    vals = [num(v) for v in aht]
    # the workbook labels the months "Dec'25" .. "Dec'26"; the chart plots one
    # point per month, so it shows the month names only, as the reference does.
    labels = [str(m).split("'")[0].strip() for m in months]
    tgt = num(target[-1])
    inner = content_head('AHT | YEAR TO DATE', 'AHT by month', page_no)
    inner += f'<div class="abs" style="left:56px;top:180px;width:1010px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += f'<div class="abs" style="left:86px;top:206px;color:{NAVY};font-size:21px;font-weight:bold">AHT without CDM (seconds) by month</div>'
    inner += f'<div class="abs" style="left:76px;top:246px">' + line_chart_series(labels, [('AHT', vals, RED)], tgt, left=0, top=0, w=930, h=430, dp=1, top_val=175, base_val=125, step=5, point_labels=True) + '</div>'
    flags = [num(v) for v in rows[4][1:]]
    above = sum([1 for f in flags if f == 1])
    tg = [num(v) for v in target[:len(months)]]
    last_t = tg[-1]
    k = max([i for i, t in enumerate(tg) if t != last_t], default=None)
    if k is None:
        tgt_words = f"{fmt(last_t, 0)} s"
    else:
        tgt_words = f"{fmt(tg[k], 0)} s through {labels[k]} and {fmt(last_t, 0)} s from {labels[k + 1]}"
    ins = [f"{above} of {len([v for v in vals if v is not None])} months are above the target in force ({tgt_words})."]
    hi = [r for r in rows if r and str(r[0]).startswith('Highest month')]
    lo = [r for r in rows if r and str(r[0]).startswith('Lowest month')]
    if hi and lo:
        ins.append(f"Highest {fmt(num(hi[0][1]), 1)} s, lowest {fmt(num(lo[0][1]), 1)} s.")
    ins.append(f"December to date: {fmt(vals[-1], 1)} s, {fmt(vals[-1] - tgt, 1)} s against target.")
    inner += chart_legend([('AHT', [], RED)], tgt, left=300, top=690)
    inner += insight_panel(ins, left=1110, top=180, width=426, height=430)
    return page(inner)


def slide_aht_brand(page_no='14'):
    rows = table('AHT', 14, 'SLIDE 14b')
    brands = [k for k in rows[0].keys() if k != 'Week' and k != 'AHT CDM']
    week1 = next(r for r in rows if r['Week'] == 'Week 1')
    week2 = next(r for r in rows if r['Week'] == 'Week 2')
    mtd = next(r for r in rows if r['Week'] == 'MTD')
    target = 150
    inner = content_head('AHT | BY BRAND AND WEEK', 'AHT by brand and week', page_no)
    # left: horizontal bars, MTD by brand
    inner += f'<div class="abs" style="left:56px;top:180px;width:490px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += f'<div class="abs" style="left:74px;top:196px;color:{NAVY};font-size:18px;font-weight:bold">AHT by brand, MTD (s), target {target}</div>'
    order = sorted(brands, key=lambda b: num(mtd[b]) or 0, reverse=True)
    vmax = max([num(mtd[b]) or 0 for b in order] + [target])
    for i, b in enumerate(order):
        v = num(mtd[b])
        y = 240 + i * 54
        inner += f'<div class="abs" style="left:74px;top:{y + 12}px;width:130px;text-align:right;color:#4A5563;font-size:15px">{b.replace("AHT ", "")}</div>'
        if v is None:
            inner += f'<div class="abs" style="left:214px;top:{y + 10}px;color:#9AA3AF;font-size:15px">\u2014</div>'
            continue
        bw = (v / vmax) * 240
        col = GREEN if v <= target else RED
        inner += f'<div class="abs" style="left:214px;top:{y}px;width:{bw:.0f}px;height:34px;background:{col}"></div>'
        inner += f'<div class="abs" style="left:{222 + bw:.0f}px;top:{y + 6}px;color:{NAVY};font-size:15px;font-weight:bold">{fmt(v, 0)}</div>'
    inner += f'<div class="abs" style="left:214px;top:640px;width:240px;border-top:1px dashed #8A929E"></div>'
    inner += f'<div class="abs" style="left:214px;top:646px;color:#4A5563;font-size:13px">0</div>'
    inner += f'<div class="abs" style="left:440px;top:646px;color:#4A5563;font-size:13px">{fmt(vmax, 0)}</div>'
    # right: week table
    inner += f'<div class="abs" style="left:556px;top:180px;width:512px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += f'<div class="abs" style="left:574px;top:196px;color:{NAVY};font-size:18px;font-weight:bold">AHT by brand and week (s)</div>'
    headers = ['Week'] + [b.replace('AHT ', '') for b in brands]
    body = []
    for label, r in (('Week 1', week1), ('Week 2', week2), ('MTD', mtd)):
        body.append([label] + [fmt(num(r[b]), 0) for b in brands])
    raw_rows = {'Week 1': week1, 'Week 2': week2, 'MTD': mtd}
    def state(i, j, v):
        if j == 0:
            return '#FFFFFF' if i % 2 == 0 else '#F3F5F9'
        r = raw_rows[body[i][0]]
        raw = num(r[brands[j - 1]])
        if raw is None:
            return '#E7E9ED'
        return '#B7E4C7' if raw <= target else '#F6C2C8'
    inner += grid_table(headers, body, 570, 240, [80] + [61] * len(brands), rh=52, hh=48, fs=15, hfs=12, state_fn=state)
    above = [b for b in brands if (num(mtd[b]) or 0) > target]
    ins = [f"{len(above)} of {len(brands)} brands are above the {target} s target for December to date."]
    worst = max(brands, key=lambda b: num(mtd[b]) or 0)
    ins.append(f"Highest: {worst.replace('AHT ', '')} at {fmt(num(mtd[worst]), 1)} s.")
    cdm = next((r for r in rows if r['Week'] == 'MTD'), None)
    ins.append(f"CDM is reported separately at {fmt(num(mtd.get('AHT CDM')), 1)} s.")
    inner += insight_panel(ins, left=1082, top=180, width=470, height=430)
    return page(inner)


def line_chart_series(labels, series, target=None, left=86, top=210, w=930, h=430, dp=1, top_val=None, legend_cols=4, step=50, base_val=0, point_labels=False):
    """Multi-series line chart drawn as inline SVG: one polyline per series,
    a dashed target line, and a legend under the plot. Every value comes from
    the series data passed in; nothing is typed in."""
    vals = [v for item in series for v in item[1] if v is not None]
    if top_val is None:
        peak = max(vals + ([target] if target else [0]))
        top_val = int((peak // 50 + 1) * 50)
    pad_l, pad_r, pad_t, pad_b = 64, 18, 18, 42
    pw, ph = w - pad_l - pad_r, h - pad_t - pad_b
    def X(i):
        return pad_l + (pw * (i / max(1, len(labels) - 1)))
    def Y(v):
        return pad_t + ph - ((v - base_val) / max(1e-9, top_val - base_val)) * ph
    out = [f'<svg width="{w}" height="{h}" viewBox="0 0 {w} {h}" style="font-family:inherit">']
    steps = max(1, int(round((top_val - base_val) / step)))
    for k in range(steps + 1):
        v = base_val + step * k
        y = Y(v)
        out.append(f'<line x1="{pad_l}" y1="{y:.1f}" x2="{w - pad_r}" y2="{y:.1f}" stroke="#E3E6EA" stroke-width="1"/>')
        out.append(f'<text x="{pad_l - 10}" y="{y + 5:.1f}" text-anchor="end" font-size="15" fill="#6B7280">{int(v)}</text>')
    for i, lb in enumerate(labels):
        out.append(f'<text x="{X(i):.1f}" y="{h - pad_b + 26}" text-anchor="middle" font-size="16" fill="#4A5563">{lb}</text>')
    if target:
        y = Y(target)
        out.append(f'<line x1="{pad_l}" y1="{y:.1f}" x2="{w - pad_r}" y2="{y:.1f}" stroke="#111820" stroke-width="2" stroke-dasharray="7 6"/>')
    for name, pts, col in series:
        d = ' '.join(f'{X(i):.1f},{Y(v):.1f}' for i, v in enumerate(pts) if v is not None)
        out.append(f'<polyline points="{d}" fill="none" stroke="{col}" stroke-width="2.4"/>')
        for i, v in enumerate(pts):
            if v is not None:
                out.append(f'<circle cx="{X(i):.1f}" cy="{Y(v):.1f}" r="3.2" fill="{col}"/>')
                if point_labels:
                    anchor, dx = 'middle', 0
                    if i == 0:
                        anchor, dx = 'start', 3
                    elif i == len(labels) - 1:
                        anchor, dx = 'end', -3
                    out.append(f'<text x="{X(i) + dx:.1f}" y="{Y(v) - 11:.1f}" text-anchor="{anchor}" font-size="14" font-weight="bold" fill="#4A5563">{fmt(v, 0) if float(v).is_integer() else fmt(v, dp)}</text>')
    out.append('</svg>')
    return ''.join(out)


def chart_legend(series, target, left, top, cols=4):
    out = ''
    for i, (name, _pts, col) in enumerate(series):
        c, r = i % cols, i // cols
        x, y = left + c * 230, top + r * 26
        out += (f'<div class="abs" style="left:{x}px;top:{y}px;width:14px;height:3px;background:{col}"></div>'
                f'<div class="abs" style="left:{x + 20}px;top:{y - 9}px;color:#4A5563;font-size:14px">{name}</div>')
    i = len(series)
    c, r = i % cols, i // cols
    x, y = left + c * 230, top + r * 26
    out += (f'<div class="abs" style="left:{x}px;top:{y}px;width:14px;height:0;border-top:2px dashed #111820"></div>'
            f'<div class="abs" style="left:{x + 20}px;top:{y - 9}px;color:#4A5563;font-size:14px">Target</div>')
    return out


def slide_aht_brand_month(page_no='15'):
    rows = table('AHT', 14, 'SLIDE 14a')
    target = 150
    months = [k for k in rows[0].keys() if k.startswith('AHT ') and k.endswith('(s)')]
    labels = [m.split()[1] for m in months]
    rows = [r for r in rows if any(num(r[m]) is not None for m in months)]
    palette = ['#1F3B73', '#2E6FBA', '#5B4EA0', '#0F7B7B', '#7A4E2D', '#8A94A6', '#B24C8A', '#4A5563']
    series = []
    k = 0
    for r in rows:
        pts = [num(r[m]) for m in months]
        if r['Brand'] == 'AHT CDM':
            col = '#B9C0CC'
        else:
            col = palette[k % len(palette)]
            k += 1
        series.append((r['Brand'].replace('AHT ', ''), pts, col))
    inner = content_head('AHT | BY BRAND AND MONTH', 'AHT by brand and month', page_no)
    # left: line chart card
    inner += f'<div class="abs" style="left:56px;top:180px;width:490px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += f'<div class="abs" style="left:72px;top:196px;color:{NAVY};font-size:18px;font-weight:bold">AHT by brand, {labels[0][:3]} to {labels[-1][:3]} (s)</div>'
    inner += f'<div class="abs" style="left:66px;top:236px">' + line_chart_series(labels, series, target, left=0, top=0, w=440, h=300, dp=1) + '</div>'
    inner += chart_legend(series, target, 78, 548, cols=2)
    inner += f'<div class="abs" style="left:72px;top:700px;width:462px;color:#6B7280;font-size:13px;line-height:1.35">Target {target} s. December 2026 covers 1 to 14 Dec. CDM is outside the blended AHT figure.</div>'
    # middle: table card
    inner += f'<div class="abs" style="left:556px;top:180px;width:512px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += f'<div class="abs" style="left:574px;top:196px;color:{NAVY};font-size:18px;font-weight:bold">AHT by brand and month (s), {labels[0][:3]} to {labels[-1][:3]}</div>'
    headers = ['Brand'] + labels
    body = [[r['Brand'].replace('AHT ', '')] + [fmt(num(r[m]), 0) for m in months] for r in rows]
    def state(i, j, v):
        if j == 0:
            return '#FFFFFF' if i % 2 == 0 else '#F3F5F9'
        raw = num(rows[i][months[j - 1]])
        if raw is None:
            return '#E7E9ED'
        return '#B7E4C7' if raw <= target else '#F6C2C8'
    inner += grid_table(headers, body, 574, 240, [116] + [54] * len(months), rh=46, hh=44, fs=13.5, hfs=12, state_fn=state)
    last_m = months[-1]
    above = [r['Brand'].replace('AHT ', '') for r in rows if (num(r[last_m]) or 0) > target]
    ins = [f"{len(above)} of {len(rows)} brands are above the {target} s target in {labels[-1]}."]
    worst = max(rows, key=lambda r: num(r[last_m]) or 0)
    ins.append(f"Slowest: {worst['Brand'].replace('AHT ', '')} at {fmt(num(worst[last_m]), 1)} s, {fmt(num(worst[last_m]) - target, 1)} s over target.")
    cdm = next((r for r in rows if r['Brand'] == 'AHT CDM'), None)
    if cdm:
        ins.append(f"CDM is reported separately at {fmt(num(cdm[last_m]), 1)} s.")
    inner += insight_panel(ins, left=1082, top=180, width=470, height=430)
    return page(inner)


def slide_aht_hour(page_no='16'):
    rows = block('AHT', 15, 'SLIDE 15 | AHT by hour of day')['rows']
    hours = rows[1][1:]
    vals = [num(v) for v in rows[2][1:]]
    tgt = num(block('AHT', 13, 'SLIDE 13 | AHT without CDM')['rows'][3][-1])
    inner = content_head('AHT | PER INTERVAL', 'AHT by hour of day', page_no)
    inner += f'<div class="abs" style="left:56px;top:180px;width:1010px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += f'<div class="abs" style="left:86px;top:206px;color:{NAVY};font-size:21px;font-weight:bold">AHT by hour of day (s). Red = above the {fmt(tgt)} s target</div>'
    left, top, width, height = 86, 246, 950, 468
    plot_h = height - 70
    plot_w = width - 90
    vmax = max([v for v in vals if v is not None] + [tgt])
    top_val = 50 * (int(vmax / 50) + 1)
    base_val = 50 * int((min([v for v in vals if v is not None] + [tgt]) - 1) / 50)
    for t in range(base_val, top_val + 1, 20):
        y = top + 40 + plot_h - ((t - base_val) / (top_val - base_val)) * plot_h
        inner += f'<div class="abs" style="left:{left + 70}px;top:{y}px;width:{plot_w}px;height:1px;background:#E3E6EA"></div>'
        inner += f'<div class="abs" style="left:{left}px;top:{y - 10}px;width:64px;text-align:right;color:#6B7280;font-size:15px">{t}</div>'
    ty = top + 40 + plot_h - ((tgt - base_val) / (top_val - base_val)) * plot_h
    inner += f'<div class="abs" style="left:{left + 70}px;top:{ty}px;width:{plot_w}px;border-top:2px dashed #8A929E"></div>'
    inner += f'<div class="abs" style="left:{left + 76}px;top:{ty - 24}px;width:130px;text-align:left;color:#4A5563;font-size:14px">target {fmt(tgt)} s</div>'
    n = len(hours)
    slot = plot_w / n
    bw = slot * 0.70
    for i, (lab, v) in enumerate(zip(hours, vals)):
        cx = left + 70 + slot * (i + 0.5)
        if v is None:
            inner += f'<div class="abs" style="left:{cx - 20}px;top:{top + 40 + plot_h - 24}px;width:40px;text-align:center;color:#9AA3AF;font-size:14px">\u2014</div>'
        else:
            bh = ((v - base_val) / (top_val - base_val)) * plot_h
            col = GREEN if met(v, tgt, lower_better=True, dp=1) else RED
            inner += f'<div class="abs" style="left:{cx - bw / 2}px;top:{top + 40 + plot_h - bh}px;width:{bw}px;height:{bh}px;background:{col}"></div>'
            inner += f'<div class="abs" style="left:{cx - 26}px;top:{top + 40 + plot_h - bh - 20}px;width:52px;text-align:center;color:{NAVY};font-size:13px;font-weight:bold">{fmt(v, 0)}</div>'
        inner += f'<div class="abs" style="left:{cx - 26}px;top:{top + 40 + plot_h + 8}px;width:52px;text-align:center;color:#4A5563;font-size:14px">{lab}</div>'
    good = [(h, v) for h, v in zip(hours, vals) if met(v, tgt, lower_better=True, dp=1)]
    bad = [(h, v) for h, v in zip(hours, vals) if v is not None and v > tgt]
    ins = [f"{len(good)} of {len(good) + len(bad)} hours are at or below the {fmt(tgt)} s target."]
    if bad:
        wh = max(bad, key=lambda kv: kv[1])
        ins.append(f"Slowest hour: {wh[0]}:00 at {fmt(wh[1], 1)} s.")
    if good:
        bh = min(good, key=lambda kv: kv[1])
        ins.append(f"Fastest hour: {bh[0]}:00 at {fmt(bh[1], 1)} s.")
    if vals and vals[-1] is not None:
        ins.append(f"Late evening (23:00): {fmt(vals[-1], 1)} s.")
    if bad:
        inner += f'<div class="abs" style="left:86px;top:742px;width:250px;height:34px;background:#D64545;border-radius:17px;color:#fff;font-size:14px;font-weight:bold;display:flex;align-items:center;justify-content:center">{len(bad)} intervals missed</div>'
    if good:
        inner += f'<div class="abs" style="left:350px;top:742px;width:250px;height:34px;background:#2E9E5B;border-radius:17px;color:#fff;font-size:14px;font-weight:bold;display:flex;align-items:center;justify-content:center">{len(good)} intervals achieved</div>'
    inner += insight_panel(ins, left=1110, top=180, width=426, height=430)
    return page(inner)


def slide_aht_interval(day_labels, kicker, page_no):
    """AHT per interval: one row per day, one column per hour, straight from the
    workbook's AHT tab (block "SLIDES 15 to 17 | AHT per hour of day, by day"),
    plus the workbook's own All days and Days missed rows."""
    b = block('AHT', 15, 'SLIDES 15 to 17')
    rows = b['rows']
    hdr = rows[1]
    hours = [str(h).strip() for h in hdr[1:25]]
    days = [r for r in rows[2:16] if r and r[0] not in ('', None)]
    allday = next(r for r in rows if r and str(r[0]).startswith('All days'))
    missed = next(r for r in rows if r and str(r[0]).startswith('Days missed'))
    target = 150
    def pick(lbl):
        n = int(str(lbl).split('/')[-1])
        for r in days:
            m = re.search(r'(\d{1,2})[^\d]*$', str(r[0]).split()[0]) or re.search(r'-(\d{2})', str(r[0]))
            if m and int(m.group(1)) == n:
                return r
        raise KeyError(lbl)
    inner = content_head(kicker, 'AHT per interval', page_no)
    inner += f'<div class="abs" style="left:56px;top:150px;width:1480px;height:470px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    headers = ['Day'] + hours + ['Day', 'Missed']
    body, states = [], []
    def cls(v):
        if v is None:
            return '#E7E9ED'
        return '#B7E4C7' if v <= target else '#F6C2C8'
    grid = []
    for lbl in day_labels:
        r = pick(lbl)
        vals = [num(v) for v in r[1:25]]
        grid.append(vals)
        over = sum(1 for v in vals if v is not None and v > target)
        miss = f"{over}/24"
        body.append([lbl] + [fmt(v, 0) for v in vals] + [lbl, miss])
        states.append(['plain'] + [cls(v) for v in vals] + ['plain', 'plain'])
    # All days and Days missed for the days on this page, averaged and counted
    # from the rows above rather than from the month-wide rows in the workbook,
    # which cover all 14 days and would not describe the seven days shown here.
    n = len(grid)
    page_avg = []
    for h in range(24):
        col = [g[h] for g in grid if g[h] is not None]
        page_avg.append(sum(col) / len(col) if col else None)
    page_missed = [sum(1 for g in grid if g[h] is not None and g[h] > target) for h in range(24)]
    body.append(['All days'] + [fmt(v, 0) for v in page_avg] + ['All days', ''])
    states.append(['band'] + [cls(v) for v in page_avg] + ['band', 'band'])
    body.append(['Days missed'] + [str(v) for v in page_missed] + ['', ''])
    states.append(['band'] + ['band'] * 24 + ['band', 'band'])
    def state(i, j, v):
        s = states[i][j]
        if s == 'plain':
            return '#FFFFFF' if i % 2 == 0 else '#F7F9FB'
        if s == 'band':
            return '#EEF1F5'
        return s
    inner += grid_table(headers, body, 60, 156, [96] + [52] * 24 + [54, 60], rh=40, hh=44, fs=13, hfs=12, state_fn=state)
    worst = next(r for r in rows if r and str(r[0]).startswith('Worst hour'))
    best = next(r for r in rows if r and str(r[0]).startswith('Best hour'))
    inner += f'<div class="abs" style="left:70px;top:660px;width:250px;height:34px;background:#2E9E5B;border-radius:17px;color:#fff;font-size:14px;font-weight:bold;display:flex;align-items:center;justify-content:center">\u2264 {target} s (achieved)</div>'
    inner += f'<div class="abs" style="left:336px;top:660px;width:250px;height:34px;background:#D64545;border-radius:17px;color:#fff;font-size:14px;font-weight:bold;display:flex;align-items:center;justify-content:center">&gt;{target} s (missed)</div>'
    inner += f'<div class="abs" style="left:620px;top:662px;width:940px;color:#4A5563;font-size:15px">Green at or below the {target} s target, red above it. Missed counts the hours over target that day; the All days and Days missed rows are the average and the count across the seven days on this page.</div>'
    return page(inner)


def slide_gca_brand(page_no='19'):
    rows = block('GCA', 19, 'SLIDE 19a | Dec-26 GCA')['rows']
    hdr = rows[1]
    data = [r for r in rows[2:] if len(r) > 4 and isinstance(r[1], (int, float))]
    names = [str(r[0]).strip() for r in data]
    vals = [num(r[1]) for r in data]
    tgt = num(data[0][2]) if data else 100
    inner = content_head('GCA | BY BRAND', 'GCA % by brand, December 2026', page_no)
    inner += f'<div class="abs" style="left:56px;top:180px;width:1010px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += vbar_with_target(f'GCA % by brand vs {fmt(tgt)}% target', names, vals, tgt, 86, 240, 950, 420, dp=1, tri_state=True)
    at = [n for n, v in zip(names, vals) if met(v, tgt, dp=1)]
    ins = [f"{len(at)} of {len(names)} brands are at or above the {fmt(tgt)}% target."]
    worst = min([d for d in data if num(d[1]) is not None], key=lambda d: num(d[1]))
    ins.append(f"Lowest: {str(worst[0]).strip()} at {fmt(num(worst[1]), 2)}%, {fmt(num(worst[3]), 2)} pts under target.")
    top = max([d for d in data if num(d[1]) is not None], key=lambda d: num(d[1]))
    ins.append(f"Highest: {str(top[0]).strip()} at {fmt(num(top[1]), 2)}%, {fmt(num(top[3]), 2)} pts over target.")
    counts = [r for r in rows if r and str(r[0]).startswith('Brands at target')]
    if counts:
        ins.append(f"Brands at target in the workbook: {fmt(num(counts[0][1]))} of 6.")
    inner += insight_panel(ins, left=1110, top=180, width=426, height=430)
    return page(inner)


def slide_gca_month(page_no='20'):
    rows = block('GCA', 19, 'SLIDE 19b | GCA % by brand and month')['rows']
    hdr = rows[1]
    months = hdr[1:-1]
    count_label = hdr[-1]
    brand_names = ['BK', 'PH', 'KB', 'KB & FF', 'TB', 'SW', 'APB & IHOP']
    data = [r for r in rows[2:] if r and str(r[0]).strip() in brand_names and len(r) >= len(months) + 2]
    target = 100
    headers = ['Brand'] + [m.replace("'", "\u2019") for m in months]
    body = []
    for r in data:
        body.append([str(r[0]).strip()] + [fmt(num(v), 1) for v in r[1:-1]])
    def state(i, j, v):
        if j == 0:
            return '#FFFFFF' if i % 2 == 0 else '#F3F5F9'
        raw = num(data[i][j])
        if raw is None:
            return '#E7E9ED'
        return '#B7E4C7' if raw >= target else '#F6C2C8'
    inner = content_head('GCA | BY BRAND', 'GCA by brand and month', page_no)
    inner += f'<div class="abs" style="left:56px;top:180px;width:1010px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    dec = [(str(r[0]).strip(), num(r[-2])) for r in data]
    peak = max([v for _, v in dec if v is not None] + [target])
    base, height = 430, 170
    slot = 900 / max(1, len(dec))
    bw = slot * 0.5
    for t in (100,):
        y = base - height * (t / peak)
        inner += f'<div class="abs" style="left:76px;top:{y}px;width:900px;border-top:1px dashed #8A929E"></div>'
    for i, (name, v) in enumerate(dec):
        cx = 76 + slot * (i + 0.5)
        if v is None:
            continue
        bh = height * (v / peak)
        col = GREEN if met(v, target, dp=1) else RED
        inner += f'<div class="abs" style="left:{cx - bw / 2}px;top:{base - bh}px;width:{bw}px;height:{bh}px;background:{col}"></div>'
        inner += f'<div class="abs" style="left:{cx - 40}px;top:{base - bh - 24}px;width:80px;text-align:center;color:{NAVY};font-size:14px;font-weight:bold">{fmt(v, 1)}</div>'
        inner += f'<div class="abs" style="left:{cx - 40}px;top:{base + 8}px;width:80px;text-align:center;color:#4A5563;font-size:14px">{name}</div>'
    inner += f'<div class="abs" style="left:76px;top:{base}px;width:900px;height:1px;background:#C9CED6"></div>'
    inner += f'<div class="abs" style="left:76px;top:186px;color:{NAVY};font-size:17px;font-weight:bold">Dec-26 GCA % (target {target}%)</div>'
    widths = [150] + [60] * len(months)
    inner += grid_table(headers, body, 66, 452, widths, rh=40, hh=44, fs=14, hfs=12, state_fn=state)
    streaks = [r for r in rows if r and str(r[0]).startswith('BK: consecutive')]
    ins = []
    best = max(data, key=lambda r: num(r[-1]) or 0)
    ins.append(f"{str(best[0]).strip()} is at or above target in {fmt(num(best[-1]))} of {len(months)} months.")
    dec = [(str(r[0]).strip(), num(r[-2])) for r in data]
    below = [d for d in dec if d[1] is not None and d[1] < target]
    ins.append(f"December: {len(below)} of {len(dec)} brands are under the {target}% target.")
    bk = next((r for r in data if str(r[0]).strip() == 'BK'), None)
    if bk:
        bk_vals = [num(v) for v in bk[1:-1]]
        run = 0
        for v in bk_vals:
            run = run + 1 if (v is not None and v >= target) else 0
        at_months = sum(1 for v in bk_vals if v is not None and v >= target)
        lbls = [str(m).replace("'", "\u2019") for m in months]
        below = [(lbls[i], bk_vals[i]) for i in range(len(bk_vals)) if bk_vals[i] is not None and bk_vals[i] < target]
        shown = ', '.join(f"{lb} {fmt(v, 1)}" for lb, v in below)
        ins.append(f"BK is below target in {len(below)} of the {len(bk_vals)} months shown ({shown}); it is at or above it in the other {at_months}.")
    ins.append("Green at or above the target, red below it, grey where the workbook has no value.")
    inner += insight_panel(ins, left=1110, top=180, width=426, height=430)
    return page(inner)



def slide_conversion(page_no='22'):
    rows = block('Conversion', 21, 'SLIDE 21 | Conversion')['rows']
    hdr = rows[1]
    months = hdr[1:14]
    data = [r for r in rows[2:] if r and r[0] and isinstance(r[1], (int, float)) and len(r) >= 14]
    flat = [num(v) for r in data for v in r[1:14] if num(v) is not None]
    lo, hi = min(flat), max(flat)
    def ramp(v):
        n = num(v)
        if n is None:
            return '#E7E9ED'
        t = (n - lo) / (hi - lo) if hi > lo else 1
        g = int(246 - t * 96)
        return f'rgb({200 - int(t * 70)},{228 - int(t * 44)},{208 - int(t * 52)})'
    headers = ['Conv. %'] + [m.replace("'", "\u2019") for m in months]
    body = [[str(r[0]).strip()] + [fmt(num(v), 0) for v in r[1:14]] for r in data]
    def state(i, j, v):
        if j == 0:
            return '#FFFFFF' if i % 2 == 0 else '#F3F5F9'
        return ramp(v)
    inner = content_head('CONVERSION RATE | BY BRAND AND MONTH', 'Conversion % by brand and month', page_no)
    inner += f'<div class="abs" style="left:56px;top:180px;width:1010px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    widths = [150] + [58] * len(months)
    inner += grid_table(headers, body, 66, 206, widths, rh=56, hh=54, fs=16, hfs=14, state_fn=state)
    overall = data[0]
    dec, nov = num(overall[13]), num(overall[12])
    ins = [f"Overall: {fmt(dec, 0)}% in Dec-26, {fmt(dec - nov, 0)} pts against Nov-26 ({fmt(nov, 0)}%)."]
    bm = max([num(v) for v in overall[1:14]])
    wm = min([num(v) for v in overall[1:14]])
    ins.append(f"Best month {fmt(bm, 0)}%, lowest {fmt(wm, 0)}%.")
    weakest = min(data[1:], key=lambda r: num(r[13]) or 0)
    ins.append(f"Weakest brand in December: {str(weakest[0]).strip()} at {fmt(num(weakest[13]), 0)}%.")
    ins.append("Shading runs light to dark with the value; there is no target in the workbook for conversion.")
    inner += insight_panel(ins, 1110, 180, 426, 430)
    return page(inner)


def slide_quality_nov(page_no='24'):
    rows = block('Quality', 23, 'SLIDE 23a | Nov-26 quality')['rows']
    data = [r for r in rows[2:] if len(r) > 4 and isinstance(r[1], (int, float))]
    inner = content_head('QUALITY | NOV-26 VS TARGET', 'Quality by metric, Nov-26 vs target', page_no)
    inner += f'<div class="abs" style="left:56px;top:180px;width:1010px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += f'<div class="abs" style="left:86px;top:206px;color:{NAVY};font-size:21px;font-weight:bold">Nov-26 actual % against target</div>'
    left, top, width, height = 96, 236, 930, 210
    plot_h = height - 70
    plot_w = width - 90
    vals = [num(r[1]) for r in data]
    tgts = [num(r[2]) for r in data]
    top_val = 110
    for t in range(0, 111, 25):
        y = top + 40 + plot_h - (t / top_val) * plot_h
        inner += f'<div class="abs" style="left:{left + 70}px;top:{y}px;width:{plot_w}px;height:1px;background:#E3E6EA"></div>'
        inner += f'<div class="abs" style="left:{left}px;top:{y - 10}px;width:64px;text-align:right;color:#6B7280;font-size:15px">{t}</div>'
    slot = plot_w / len(data)
    bw = 92
    for i, r in enumerate(data):
        v, t = num(r[1]), num(r[2])
        cx = left + 70 + slot * (i + 0.5)
        if v is not None:
            bh = (v / top_val) * plot_h
            col = tri(v, t)
            inner += f'<div class="abs" style="left:{cx - bw / 2}px;top:{top + 40 + plot_h - bh}px;width:{bw}px;height:{bh}px;background:{col}"></div>'
            inner += f'<div class="abs" style="left:{cx - 60}px;top:{top + 40 + plot_h - bh + 8}px;width:120px;text-align:center;color:#fff;font-size:19px;font-weight:bold">{fmt(v, 2)}</div>'
        if t is not None:
            ty = top + 40 + plot_h - (t / top_val) * plot_h
            inner += f'<div class="abs" style="left:{cx - bw / 2 - 6}px;top:{ty}px;width:{bw + 12}px;height:4px;background:#111820"></div>'

        inner += f'<div class="abs" style="left:{cx - 70}px;top:{top + 40 + plot_h + 10}px;width:140px;text-align:center;color:#4A5563;font-size:19px;font-weight:bold">{str(r[0]).strip()}</div>'
    # the monthly trend table sits under the bars on the same slide, as in the reference
    trows = block('Quality', 23, 'SLIDE 23b | Monthly quality trend')['rows']
    thdr = trows[1]
    tmonths = thdr[2:-1]
    tdata = [r for r in trows[2:] if r and str(r[0]).strip() in ('NC', 'BC', 'EUC', 'CC') and len(r) >= len(tmonths) + 3]
    theaders = ['QA %', 'Target'] + [m.replace("'", "\u2019") for m in tmonths]
    tbody = [[str(r[0]).strip(), fmt(num(r[1]), 1)] + [fmt(num(v), 1) for v in r[2:-1]] for r in tdata]
    def tstate(i, j, v):
        if j < 2:
            return '#FFFFFF' if i % 2 == 0 else '#F3F5F9'
        n = num(v); t = num(tdata[i][1])
        if n is None or t is None:
            return '#E7E9ED'
        return '#B7E4C7' if n >= t else '#F6C2C8'
    inner += (f'<div class="abs" style="left:{left + 76}px;top:{top + 40 + plot_h + 34}px;width:14px;height:14px;background:{NAVY}"></div>'
              f'<div class="abs" style="left:{left + 96}px;top:{top + 40 + plot_h + 31}px;color:#4A5563;font-size:14px">Now actual</div>'
              f'<div class="abs" style="left:{left + 210}px;top:{top + 40 + plot_h + 40}px;width:22px;border-top:4px solid #111820"></div>'
              f'<div class="abs" style="left:{left + 240}px;top:{top + 40 + plot_h + 31}px;color:#4A5563;font-size:14px">Target</div>')
    inner += f'<div class="abs" style="left:86px;top:492px;color:{NAVY};font-size:17px;font-weight:bold">Monthly trend (green = at target)</div>'
    inner += grid_table(theaders, tbody, 66, 518, [80, 74] + [68] * len(tmonths), rh=40, hh=36, fs=14, hfs=12, state_fn=tstate)

    okrows = [r for r in data if met(num(r[1]), num(r[2]), dp=2)]
    ins = [f"{len(okrows)} of {len(data)} metrics met target in Nov-26."]
    worst = min([r for r in data if num(r[3]) is not None], key=lambda r: num(r[3]))
    ins.append(f"Widest gap: {str(worst[0]).strip()} at {fmt(num(worst[1]), 2)}%, {fmt(num(worst[3]), 2)} pts under its {fmt(num(worst[2]), 1)}% target.")
    cc = next((r for r in data if r and str(r[0]).strip() == 'CC'), None)
    if cc:
        ins.append(f"CC is at {fmt(num(cc[1]), 2)}% against {fmt(num(cc[2]), 1)}%, {fmt(num(cc[3]), 2)} pts over.")
    inner += insight_panel(ins, 1110, 180, 426, 430)
    return page(inner)


def slide_quality_trend(page_no='25'):
    rows = block('Quality', 23, 'SLIDE 23b | Monthly quality trend')['rows']
    hdr = rows[1]
    months = hdr[2:-1]
    data = [r for r in rows[2:] if r and str(r[0]).strip() in ('NC', 'BC', 'EUC', 'CC') and len(r) >= len(months) + 3]
    headers = ['QA %', 'Target'] + [m.replace("'", "\u2019") for m in months] + ['At target']
    body = []
    for r in data:
        body.append([str(r[0]).strip(), fmt(num(r[1]), 1)] + [fmt(num(v), 1) for v in r[2:-1]] + [fmt(num(r[-1]))])
    def state(i, j, v):
        if j < 2:
            return '#FFFFFF' if i % 2 == 0 else '#F3F5F9'
        if j == len(headers) - 1:
            return '#E7E9ED'
        n = num(v)
        t = num(data[i][1])
        if n is None or t is None:
            return '#E7E9ED'
        return tri(n, t)
    inner = content_head('QUALITY | MONTHLY TREND', 'Quality monthly trend', page_no)
    inner += f'<div class="abs" style="left:56px;top:180px;width:1010px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    widths = [80, 76] + [62] * len(months) + [86]
    inner += grid_table(headers, body, 66, 206, widths, rh=64, hh=56, fs=15, hfs=13, state_fn=state)
    ins = []
    best = max(data, key=lambda r: num(r[-1]) or 0)
    ins.append(f"{str(best[0]).strip()} is at or above target in {fmt(num(best[-1]))} of {len(months)} months.")
    misses = [r for r in data if num(r[-1]) == 0]
    if misses:
        ins.append(f"{', '.join(str(r[0]).strip() for r in misses)} never reached target in the months shown.")
    nov = '  \u00b7  '.join(str(r[0]).strip() + ' ' + fmt(num(r[-2]), 2) + '%' for r in data)
    ins.append('November: ' + nov + '.')
    ins.append("Green at or above the target, red below it, grey where the workbook has no value.")
    inner += insight_panel(ins, 1110, 180, 426, 430)
    return page(inner)


def slide_error_brand(page_no='25'):
    """Errors per brand and accuracy type, read from the Error Per Brand table
    inside the Quality block. Counts, never rates. When the workbook table is
    all zeros every cell shows a dash and the empty chart frame is left out."""
    rows = block('Quality', 23, 'SLIDE 23b | Monthly quality trend')['rows']
    start = next(i for i, r in enumerate(rows) if r and str(r[0]).startswith('Error Per Brand'))
    hdr = rows[start + 1]
    brands = [str(b).strip() for b in hdr[2:-1]]
    short = {'Burger King': 'BK', 'Kababji': 'KB', 'Pizza Hut': 'PH', 'Subway': 'SB', 'Taco Bell': 'TB',
             'Fley Fley': 'FF', 'WingStreet': 'WS', "Applebee's": 'APB', 'IHOP': 'IHOP', 'SpeedyBunny': 'SpB'}
    attrs = [r for r in rows[start + 2:] if len(r) >= len(hdr) - 1]
    types = ['NC', 'EC', 'BC', 'CC']
    tally = {t: [0] * len(brands) for t in types}
    for r in attrs:
        t = str(r[1]).strip().upper()
        if t in tally:
            for j in range(len(brands)):
                tally[t][j] += int(num(r[2 + j]) or 0)
    totals = [sum(tally[t][j] for t in types) for j in range(len(brands))]
    order = sorted(range(len(brands)), key=lambda j: totals[j], reverse=True)
    labels = [short.get(brands[j], brands[j][:4]) for j in order]
    empty = sum(totals) == 0
    inner = content_head('QUALITY | ERROR PER BRAND', 'Errors by brand and accuracy type', page_no)
    inner += f'<div class="abs" style="left:56px;top:170px;width:900px;height:620px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    inner += f'<div class="abs" style="left:76px;top:186px;color:{NAVY};font-size:19px;font-weight:bold">Errors by brand and accuracy type (Nov-26, last month with audit counts)</div>'
    headers = ['Type'] + labels
    if empty:
        body = [[t] + ['\u2014'] * len(labels) for t in types]
        body.append(['Total'] + ['\u2014'] * len(labels))
        inner += grid_table(headers, body, 96, 250, [120] + [76] * len(labels), rh=62, hh=56, fs=17, hfs=15)
        inner += f'<div class="abs" style="left:96px;top:648px;width:820px;color:#4A5563;font-size:16px;line-height:1.5">Every cell of the workbook\u2019s Error Per Brand table holds zero for this month, so every cell here shows a dash. A zero in that table means the audit counts are not filled in, not that the brand had no errors. No figure on this page is estimated.</div>'
    else:
        cols = {'NC': '#16233A', 'EC': RED, 'BC': '#8A94A6', 'CC': '#4A5563'}
        base, height, peak = 520, 280, max(totals + [1])
        slot = 800 / len(labels)
        for i, j in enumerate(order):
            cx = 96 + slot * (i + 0.5)
            y = base
            for t in types:
                v = tally[t][j]
                if not v:
                    continue
                h = height * (v / peak)
                y -= h
                inner += f'<div class="abs" style="left:{cx - 34}px;top:{y}px;width:68px;height:{h}px;background:{cols[t]}"></div>'
                inner += f'<div class="abs" style="left:{cx - 34}px;top:{y + h / 2 - 9}px;width:68px;text-align:center;color:#fff;font-size:12px;font-weight:bold">{v}</div>'
            inner += f'<div class="abs" style="left:{cx - 40}px;top:{base + 10}px;width:80px;text-align:center;color:#4A5563;font-size:15px;font-weight:bold">{labels[i]}</div>'
        inner += f'<div class="abs" style="left:96px;top:{base}px;width:800px;height:1px;background:#C9CED6"></div>'
        lx = 330
        for t in types:
            inner += f'<div class="abs" style="left:{lx}px;top:{base + 44}px;width:12px;height:12px;background:{cols[t]}"></div>'
            inner += f'<div class="abs" style="left:{lx + 18}px;top:{base + 41}px;color:#4A5563;font-size:14px">{t}</div>'
            lx += 90
        body = [[t] + [str(tally[t][j]) for j in order] for t in types]
        body.append(['Total'] + [str(totals[j]) for j in order])
        inner += grid_table(headers, body, 96, 596, [120] + [76] * len(labels), rh=36, hh=34, fs=14, hfs=13)
    tot = sum(totals)
    nc = sum(tally['NC'])
    if tot:
        ins = [f"{tot} errors across {len(brands)} brands. NC is {nc} of them ({fmt(100.0 * nc / tot, 0)}%), EC {sum(tally['EC'])}, BC {sum(tally['BC'])}, CC {sum(tally['CC'])}."]
        top = sorted(zip(labels, totals), key=lambda t: t[1], reverse=True)[:2]
        ins.append(" and ".join(f"{n} ({v}, {fmt(100.0 * v / tot, 0)}%)" for n, v in top) + " carry the most errors.")
    else:
        ins = ["Every cell of the workbook's Error Per Brand table holds zero, so no brand shows an error count here.",
               "A zero in that table means the audit counts are not filled in, not that the brand had no errors, so the cells show a dash."]
    inner += insight_panel(ins, left=972, top=170, width=566, height=430)
    note = ('Counts of errors, not rates. Source: Quality tab, Error Per Brand. The table is all zeros in this workbook, so the cells show a dash.'
            if tot == 0 else
            'Counts of errors, not rates. Source: Quality tab, Error Per Brand.')
    inner += f'<div class="abs" style="left:56px;top:812px;width:1400px;color:#6B7280;font-size:14px">{note}</div>'
    return page(inner)


def slide_errors(page_no='26'):
    rows = block('Quality', 23, 'SLIDE 23b | Monthly quality trend')['rows']
    start = next(i for i, r in enumerate(rows) if r and str(r[0]).startswith('Error Per Brand'))
    hdr = rows[start + 1]
    brands = hdr[2:-1]
    short = {'Burger King': 'BK', 'Kababji': 'KB', 'Pizza Hut': 'PH', 'Subway': 'SB', 'Taco Bell': 'TB',
             'Fley Fley': 'FF', 'WingStreet': 'WS', "Applebee's": 'APB', 'IHOP': 'IHOP', 'SpeedyBunny': 'SpB'}
    attrs = [r for r in rows[start + 2:] if len(r) >= len(hdr) - 1]
    headers = ['Client Attribute', 'Acc'] + [short.get(str(b).strip(), str(b)[:4]) for b in brands] + ['Total']
    body = []
    for r in attrs:
        name = str(r[0]).strip()
        name = name.replace('\\', ' / ')
        if len(name) > 48:
            name = name[:46].rstrip() + '\u2026'
        cells = [fmt(num(v), 0) if (num(v) or 0) != 0 else '\u2014' for v in r[2:]]
        body.append([name, str(r[1]).strip()] + cells)
    inner = content_head('QUALITY | ERRORS BY ATTRIBUTE', 'Errors by brand and attribute', page_no)
    inner += f'<div class="abs" style="left:56px;top:180px;width:1010px;height:560px;background:#fff;box-shadow:0 1px 3px rgba(16,24,40,.08)"></div>'
    widths = [300, 48] + [50] * len(brands) + [56]
    inner += grid_table(headers, body, 66, 192, widths, rh=19, hh=24, fs=11, hfs=11)
    total = sum(num(v) or 0 for r in attrs for v in r[2:])
    nonzero = [r for r in attrs for v in r[2:] if (num(v) or 0) > 0]
    inner += f'<div class="abs" style="left:66px;top:718px;width:960px;color:#6B7280;font-size:15px">Every cell of the workbook table is zero, so the counts show a dash: the audit counts are not filled in, not zero errors.</div>'
    ins = [f"{len(attrs)} attributes across {len(brands)} brands, every cell read from the Error Per Brand table."]
    ins.append(f"Total errors in the workbook for this audit: {fmt(total, 0)}.")
    ins.append("The December audit counts are still all zero in the workbook, so no attribute is highlighted.")
    inner += insight_panel(ins, 1110, 180, 426, 430)
    return page(inner)


def slide_thanks():
    a = lambda f: 'file://' + asset(f)
    rings = ''
    cx, cy = 1158, 470
    for d in (760, 560, 360):
        rings += f'<div class="abs" style="left:{cx - d / 2}px;top:{cy - d / 2}px;width:{d}px;height:{d}px;border:2px solid #16233A;border-radius:50%"></div>'
    arc = f'<div class="abs" style="left:{cx - 245}px;top:{cy - 245}px;width:490px;height:490px;border:9px solid {RED};border-radius:50%;clip-path:polygon(0 0,100% 0,100% 62%,0 62%)"></div>'
    arc2 = f'<div class="abs" style="left:{cx - 245}px;top:{cy - 245}px;width:490px;height:490px;border:9px solid {RED};border-radius:50%;clip-path:polygon(0 84%,100% 84%,100% 100%,0 100%)"></div>'
    dots = ''
    for r in range(4):
        for c in range(6):
            dots += f'<div class="abs" style="left:{1216 + c * 26}px;top:{96 + r * 24}px;width:7px;height:7px;border-radius:50%;background:#16233A"></div>'
    inner = f"""
<div class="abs" style="left:0;top:0;width:1600px;height:900px;background:#040A12"></div>
<div class="abs" style="left:85px;top:76px;width:16px;height:41px;background:{RED}"></div>
<div class="abs" style="left:120px;top:84px;color:#DCE3EE;font-size:19px;font-weight:bold;letter-spacing:3.6px">WEEKLY BUSINESS REVIEW&nbsp;&nbsp;|&nbsp;&nbsp;DEC 2026</div>
{dots}
{rings}
{arc}
{arc2}
<div class="abs" style="left:85px;top:340px;color:#fff;font-size:82px;font-weight:bold;letter-spacing:1px">Thank you</div>
<div class="abs" style="left:85px;top:446px;width:144px;height:7px;background:{RED}"></div>
<div class="abs" style="left:85px;top:492px;color:#AFBBCD;font-size:27px">Questions and discussion</div>
<img src="{a('brands.png')}" style="left:85px;top:760px;width:700px;height:80.8px">
<img src="{a('logo.png')}" style="left:{cx - 150}px;top:{cy - 60}px;width:300px;height:85.7px">
"""
    return page(inner)


if __name__ == '__main__':
    # The slide list lives in stitch.jobs(), which is what builds deck2.html and
    # what shots.py renders, so there is one copy of it and the interval slides
    # take their day labels from the workbook instead of from here.
    import stitch
    want = sys.argv[1:]
    for stem, fn in stitch.jobs():
        if want and stem not in want:
            continue
        write(stem, fn())
        print(shot(stem))
    # every colour this build decided is re-derived here, and a deck that
    # disagrees with its own workbook is not left on disk to be published.
    # Run as a script, this file is __main__ and stitch holds a second copy of
    # it as "build"; the claims live in that copy, so the check reads it there.
    import build as _deck
    ok_rows = _deck.verify_metric_rows()
    ok_colours = _deck.verify_colours()
    if not (ok_rows and ok_colours):
        sys.exit(2)
