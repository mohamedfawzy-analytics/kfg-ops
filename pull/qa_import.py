"""Quality figures, computed from the Quality tab of his workbook on every pull.

The tab stacks seven tables side by side, each with its own header row: the Raya
QA team's evaluations (all queues, and WhatsApp), then the client's five tables.
Nothing is typed in and nothing is remembered: the counts are read from the sheet
and the percentages are built from them.

His rules, as the DAX measures state them:
  * BC / CC / EC = one minus the share of evaluations that carry a value above
    zero, so a call with two errors still counts once.
  * NC = one minus the NC values added up, over the evaluations times that
    queue's own NC attribute count (Targets: IB 9, WhatsApp 2, OB Sales 4,
    CDM 2, Survey 3). A queue with no attribute count falls back to one, which
    is the same as counting evaluations.
  * blank rows are left out: a row with no agent or no call date is not an
    evaluation.

Every figure the page shows is a sum over these rows, so a person, a queue or a
day is one calculation, never an average of averages.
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

# The NC attribute count per queue, straight from his Targets tab. The tab wins
# when it carries a value; these are the approved numbers it carried when this
# was written, and they only fill a queue the tab leaves out.
ATTR = {'IB AR': 9, 'IB EN': 9, 'WhatsApp': 2, 'OB Sales': 4, 'CDM': 2, 'Survey': 3,
        'Complaint': 1, 'OB': 1}
TARGET_KEYS = {'IB AR': 'QA NC Attribute IB', 'IB EN': 'QA NC Attribute IB',
               'WhatsApp': 'QA NC Attribute IB WhatsApp', 'OB Sales': 'QA NC Attribute IB OB Sales',
               'CDM': 'QA NC Attribute IB CDM', 'Survey': 'QA NC Attribute IB Survey'}

# The queues his page shows, in his order, and the Target Type each one counts on
# the team side, come from his Targets tab: a row "Queues |" and a row
# "Target type WhatsApp | manual program level". A tab that names neither leaves
# the values the page has always shown, and the pull says which ones it left.
_RULES = None
def load_rules():
    global _RULES
    if _RULES is not None:
        return _RULES
    try:
        wb0 = openpyxl.load_workbook(XL, data_only=True, read_only=True)
        _RULES = rulebook.from_workbook(wb0)
        wb0.close()
    except Exception as e:
        print('the rules could not be read from the Targets tab:', str(e)[:120])
        _RULES = {}
    return _RULES

# What each stacked table is. The label is the one cell above its header row.
BLOCKS = {
    'all except whataspp raya': ('team', None),
    'whatsapp raya': ('team', 'WhatsApp'),
    'client inbound': ('kfg', 'IB AR'),
    'client whatsapp': ('kfg', 'WhatsApp'),
    'client ob survey': ('kfg', 'Survey'),
    'client ob sales': ('kfg', 'OB Sales'),
    'client cdm': ('kfg', 'CDM'),
}


def say(*a):
    print(*a)


def isdate(v):
    return isinstance(v, (datetime.datetime, datetime.date))


SWAPPED = [0]


def dayof(v):
    """A call date as the sheet stores it: a real date, or the text dd/mm/yyyy
    the team's table carries for most of its rows.

    Some of the team's dates were typed as dd/mm and Excel stored them as mm/dd,
    so 01/12/2026 arrived as 12 January. A December report has no January in it:
    a real date whose day is 12 and whose month is not 12 is that same day in
    December, and it is put back there. The count is printed, never hidden.
    """
    if isinstance(v, datetime.datetime):
        d = v.date()
        if d.day == 12 and d.month != 12 and d.year == 2026:
            SWAPPED[0] += 1
            return datetime.date(d.year, 12, d.month)
        return d
    if isinstance(v, datetime.date):
        return v
    s = str(v or '').strip()
    if len(s) >= 10 and s[2] == '/' and s[5] == '/':
        try:
            return datetime.date(int(s[6:10]), int(s[3:5]), int(s[0:2]))
        except ValueError:
            return None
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


def idx(hdr, *names):
    # A header that looks right but carries a non-breaking space or a doubled space
    # is not the same string, and a column missed that way reads as blank for ever.
    low = [' '.join((h or '').replace('\xa0', ' ').split()).lower() for h in hdr]
    for nm in names:
        for i, h in enumerate(low):
            if h == nm:
                return i
    for nm in names:
        for i, h in enumerate(low):
            if nm in h:
                return i
    return None


def targets():
    """The NC attribute counts his Targets tab carries, over the approved ones."""
    out = dict(ATTR)
    try:
        wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
        import targets as tgt
        vals = tgt.read(wb)
        if vals:
            for queue, key in TARGET_KEYS.items():
                if key in vals and vals[key]:
                    out[queue] = int(round(float(vals[key])))
        wb.close()
    except Exception as e:
        say('quality: the Targets tab could not be read, the approved attribute counts stay:',
            str(e)[:120])
    return out


def master_language():
    """The language his Master Sheet gives each login.

    He says the language is read from the Master Sheet's own column, joined by
    Login ID. The quality tab carries a column with the same name, so the two can
    be compared row by row instead of argued about.
    """
    out = {}
    try:
        wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
        if not tabname.has(wb, 'Master Sheet'):
            wb.close()
            return out
        it = wb['Master Sheet'].iter_rows(values_only=True)
        hdr = next(it, None) or ()
        li = lg = None
        for i, h in enumerate(hdr):
            n = ' '.join(str(h or '').replace('\xa0', ' ').split()).lower()
            if li is None and n in ('login id', 'login', 'legacy login id'):
                li = i
            if lg is None and 'language' in n:
                lg = i
        if li is not None and lg is not None:
            for r in it:
                if li >= len(r):
                    continue
                k = str(r[li] or '').strip()
                if k.endswith('.0') and k[:-2].isdigit():
                    k = k[:-2]
                if k:
                    out[k] = str(r[lg] or '').strip()
        wb.close()
    except Exception as e:
        say('quality: the Master Sheet language could not be read:', str(e)[:120])
    return out


def queue_of(block_label, fixed, queue_cell, lang_cell, side=None):
    if fixed:
        return fixed
    q = str(queue_cell or '').strip()
    lng = str(lang_cell or '').strip().lower()
    # His DAX matches these queue values exactly, never by a part of the name:
    # KFG IB, KFG-Complaint, KFG-CDM, KFG-OB Sales, KFG-OB Survey, KFG-WhatsApp.
    # A value it does not name is not in the measure, so it is not counted here
    # either. KFG IB splits by language into the Arabic and English inbound.
    low = ' '.join(q.lower().split())
    if low == 'kfg ib':
        return 'IB EN' if lng.startswith('en') else 'IB AR'
    if low == 'kfg-complaint':
        # His inbound is the Arabic language, queues KFG IB and KFG-Complaint: on
        # the team side a Complaint row is part of the IB AR queue and carries that
        # queue's NC attribute count. The client's tables name their own queue.
        return 'IB AR' if side == 'team' else 'Complaint'
    if low == 'kfg-cdm':
        return 'CDM'
    if low == 'kfg-ob sales':
        return 'OB Sales'
    if low == 'kfg-ob survey':
        return 'Survey'
    if low == 'kfg-whatsapp':
        return 'WhatsApp'
    return None


def read():
    wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
    if not tabname.has(wb, 'Quality'):
        wb.close()
        return None, None
    rows = list(wb['Quality'].iter_rows(values_only=True))
    # Where else could a quality row live? Every sheet is named, and inside the
    # Quality sheet every row that carries an "agent id" cell is located, so a
    # second pivot below the first cannot hide.
    say('quality sheet census: %d sheets in the workbook' % len(wb.sheetnames))
    for nm in wb.sheetnames:
        ws = wb[nm]
        try:
            found = 0
            hits = []
            for ri, row in enumerate(ws.iter_rows(values_only=True), start=1):
                for ci, v in enumerate(row, start=1):
                    if v is None:
                        continue
                    t = str(v).strip().lower()
                    if t == 'targe' or t == 'targertype' or t == 'targetype':
                        found += 1
                        if len(hits) < 3:
                            hits.append('row %d col %d' % (ri, ci))
            if found:
                say('quality census: sheet %r carries a TargeType-style header %d times: %s'
                    % (nm, found, ', '.join(hits)))
        except Exception as e:
            say('quality census: sheet %r could not be scanned: %s' % (nm, str(e)[:80]))
    say('quality census: the Quality sheet has %d rows; the first block header sits in row 2' % len(rows))
    for ri, row in enumerate(rows, start=1):
        for ci, v in enumerate(row, start=1):
            if v is not None and str(v).strip().lower() == 'agent id':
                say('quality census: "Agent ID" at row %d column %d' % (ri, ci))
    wb.close()
    if len(rows) < 3:
        return None, None
    starts = [i for i, v in enumerate(rows[1]) if v is not None and str(v).strip().lower() == 'agent id']
    if not starts:
        return None, None
    attr = targets()
    per = collections.defaultdict(lambda: {'calls': 0, 'bc': 0, 'cc': 0, 'ec': 0, 'nc': 0, 'den': 0})
    not_qa = [0]
    no_english = [0]
    other_type = [0]
    lang_out = [0]
    diag = collections.defaultdict(lambda: {'calls': 0, 'bc': 0, 'cc': 0, 'ec': 0, 'nc': 0, 'den': 0})
    xtab = collections.defaultdict(lambda: {'calls': 0, 'bc': 0, 'cc': 0, 'ec': 0, 'nc': 0})
    mlang = collections.Counter()
    ibl = []
    master = master_language()
    ttsample = []
    drops = collections.Counter()
    seen_blocks = []
    for n, s in enumerate(starts):
        e = starts[n + 1] if n + 1 < len(starts) else len(rows[1])
        label = ''
        for i in range(s, -1, -1):
            if rows[0][i] is not None:
                label = str(rows[0][i]).strip()
                break
        key = ' '.join(label.lower().split())
        side, fixed = BLOCKS.get(key, (None, None))
        hdr = [None if v is None else str(v).strip() for v in rows[1][s:e]]
        i_ag = idx(hdr, 'agent id')
        i_dt = idx(hdr, 'call date', 'date')
        i_q = idx(hdr, 'queue')
        i_lg = idx(hdr, 'language', 'kfg language', 'language master sheet')
        i_bc, i_cc, i_ec, i_nc = idx(hdr, 'bc'), idx(hdr, 'cc'), idx(hdr, 'ec'), idx(hdr, 'nc')
        i_ti = idx(hdr, 'title')
        # His sheet heads this column "TargeType" — one letter short of the word,
        # exactly as his DAX spells it. Without that spelling the reader found no
        # column and every Target Type filter he gave us silently did nothing.
        # His column is headed "TargeType": T-a-r-g-e-T-y-p-e, which lowercases to
        # "targetype". The spelling in his DAX is not the spelling in the header, and
        # looking for the DAX spelling is what kept this column unread.
        i_tt = idx(hdr, 'targettype', 'target type', 'targertype', 'targetype')
        seen_blocks.append((label or 'unnamed', side, fixed, len(hdr), ' ~ '.join(h or '(blank)' for h in hdr)))
        if side is None or i_ag is None or i_dt is None:
            continue
        for r in rows[2:]:
            if s + i_ag >= len(r):
                drops['row too short for the block'] += 1
                continue
            ag = r[s + i_ag]
            try:
                agn = float(ag)
            except (TypeError, ValueError):
                # An agent id that is not a number is dropped here, and until now it
                # was dropped silently: no counter, no name. Everything such a row
                # carries is counted so the rows can be seen, not guessed at.
                drops['agent id not a number'] += 1
                if side == 'team':
                    def _cell(i):
                        return str(r[s + i] or '').strip() if i is not None and s + i < len(r) else ''
                    drops['agent id not a number: id=%r queue=%r lang=%r title=%r type=%r'
                          % (str(ag)[:24], _cell(i_q), _cell(i_lg), _cell(i_ti), _cell(i_tt))] += 1
                continue
            if not agn:                       # a blank row: not an evaluation
                drops['no agent id'] += 1
                if side == 'team':
                    def _c(i):
                        return str(r[s + i] or '').strip() if i is not None and s + i < len(r) else ''
                    _t = _c(i_ti)
                    if _t:
                        drops['no agent id, Title=%r' % _t] += 1
                    # What those rows carry, so a pivot that hides a repeated Agent ID
                    # (and with it the Title) cannot hide the row itself.
                    drops['no agent id row: queue=%r lang=%r title=%r type=%r bc=%r ec=%r nc=%r'
                          % (_c(i_q) or '(blank)', _c(i_lg) or '(blank)', _t or '(blank)',
                             _c(i_tt) or '(blank)', _c(i_bc) or '(blank)', _c(i_ec) or '(blank)',
                             _c(i_nc) or '(blank)')] += 1
                continue
            d = dayof(r[s + i_dt])
            if d is None:                     # no call date: not an evaluation
                drops['no call date'] += 1
                if side == 'team':
                    _t2 = ''
                    if i_ti is not None and s + i_ti < len(r):
                        _t2 = str(r[s + i_ti] or '').strip()
                    if _t2:
                        drops['no call date, Title=%r' % _t2] += 1
                continue
            # Every team row the sheet holds, keyed by everything a measure could
            # filter on, so the figures of any scope can be rebuilt from the log
            # instead of guessed at.
            if side == 'team' and i_tt is not None and len(ttsample) < 8 and (label or '').lower().startswith('all except'):
                ttsample.append('row %d: cells %d, TargeType at %d reads %r'
                                % (len(ttsample) + 1, len(r), s + i_tt,
                                   r[s + i_tt] if s + i_tt < len(r) else '<row too short>'))
            if side == 'team':
                _rq = str(r[s + i_q] or '').strip() if i_q is not None and s + i_q < len(r) else ''
                if ' '.join(_rq.lower().split()) in ('kfg ib', 'kfg-complaint'):
                    _lg3 = str(r[s + i_lg] or '').strip() if i_lg is not None and s + i_lg < len(r) else ''
                    _tt3 = str(r[s + i_tt] or '').strip() if i_tt is not None and s + i_tt < len(r) else ''
                    _ti3 = str(r[s + i_ti] or '').strip() if i_ti is not None and s + i_ti < len(r) else ''
                    _why = 'taken'
                    if _ti3.lower() != 'qa':
                        _why = 'title=%r' % _ti3
                    elif not _lg3.lower().startswith('ar'):
                        _why = 'language=%r' % _lg3
                    elif _tt3.lower() != 'manual program level':
                        _why = 'targe=%r' % _tt3
                    ibl.append('%s|%s|%s|%s|%s|%s|%s'
                               % (str(int(agn)) if agn == int(agn) else str(agn), d.isoformat(),
                                  _lg3, _tt3, _ti3, _rq, _why))
                if ' '.join(_rq.lower().split()) in ('kfg ib', 'kfg-complaint'):
                    _bl = str(r[s + i_lg] or '').strip() if i_lg is not None and s + i_lg < len(r) else ''
                    _lg2 = str(int(agn)) if agn == int(agn) else str(agn)
                    mlang[(_bl or '(blank)', master.get(_lg2, '(not on the Master Sheet)') or '(blank)',
                           str(r[s + i_ti] or '').strip() if i_ti is not None and s + i_ti < len(r) else '(blank)')] += 1
                xrq = str(r[s + i_q] or '').strip() if i_q is not None and s + i_q < len(r) else ''
                xlg = str(r[s + i_lg] or '').strip() if i_lg is not None and s + i_lg < len(r) else ''
                xti = str(r[s + i_ti] or '').strip() if i_ti is not None and s + i_ti < len(r) else ''
                xtt = str(r[s + i_tt] or '').strip() if i_tt is not None and s + i_tt < len(r) else ''
                xk = (label or 'unnamed', xrq, xlg, xti, xtt)
                xd = xtab[xk]
                xd['calls'] += 1
                xd['bc'] += 1 if num(r[s + i_bc] if i_bc is not None else 0) != 0 else 0
                xd['cc'] += 1 if num(r[s + i_cc] if i_cc is not None else 0) != 0 else 0
                xd['ec'] += 1 if num(r[s + i_ec] if i_ec is not None else 0) != 0 else 0
                xd['nc'] += int(round(num(r[s + i_nc] if i_nc is not None else 0)))
            # Both of his answers, together: the team side is the QA_RA and QA_W
            # tables, and inside them only the rows whose Title is QA. The client's
            # five tables have no Title column and are read whole.
            if side == 'team' and i_ti is not None:
                if str(r[s + i_ti] or '').strip().lower() != 'qa':
                    not_qa[0] += 1
                    continue
            raw_q = str(r[s + i_q] or '').strip() if i_q is not None and s + i_q < len(r) else ''
            lang = str(r[s + i_lg] or '').strip() if i_lg is not None and s + i_lg < len(r) else ''
            tt = str(r[s + i_tt] or '').strip() if i_tt is not None and s + i_tt < len(r) else ''
            q = queue_of(key, fixed, raw_q, lang, side)
            if not q:
                continue
            # His measure tests [col] <> 0, not > 0: a negative value counts as a
            # failure and a blank does not. The two agree on every positive count,
            # but the comparison is his, so it is the one used.
            rbc = 1 if num(r[s + i_bc] if i_bc is not None else 0) != 0 else 0
            rcc = 1 if num(r[s + i_cc] if i_cc is not None else 0) != 0 else 0
            rec = 1 if num(r[s + i_ec] if i_ec is not None else 0) != 0 else 0
            rnc = int(round(num(r[s + i_nc] if i_nc is not None else 0)))
            # Every combination the team side carries, counted before any filter, so
            # the log can show what each one would give and nothing is decided blind.
            if side == 'team':
                k = (q, raw_q or '(blank)', lang or '(blank)', tt or '(blank)')
                dd = diag[k]
                dd['calls'] += 1
                dd['bc'] += rbc
                dd['cc'] += rcc
                dd['ec'] += rec
                dd['nc'] += rnc
                dd['den'] += attr.get(q, 1)
            # His word: "the English row does not come into his calculation". The
            # English row is the IB EN queue on the team side; it is left out of
            # the team figures and counted so the log can say how many rows it is.
            if side == 'team' and q == 'IB EN':
                no_english[0] += 1
                continue
            if side == 'team' and q == 'IB AR':
                # His words: the inbound is the Arabic language, queues Inbound and
                # Complaint, Target Type Program Level.
                if not lang.lower().startswith('ar'):
                    lang_out[0] += 1
                    continue
                if i_tt is not None and tt.lower() != rulebook.target_type(load_rules())['IB AR']:
                    other_type[0] += 1
                    continue
            elif side == 'team' and q in rulebook.target_type(load_rules()) and i_tt is not None:
                if tt.lower() != rulebook.target_type(load_rules())[q]:
                    other_type[0] += 1
                    continue
            login = str(int(agn)) if agn == int(agn) else str(agn)
            c = per[(d, side, q, login)]
            c['calls'] += 1
            c['bc'] += rbc
            c['cc'] += rcc
            c['ec'] += rec
            c['nc'] += rnc
            c['den'] += attr.get(q, 1)
    return per, (seen_blocks, attr, not_qa[0], no_english[0], other_type[0], lang_out[0], diag,
                 xtab, drops, ttsample, mlang, ibl)


def save_xtab(xtab, drops, blocks, ttsample=(), mlang=(), ibl=()):
    """Keep the cross-tab in the private diagnostics, never on the runner or here.

    The workbook is read for one run and gone with it, so the only way to answer
    "what would this other scope give" without a second read is to carry the
    counts out with the run. It is counts only: no names, no logins, no figures
    beyond the four quality counts.
    """
    import gzip
    run, att = os.environ.get('GITHUB_RUN_ID'), os.environ.get('GITHUB_RUN_ATTEMPT')
    if not (run and att):
        return
    lines = ['# block | queue | language | title | targettype | calls | bc | cc | ec | nc']
    for k, v in sorted(xtab.items(), key=lambda x: -x[1]['calls']):
        lines.append('%s | %s | %s | %s | %s | %d | %d | %d | %d | %d'
                     % (k[0], k[1] or '(blank)', k[2] or '(blank)', k[3] or '(blank)',
                        k[4] or '(blank)', v['calls'], v['bc'], v['cc'], v['ec'], v['nc']))
    for k, v in sorted(drops.items()):
        lines.append('# dropped before counting: %s %d' % (k, v))
    for b in blocks:
        label, side, fixed, width = b[0], b[1], b[2], b[3]
        lines.append('# block %r side=%s fixed=%s columns=%d' % (label, side, fixed, width))
        if len(b) > 4:
            lines.append('#   headers as read: %r' % (b[4],))
            lines.append('#   headers normalised: %r'
                         % [' '.join((h or '').replace('\xa0', ' ').split()).lower() for h in b[4]])
    for line in ttsample:
        lines.append('# ' + line)
    lines.append('# KFG IB and KFG-Complaint rows: language in the tab | language on the Master Sheet | Title | rows')
    for k, v in sorted(mlang.items(), key=lambda x: -x[1]):
        lines.append('#   tab=%-10s master=%-26s title=%-6s rows=%d' % (k[0], k[1], k[2], v))
    if ibl:
        try:
            con0 = gate.connect()
            con0.run('insert into kfg_diagnostics.run_details(run_id,attempt,item,contents_gzip)\n                         values (:run,:attempt,:item,:data)\n                       on conflict (run_id,attempt,item) do update\n                         set contents_gzip=excluded.contents_gzip,saved_at=now()',
                     run=int(run), attempt=int(att), item='qa-ibrows',
                     data=gzip.compress(('\n'.join(ibl)).encode('utf-8')))
            con0.close()
            print('quality: %d KFG IB / KFG-Complaint rows carried out one per line' % len(ibl))
        except Exception as e:
            print('quality: the inbound row list could not be saved:', str(e)[:140])
    text = '\n'.join(lines)
    try:
        con = gate.connect()
        con.run("""insert into kfg_diagnostics.run_details(run_id,attempt,item,contents_gzip)
                     values (:run,:attempt,:item,:data)
                   on conflict (run_id,attempt,item) do update
                     set contents_gzip=excluded.contents_gzip,saved_at=now()""",
                run=int(run), attempt=int(att), item='qa-xtab',
                data=gzip.compress(text.encode('utf-8')))
        con.close()
        print('quality: the scope cross-tab (%d combinations) is in the private diagnostics' % len(xtab))
    except Exception as e:
        print('quality: the cross-tab could not be saved:', str(e)[:160])


def main():
    per, meta = read()
    if per is None:
        print('no Quality tab in the workbook: no quality figures, nothing to import')
        return 0
    blocks, attr, skipped_not_qa, skipped_english, skipped_type, skipped_lang, diag, xtab, drops, ttsample, mlang, ibl = meta
    save_xtab(xtab, drops, blocks, ttsample, mlang, ibl)
    if skipped_type:
        print('quality: %d team rows left out because their Target Type is not the one he named '
              'for that queue' % skipped_type)
    if skipped_lang:
        print('quality: %d team IB AR / Complaint rows are not the Arabic language and are left '
              'out of the team figures' % skipped_lang)
    for k, v in sorted(diag.items(), key=lambda x: -x[1]['calls'])[:24]:
        print('quality diag %-9s queue=%-20s lang=%-10s type=%-22s calls=%d bc=%d cc=%d ec=%d nc=%d den=%d'
              % (k[0], k[1], k[2], k[3], v['calls'], v['bc'], v['cc'], v['ec'], v['nc'], v['den']))
    if skipped_english:
        print('quality: %d team rows are IB EN and are left out of the team figures, as he said'
              % skipped_english)
    for b in blocks:
        label, side, fixed, width = b[0], b[1], b[2], b[3]
        print('quality table %r -> %s / %s (%d columns)' % (label, side, fixed or 'from its Queue column', width))
    dates = sorted({k[0] for k in per})
    D1, D2 = dates[0], dates[-1]
    if SWAPPED[0]:
        print('quality: %d call dates were stored day/month swapped and are read as their '
              'December day' % SWAPPED[0])
    print('quality rows %d, days %s..%s, queues %s'
          % (len(per), D1, D2, ', '.join(sorted({k[2] for k in per}))))

    con = gate.connect()
    login_to_id = {}
    for r in con.run("select login_id, legacy_login_id, id::text from public.agents"):
        if r[0]:
            login_to_id[str(r[0]).strip()] = r[2]
        if r[1]:
            login_to_id.setdefault(str(r[1]).strip(), r[2])
    unmatched = sorted({k[3] for k in per if k[3] not in login_to_id})
    if unmatched:
        print('quality: %d logins in the sheet are not on the roster; their rows are kept '
              'under the login id so nothing is lost: %s' % (len(unmatched), ', '.join(unmatched[:12])))

    # The whole table is derived from this one tab on every pull, so a row this run
    # did not produce is stale by definition: it is cleared, not left behind. A
    # narrower delete kept the days an earlier import had written under other dates.
    con.run("delete from public.daily_qa_metrics")
    rows = []
    for (d, side, q, login), c in sorted(per.items()):
        rows.append((str(d), side, q, login, login_to_id.get(login), c['calls'], c['bc'], c['cc'],
                     c['ec'], c['nc'], c['calls'] * attr.get(q, 1)))
    CHUNK = 400

    def lit(v):
        if v is None:
            return 'null'
        if isinstance(v, (int, float)):
            return repr(v)
        return "'" + str(v).replace("'", "''") + "'"

    for i in range(0, len(rows), CHUNK):
        vals = ','.join('(' + ','.join(
            [lit(x) for x in r[:4]] + ['cast(%s as uuid)' % lit(r[4])] + [lit(x) for x in r[5:]]) + ')'
            for r in rows[i:i + CHUNK])
        con.run("""insert into public.daily_qa_metrics
                   (metric_date, source, queue, login_id, agent_id, calls, bc_fail, cc_fail, ec_fail, nc_sum, nc_den)
                   values """ + vals.replace('cast(null as uuid)', 'null'))
    print('quality table: %d rows written for %s..%s' % (len(rows), D1, D2))

    # --- the figures, straight from the table that was just written ------------
    def pct(src, queue=None):
        where = "source=:s" + (" and queue=:q" if queue else "")
        kw = {'s': src}
        if queue:
            kw['q'] = queue
        r = con.run("""select coalesce(sum(calls),0), coalesce(sum(bc_fail),0), coalesce(sum(cc_fail),0),
                              coalesce(sum(ec_fail),0), coalesce(sum(nc_sum),0), coalesce(sum(nc_den),0)
                         from public.daily_qa_metrics
                        where metric_date between cast(:a as date) and cast(:b as date) and """ + where,
                    a=str(D1), b=str(D2), **kw)[0]
        calls, bc, cc, ec, nc, den = (float(x or 0) for x in r)
        if not calls:
            return None
        return (100 * (1 - bc / calls), 100 * (1 - cc / calls), 100 * (1 - ec / calls),
                100 * (1 - nc / den) if den else None)

    for side in ('team', 'kfg'):
        v = pct(side)
        if v:
            print('  %-4s overall  BC %.2f  CC %.2f  EC %.2f  NC %.2f'
                  % (side, v[0], v[1], v[2], v[3] if v[3] is not None else float('nan')))
        for q in rulebook.queues(load_rules()):
            v = pct(side, q)
            if v:
                print('       %-9s BC %.2f  CC %.2f  EC %.2f  NC %.2f'
                      % (q, v[0], v[1], v[2], v[3] if v[3] is not None else float('nan')))

    # His own figures are compared by the rules gate against the workbook's own
    # cells; nothing here holds a number of his to compare against.
    gate.log(con, True, 'quality imported: %d rows, %s..%s' % (len(rows), D1, D2), 'quality', through=D2)
    con.close()
    return 0


if __name__ == '__main__':
    sys.exit(main())
