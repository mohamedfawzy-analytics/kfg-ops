"""Write the WBR deck blocks into wbr_blocks / wbr_meta.

Reads the workbook the workflow fetched (KFG_XL), runs the deck builder that
lives next to this file (gen_deck.py, OUT from KFG_OUT), then stores the deck
one row per slide. It writes only wbr_* - no daily_* table is ever touched.
"""
import json, os, subprocess, sys, datetime
import pg8000.native

XL = os.environ['KFG_XL']
META = {}
try:
    META = json.load(open(XL + '.json', encoding='utf-8'))
except Exception:
    META = {}
OUT = os.environ.get('KFG_OUT', '/tmp/deck.js')
PERIOD_FROM = os.environ.get('KFG_PERIOD_FROM', '2026-12-01')
PERIOD_TO = os.environ.get('KFG_PERIOD_TO', '2026-12-15')

env = dict(os.environ, KFG_XL=XL, KFG_OUT=OUT)
subprocess.run([sys.executable, os.path.join(os.path.dirname(__file__), '..', 'wbr', 'gen_deck.py')],
               check=True, env=env)

raw = open(OUT, encoding='utf-8').read()
raw = raw[raw.index('{'):raw.rindex('}') + 1]
deck = json.loads(raw)
slides = deck.get('slides') or deck.get('S') or []
if not slides:
    sys.exit('deck builder produced no slides')

db = pg8000.native.Connection(
    user=os.environ['KFG_DB_USER'], password=os.environ['KFG_DB_PASSWORD'],
    host=os.environ['KFG_DB_HOST'], database='postgres', port=5432)

for i, sl in enumerate(slides, start=1):
    db.run("""insert into public.wbr_blocks (block_key, slide_no, period_from, period_to, payload, pulled_at)
              values (:k, :n, :pf, :pt, :p::jsonb, now())
              on conflict (block_key, period_from, period_to)
              do update set payload = excluded.payload, slide_no = excluded.slide_no, pulled_at = now()""",
           k='slide.%d' % i, n=i, pf=PERIOD_FROM, pt=PERIOD_TO, p=json.dumps(sl, ensure_ascii=False))

db.run("""insert into public.wbr_meta (id, workbook_file_name, period_from, period_to, slide_count, pulled_at, ok, note)
          values (1, :f, :pf, :pt, :n, now(), true, :note)
          on conflict (id) do update set workbook_file_name = excluded.workbook_file_name,
            period_from = excluded.period_from, period_to = excluded.period_to,
            slide_count = excluded.slide_count, pulled_at = now(), ok = true, note = excluded.note""",
       f=META.get('name') or os.path.basename(XL), pf=PERIOD_FROM, pt=PERIOD_TO, n=len(slides),
       note='deck blocks' + ((' | modified ' + META['modified']) if META.get('modified') else ''))
print('wrote %d slides' % len(slides))
"""Write the WBR deck blocks into wbr_blocks / wbr_meta.

Reads the workbook the workflow fetched (KFG_XL), runs the deck builder that
lives next to this file (gen_deck.py, OUT from KFG_OUT), then stores the deck
one row per slide. It writes only wbr_* - no daily_* table is ever touched.
"""
import json, os, subprocess, sys, datetime
import pg8000.native

XL = os.environ['KFG_XL']
OUT = os.environ.get('KFG_OUT', '/tmp/deck.js')
PERIOD_FROM = os.environ.get('KFG_PERIOD_FROM', '2026-12-01')
PERIOD_TO = os.environ.get('KFG_PERIOD_TO', '2026-12-15')

env = dict(os.environ, KFG_XL=XL, KFG_OUT=OUT)
subprocess.run([sys.executable, os.path.join(os.path.dirname(__file__), '..', 'wbr', 'gen_deck.py')],
               check=True, env=env)

raw = open(OUT, encoding='utf-8').read()
raw = raw[raw.index('{'):raw.rindex('}') + 1]
deck = json.loads(raw)
slides = deck.get('slides') or deck.get('S') or []
if not slides:
    sys.exit('deck builder produced no slides')

db = pg8000.native.Connection(
    user=os.environ['KFG_DB_USER'], password=os.environ['KFG_DB_PASSWORD'],
    host=os.environ['KFG_DB_HOST'], database='postgres', port=5432)

for i, sl in enumerate(slides, start=1):
    db.run("""insert into public.wbr_blocks (block_key, slide_no, period_from, period_to, payload, pulled_at)
              values (:k, :n, :pf, :pt, :p::jsonb, now())
              on conflict (block_key, period_from, period_to)
              do update set payload = excluded.payload, slide_no = excluded.slide_no, pulled_at = now()""",
           k='slide.%d' % i, n=i, pf=PERIOD_FROM, pt=PERIOD_TO, p=json.dumps(sl, ensure_ascii=False))

db.run("""insert into public.wbr_meta (id, workbook_file_name, period_from, period_to, slide_count, pulled_at, ok, note)
          values (1, :f, :pf, :pt, :n, now(), true, :note)
          on conflict (id) do update set workbook_file_name = excluded.workbook_file_name,
            period_from = excluded.period_from, period_to = excluded.period_to,
            slide_count = excluded.slide_count, pulled_at = now(), ok = true, note = excluded.note""",
       f=os.path.basename(XL), pf=PERIOD_FROM, pt=PERIOD_TO, n=len(slides), note='deck blocks')
print('wrote %d slides' % len(slides))
