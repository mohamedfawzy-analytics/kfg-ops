"""Record the deck pull in kfg_pull_log with source='wbr'.

The dashboard's own rows keep source='action' (or whatever they already carry);
this only ever inserts a new row, so the two pulls stay distinguishable.
"""
import os
import pg8000.native

db = pg8000.native.Connection(
    user=os.environ['KFG_DB_USER'], password=os.environ['KFG_DB_PASSWORD'],
    host=os.environ['KFG_DB_HOST'], database='postgres', port=5432)

ok = str(os.environ.get('KFG_OK', 'false')).lower() == 'true'
db.run("""insert into public.kfg_pull_log (ran_at, ok, note, source)
          values (now(), :ok, :note, 'wbr')""",
       ok=ok, note='wbr deck pull' if ok else 'wbr deck pull failed')
print('logged source=wbr ok=%s' % ok)
