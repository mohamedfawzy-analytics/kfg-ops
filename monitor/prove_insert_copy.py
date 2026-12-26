"""Prove the three batched importers' insert path against a copy schema.

Never runs against his tables: every statement resolves inside the schema named
by KFG_PROVE_SCHEMA (default kfg_copy), and the search_path holds that schema
alone, so a table missing from the copy fails the run instead of quietly
falling through to public.

Used by .github/workflows/prove-insert.yml, which is manual only. The copy is
built by hand in the project's SQL editor from the live tables with one day
removed, so a green run means: the importers created that day's rows, the gate
compared them to the workbook and passed, and his own tables were never written.
"""
import os
import re
import runpy
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, '..', 'pull'))

import gate  # noqa: E402  (the path above has to come first)

SCHEMA = os.environ.get('KFG_PROVE_SCHEMA', 'kfg_copy')
if not re.match(r'^[a-z_][a-z0-9_]*$', SCHEMA) or SCHEMA == 'public':
    raise SystemExit('refusing to run: %r is not a copy schema' % SCHEMA)

_real_connect = gate.connect


def connect():
    con = _real_connect()
    con.run('set search_path to %s' % SCHEMA)
    print('search_path:', con.run('show search_path')[0][0], flush=True)
    return con


gate.connect = connect

for module in ('wa_import', 'fte_import', 'import_brand'):
    print('==== %s' % module, flush=True)
    sys.argv = [module]
    runpy.run_module(module, run_name='__main__')
