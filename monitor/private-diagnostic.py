"""Keep private workflow diagnostics in the already-connected database."""
import gzip
import os
from pathlib import Path
import re
import sys

import pg8000.native as pg


def connection():
    """The same client and credentials every importer already uses.

    psql is not installed on the runner, so the write goes through pg8000 like
    the rest of the pull: KFG_DB_HOST / KFG_DB_USER / KFG_DB_PASSWORD.
    """
    password = os.environ.get('KFG_DB_PASSWORD')
    if not password:
        raise RuntimeError('KFG_DB_PASSWORD is not configured')
    return pg.Connection(user=os.environ['KFG_DB_USER'],
                         host=os.environ['KFG_DB_HOST'],
                         port=5432, database='postgres',
                         password=password, timeout=30)


def main():
    label, *paths = sys.argv[1:]
    run, attempt = os.environ['GITHUB_RUN_ID'], os.environ['GITHUB_RUN_ATTEMPT']
    if not (re.fullmatch('[0-9]{1,18}', run) and re.fullmatch('[0-9]{1,8}', attempt)
            and re.fullmatch('[a-z0-9_-]{1,70}', label)):
        raise ValueError('invalid diagnostic identity')
    chunks = []
    for index, path in enumerate(map(Path, paths)):
        if not path.is_file():
            continue
        with path.open('rb') as handle:
            contents = handle.read(2_000_000)
        if contents:
            chunks.append(('--- diagnostic %d ---\n' % index).encode('utf-8') + contents)
    if not chunks:
        return
    data = gzip.compress(b'\n'.join(chunks))
    if len(data) > 1_048_576:
        return
    con = connection()
    con.run('begin')
    con.run('''insert into kfg_diagnostics.run_details(run_id,attempt,item,contents_gzip)
                 values (:run,:attempt,:item,:data)
               on conflict (run_id,attempt,item) do update
                 set contents_gzip=excluded.contents_gzip,saved_at=now()''',
            run=int(run), attempt=int(attempt), item=label, data=data)
    con.run("delete from kfg_diagnostics.run_details where saved_at < now()-interval '7 days'")
    con.run('''delete from kfg_diagnostics.run_details where (run_id,attempt,item) in (
                 select run_id,attempt,item from kfg_diagnostics.run_details
                 order by saved_at desc,run_id desc,item offset 32)''')
    con.run('commit')


if __name__ == '__main__':
    try:
        main()
    except Exception:
        raise SystemExit('Private diagnostics were not stored.') from None
