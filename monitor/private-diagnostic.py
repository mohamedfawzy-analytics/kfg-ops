"""Keep private workflow diagnostics in the already-connected database."""
import base64
import gzip
import os
from pathlib import Path
import re
import subprocess
import sys


def main():
    label, *paths = sys.argv[1:]
    run, attempt = os.environ['GITHUB_RUN_ID'], os.environ['GITHUB_RUN_ATTEMPT']
    if not (re.fullmatch('[0-9]{1,18}', run) and re.fullmatch('[0-9]{1,8}', attempt)
            and re.fullmatch('[a-z0-9_-]{1,70}', label)):
        raise ValueError('invalid diagnostic identity')
    env = os.environ.copy()
    for a, b in [('PGHOST','KFG_DB_HOST'),('PGUSER','KFG_DB_USER'),('PGPASSWORD','KFG_DB_PASSWORD')]:
        env[a] = env.get(a) or env[b]
    env.update(PGPORT='5432', PGDATABASE='postgres', PGSSLMODE='require')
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
    encoded = base64.b64encode(data).decode('ascii')
    query = f'''begin;
      insert into kfg_diagnostics.run_details(run_id,attempt,item,contents_gzip)
        values ({run},{attempt},'{label}',decode('{encoded}','base64'))
        on conflict (run_id,attempt,item) do update set contents_gzip=excluded.contents_gzip,saved_at=now();
      delete from kfg_diagnostics.run_details where saved_at < now()-interval '7 days';
      delete from kfg_diagnostics.run_details where (run_id,attempt,item) in (
        select run_id,attempt,item from kfg_diagnostics.run_details order by saved_at desc,run_id desc,item offset 32);
      commit;'''
    cmd = ['psql','-X','-q','-w','-v','ON_ERROR_STOP=1','-f','-']
    subprocess.run(cmd, input=query, text=True, env=env, capture_output=True, check=True)


if __name__ == '__main__':
    try:
        main()
    except Exception:
        raise SystemExit('Private diagnostics were not stored.') from None
