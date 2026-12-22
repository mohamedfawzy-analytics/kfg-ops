"""Write one row into public.kfg_pull_log at the end of a pull.

The dashboard reads the newest row to know that a pull finished and what it
wrote. Logging must never turn a good import into a failed run, so every
failure here is printed and swallowed.
"""
import datetime
import json
import os
import sys
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gate

# table -> does it carry metric_date
TABLES = [
    ('daily_agent_metrics', True),
    ('daily_whatsapp_metrics', True),
    ('daily_queue_fte', True),
    ('daily_op_metrics', True),
    ('daily_agent_brand_metrics', True),
    ('daily_brand_metrics', True),
    ('daily_agent_workforce', False),
]


def env(name, default=''):
    return os.environ.get(name) or default


def main():
    steps = {}
    for part in env('KFG_OUTCOMES').split():
        if '=' in part:
            k, v = part.split('=', 1)
            steps[k] = v
    status = 'ok' if steps and all(v == 'success' for v in steps.values()) else 'partial'
    started = env('KFG_RUN_STARTED') or None

    con = gate.connect()
    try:
        detail = {'steps': steps, 'tables': {}}
        for table, dated in TABLES:
            info = {'rows': int(con.run('select count(*) from public.' + table)[0][0])}
            if started:
                info['rows_new'] = int(con.run(
                    'select count(*) from public.' + table +
                    ' where created_at >= cast(:s as timestamptz)', s=started)[0][0])
            if dated:
                newest = con.run('select max(metric_date)::text from public.' + table)[0][0]
                info['newest_day'] = newest
            detail['tables'][table] = info
        con.run(
            'insert into public.kfg_pull_log (run_id, run_url, status, started_at, finished_at, detail)'
            ' values (:rid, :url, :st, cast(:started as timestamptz), now(), cast(:detail as jsonb))',
            rid=env('KFG_RUN_ID'), url=env('KFG_RUN_URL'), st=status,
            started=started, detail=json.dumps(detail))
        print('pull log row written: status=%s started=%s' % (status, started))
    finally:
        con.close()


if __name__ == '__main__':
    try:
        main()
    except Exception:
        traceback.print_exc()
        print('::warning title=Pull log::the pull log row was not written')
