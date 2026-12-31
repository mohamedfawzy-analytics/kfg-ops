"""One publication marker for one workbook run.

The page can only trust the figures if every table it reads came from the same
workbook, written by the same run. The pull writes this marker in the existing
status table:

  pending  before the first writer starts
  ready    only after every writer and every gate passed on one period
  failed   when any job failed, was skipped, or the period disagrees

The page reads it before and after its own reads, so a read that lands inside a
pull is a wait, never a half-written set of figures.
"""
import json
import os
import re
import sys

import gate

SOURCE = 'dashboard-release'
REQUIRED = {'rules', 'roster', 'workforce', 'action', 'operators', 'fte', 'perf', 'whatsapp', 'brand-aht', 'targets'}
DATED = {'workforce', 'action', 'operators', 'fte', 'perf', 'whatsapp', 'targets'}
# His rules report, they do not veto. The row still has to be written and its
# verdict is still logged and shown, but a broken rule no longer stops the page
# from publishing (he confirmed this on 31 Dec 2026). Every other row below keeps
# its veto, so a table that failed its import or its gate still blocks.
ADVISORY = {'rules'}


def run_id(env=os.environ):
    parts = (env['GITHUB_RUN_ID'], env['GITHUB_RUN_ATTEMPT'])
    if any(not re.fullmatch(r'\d{1,18}', v) for v in parts):
        raise ValueError('Invalid run identity')
    return ':'.join(parts)


def note(run, state):
    return json.dumps({'state': state, 'run': run}, separators=(',', ':'))


def owner(value):
    """(run number, attempt) of the run a marker note names, or (0, 0)."""
    try:
        seq, attempt = str(json.loads(value or '{}').get('run') or '').split(':')[:2]
        return int(seq), int(attempt)
    except (ValueError, TypeError, AttributeError):
        return 0, 0


def begin(con, run):
    seq, attempt = (int(x) for x in run.split(':'))
    con.run('begin')
    try:
        rows = con.run('select note from public.kfg_pull_status where source=:src for update', src=SOURCE)
        if rows and owner(rows[0][0]) > (seq, attempt):
            raise RuntimeError('A newer workbook run already owns publication')
        con.run('''insert into public.kfg_pull_status(source,ran_at,ok,workbook_through,note)
                   values(:src,clock_timestamp(),true,null,:pending)
                   on conflict(source) do update set ran_at=excluded.ran_at,ok=true,
                   workbook_through=null,note=excluded.note''', src=SOURCE, pending=note(run, 'pending'))
        con.run('commit')
    except BaseException:
        con.run('rollback')
        raise


def finish(con, run, jobs_ok):
    con.run('begin')
    try:
        rows = con.run('''select ran_at from public.kfg_pull_status
                       where source=:src and note=:pending for update''',
                       src=SOURCE, pending=note(run, 'pending'))
        if not rows:
            raise RuntimeError('This run does not own the publication marker')
        started = rows[0][0]
        result = con.run('''select source, ok, workbook_through from public.kfg_pull_status
                        where ran_at>=:started''', started=started)
        ledger = {source: (ok, through) for source, ok, through in result}
        through = ledger.get('perf', (False, None))[1]
        through = str(through)[:10] if through is not None else None
        good = bool(jobs_ok) and through is not None and all(
            source in ledger
            and (ledger[source][0] is True or source in ADVISORY)
            and (source not in DATED or str(ledger[source][1])[:10] == through)
            for source in REQUIRED)
        con.run('''update public.kfg_pull_status
                set ran_at=clock_timestamp(),ok=:ok,workbook_through=cast(:through as date),note=:value
                where source=:src and note=:pending''',
                ok=good, through=through if good else None,
                value=note(run, 'ready' if good else 'failed'), src=SOURCE, pending=note(run, 'pending'))
        con.run('commit')
        return good
    except BaseException:
        con.run('rollback')
        raise



def settle(con, run, through, state):
    """Close this run's own pending marker after a run that imported nothing.

    Every pull marks publication pending before it looks at the workbook, and only
    a run that imports finishes that marker. A run that finds the workbook
    unchanged therefore left it pending for ever: the page kept saying a pull was
    running and refused to trust a live read. Such a run wrote nothing, so the set
    already on the page is still the one to trust - it is closed as ready for the
    period the pin remembers, and only when every table the page reads still
    agrees on that period.
    """
    marker = state.get(SOURCE)
    if not marker or marker[2] != note(run, 'pending'):
        return False          # nothing of this run's is pending: leave the marker alone
    for source in REQUIRED:
        row = state.get(source)
        if not row or (row[0] is not True and source not in ADVISORY):
            return False
        if source in DATED and str(row[1])[:10] != str(through)[:10]:
            return False
    con.run("""update public.kfg_pull_status
               set ran_at=clock_timestamp(), ok=true,
                   workbook_through=cast(:through as date), note=:value
               where source=:src and note=:pending""",
            through=through, value=note(run, 'ready'), src=SOURCE, pending=note(run, 'pending'))
    return True

def main():
    con = gate.connect()
    try:
        run = run_id()
        if sys.argv[1:] == ['begin']:
            begin(con, run)
            print('Workbook run started; publication is waiting on its gates.')
            return 0
        if sys.argv[1:] not in (['finish', 'true'], ['finish', 'false']):
            raise ValueError('Use begin or finish <true|false>')
        if finish(con, run, sys.argv[2] == 'true'):
            print('All tables passed for one workbook run; publication ready.')
            return 0
        print('Workbook run did not clear the publication gates.')
        return 1
    finally:
        con.close()


if __name__ == '__main__':
    sys.exit(main())
