"""Which workbook the last finished run imported, and is this run the same one.

A pull that has nothing to do should cost nothing. He uploads the workbook a few
times a day; the schedule asks every ten minutes, and every one of those runs
used to rewrite seven tables and take minutes. During that window the page has no
verified figures to show, which is the blank page he hit.

So a run first asks one question: is the workbook in Drive the one the last
finished run imported, and does the database still hold that run's tables whole?
Only when the answer is yes does it skip every importer.

  check <file_id> <sha256>   prints 'unchanged' or 'changed'
  record <file_id> <sha256>  remembers this workbook as the imported one

Both are read-mostly and idempotent. The pin lives in the existing status table
as one more source row, so nothing new has to be created in his database.
"""
import json
import os
import sys

import gate
import run_marker

PIN = 'workbook-pin'


def rows(con):
    return {source: (ok, through, note) for source, ok, through, note in con.run(
        'select source, ok, workbook_through, note from public.kfg_pull_status')}


def through_of(value):
    return str(value)[:10] if value is not None else None


def remembered(con):
    """(file_id, sha256, through) the last finished run imported, or None."""
    row = con.run('select note from public.kfg_pull_status where source=:s', s=PIN)
    if not row:
        return None
    try:
        note = json.loads(row[0][0] or 'null')
    except (ValueError, TypeError):
        return None
    if not isinstance(note, dict):
        return None
    file_id, sha, through = note.get('file_id'), note.get('sha256'), note.get('through')
    if not file_id or not sha or not through:
        return None
    return str(file_id), str(sha), through_of(through)


def whole(con, state, through):
    """Does every table the page reads still belong to one finished run?

    The same test the page makes: the run marker is ready, every source is ok,
    and every dated table carries the marker's period. A table that is stale or
    half written makes this run import again instead of skipping.
    """
    marker = state.get(run_marker.SOURCE)
    if not marker or marker[0] is not True:
        return False
    try:
        note = json.loads(marker[2] or 'null')
    except (ValueError, TypeError):
        return False
    if not isinstance(note, dict) or note.get('state') != 'ready':
        return False
    if through_of(marker[1]) != through:
        return False
    for source in run_marker.REQUIRED:
        row = state.get(source)
        if not row or row[0] is not True:
            return False
        if source in run_marker.DATED and through_of(row[1]) != through:
            return False
    return True


def check(con, file_id, sha256):
    known = remembered(con)
    if not known:
        print('no finished run has recorded its workbook yet', file=sys.stderr)
        return 'changed'
    if known[0] != file_id or known[1] != sha256:
        print('the workbook in Drive is not the one the last finished run imported', file=sys.stderr)
        return 'changed'
    state = rows(con)
    if not whole(con, state, known[2]):
        print('the tables no longer all belong to that run', file=sys.stderr)
        return 'changed'
    print('the workbook is unchanged since the run that is on the page (through %s)' % known[2],
          file=sys.stderr)
    return 'unchanged'


def record(con, file_id, sha256):
    state = rows(con)
    marker = state.get(run_marker.SOURCE)
    through = through_of(marker[1]) if marker else None
    if not through:
        # A run that failed leaves the marker pending and without a period. The
        # period the page is showing is the one the pin already remembers.
        known = remembered(con)
        through = known[2] if known else None
    if not through:
        print('no verified period to remember; the workbook pin was not written')
        return 1
    # This run opened a pending marker and imported nothing, so nothing else will
    # close it. Close it here, or the page keeps saying a pull is running.
    if run_marker.settle(con, run_marker.run_id(), through, state):
        print('the pending marker this run opened was closed for period %s' % through)
    note = json.dumps({'file_id': file_id, 'sha256': sha256, 'through': through},
                      separators=(',', ':'))
    gate.log(con, True, 'no new workbook: nothing was imported, the figures are the ones on the page',
             PIN, through=through)
    con.run('''insert into public.kfg_pull_status(source, ran_at, ok, workbook_through, note)
               values(:s, now(), true, cast(:t as date), :n)
               on conflict (source) do update set ran_at=now(), ok=true,
                 workbook_through=cast(:t as date), note=:n''', s=PIN, t=through, n=note)
    print('workbook remembered: %s through %s' % (file_id, through))
    return 0


def main():
    if len(sys.argv) != 4:
        sys.exit('Use: pin_state.py check|record <file_id> <sha256>')
    mode, file_id, sha256 = sys.argv[1], sys.argv[2], sys.argv[3]
    con = gate.connect()
    try:
        if mode == 'check':
            print(check(con, file_id, sha256))
            return 0
        if mode == 'record':
            return record(con, file_id, sha256)
        sys.exit('Use: pin_state.py check|record <file_id> <sha256>')
    finally:
        con.close()


if __name__ == '__main__':
    sys.exit(main())
