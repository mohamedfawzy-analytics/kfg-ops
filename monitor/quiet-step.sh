#!/usr/bin/env bash
# Public GitHub reads must see a verdict only, not workbook figures or contacts.
set -uo pipefail
label="$1"
shift
out=$(mktemp)
meta=$(mktemp)
trap 'rm -f "$out" "$meta"' EXIT
export GITHUB_STEP_SUMMARY="$meta"
"$@" >"$out" 2>&1
status=$?
if [ "$status" -eq 0 ]; then echo 'Step passed.'; exit 0; fi
python3 "${GITHUB_WORKSPACE:-.}/monitor/private-diagnostic.py" "$label" "$out" "$meta" || true
# The verdict alone does not say what kind of failure it was. These lines are the
# step's own progress notes and the shape of the exception - the class, the code
# path and the database's own message - never a cell from the workbook.
grep -E '^(roster|Master Sheet rows|agents [0-9]|Traceback|  File "|  [a-z_]+ = )' "$out" | tail -12 || true
tail -n 1 "$out" | cut -c1-220 || true
case "$status" in
  2) echo 'Step needs a fresh read.' ;;
  *) echo 'Step did not pass. See private diagnostics.' ;;
esac
exit "$status"
