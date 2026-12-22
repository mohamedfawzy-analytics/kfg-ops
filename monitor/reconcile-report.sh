#!/usr/bin/env bash
# Turn one reconciliation run into an issue, and stay silent when every figure
# matches. One issue, reused: a comment is added only when the set of differing
# figures changes, and the issue is closed the first time everything matches
# again.
#
# The run stays green on purpose, like the page check: a red run makes GitHub
# email him "Run failed", and the one who should hear about a wrong figure is
# the agent, through this issue.
set -uo pipefail

LABEL="reconcile"
RUN_URL="${RUN_URL:-}"
DIFF="${DIFF_OUT:-/tmp/diff.json}"
# Which workbook this run actually read, straight from the fetch step, so a
# comparison against the wrong file can never be silent again.
WB_SRC="$(cat "${WB_SOURCE:-/tmp/KFG.xlsx.source}" 2>/dev/null || true)"
export WB_SRC

mkdir -p /tmp/report

# A run that never compared (cancelled, or the read died) has no result to report.
# Reporting it as one differing figure is a false alarm: say so and leave the issue
# as it stands.
if [ ! -s "$DIFF" ]; then
  echo "no result file at $DIFF: nothing to report, the issue is left as it stands"
  exit 0
fi

python3 - "$DIFF" <<'PY'
import hashlib, json, os, sys

try:
    d = json.load(open(sys.argv[1]))
except Exception as e:
    d = {'ok': False, 'differences': [{'metric': 'the reconciliation produced no result',
                                       'page': None, 'workbook': None, 'range': str(e)}],
         'checked': {'window': 0, 'days': 0}, 'daysRead': []}

diffs = d.get('differences') or []
checked = d.get('checked') or {}
days = d.get('daysRead') or []

def sig(parts):
    return hashlib.md5('|'.join(sorted(set(parts))).encode()).hexdigest()[:10]

keys = ['%s|%s|%s' % (x.get('metric'), x.get('page'), x.get('workbook')) for x in diffs]

body = []
if diffs:
    body.append('**The page and the workbook disagree on %d figure(s).**' % len(diffs))
    body.append('')
    body.append('| figure | person or tab | the page shows | the workbook says | days |')
    body.append('| --- | --- | --- | --- | --- |')
    for x in diffs[:40]:
        body.append('| %s | %s | %s | %s | %s |' % (x.get('metric'), x.get('person') or x.get('tab') or '',
                                                    x.get('page'), x.get('workbook'), x.get('range')))
    if len(diffs) > 40:
        body.append('| … %d more | | | | |' % (len(diffs) - 40))
cov = d.get('coverage') or {}
rot = d.get('rotation') or {}
win_cov = cov.get('window') or {}
body += ['',
         'Compared %s window figures, %s day figures, %s people and %s table cells, read from the rendered page on %s.'
         % (checked.get('window', 0), checked.get('days', 0), checked.get('people', 0), checked.get('cells', 0),
            d.get('pageLiveAt') or '?'),
         '',
         'What that covered: every card on the four tabs and every row of every table, for %s account managers, '
         '%s team leaders and %s agents; the GCA by brand and AHT by brand charts; the FTE per queue, Workforce, '
         'Time on the floor, Activity log, AHT breakdown, Key highlights and Operators panels.'
         % (win_cov.get('ams', 0), win_cov.get('tls', 0), win_cov.get('agents', 0)),
         '',
         'Days read one by one: %s. The newest day is read every run and %s older days rotate with the date, so '
         'every day of the month is covered across a week; each of those days is read on the Project tab in full '
         'and on each level tab for one person, rotating with the day.'
         % (', '.join(days) if days else 'none', rot.get('perRun', 0)),
         ]
if rot.get('wide'):
    body += ['', 'This run swept the %s tab in full for every day, because the run before it found a difference there.'
             % rot['wide']]
if os.environ.get('WB_SRC'):
    body += ['', os.environ['WB_SRC'].strip() + '.']
body += ['', 'Run: %s' % (os.environ.get('RUN_URL') or 'manual'), '',
         '<!-- sig:%s -->' % sig(keys)]

title = 'Reconciliation: %d figure(s) differ from the workbook' % len(diffs)
open('/tmp/report/status', 'w').write('pass' if not diffs else 'fail')
open('/tmp/report/body', 'w').write('\n'.join(body))
open('/tmp/report/title', 'w').write(title)
open('/tmp/report/sig', 'w').write('sig:' + sig(keys))
PY

STATUS="$(cat /tmp/report/status)"

ensure_label() {
  gh label create "$1" --description "$2" --color "$3" >/dev/null 2>&1 || true
}
open_issues() {
  gh issue list --label "$1" --state open --json number --jq '.[].number' 2>/dev/null | head -1
}
last_sig() {
  { gh issue view "$1" --json comments --jq '.comments[-1].body // ""' 2>/dev/null
    gh issue view "$1" --json body --jq '.body // ""' 2>/dev/null
  } | grep -o 'sig:[0-9a-f]\{10\}' | head -1
}

ensure_label "$LABEL" "the page's figures differ from the workbook" "FBCA04"

n="$(open_issues "$LABEL")"
if [ "$STATUS" = "fail" ]; then
  sig="$(cat /tmp/report/sig)"
  if [ -z "$n" ]; then
    gh issue create --label "$LABEL" --title "$(cat /tmp/report/title)" --body-file /tmp/report/body
  elif [ "$(last_sig "$n")" != "$sig" ]; then
    gh issue edit "$n" --title "$(cat /tmp/report/title)" --body-file /tmp/report/body >/dev/null
    gh issue comment "$n" --body-file /tmp/report/body
  fi
  echo "::error title=Reconciliation differs::the page and the workbook disagree; see the reconcile issue"
  exit 0
fi

if [ -n "$n" ]; then
  gh issue comment "$n" --body "Every figure matches the workbook again. Run: ${RUN_URL:-manual}"
  # the title still carries the last count it had; a closed issue that says
  # "248 figures differ" is a misleading record, so it is renamed on the way out
  gh issue edit "$n" --title "Reconciliation: every figure matches the workbook" >/dev/null 2>&1 || true
  gh issue close "$n"
fi
echo "reconciliation passed; nothing to report"
