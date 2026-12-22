#!/usr/bin/env bash
# Turn one reconciliation run into an issue, and stay silent when every figure
# matches. One issue, reused: a comment is added only when the set of differing
# figures changes, and the issue is closed only when every figure that was
# flagged has been compared again and come back clean.
#
# Three outcomes, not two:
#   pass       every figure was compared and matches  -> close, once the flags
#              the issue carries are all cleared
#   fail       a figure differs                      -> report it, carry the flags
#   unsettled  the read overlapped an import, so every difference was dropped
#              and nothing was really compared      -> say so, close nothing
#
# The run stays green on purpose, like the page check: a red run makes GitHub
# email him "Run failed", and the one who should hear about a wrong figure is
# the agent, through this issue.
set -uo pipefail

LABEL="reconcile"
RUN_URL="${RUN_URL:-}"
DIFF="${DIFF_OUT:-/tmp/diff.json}"
mkdir -p /tmp/report

# A run that never compared (cancelled, or the read died) has no result to report.
# Reporting it as one differing figure is a false alarm: say so and leave the issue
# as it stands.
if [ ! -s "$DIFF" ]; then
  echo "no result file at $DIFF: nothing to report, the issue is left as it stands"
  exit 0
fi

python3 - "$DIFF" <<'PY'
import hashlib, json, os, re, sys

try:
    d = json.load(open(sys.argv[1]))
except Exception as e:
    d = {'ok': False, 'differences': [{'metric': 'the reconciliation produced no result',
                                       'page': None, 'workbook': None, 'range': str(e)}],
         'checked': {'window': 0, 'days': 0}, 'daysRead': []}

diffs = d.get('differences') or []
checked = d.get('checked') or {}
days = d.get('daysRead') or []
dropped = int(d.get('droppedRaces') or 0)

def sig(parts):
    return hashlib.sha256('|'.join(sorted(set(parts))).encode()).hexdigest()[:10]

# Keep only checked scope identifiers for repeat/clear logic. Never publish values or names.
allowed_tabs = {'project', 'am', 'tl', 'agent'}
flags = sorted({'%s:%s' % (x['tab'], x['scope']) for x in diffs
                if x.get('tab') in allowed_tabs
                and (x.get('scope') == 'window' or re.fullmatch(r'\d{4}-\d{2}-\d{2}', str(x.get('scope'))))})
keys = flags or ['comparison-status']
body = ['**Reconciliation found a difference.**', 'Details were retained privately.',
        'Run: %s' % (os.environ.get('RUN_URL') or 'manual'),
        '<!-- flags:%s -->' % ','.join(flags), '<!-- sig:%s -->' % sig(keys)]
title = 'Reconciliation: a difference needs review'
status = 'fail' if diffs else ('unsettled' if dropped else 'pass')
open('/tmp/report/status', 'w').write(status)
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

if [ "$STATUS" = "unsettled" ]; then
  echo "the read overlapped an import: nothing was really compared, the issue is left as it stands"
  if [ -n "$n" ]; then
    gh issue comment "$n" --body "This run read the page while an import was landing, so no figure was compared. Nothing is claimed either way. Run: ${RUN_URL:-manual}" >/dev/null
  fi
  exit 0
fi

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

# pass: close only when every figure the issue flagged has been compared again.
if [ -n "$n" ]; then
  gh issue view "$n" --json body --jq '.body // ""' > /tmp/report/issue.body 2>/dev/null || true
  REMAIN="$(python3 - <<'PY'
import json, os, re
body = ''
try:
    body = open('/tmp/report/issue.body').read()
except Exception:
    pass
m = re.search(r'<!-- flags:([^>]*) -->', body)
flags = [f.strip() for f in ((m.group(1).split(',') if m else [])) if f.strip()]
wide = (os.environ.get('RECON_WIDE') or '').strip().lower()
try:
    d = json.load(open(os.environ.get('DIFF_OUT', '/tmp/diff.json')))
except Exception:
    d = {}
days = set(str(x) for x in ((d.get('coverage') or {}).get('days') or []))
left = []
for f in flags:
    tab, _, scope = f.partition(':')
    if wide:
        cleared = (tab == wide)
    else:
        cleared = (scope == 'window' or scope in days)
    if not cleared:
        left.append(f)
newbody = re.sub(r'<!-- flags:[^>]* -->', '<!-- flags:%s -->' % ','.join(left), body)
open('/tmp/report/issue.body.new', 'w').write(newbody)
print(','.join(left))
PY
)"
  if [ -n "$REMAIN" ]; then
    gh issue comment "$n" --body "The checked scopes now pass, but earlier scopes still need review. Run: ${RUN_URL:-manual}" >/dev/null
    gh issue edit "$n" --body-file /tmp/report/issue.body.new >/dev/null 2>&1 || true
    echo "reconciliation clean on what it read; the issue stays open until every flagged figure is read again"
    exit 0
  fi
  gh issue comment "$n" --body "Every figure matches the workbook again. Run: ${RUN_URL:-manual}"
  # the title still carries the last count it had; a closed issue that says
  # "248 figures differ" is a misleading record, so it is renamed on the way out
  gh issue edit "$n" --title "Reconciliation: every figure matches the workbook" >/dev/null 2>&1 || true
  gh issue close "$n"
fi
echo "reconciliation passed; nothing to report"
