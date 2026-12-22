#!/usr/bin/env bash
# Turn one page-check run into an issue, and stay silent when everything passes.
#
# Two issues at most, both reused rather than re-created:
#   page-check  the page itself failed an assertion
#   page-error  a real user's browser reported an error (monitor/reporter.js)
#
# A comment is added only when the set of failures changes, so an outage that
# lasts all night leaves one issue and no hourly noise. When the check passes
# again the issue is closed with a note.
set -uo pipefail

EXIT_CODE="${1:-1}"
LABEL="page-check"
ERR_LABEL="page-error"
RUN_URL="${RUN_URL:-}"

mkdir -p /tmp/report

python3 - "$EXIT_CODE" <<'PY'
import hashlib, json, os, sys

code = sys.argv[1]
run_url = os.environ.get('RUN_URL') or 'manual'
try:
    d = json.load(open(os.environ.get('CHECK_OUT', '/tmp/check.json')))
except Exception:
    d = {'status': 'fail', 'failures': [{'id': 'check', 'label': 'the check produced no result', 'detail': ''}], 'info': {}}

fails = d.get('failures') or []
ok = (code == '0' and d.get('status') == 'pass' and not fails)

def sig(parts):
    return hashlib.sha256('|'.join(sorted(set(parts))).encode()).hexdigest()[:10]

with open('/tmp/report/status', 'w') as f:
    f.write('pass' if ok else 'fail')

allowed_ids = {'auth', 'live', 'newest-day', 'cards', 'banner', 'data-age', 'load', 'console', 'check'}
ids = [f.get('id') if f.get('id') in allowed_ids else 'check' for f in fails] or ['check']
title = 'Page health check failed'
body = ['**The hourly page check failed.**', 'Details were retained privately.',
        'Run: %s' % run_url, '<!-- sig:%s -->' % sig(ids)]
open('/tmp/report/check_title', 'w').write(title)
open('/tmp/report/check_sig', 'w').write('sig:' + sig(ids))
open('/tmp/report/check_body', 'w').write('\n'.join(body))

# ---- errors real users hit
try:
    errs = json.load(open('/tmp/errors.json'))
except Exception:
    errs = []
if not isinstance(errs, list):
    errs = []
keys = ['browser-errors']
body = ['**The dashboard reported a browser error.**', 'Details were retained privately.',
        'Run: %s' % run_url, '<!-- sig:%s -->' % sig(keys)]
open('/tmp/report/err_body', 'w').write('\n'.join(body))
open('/tmp/report/err_sig', 'w').write('sig:' + sig(keys))
open('/tmp/report/err_count', 'w').write(str(len(errs)))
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

ensure_label "$LABEL" "the hourly page check is failing" "B60205"
ensure_label "$ERR_LABEL" "errors reported by real users" "D4C5F9"

if [ "$STATUS" = "fail" ]; then
  title="$(cat /tmp/report/check_title)"
  sig="$(cat /tmp/report/check_sig)"
  n="$(open_issues "$LABEL")"
  if [ -z "$n" ]; then
    gh issue create --label "$LABEL" --title "$title" --body-file /tmp/report/check_body
  elif [ "$(last_sig "$n")" != "$sig" ]; then
    gh issue edit "$n" --title "$title" >/dev/null
    gh issue comment "$n" --body-file /tmp/report/check_body
  fi
else
  n="$(open_issues "$LABEL")"
  if [ -n "$n" ]; then
    gh issue comment "$n" --body "Recovered: the page check passes again. Run: ${RUN_URL:-manual}"
    gh issue close "$n"
  fi
fi

ERR6H="$(tr -dc '0-9' < /tmp/errors_6h 2>/dev/null || echo 0)"
if [ "$(cat /tmp/report/err_count)" = "0" ] && [ "${ERR6H:-0}" = "0" ]; then
  # nothing from a real browser for six hours: the error issue has served its purpose
  n="$(open_issues "$ERR_LABEL")"
  if [ -n "$n" ]; then
    gh issue comment "$n" --body "No new errors from a real browser in the last 6 hours. Closing."
    gh issue close "$n"
  fi
fi

if [ "$(cat /tmp/report/err_count)" != "0" ]; then
  sig="$(cat /tmp/report/err_sig)"
  n="$(open_issues "$ERR_LABEL")"
  if [ -z "$n" ]; then
    gh issue create --label "$ERR_LABEL" --title "Page errors reported by real users" --body-file /tmp/report/err_body
  elif [ "$(last_sig "$n")" != "$sig" ]; then
    gh issue comment "$n" --body-file /tmp/report/err_body
  fi
fi

if [ "$STATUS" = "fail" ]; then
  # The run stays green on purpose: a red run makes GitHub email him "Run failed",
  # and the one who should hear about a broken page is the agent, through the issue
  # and public.page_checks. The annotation still shows on the run summary.
  echo "::error title=Page check failed::the live page failed an assertion; see the page-check issue"
  exit 0
fi
echo "page check passed; nothing to report"
