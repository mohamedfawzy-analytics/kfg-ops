# Monitoring the KFG ops page

Two things watch the live site. Neither changes what the page shows.

## 1. Errors from real users (`reporter.js`)

`app.html` loads `monitor/reporter.js` as its first script. It records, into
`public.app_errors`:

| kind | what it means |
| --- | --- |
| `error` | an uncaught script error, with the stack |
| `rejection` | a promise nothing caught |
| `read` | a Supabase request that came back 4xx/5xx, with the response body |
| `request` | a request that never reached the server |
| `slow` | a read that took longer than 8 seconds |
| `stuck` | after 45 seconds the page still had not read its tables, so it was showing the snapshot |

Each row carries the page, the account that was signed in, the browser and the
time. The page can only *add* a row: `anon` and `authenticated` have `insert`
and nothing else, and row-level security has no select policy, so nobody can
read the table through the API. Only the database owner can.

It never changes the page's behaviour: every hook passes the original value
through, everything is wrapped in `try/catch`, and it stops after 8 reports per
page load.

## 2. The hourly check (`check.mjs` + `.github/workflows/page-check.yml`)

`kfg-page-check` runs at :17 every hour (GitHub Actions, free on a public repo)
and again on demand. It signs in with the `monitor@kfg.local` account, waits for
the page to finish reading its tables, and asserts:

| id | assertion |
| --- | --- |
| `sign-in` | the account signs in and the page knows its role |
| `live` | the page finished reading and drew live numbers, not the baked snapshot |
| `newest-day` | the newest day in the data is in the page's day list, and the header agrees |
| `cards` | no card is left on a placeholder |
| `totals` | offered and answered are real numbers, answered ≤ offered, AHT is sane |
| `banner` | the page is not carrying its "behind the workbook" / "pull failed" warning |
| `errors` | nothing threw, no Supabase request failed |
| `fresh` | the newest day is not more than 3 days old |

`CHECK_LIVE_WAIT_MS` (default 120000) and `CHECK_MAX_AGE_DAYS` (default 3) tune
the two time-based assertions. `KFG_BASE` points it at another copy of the site,
which is how it is tested against a deliberately broken page.

### Where a result goes

- **Passing:** silence. One row in `public.page_checks`, nothing else.
- **Failing:** an issue labelled `page-check`, titled with the failing
  assertions. A comment is added only when the set of failures changes, so a
  long outage stays one issue. Diagnostic screenshots and raw comparisons are
  stored in the private `kfg_diagnostics.run_details` database table. Public
  issues report state only, and no report data is uploaded as an Actions artifact.
- **Recovered:** the issue is commented and closed.
- **Real-user errors:** an issue labelled `page-error`, one per distinct set of
  error signatures.

Reading it from outside GitHub:

```bash
# newest checks
psql -c "select run_at, status, jsonb_array_length(failures) as fails from public.page_checks order by run_at desc limit 12;"
# errors in the last day, grouped
psql -c "select kind, message, count(*), max(created_at) from public.app_errors where created_at > now() - interval '1 day' group by 1,2 order by 3 desc;"
```

Or through the Supabase management API with the project access token:

```bash
curl -sS -X POST "https://api.supabase.com/v1/projects/lwoysbznsqjebkwpwjvb/database/query" \
  -H "Authorization: Bearer $SUPABASE_ACCESS_TOKEN" -H 'Content-Type: application/json' \
  -d '{"query":"select run_at,status,failures from public.page_checks order by run_at desc limit 5"}'
```

## The account it signs in with

`monitor@kfg.local` — a Supabase auth user with a row in `app_users`
(role `admin`, display name "Automated check"), so it sees exactly what he sees
on the Project tab. It is not a person's account and it is used for nothing but
this check. The password lives in the repository secrets `KFG_MONITOR_EMAIL`
and `KFG_MONITOR_PASSWORD`.

To rotate it: change the password in the Supabase dashboard (Authentication →
Users → monitor@kfg.local), then update the `KFG_MONITOR_PASSWORD` secret. To
remove the account entirely: delete its `app_users` row, delete the auth user,
and disable the workflow.

## Running it by hand

Actions → **kfg-page-check** → *Run workflow*. Locally:

```bash
npm install --no-save playwright-core     # uses the machine's own Chrome
KFG_MONITOR_EMAIL=... KFG_MONITOR_PASSWORD=... node monitor/check.mjs
```
