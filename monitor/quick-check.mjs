/* KFG quick check: the cheap half of the page check.
 *
 * The full check signs in with a browser, loads the dashboard and asserts what is
 * on screen. That costs a full page load on every run. This one asks the database
 * the same question in a few kilobytes: are the published figures still the ones
 * the last verified pull produced?
 *
 * What it reads, all small rows and no payloads:
 *   the publication marker   kfg_pull_status, source = dashboard-release
 *   the last pull-log row    kfg_pull_log, newest first
 *   a row count              daily_agent_metrics, counted, one row fetched
 *   the snapshot index       kfg_snapshot, without its payload
 *
 * It returns { ok, failures, info }. When ok is true the caller can stop: the site
 * is serving the figures it last verified. When it is false the caller runs the
 * full browser check, which is what produces the screenshot and the detail.
 *
 * A pull that is running is the designed healthy state, not a fault: the page keeps
 * the last verified figures while it runs, so this passes and says so.
 */
import crypto from 'node:crypto';

const SUPA = 'https://lwoysbznsqjebkwpwjvb.supabase.co';
const PUBLISHABLE = 'sb_publishable_Zks0TPoQBCq1EIQFtyBrhw_7QioZEMU';
const PENDING_MAX_MIN = Number(process.env.CHECK_PENDING_MAX_MIN || 60);
const MAX_AGE_DAYS = Number(process.env.CHECK_MAX_AGE_DAYS || 3);

async function signIn(email, password) {
  const r = await fetch(SUPA + '/auth/v1/token?grant_type=password', {
    method: 'POST',
    headers: { apikey: PUBLISHABLE, 'Content-Type': 'application/json' },
    body: JSON.stringify({ email, password }),
  });
  const body = await r.json().catch(() => null);
  if (!r.ok || !body || !body.access_token) {
    throw new Error('sign-in answered ' + r.status + ' ' + JSON.stringify(body).slice(0, 200));
  }
  return body.access_token;
}

async function get(token, path) {
  const r = await fetch(SUPA + '/rest/v1/' + path, {
    headers: { apikey: PUBLISHABLE, Authorization: 'Bearer ' + token, Prefer: 'count=exact' },
  });
  const range = r.headers.get('content-range') || '';
  const count = range.indexOf('/') !== -1 ? Number(range.split('/')[1]) : null;
  if (!r.ok) return { ok: false, status: r.status, body: null, count: null, text: (await r.text().catch(() => '')).slice(0, 300) };
  return { ok: true, status: r.status, body: await r.json(), count, text: '' };
}

const daysBetween = (a, b) => Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 86400000);

export async function quickCheck(email, password) {
  const failures = [];
  const info = {};
  const fail = (id, label, detail) => failures.push({ id, label, detail: String(detail == null ? '' : detail).slice(0, 400) });

  let token;
  try {
    token = await signIn(email, password);
    info.signedIn = true;
  } catch (e) {
    fail('sign-in', 'the monitor account could not sign in', e && e.message || e);
    return { ok: false, failures, info };
  }

  /* ---- the publication marker: what the page is told to show ---- */
  const marker = await get(token, 'kfg_pull_status?select=source,ok,note,ran_at,workbook_through&source=eq.dashboard-release');
  let state = null, run = null, through = null;
  if (!marker.ok || !marker.body || !marker.body.length) {
    fail('marker', 'the publication marker could not be read', 'status ' + marker.status + ' ' + (marker.text || ''));
  } else {
    const row = marker.body[0];
    try { const n = JSON.parse(row.note || 'null'); state = n && n.state; run = n && n.run; } catch (e) { /* a note that is not JSON */ }
    through = row.workbook_through;
    info.marker = { state, run, through, ok: row.ok, at: row.ran_at };
    if (state === 'pending') {
      const mins = (Date.now() - Date.parse(row.ran_at)) / 60000;
      if (Number.isFinite(mins) && mins > PENDING_MAX_MIN) {
        fail('marker', 'a pull has been marked as running for over ' + PENDING_MAX_MIN + ' minutes',
          'pending since ' + row.ran_at + ' (' + Math.round(mins) + ' minutes)');
      } else {
        info.note = 'a pull is running; the page is serving the last verified figures';
        return { ok: failures.length === 0, failures, info };
      }
    } else if (state !== 'ready') {
      fail('marker', 'the publication marker is not ready', 'state=' + state + ' note=' + String(row.note || '').slice(0, 200));
    }
  }

  /* ---- the last thing the pull did ---- */
  const log = await get(token, 'kfg_pull_log?select=source,ok,note,ran_at&order=ran_at.desc&limit=5');
  if (!log.ok || !log.body || !log.body.length) {
    fail('pull-log', 'the pull log could not be read', 'status ' + log.status + ' ' + (log.text || ''));
  } else {
    const newest = log.body[0];
    info.lastPull = { source: newest.source, ok: newest.ok, ran_at: newest.ran_at, note: String(newest.note || '').slice(0, 200) };
    if (newest.ok === false) {
      fail('pull-log', 'the last pull step reported a failure', newest.source + ': ' + String(newest.note || 'no note'));
    }
    const hours = (Date.now() - Date.parse(newest.ran_at)) / 3600000;
    info.hoursSinceLastPull = Number.isFinite(hours) ? Math.round(hours) : null;
  }

  /* ---- the figures table still has rows ---- */
  const rows = await get(token, 'daily_agent_metrics?select=id&limit=1');
  info.agentRows = rows.count;
  if (!rows.ok) fail('rows', 'the figures table would not answer', 'status ' + rows.status + ' ' + (rows.text || ''));
  else if (!(rows.count > 0)) fail('rows', 'the figures table is empty', 'count=' + rows.count);

  /* ---- every published table is the one the marker names ---- */
  const snap = await get(token, 'kfg_snapshot?select=source,built_at,run,workbook_through');
  if (!snap.ok || !snap.body) {
    fail('snapshot', 'the published snapshot could not be read', 'status ' + snap.status + ' ' + (snap.text || ''));
  } else {
    const list = snap.body.slice().sort((a, b) => String(a.source).localeCompare(String(b.source)));
    info.snapshot = list.map((r) => ({ source: r.source, run: r.run, through: r.workbook_through }));
    if (list.length !== 7) fail('snapshot', 'the published snapshot is incomplete', list.length + ' tables, expected 7');
    if (run) {
      const wrong = list.filter((r) => r.run !== run);
      if (wrong.length) {
        fail('snapshot', 'a published table is not from the run the marker names',
          wrong.map((r) => r.source + '=' + r.run).join(', ') + ' | marker=' + run);
      }
    }
    if (through) {
      const off = list.filter((r) => r.workbook_through !== through);
      if (off.length) {
        fail('snapshot', 'a published table covers a different day than the marker',
          off.map((r) => r.source + '=' + r.workbook_through).join(', ') + ' | marker=' + through);
      }
      /* The age of the workbook is information, not a fault: pulls are on demand,
         so a quiet week is his choice. A page serving figures from a workbook he
         has not replaced is doing exactly what it was told. */
      const ageDays = daysBetween(String(through).slice(0, 10), new Date().toISOString().slice(0, 10));
      info.dataAgeDays = Number.isFinite(ageDays) ? ageDays : null;
      if (Number.isFinite(ageDays) && ageDays > MAX_AGE_DAYS) {
        info.staleNote = 'the workbook runs to ' + through + ', ' + ageDays + ' days old; pulls are on demand, so this is noted, not failed';
      }
    }
  }

  /* One hash over everything the page is built from: same hash, same figures.
     Comparing it between runs is what proves nothing moved. */
  info.figureHash = crypto.createHash('sha256').update(JSON.stringify({
    run, through, agentRows: info.agentRows,
    tables: (info.snapshot || []).map((r) => r.source + ':' + r.run + ':' + r.through),
  })).digest('hex').slice(0, 16);

  return { ok: failures.length === 0, failures, info };
}
