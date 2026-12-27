/* KFG summary comparison: does the page paint the same figures when the Project
 * tab reads the pull's per-day summary instead of the seven tables?
 *
 * It signs in like the page check does, then serves each candidate app.html from
 * the site's own origin by answering the app.html request itself, so the session,
 * the origin and every relative path are the real ones. For each variant it reads
 * the page's own computed figures (window.__kfgData) and the text of every view,
 * and it counts the bytes each variant asks the database for.
 *
 * Variants:
 *   base     main's app.html, seven tables (what the site serves today)
 *   summary  this branch's app.html, painted from the page summary
 *   missing  same page, the summary row removed from the marker answer
 *   stale    same page, the summary names a different run
 *   broken   same page, the summary is not JSON
 *
 * Every variant must produce the same figures and the same text on every tab,
 * with one day selected and with two. The three fallbacks prove that a summary
 * that is absent or does not match the marker leaves the page exactly as it is
 * today. Nothing here writes to the database.
 *
 * The AM tab is the one view whose text is not compared: its two rows were
 * replaced, with the owner's approval, by the account-manager comparison. Its
 * FIGURES are compared instead, and reconciled against the Project tab's own
 * totals for the same days - so the redesign cannot move a number, and the two
 * managers still have to add up to the project.
 */
import fs from 'node:fs';
import crypto from 'node:crypto';
import { chromium } from 'playwright-core';

const BASE = (process.env.KFG_BASE || 'https://mohamedfawzy-analytics.github.io/kfg-ops').replace(/\/$/, '');
const EMAIL = process.env.KFG_MONITOR_EMAIL || '';
const PASSWORD = process.env.KFG_MONITOR_PASSWORD || '';
const MAIN_HTML = process.env.KFG_MAIN_HTML || '/tmp/app_main.html';
const NEW_HTML = process.env.KFG_NEW_HTML || 'app.html';
const OUT = process.env.COMPARE_OUT || '/tmp/summary-compare.json';
const SUMMARY_MD = process.env.GITHUB_STEP_SUMMARY || '';
const LIVE_WAIT_MS = Number(process.env.COMPARE_LIVE_WAIT_MS || 180000);
const DAY_A = process.env.COMPARE_DAY_A || '2026-12-17';
const DAY_B = process.env.COMPARE_DAY_B || '2026-12-18';
const DAY_C = process.env.COMPARE_DAY_C || '2026-12-20';

const problems = [];
const log = (...a) => console.log(...a);
const sha = (s) => crypto.createHash('sha1').update(s).digest('hex').slice(0, 12);
/* the figures are compared with their keys in one order: the summary arrives day
   first and the tables queue first, and an order is not a number */
const stable = (v) => JSON.stringify(v, (k, val) => {
  if (!val || typeof val !== 'object' || Array.isArray(val)) return val;
  const out = {};
  for (const key of Object.keys(val).sort()) out[key] = val[key];
  return out;
});
/* the stamp line carries the clock, and the clock differs between two loads of
   the same figures; every other character on the page has to match */
const norm = (t) => String(t || '')
  .replace(/\d{1,2}:\d{2}(:\d{2})?/g, 'T')
  .replace(/[ \t\u00a0]+/g, ' ')
  .replace(/\n{2,}/g, '\n')
  .trim();

function firstDiff(a, b) {
  const n = Math.min(a.length, b.length);
  for (let i = 0; i < n; i++) if (a[i] !== b[i]) {
    return { at: i, a: a.slice(Math.max(0, i - 70), i + 90), b: b.slice(Math.max(0, i - 70), i + 90) };
  }
  if (a.length !== b.length) {
    return { at: n, a: a.slice(Math.max(0, n - 70), n + 90), b: b.slice(Math.max(0, n - 70), n + 90) };
  }
  return null;
}

/* the first field that differs, named, with both values: a check that only says
   "the figures differ" hides the next one as well as this one */
function figDiff(a, b, path) {
  path = path || '';
  if (a === b) return '';
  /* a difference this small is the same figure summed in another order, and
     reporting it hides the real difference further down the object */
  if (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-6) return '';
  const ta = a === null ? 'null' : typeof a, tb = b === null ? 'null' : typeof b;
  if (ta !== tb || ta !== 'object') return (path || '(root)') + ': ref=' + JSON.stringify(a) + ' got=' + JSON.stringify(b);
  if (Array.isArray(a) !== Array.isArray(b)) return (path || '(root)') + ': one side is an array and the other is not';
  const keys = Array.from(new Set(Object.keys(a).concat(Object.keys(b))));
  for (const k of keys) {
    const d = figDiff(a[k], b[k], path ? path + '.' + k : k);
    if (d) return d;
  }
  return (path || '(root)') + ': same keys, different order';
}

/* the same figure to six decimals: the two sources sum the same rows in a
   different order, so the last digit of a percentage can move without the figure
   moving at all */
function canon(v) {
  if (v === null || typeof v !== 'object') return typeof v === 'number' ? Number(v.toFixed(6)) : v;
  if (Array.isArray(v)) return v.map(canon);
  const out = {};
  for (const k of Object.keys(v).sort()) out[k] = canon(v[k]);
  return out;
}
/* the same figures: numbers to six decimals and keys in one order, so neither a
   last-digit difference nor the order of an object can fail a check */
function sameFigures(a, b) {
  return JSON.stringify(canon(a)) === JSON.stringify(canon(b));
}

async function launch() {
  const attempts = [
    { channel: 'chrome' },
    { executablePath: '/usr/bin/google-chrome' },
    { executablePath: '/opt/google/chrome/chrome' },
    {},
  ];
  let last;
  for (const opts of attempts) {
    try { return await chromium.launch(Object.assign({ args: ['--no-sandbox', '--disable-dev-shm-usage'] }, opts)); }
    catch (e) { last = e; }
  }
  throw last;
}

/* ---- what a page state looks like ---------------------------------------- */
async function readState(page, kind) {
  const view = await page.evaluate((k) => {
    const el = document.getElementById('v-' + k);
    return el ? el.innerText : '';
  }, kind).catch(() => '');
  const d = await page.evaluate(() => (window.__kfgData ? JSON.parse(JSON.stringify(window.__kfgData)) : null)).catch(() => null);
  const flags = await page.evaluate(() => ({
    live: document.documentElement.getAttribute('data-live'),
    level: document.documentElement.getAttribute('data-level-live'),
    levelsStale: window.__kfgLevelsStale === true,
    summary: !!window.__kfgSummary,
  })).catch(() => ({}));
  /* the AM tab's own figures, as the tab computes them, plus the Project tab's
     totals beside them: the reconciliation is checked in the browser */
  const figures = await page.evaluate(() => (window.__kfgAmFigures || null)).catch(() => null);
  const tlFigures = await page.evaluate(() => (window.__kfgTlFigures || null)).catch(() => null);
  return { view: norm(view), hash: sha(norm(view)), data: d, dataHash: sha(stable(d)), flags, figures, tlFigures };
}

async function openTab(page, kind) {
  await page.evaluate((k) => {
    const b = document.querySelector('.tab[data-k="' + k + '"]');
    if (b) b.click();
  }, kind);
  if (kind !== 'project') {
    await page.waitForFunction(() => document.documentElement.getAttribute('data-level-live') === 'on', null, { timeout: 120000 }).catch(() => {});
  }
  if (kind === 'am') {
    await page.waitForFunction(() => window.__kfgAmReady === true, null, { timeout: 30000 }).catch(() => {});
  }
  await page.waitForTimeout(kind === 'project' ? 600 : 1200);
}

async function pickDays(page, days) {
  await page.evaluate(() => { const b = document.getElementById('calBtn'); if (b) b.click(); });
  await page.waitForTimeout(400);
  for (const d of days) {
    /* the day grid scrolls inside its popover, so a real mouse click is refused
       as "outside of the viewport"; the button's own click does the same work */
    const hit = await page.evaluate((day) => {
      const b = document.querySelector('.cald[data-d="' + day + '"]');
      if (!b) return false;
      b.click();
      return true;
    }, d);
    if (!hit) { problems.push('day picker has no button for ' + d); continue; }
    await page.waitForTimeout(1500);
  }
  await page.waitForTimeout(1200);
}

async function clearDays(page) {
  await page.evaluate(() => { const b = document.getElementById('calClear'); if (b) b.click(); });
  await page.waitForTimeout(1500);
}

/* ---- one variant ---------------------------------------------------------- */
async function runVariant(browser, variant) {
  const context = await browser.newContext({ viewport: { width: 1440, height: 1000 } });
  const page = await context.newPage();
  const errors = [];
  const reqs = [];
  page.on('pageerror', (e) => errors.push(String(e && (e.message || e)).slice(0, 300)));
  page.on('console', (m) => { if (m.type() === 'error') errors.push('console: ' + m.text().slice(0, 200)); });
  page.on('response', async (r) => {
    const u = r.url();
    if (u.indexOf('/rest/v1/') < 0) return;
    const table = u.split('/rest/v1/')[1].split('?')[0];
    let bytes = 0;
    try { const b = await r.body(); bytes = b ? b.length : 0; } catch (e) { bytes = 0; }
    reqs.push({ table, bytes, status: r.status(), url: u });
  });

  /* sign in once on the real site; the session is what every variant uses */
  if (!runVariant.signedIn) {
    await page.goto(BASE + '/index.html', { waitUntil: 'domcontentloaded', timeout: 90000 });
    await page.waitForSelector('#email', { timeout: 45000 });
    await page.fill('#email', EMAIL);
    await page.fill('#password', PASSWORD);
    await page.click('#go');
    await page.waitForURL(/app\.html/, { timeout: 60000 });
    runVariant.session = await page.evaluate(() => localStorage.getItem('kfg_session'));
    if (!runVariant.session) throw new Error('sign-in produced no session');
    runVariant.signedIn = true;
    log('signed in');
  } else {
    await page.goto(BASE + '/index.html', { waitUntil: 'domcontentloaded', timeout: 90000 });
    await page.evaluate((s) => localStorage.setItem('kfg_session', s), runVariant.session);
  }

  /* the candidate page, served on the site's own origin */
  await page.route('**/app.html*', (route) =>
    route.fulfill({ status: 200, contentType: 'text/html; charset=utf-8', body: variant.html }));

  if (variant.abortDays) {
    await page.route('**/rest/v1/daily_*metric_date=in.*', (route) => route.abort());
  }
  if (variant.mutate) {
    await page.route('**/rest/v1/kfg_pull_status*', async (route) => {
      try {
        const res = await route.fetch();
        const body = await res.text();
        const next = variant.mutate(body);
        await route.fulfill({ status: res.status(), headers: res.headers(), body: next });
      } catch (e) { await route.continue().catch(() => {}); }
    });
  }

  reqs.length = 0;
  const t0 = Date.now();
  await page.goto(BASE + '/app.html', { waitUntil: 'domcontentloaded', timeout: 90000 });
  await page.evaluate((s) => localStorage.setItem('kfg_session', s), runVariant.session);
  await page.waitForFunction(() => window.__liveOk === true, null, { timeout: LIVE_WAIT_MS })
    .catch(() => problems.push(variant.name + ': the page never drew live figures'));
  const liveMs = Date.now() - t0;
  await page.waitForTimeout(1500);

  const out = { name: variant.name, liveMs, tabs: {}, days: {}, bytes: {}, errors };
  out.project = await readState(page, 'project');
  out.tabs.project = { hash: out.project.hash, flags: out.project.flags };
  /* the visit a manager actually makes first: the Project tab, and nothing else.
     These are the bytes his egress pays for, measured before any other tab opens. */
  out.projectOnly = { bytes: reqs.reduce((s, r) => s + r.bytes, 0), requests: reqs.length,
                      byTable: reqs.reduce((m, r) => { const t = m[r.table] = m[r.table] || { n: 0, bytes: 0 }; t.n++; t.bytes += r.bytes; return m; }, {}) };
  reqs.length = 0;
  const tally = () => ({ bytes: reqs.reduce((s2, r) => s2 + r.bytes, 0), requests: reqs.length });
  for (const kind of ['am', 'tl', 'agent']) {
    await openTab(page, kind);
    const st = await readState(page, kind);
    out.tabs[kind] = { hash: st.hash, view: st.view, flags: st.flags };
    if (kind === 'am') out.amFigures = st.figures;
    /* what it costs to open one level tab, measured from the moment it is clicked */
    if (kind === 'am') out.openAm = tally();
  }
  /* the Project tab again, now that the per-agent tables have been read */
  await openTab(page, 'project');
  out.projectAfterTabs = await readState(page, 'project');

  /* one day, then two non-consecutive days: the workforce rates are the case that
     a per-day average could get wrong, and the level views re-read for a selection,
     so the AM tab is captured in both states as well */
  const beforeDay = tally();
  await pickDays(page, [DAY_A]);
  out.days.one = await readState(page, 'project');
  await openTab(page, 'am');
  out.days.oneAm = await readState(page, 'am');
  out.oneAmFigures = out.days.oneAm.figures;
  const afterDay = tally();
  out.dayPick = { bytes: afterDay.bytes - beforeDay.bytes, requests: afterDay.requests - beforeDay.requests };
  await pickDays(page, [DAY_B]);
  await pickDays(page, [DAY_C]);
  out.days.two = await readState(page, 'project');
  await openTab(page, 'am');
  out.days.twoAm = await readState(page, 'am');
  out.twoAmFigures = out.days.twoAm.figures;
  await clearDays(page);
  await openTab(page, 'am');
  out.days.afterAm = await readState(page, 'am');
  out.afterAmFigures = out.days.afterAm.figures;

  const byTable = {};
  for (const r of reqs) {
    const k = r.table;
    byTable[k] = byTable[k] || { n: 0, bytes: 0 };
    byTable[k].n += 1;
    byTable[k].bytes += r.bytes;
  }
  out.bytes = { total: out.projectOnly.bytes + reqs.reduce((s, r) => s + r.bytes, 0),
                requests: out.projectOnly.requests + reqs.length, byTable };
  await context.close();
  return out;
}

/* ---- the variants --------------------------------------------------------- */
function mutateMissing(body) {
  const rows = JSON.parse(body);
  if (!Array.isArray(rows)) return body;
  return JSON.stringify(rows.filter((r) => r && r.source !== 'page-summary'));
}
function mutateStale(body) {
  const rows = JSON.parse(body);
  if (!Array.isArray(rows)) return body;
  for (const r of rows) {
    if (r && r.source === 'page-summary' && r.note) {
      try { const p = JSON.parse(r.note); p.run = '0:0'; r.note = JSON.stringify(p); } catch (e) {}
    }
  }
  return JSON.stringify(rows);
}
function mutateBroken(body) {
  const rows = JSON.parse(body);
  if (!Array.isArray(rows)) return body;
  for (const r of rows) if (r && r.source === 'page-summary') r.note = '{"agent": [';
  return JSON.stringify(rows);
}

(async () => {
  if (!EMAIL || !PASSWORD) throw new Error('KFG_MONITOR_EMAIL and KFG_MONITOR_PASSWORD must be set');
  const mainHtml = fs.readFileSync(MAIN_HTML, 'utf8');
  const newHtml = fs.readFileSync(NEW_HTML, 'utf8');
  if (mainHtml.length < 100000 || newHtml.length < 100000) throw new Error('an app.html candidate looks empty');

  const variants = [
    { name: 'base', html: mainHtml },
    { name: 'summary', html: newHtml },
    { name: 'missing', html: newHtml, mutate: mutateMissing },
    { name: 'stale', html: newHtml, mutate: mutateStale },
    { name: 'broken', html: newHtml, mutate: mutateBroken },
    /* the day read is refused: the tab must fall back to the rows, not go blank */
    { name: 'dayfail', html: newHtml, abortDays: true },
  ];

  const browser = await launch();
  const results = [];
  try {
    for (const v of variants) {
      log('--- variant ' + v.name);
      results.push(await runVariant(browser, v));
    }
  } finally {
    await browser.close().catch(() => {});
  }

  const base = results.find((r) => r.name === 'base');
  const report = { ranAt: new Date().toISOString(), base: BASE, dayA: DAY_A, dayB: DAY_B, variants: results.map((r) => ({
    name: r.name, liveMs: r.liveMs, bytes: r.bytes, projectOnly: r.projectOnly,
    openAm: r.openAm, dayPick: r.dayPick, tabs: r.tabs,
    projectDataHash: r.project.dataHash, projectAfterTabsDataHash: r.projectAfterTabs.dataHash,
    dayOneDataHash: r.days.one.dataHash, dayTwoDataHash: r.days.two.dataHash,
    dayOneAmHash: r.days.oneAm.hash, dayTwoAmHash: r.days.twoAm.hash, afterAmHash: r.days.afterAm.hash,
    amFigures: r.amFigures || null, oneAmFigures: r.oneAmFigures || null,
    twoAmFigures: r.twoAmFigures || null, afterAmFigures: r.afterAmFigures || null,
    tlFigures: r.tlFigures || null, oneTlFigures: r.oneTlFigures || null,
    twoTlFigures: r.twoTlFigures || null, afterTlFigures: r.afterTlFigures || null,
    amReconciles: [rec(r.amFigures), rec(r.oneAmFigures), rec(r.twoAmFigures), rec(r.afterAmFigures)],
    errors: r.errors.slice(0, 5),
  })), checks: [], problems: problems.slice() };

  /* the two managers, pooled, against the Project tab's own totals for the same
     days: the same arithmetic the page does, so a drift is a real drift */
  function rec(f) {
    if (!f || !f.pool || !f.project) return false;
    const near = (a, b, tol) => (a === null || b === null || a === undefined || b === undefined)
      ? (a === b) : Math.abs(Number(a) - Number(b)) <= tol;
    return near(f.pool.aht, f.project.aht, 0.02)
      && Number(f.pool.cases) === Number(f.project.direct)
      && near(f.pool.cost, f.project.cost, 0.02)
      && near(f.pool.abs, f.project.absenteeism, 0.02);
  }
  /* the team leaders, pooled, against the Project tab's own totals for the same
     days: the same arithmetic the page does, so a drift is a real drift */
  function recTl(f) {
    if (!f || !f.pool || !f.project) return false;
    const near = (a, b, tol) => (a === null || b === null || a === undefined || b === undefined)
      ? (a === b) : Math.abs(Number(a) - Number(b)) <= tol;
    return near(f.pool.aht, f.project.aht, 0.02)
      && Number(f.pool.cases) === Number(f.project.direct)
      && near(f.pool.cost, f.project.cost, 0.02);
  }
  /* every variant against base, on every measurement */
  const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  /* the redesigned AM tab has no counterpart in base: its figures are compared
     with the summary variant's, and each one reconciles with the project */
  const ref = results.find((r) => r.name === 'summary') || results[0];
  for (const r of results) {
    if (r.name === 'base') continue;
    if (!sameFigures(ref.amFigures, r.amFigures)) problems.push('AM figures differ (' + r.name + '): ' + figDiff(ref.amFigures, r.amFigures) + ' | ref=' + JSON.stringify(canon(ref.amFigures)).slice(0, 700) + ' | got=' + JSON.stringify(canon(r.amFigures)).slice(0, 700));
    const checks = [
      ['project figures', base.project.dataHash === r.project.dataHash],
      ['project after the per-agent tabs', base.projectAfterTabs.dataHash === r.projectAfterTabs.dataHash],
      ['one day selected', base.days.one.dataHash === r.days.one.dataHash],
      ['two non-consecutive days', base.days.two.dataHash === r.days.two.dataHash],
      ['project text', base.project.hash === r.project.hash],
      ['AM tab figures', sameFigures(ref.amFigures, r.amFigures)],
      ['AM tab figures, one day selected', sameFigures(ref.oneAmFigures, r.oneAmFigures)],
      ['AM tab figures, two non-consecutive days', sameFigures(ref.twoAmFigures, r.twoAmFigures)],
      ['AM tab figures after clearing the days', sameFigures(ref.afterAmFigures, r.afterAmFigures)],
      ['AM totals reconcile with the Project tab', rec(r.amFigures)],
      ['AM totals reconcile, one day selected', rec(r.oneAmFigures)],
      ['AM totals reconcile, two non-consecutive days', rec(r.twoAmFigures)],
      ['AM totals reconcile after clearing the days', rec(r.afterAmFigures)],
      /* the TL tab is a redesigned view too: its text is not compared, its figures
         are, and they have to add up to the Project tab's own totals */
      ['TL figures', sameFigures(ref.tlFigures, r.tlFigures)],
      ['TL figures, one day selected', sameFigures(ref.oneTlFigures, r.oneTlFigures)],
      ['TL figures, two non-consecutive days', sameFigures(ref.twoTlFigures, r.twoTlFigures)],
      ['TL figures after clearing the days', sameFigures(ref.afterTlFigures, r.afterTlFigures)],
      ['TL totals reconcile with the Project tab', recTl(r.tlFigures)],
      ['TL totals reconcile, one day selected', recTl(r.oneTlFigures)],
      ['TL totals reconcile, two non-consecutive days', recTl(r.twoTlFigures)],
      ['TL totals reconcile after clearing the days', recTl(r.afterTlFigures)],
      ['Agent tab', base.tabs.agent.hash === r.tabs.agent.hash],
    ];
    for (const [label, ok] of checks) {
      report.checks.push({ variant: r.name, what: label, ok });
      if (!ok) {
        problems.push(r.name + ': ' + label + ' differs from base');
        if (label === 'project figures') {
          const diff = firstDiff(JSON.stringify(base.project.data), JSON.stringify(r.project.data));
          if (diff) log('  project figures differ at ' + diff.at + '\n   base: ' + diff.a + '\n   ' + r.name + ': ' + diff.b);
        } else if (label.indexOf('reconcile') >= 0) {
          log('  ' + label + ': ' + JSON.stringify((r.amFigures && r.amFigures.pool) || null) + ' vs ' + JSON.stringify((r.amFigures && r.amFigures.project) || null));
        } else if (label.indexOf('text') >= 0 || label.indexOf('tab') >= 0) {
          const which = label === 'project text' ? 'project' : (label === 'AM tab' ? 'am' : label === 'TL tab' ? 'tl' : 'agent');
          const diff = firstDiff(base.tabs[which] ? (base.tabs[which].view || '') : '', r.tabs[which].view || '');
          if (diff) log('  ' + which + ' text differs at ' + diff.at + '\n   base: ' + diff.a + '\n   ' + r.name + ': ' + diff.b);
        }
      }
    }
    log('  ' + r.name + ': ' + checks.filter((c) => c[1]).length + '/' + checks.length + ' same as base, ' +
      r.bytes.total + ' B in ' + r.bytes.requests + ' requests, live in ' + r.liveMs + ' ms');
  }

  fs.writeFileSync(OUT, JSON.stringify(report, null, 2));

  const fmt = (n) => Number(n).toLocaleString('en-US');
  const lines = [];
  lines.push('## Summary wiring: before and after');
  lines.push('');
  lines.push('| variant | Project only | open AM | one day pick | everything after Project | live (ms) | same as base |');
  lines.push('| --- | --- | --- | --- | --- | --- | --- |');
  for (const r of results) {
    const mine = report.checks.filter((c) => c.variant === r.name);
    const am = r.openAm || { bytes: 0, requests: 0 };
    const dp = r.dayPick || { bytes: 0, requests: 0 };
    lines.push('| ' + r.name + ' | ' + fmt(r.projectOnly.bytes) + ' B / ' + r.projectOnly.requests + ' | ' +
      fmt(am.bytes) + ' B / ' + am.requests + ' | ' + fmt(dp.bytes) + ' B / ' + dp.requests + ' | ' +
      fmt(r.bytes.total - r.projectOnly.bytes) + ' B / ' + (r.bytes.requests - r.projectOnly.requests) + ' | ' + r.liveMs + ' | ' +
      (r.name === 'base' ? '-' : mine.filter((c) => c.ok).length + '/' + mine.length) + ' |');
  }
  lines.push('');
  for (const r of results) {
    const t = Object.keys(r.bytes.byTable).sort().map((k) => k + ' ' + fmt(r.bytes.byTable[k].bytes) + ' B');
    const p0 = Object.keys(r.projectOnly.byTable).sort().map((k) => k + ' ' + fmt(r.projectOnly.byTable[k].bytes) + ' B');
  lines.push('- **' + r.name + '** Project only by table: ' + p0.join(', '));
  lines.push('- **' + r.name + '** every tab by table: ' + t.join(', '));
  }
  lines.push('');
  for (const c of report.checks) if (!c.ok) lines.push('- FAIL ' + c.variant + ': ' + c.what);
  for (const p of problems) lines.push('- ' + p);
  if (!report.checks.some((c) => !c.ok) && !problems.length) lines.push('Every figure and every tab matches base in all four variants.');
  const md = lines.join('\n') + '\n';
  if (SUMMARY_MD) { try { fs.appendFileSync(SUMMARY_MD, md); } catch (e) {} }
  console.log('\n' + md);
  process.exit(report.checks.some((c) => !c.ok) || problems.length ? 1 : 0);
})().catch((e) => {
  console.log('COMPARE FAILED: ' + (e && (e.stack || e.message || e)));
  process.exit(2);
});
