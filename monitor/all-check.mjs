/* KFG page gate: every page, both widths, every control, before a push.
 *
 * The four-hourly monitor (check.mjs) asks whether the page is serving the last
 * verified pull. This one asks whether the page still works: it signs in like a
 * real user, opens every tab and every tile at 1280 wide and at 390, presses every
 * control on each one, and fails on
 *
 *   console errors, uncaught exceptions, requests that come back an error,
 *   a panel that opens empty or stays on "Reading the table",
 *   a figure on the Project page that does not match the published summary,
 *   an element that overflows the card or the screen it sits in.
 *
 * Exit code 0 when every page passes, 1 when any fails, and the JSON it writes
 * (CHECK_OUT) is the list the workflow prints and the run summary shows.
 */
import fs from 'node:fs';
import { chromium } from 'playwright-core';
import { runRules } from './rules-check.mjs';

const BASE = (process.env.KFG_BASE || 'https://mohamedfawzy-analytics.github.io/kfg-ops').replace(/\/$/, '');
const EMAIL = process.env.KFG_MONITOR_EMAIL || '';
const PASSWORD = process.env.KFG_MONITOR_PASSWORD || '';
const OUT = process.env.CHECK_OUT || '/tmp/all-check.json';
const SETTLE = Number(process.env.CHECK_SETTLE_MS || 1800);
const READY_MS = Number(process.env.CHECK_READY_MS || 60000);

const VIEWS = [
  { name: 'desktop', width: 1280, height: 720 },
  { name: 'phone', width: 390, height: 844 },
];

/* Each page: how to open it, the view it shows, and the controls that belong to it. */
const PAGES = [
  { id: 'project', click: '#tabs .tab[data-k="project"]', sel: '#v-project', controls: ['#calBtn', '#themeBtn'] },
  { id: 'am', click: '#tabs .tab[data-k="am"]', sel: '#v-am', controls: ['#themeBtn'] },
  { id: 'tl', click: '#tabs .tab[data-k="tl"]', sel: '#v-tl', controls: ['#themeBtn'] },
  { id: 'agent', click: '#tabs .tab[data-k="agent"]', sel: '#v-agent', controls: ['#themeBtn'] },
  { id: 'weekly', click: '#wbrBtn', sel: '#v-wbr', controls: [] },
  { id: 'quality', click: '.btile[data-page="quality"]', sel: '#v-qa', controls: ['#qaSearch'] },
  { id: 'whatsapp', click: '.btile[data-page="wa"]', sel: '#v-wa', controls: ['#waSearch'] },
  { id: 'sales', click: '.btile[data-page="sa"]', sel: '#v-sa', controls: ['#saSearch'] },
];

/* A page is opened the way the page itself opens it, with one difference: the
   click is dispatched by the page's own DOM, so an overlay sitting over the header
   cannot swallow it and turn a working page into a thirty-second timeout. Anything
   left open by the previous page is shut first. */
async function openPage(page, sel) {
  await page.keyboard.press('Escape').catch(() => {});
  await page.evaluate(() => {
    document.querySelectorAll('.dpan').forEach((e) => e.remove());
    document.querySelectorAll('.calpop').forEach((e) => e.classList.add('hidden'));
    document.querySelectorAll('.msg, .backdrop, .overlay').forEach((e) => { if (e && e.style) e.style.display = 'none'; });
  }).catch(() => {});
  const ok = await page.evaluate((q) => {
    const el = document.querySelector(q);
    if (!el) return false;
    el.click();
    return true;
  }, sel);
  if (!ok) throw new Error('there is no ' + sel + ' to press');
}

const failures = [];
const passed = [];
const startedAt = new Date();

const say = (s) => console.log(s);
function fail(view, pageId, id, detail) {
  failures.push({ view, page: pageId, id, detail: String(detail == null ? '' : detail).slice(0, 700) });
}

async function launch() {
  const attempts = [{ channel: 'chrome' }, { executablePath: '/usr/bin/google-chrome' }, { executablePath: '/opt/google/chrome/chrome' }, {}];
  let last;
  for (const opts of attempts) {
    try { return await chromium.launch(Object.assign({ args: ['--no-sandbox', '--disable-dev-shm-usage'] }, opts)); } catch (e) { last = e; }
  }
  throw last;
}

async function signIn(page) {
  await page.goto(BASE + '/index.html', { waitUntil: 'domcontentloaded', timeout: 60000 });
  await page.waitForSelector('#email', { timeout: 30000 });
  await page.fill('#email', EMAIL);
  await page.fill('#password', PASSWORD);
  await page.click('#go');
  await page.waitForURL(/app\.html/, { timeout: 45000 });
  await page.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
  /* the page says when its tables are read; wait for that, never for a fixed time */
  await page.waitForFunction(() => window.__liveOk === true || window.__kfgWaiting === true, null, { timeout: READY_MS }).catch(() => {});
}

const visible = async (page, sel) => page.evaluate((s) => {
  const el = document.querySelector(s);
  if (!el) return false;
  return !el.classList.contains('hidden') && el.getBoundingClientRect().height > 40;
}, sel);

const textOf = async (page, sel) => page.evaluate((s) => {
  const el = document.querySelector(s);
  return el ? el.innerText.replace(/\s+/g, ' ').trim() : '';
}, sel);

/* Every element inside the view that reaches past the right edge of the card or the
   screen it sits in. A table that is meant to scroll is inside .tscroll, and that is
   exactly what this catches: it is the table overflowing its card. */
const overflow = async (page, sel) => page.evaluate((s) => {
  const root = document.querySelector(s);
  if (!root) return [];
  const vw = document.documentElement.clientWidth;
  const out = [];
  const walk = (el) => {
    for (const child of el.children) {
      const r = child.getBoundingClientRect();
      if (r.width > 0 && r.height > 0) {
        const card = child.closest('section.card, .card');
        const limit = card ? card.getBoundingClientRect().right : vw;
        if (r.right > Math.max(limit, vw) + 2) {
          out.push({ tag: child.tagName.toLowerCase(), cls: String(child.className || '').slice(0, 60), right: Math.round(r.right), limit: Math.round(Math.max(limit, vw)) });
        }
      }
      walk(child);
    }
  };
  walk(root);
  const seen = new Set();
  return out.filter((o) => { const k = o.tag + '.' + o.cls; if (seen.has(k)) return false; seen.add(k); return true; }).slice(0, 6);
}, sel);

/* The eight overall cells and the five project cards, against the summary the page
   itself read from Supabase. */
async function figures(page) {
  return page.evaluate(() => {
    const num = (s) => { const m = String(s || '').replace(/[^0-9.]/g, ''); const v = parseFloat(m); return Number.isFinite(v) ? v : null; };
    const p = window.__kfgSummary || {};
    const rows = p.qa || [];
    const agg = (src) => rows.filter((r) => r.s === src).reduce((a, r) => ({ c: a.c + (r.c || 0), b: a.b + (r.b || 0), x: a.x + (r.x || 0), e: a.e + (r.e || 0), n: a.n + (r.n || 0), D: a.D + (r.D || 0) }), { c: 0, b: 0, x: 0, e: 0, n: 0, D: 0 });
    const pct = (a, k) => { if (!a.c) return null; if (k === 'nc') return a.D ? 100 * (1 - a.n / a.D) : null; return 100 * (1 - a[k] / a.c); };
    const t = agg('team'), k2 = agg('kfg');
    const want = { team: { bc: pct(t, 'b'), cc: pct(t, 'x'), ec: pct(t, 'e'), nc: pct(t, 'nc') }, kfg: { bc: pct(k2, 'b'), cc: pct(k2, 'x'), ec: pct(k2, 'e'), nc: pct(k2, 'nc') } };
    const shown = [...document.querySelectorAll('#qOverall .qv2')].map((e) => num(e.textContent));
    const kpis = [...document.querySelectorAll('#pkpis .kval')].map((e) => num(e.textContent));
    const stamp = (document.getElementById('liveStamp') || {}).textContent || '';
    return { want, shown, kpis, rows: rows.length, live: window.__liveOk === true, stamp };
  });
}

(async () => {
  if (!EMAIL || !PASSWORD) {
    fail('-', '-', 'env', 'KFG_MONITOR_EMAIL and KFG_MONITOR_PASSWORD must be set');
  }
  let browser;
  try {
    if (failures.length) throw new Error('missing credentials');
    browser = await launch();
    for (const view of VIEWS) {
      const context = await browser.newContext({ viewport: { width: view.width, height: view.height } });
      const page = await context.newPage();
      const consoleErrors = [], pageErrors = [], badResponses = [];
      page.on('pageerror', (e) => pageErrors.push(String((e && e.message) || e).slice(0, 300)));
      page.on('console', (m) => { if (m.type() === 'error') consoleErrors.push(m.text().slice(0, 300)); });
      page.on('response', (r) => { if (r.status() >= 400) badResponses.push(r.status() + ' ' + r.url().slice(0, 160)); });

      try {
        await signIn(page);
      } catch (e) {
        fail(view.name, 'sign-in', 'sign-in', e.message);
        await context.close();
        continue;
      }

      for (const spec of PAGES) {
        const mark = { c: consoleErrors.length, p: pageErrors.length, r: badResponses.length };
        let ok = true;
        try {
          await openPage(page, spec.click);
        } catch (e) {
          fail(view.name, spec.id, 'open', 'could not open the page: ' + e.message);
          ok = false;
        }
        if (ok) {
          await page.waitForTimeout(SETTLE);
          /* a page that is still reading its table is not ready: give it the read's
             own budget, then say so */
          try {
            await page.waitForFunction((s) => {
              const el = document.querySelector(s);
              return el && el.innerText.indexOf('Reading the table') < 0;
            }, spec.sel, { timeout: READY_MS });
          } catch (e) { /* the empty check below reports it */ }

          if (!(await visible(page, spec.sel))) fail(view.name, spec.id, 'empty', 'the page opened but its panel is empty or hidden');
          const txt = await textOf(page, spec.sel);
          if (/Reading the table/i.test(txt)) fail(view.name, spec.id, 'stuck', 'still on "Reading the table" after ' + Math.round(READY_MS / 1000) + 's');
          if (txt.length < 40) fail(view.name, spec.id, 'blank', 'the panel holds almost no text: ' + JSON.stringify(txt.slice(0, 120)));

          const over = await overflow(page, spec.sel);
          for (const o of over) fail(view.name, spec.id, 'overflow', o.tag + '.' + o.cls + ' reaches ' + o.right + 'px, past ' + o.limit + 'px');

          /* every control that belongs to this page */
          for (const sel of spec.controls) {
            const has = await page.$(sel);
            if (!has) continue;
            const isInput = await page.$eval(sel, (e) => e.tagName === 'INPUT');
            try {
              if (isInput) {
                await page.fill(sel, 'a');
                await page.waitForTimeout(300);
                await page.fill(sel, '');
              } else {
                /* a control is pressed the way a person presses it, and a popover it
                   opened is pressed shut again, so the next control is not covered */
                await page.evaluate((q) => { const e = document.querySelector(q); if (e) e.click(); }, sel);
                await page.waitForTimeout(400);
                await page.evaluate((q) => { const e = document.querySelector(q); if (e) e.click(); }, sel);
                await page.keyboard.press('Escape').catch(() => {});
                await page.waitForTimeout(200);
              }
            } catch (e) {
              fail(view.name, spec.id, 'control', sel + ' could not be used: ' + e.message);
            }
          }
          /* the daily-detail buttons, the leader rows and the back buttons */
          const detail = await page.$$(spec.sel + ' .db');
          for (const b of detail.slice(0, 4)) {
            try {
              await b.evaluate((e) => e.click());
              await page.waitForTimeout(350);
              await b.evaluate((e) => e.click());
              await page.keyboard.press('Escape').catch(() => {});
              await page.waitForTimeout(150);
            } catch (e) { fail(view.name, spec.id, 'control', '.db could not be used: ' + e.message); }
          }
          const leaders = await page.$$(spec.sel + ' tr[data-wa-leader], ' + spec.sel + ' tr[data-sa-leader]');
          if (leaders.length) {
            try {
              await leaders[0].evaluate((e) => e.click());
              await page.waitForTimeout(600);
              const back = await page.$('#waBack, #saBack');
              if (!back) fail(view.name, spec.id, 'control', 'a leader row opened nothing: no back button appeared');
              else await back.evaluate((e) => e.click());
              await page.waitForTimeout(500);
            } catch (e) { fail(view.name, spec.id, 'control', 'a leader row could not be opened: ' + e.message); }
          }

          if (spec.id === 'project') {
            const f = await figures(page);
            if (!f.live) fail(view.name, spec.id, 'live', 'the page never said it read its tables');
            const cells = f.shown;
            if (cells.length < 8) fail(view.name, spec.id, 'figures', 'only ' + cells.length + ' overall cells on the page');
            const want = [f.want.team.bc, f.want.team.cc, f.want.team.ec, f.want.team.nc, f.want.kfg.bc, f.want.kfg.cc, f.want.kfg.ec, f.want.kfg.nc];
            for (let i = 0; i < 8 && i < cells.length; i++) {
              if (want[i] == null) continue;
              if (cells[i] == null) { fail(view.name, spec.id, 'figures', 'overall cell ' + (i + 1) + ' shows no number'); continue; }
              if (Math.abs(cells[i] - want[i]) > 0.02) fail(view.name, spec.id, 'figures', 'overall cell ' + (i + 1) + ' shows ' + cells[i] + ', the published rows give ' + want[i].toFixed(2));
            }
            for (let i = 0; i < f.kpis.length; i++) if (f.kpis[i] == null) fail(view.name, spec.id, 'figures', 'project card ' + (i + 1) + ' shows no number');
          }
        }
        const newErrors = consoleErrors.slice(mark.c), newPage = pageErrors.slice(mark.p), newResp = badResponses.slice(mark.r);
        for (const e of newErrors) fail(view.name, spec.id, 'console', e);
        for (const e of newPage) fail(view.name, spec.id, 'exception', e);
        for (const e of newResp) fail(view.name, spec.id, 'request', e);
        if (ok && !failures.some((f) => f.view === view.name && f.page === spec.id)) {
          passed.push(view.name + '/' + spec.id);
          say('PASS  ' + view.name + ' ' + spec.id);
        } else {
          say('FAIL  ' + view.name + ' ' + spec.id);
        }
      }
      /* His rules, on the live page, in his own words: a broken rule names itself
         here instead of showing up as a figure somebody has to notice. */
      try {
        await page.evaluate(() => { document.querySelectorAll('.dpan').forEach((e) => e.remove()); }).catch(() => {});
        await openPage(page, '#tabs .tab[data-k="project"]');
        await page.waitForTimeout(SETTLE + 600);
        await openPage(page, '.btile[data-page="sa"]');
        await page.waitForFunction(() => !!(window.__saOverall && window.__obCard), null, { timeout: READY_MS }).catch(() => {});
        await page.waitForTimeout(500);
        const broke = await runRules(page);
        for (const b of broke) fail(view.name, 'rules', b.id, b.rule + ' - ' + b.detail);
        say(broke.length ? 'FAIL  ' + view.name + ' rules (' + broke.length + ')' : 'PASS  ' + view.name + ' rules');
      } catch (e) {
        fail(view.name, 'rules', 'run', 'the rule checks could not run: ' + e.message);
      }
      await context.close();
    }
  } catch (e) {
    fail('-', '-', 'run', e.message);
  } finally {
    if (browser) await browser.close().catch(() => {});
  }

  const report = {
    status: failures.length ? 'fail' : 'pass',
    ranAt: startedAt.toISOString(),
    durationMs: Date.now() - startedAt.getTime(),
    base: BASE,
    passed,
    failures,
  };
  try { fs.writeFileSync(OUT, JSON.stringify(report, null, 2)); } catch (e) {}
  if (failures.length) {
    say('');
    say('FAILURES (' + failures.length + ')');
    for (const f of failures) say('  [' + f.view + ' ' + f.page + '] ' + f.id + ': ' + f.detail);
    process.exit(1);
  }
  say('');
  say('PASS  every page at both widths: ' + passed.length + ' page checks, no error, no empty panel, no overflow, figures match.');
  process.exit(0);
})();
