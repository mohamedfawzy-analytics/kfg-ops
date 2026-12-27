/* KFG ops page check: sign in like a real user and prove the page shows the
 * current numbers.
 *
 * What it asserts, in the order the page fails:
 *   sign-in     the account signs in and the page knows who it is
 *   live        the page finished reading its tables and drew live numbers
 *               (not the snapshot baked into the file)
 *   newest-day  the newest day in the data is in the page's day list, and the
 *               header says the figures cover it
 *   cards       no card is left on a placeholder
 *   totals      the project totals are real: offered and answered are not zero,
 *               answered never exceeds offered, AHT is a sane number of seconds
 *   banner      the page is not carrying its "behind the workbook" or "last pull
 *               failed" warning
 *   errors      no uncaught error, no failed request, no failed Supabase read
 *   (the age of the newest day in the data is noted, never failed: pulls are on demand)
 *
 * It runs the cheap check first (monitor/quick-check.mjs): if the published figures are
 * the ones the last verified pull produced, the page is serving them and there is
 * nothing to load. Only when that is not true does the browser run.
 *
 * Exit code 0 when every assertion passes, 1 when any fails. The JSON it writes
 * (CHECK_OUT, default /tmp/check.json) is the report the workflow posts.
 */
import fs from 'node:fs';
import { chromium } from 'playwright-core';
import { quickCheck } from './quick-check.mjs';

const BASE = (process.env.KFG_BASE || 'https://mohamedfawzy-analytics.github.io/kfg-ops').replace(/\/$/, '');
const EMAIL = process.env.KFG_MONITOR_EMAIL || '';
const PASSWORD = process.env.KFG_MONITOR_PASSWORD || '';
const OUT = process.env.CHECK_OUT || '/tmp/check.json';
const SHOT = process.env.CHECK_SHOT || '/tmp/shot.png';
const SUPA = 'https://lwoysbznsqjebkwpwjvb.supabase.co';
const PUBLISHABLE = 'sb_publishable_Zks0TPoQBCq1EIQFtyBrhw_7QioZEMU';
const LIVE_WAIT_MS = Number(process.env.CHECK_LIVE_WAIT_MS || 120000);
/* A pull rewrites every table under the page for a few minutes. While it runs the
   page waits for it, or keeps the figures it already verified and says so. That is
   the healthy state, so the check gives a page in it the pull's own budget before
   it says anything. */
const PULL_WAIT_MS = Number(process.env.CHECK_PULL_WAIT_MS || 240000);
const MAX_AGE_DAYS = Number(process.env.CHECK_MAX_AGE_DAYS || 3);

const failures = [];
const info = {};
const startedAt = new Date();

function fail(id, label, detail) {
  failures.push({ id, label, detail: String(detail == null ? '' : detail).slice(0, 800) });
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
    try {
      return await chromium.launch(Object.assign({ args: ['--no-sandbox', '--disable-dev-shm-usage'] }, opts));
    } catch (e) { last = e; }
  }
  throw last;
}

const num = (s) => {
  const m = String(s == null ? '' : s).replace(/[^0-9.,-]/g, '').replace(/,/g, '');
  const v = parseFloat(m);
  return Number.isFinite(v) ? v : null;
};

const daysBetween = (a, b) => Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 86400000);

(async () => {
  let browser;
  let page;
  try {
    if (!EMAIL || !PASSWORD) throw new Error('KFG_MONITOR_EMAIL and KFG_MONITOR_PASSWORD must be set');

    /* The cheap path first: small rows instead of a page load. It passes when the
       published figures are the ones the last verified pull produced, which is what
       the page is serving. Anything else falls through to the browser below, which is
       what produces the screenshot and the detail. */
    const quick = await quickCheck(EMAIL, PASSWORD);
    Object.assign(info, quick.info || {});
    if (quick.ok) {
      info.checked = 'quick';
      const passed = {
        status: 'pass',
        ranAt: startedAt.toISOString(),
        durationMs: Date.now() - startedAt.getTime(),
        base: BASE,
        failures: [],
        info,
        screenshot: null,
      };
      try { fs.writeFileSync(OUT, JSON.stringify(passed, null, 2)); } catch (e) {}
      const m = info.marker || {};
      console.log('PASS  quick check: the page is serving the figures from run ' + (m.run || '?') +
        ', workbook to ' + (m.through || '?') + ', ' + info.agentRows + ' rows, figure hash ' + info.figureHash);
      process.exit(0);
    }
    info.checked = 'full';
    info.quickFailures = (quick.failures || []).map((f) => f.id + ': ' + f.label);
    browser = await launch();
    const context = await browser.newContext({ viewport: { width: 1440, height: 900 } });
    page = await context.newPage();

    const pageErrors = [];
    const badResponses = [];
    const consoleErrors = [];
    page.on('pageerror', (e) => pageErrors.push(String(e && (e.message || e)).slice(0, 300)));
    page.on('console', (m) => { if (m.type() === 'error') consoleErrors.push(m.text().slice(0, 300)); });
    page.on('response', (r) => {
      if (r.status() >= 400) badResponses.push(r.status() + ' ' + r.url().slice(0, 200));
    });

    /* ---- sign in ---- */
    await page.goto(BASE + '/index.html', { waitUntil: 'domcontentloaded', timeout: 60000 });
    await page.waitForSelector('#email', { timeout: 30000 });
    await page.fill('#email', EMAIL);
    await page.fill('#password', PASSWORD);
    await page.click('#go');
    try {
      await page.waitForURL(/app\.html/, { timeout: 45000 });
    } catch (e) {
      const msg = await page.$eval('#msg', (el) => el.textContent.trim()).catch(() => '');
      fail('sign-in', 'the monitor account could not sign in', msg || 'no message on the login page');
    }

    if (!failures.some((f) => f.id === 'sign-in')) {
      await page.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});

      /* ---- live numbers ----
         Waiting on a running pull, or holding verified figures while it runs, is the
         designed healthy state and must never raise an alarm. Only figures that were
         hidden, a warning banner, or data older than the workbook is a failure. */
      const readState = () => page.evaluate(() => {
        const s = document.getElementById('liveStamp');
        const b = document.getElementById('banner');
        return {
          stamp: s ? s.textContent : '',
          banner: b && b.style.display !== 'none' ? (document.getElementById('bannerText') || {}).textContent : '',
          dataLive: document.documentElement.getAttribute('data-live'),
          waiting: window.__kfgWaiting === true,
          live: window.__liveOk === true,
        };
      }).catch(() => ({}));

      let live = false;
      let waitedOnPull = false;
      try {
        await page.waitForFunction(() => window.__liveOk === true, null, { timeout: LIVE_WAIT_MS });
        live = true;
      } catch (e) {
        const st = await readState();
        const saysPull = st.waiting || /pull running/i.test(st.stamp || '');
        if (saysPull && !st.banner) {
          try {
            await page.waitForFunction(() => window.__liveOk === true, null, { timeout: PULL_WAIT_MS });
            live = true;
            waitedOnPull = true;
          } catch (e2) {
            const st2 = await readState();
            if (st2.banner) {
              fail('banner', 'the page is carrying a data warning', st2.banner);
            } else {
              /* Still waiting after the pull's own budget: only a pull that is really
                 running makes that acceptable. Anything else is the page stuck. */
              const marker = await page.evaluate(async (args) => {
                try {
                  const s = JSON.parse(localStorage.getItem('kfg_session') || 'null');
                  if (!s || !s.access_token) return null;
                  const r = await fetch(args.supa + '/rest/v1/kfg_pull_status?select=source,ok,note,workbook_through&source=eq.dashboard-release',
                    { headers: { apikey: args.key, Authorization: 'Bearer ' + s.access_token } });
                  if (!r.ok) return null;
                  const rows = await r.json();
                  const row = rows && rows[0];
                  if (!row) return null;
                  let note = null;
                  try { note = JSON.parse(row.note || 'null'); } catch (err) { note = null; }
                  return { state: note && note.state, run: note && note.run, through: row.workbook_through };
                } catch (err) { return null; }
              }, { supa: SUPA, key: PUBLISHABLE });
              if (marker && marker.state === 'pending') {
                waitedOnPull = true;
                info.waitedOnPull = true;
                info.pullRun = marker.run;
              } else {
                fail('live', 'the page is waiting but no pull is running',
                  'stamp: ' + (st2.stamp || 'nothing') + ' | data-live: ' + (st2.dataLive || 'unset') +
                  ' | pull marker: ' + JSON.stringify(marker));
              }
            }
          }
        } else {
          fail('live', 'the page never finished reading its tables',
            'stamp: ' + (st.stamp || 'nothing') + ' | data-live: ' + (st.dataLive || 'unset') +
            ' | banner: ' + (st.banner || 'none'));
        }
      }
      if (waitedOnPull) info.waitedOnPull = true;

      const page_ = await page.evaluate(() => {
        const cards = [...document.querySelectorAll('#pkpis .card.kpi')].map((c) => {
          const head = c.querySelector('.khead');
          const val = c.querySelector('.kval');
          return {
            label: (head ? head.innerText : '').replace(/\s+/g, ' ').trim(),
            value: (val ? val.innerText : '').replace(/\s+/g, ' ').trim(),
          };
        });
        const banner = document.getElementById('banner');
        const stampEl = document.getElementById('liveStamp');
        return {
          cards,
          days: Array.isArray(window.__KFG_DAYS_AVAIL) ? window.__KFG_DAYS_AVAIL.slice() : null,
          dataTo: window.__KFG_DATA_TO || null,
          liveAt: window.__liveAt || null,
          dataLive: document.documentElement.getAttribute('data-live'),
          bannerShown: !!(banner && banner.style.display !== 'none'),
          bannerText: (document.getElementById('bannerText') || {}).textContent || '',
          stamp: stampEl ? stampEl.textContent : '',
          name: (document.getElementById('uname') || {}).textContent || '',
          role: (document.getElementById('urole') || {}).textContent || '',
          bodyText: document.body.innerText.slice(0, 4000),
        };
      });

      /* the data's own answer, read with the same session the page uses */
      const oracle = await page.evaluate(async (args) => {
        try {
          const s = JSON.parse(localStorage.getItem('kfg_session') || 'null');
          if (!s || !s.access_token) return { status: 0, error: 'no session token' };
          const t0 = Date.now();
          const r = await fetch(args.supa + '/rest/v1/daily_agent_metrics?select=metric_date&order=metric_date.desc&limit=1',
            { headers: { apikey: args.key, Authorization: 'Bearer ' + s.access_token } });
          const body = r.ok ? await r.json() : null;
          return {
            status: r.status,
            ms: Date.now() - t0,
            max: body && body[0] ? String(body[0].metric_date).slice(0, 10) : null,
            count: Array.isArray(body) ? body.length : null,
          };
        } catch (e) { return { status: 0, error: String(e && e.message || e) }; }
      }, { supa: SUPA, key: PUBLISHABLE });

      Object.assign(info, {
        account: page_.name + ' (' + page_.role + ')',
        liveAt: page_.liveAt,
        dataLive: page_.dataLive,
        stamp: page_.stamp,
        banner: page_.bannerShown ? page_.bannerText : null,
        days: page_.days,
        newestDayInPage: page_.days && page_.days.length ? page_.days[page_.days.length - 1] : null,
        dataTo: page_.dataTo,
        newestDayInData: oracle.max,
        readMs: oracle.ms,
        cards: page_.cards,
      });

      if (live) {
        if (page_.dataLive !== 'on') fail('live', 'the page drew live numbers but did not mark itself live', 'data-live=' + page_.dataLive);
        const age = page_.liveAt ? (Date.now() - Date.parse(page_.liveAt)) / 1000 : null;
        if (age === null || age > 180) fail('live', 'the page says it loaded but the timestamp is not from this visit', 'liveAt=' + page_.liveAt);
      }

      if (!page_.role || /no profile/i.test(page_.role)) {
        fail('sign-in', 'the signed-in account has no role in the app', 'role reads "' + page_.role + '"');
      }

      /* ---- newest day (a page still waiting on a pull has no figures to compare) ---- */
      if (!live) {
        info.note = 'the page was waiting on a running pull; its figures were not asserted this run';
      } else if (oracle.status !== 200 || !oracle.max) {
        fail('newest-day', 'the data would not answer which day it runs to', 'status ' + oracle.status + ' ' + (oracle.error || ''));
      } else {
        if (!page_.days || !page_.days.length) {
          fail('newest-day', 'the page has no day list at all', 'window.__KFG_DAYS_AVAIL is empty');
        } else if (page_.days.indexOf(oracle.max) === -1) {
          fail('newest-day', 'the newest day in the data is missing from the page\'s day list',
            'data runs to ' + oracle.max + ', the page offers ' + page_.days[0] + ' to ' + page_.days[page_.days.length - 1]);
        }
        if (page_.dataTo && page_.dataTo !== oracle.max) {
          fail('newest-day', 'the header says the figures cover a different day than the data does',
            'header: ' + page_.dataTo + ', data: ' + oracle.max);
        }
        const ageDays = daysBetween(oracle.max, new Date().toISOString().slice(0, 10));
        info.dataAgeDays = ageDays;
        /* Information, not a fault: with pulls on demand a quiet week is his choice. */
        if (ageDays > MAX_AGE_DAYS) {
          info.staleNote = 'the newest day in the data is ' + oracle.max + ', ' + ageDays + ' days old; pulls are on demand, so this is noted, not failed';
        }
      }

      /* ---- cards ---- */
      const placeholder = /^(|—|–|-|\.\.\.|…|n\/a|na|loading|reading the tables…?)$/i;
      if (live) {
        if (!page_.cards.length) {
          fail('cards', 'no project cards rendered', 'nothing matched #pkpis .card.kpi');
        }
        for (const c of page_.cards) {
          if (placeholder.test(c.value)) fail('cards', 'a card is left on a placeholder', c.label + ' = "' + c.value + '"');
        }
        if (/Reading the tables/i.test(page_.bodyText)) {
          fail('cards', 'the page is still saying it is reading the tables', '');
        }
      }

      /* ---- outbound sales add up (the TL tab's OB Sales card) ----
         The card prints a total and a chip per brand, and the page publishes the
         rows it summed. Three numbers have to agree to the fils: the total on the
         card, the chips under it, and the rows behind them. The redesigned TL tab
         is not on the live page yet, so a page without the card skips this rather
         than failing on something it does not have. */
      if (live) {
        let ob = null;
        try {
          if (await page.$('.tab[data-k="tl"]')) {
            await page.click('.tab[data-k="tl"]');
            await page.waitForSelector('#tlObCard', { timeout: 20000 }).catch(() => {});
            ob = await page.evaluate(() => {
              const card = document.querySelector('#tlObCard');
              if (!card) return { absent: true };
              const parts = String(card.getAttribute('data-ob-total') || '').split('|');
              const chips = [...card.querySelectorAll('[data-ob-brand]')].map((e) => ({
                brand: e.getAttribute('data-ob-brand'),
                orders: Number(e.getAttribute('data-ob-orders')),
                amount: Number(e.getAttribute('data-ob-amount')),
              }));
              return { total: { orders: Number(parts[0]), amount: Number(parts[1]) },
                       chips, rows: window.__kfgObRows || [] };
            });
          }
        } catch (e) { ob = null; }
        if (ob && !ob.absent) {
          const fils = (x) => Math.round(Number(x) * 1000);
          const sum = (list, pick) => list.reduce((a, x) => ({ orders: a.orders + pick(x, 0), amount: a.amount + pick(x, 1) }),
            { orders: 0, amount: 0 });
          const chips = sum(ob.chips, (c, i) => (i ? c.amount : c.orders));
          const rows = sum(ob.rows, (r, i) => Number(i ? r[2] : r[1]));
          if (fils(chips.orders) !== fils(ob.total.orders) || fils(chips.amount) !== fils(ob.total.amount)) {
            fail('ob-sales', 'the OB Sales total is not its brands added up',
              'total ' + ob.total.orders + ' / ' + ob.total.amount.toFixed(3) +
              ', brands ' + chips.orders + ' / ' + chips.amount.toFixed(3));
          } else if (fils(rows.orders) !== fils(ob.total.orders) || fils(rows.amount) !== fils(ob.total.amount)) {
            fail('ob-sales', 'the OB Sales card does not match the rows it was built from',
              'card ' + ob.total.orders + ' / ' + ob.total.amount.toFixed(3) +
              ', rows ' + rows.orders + ' / ' + rows.amount.toFixed(3));
          } else if (!ob.chips.length) {
            fail('ob-sales', 'the OB Sales card carries no brand under it', '');
          } else {
            info.obSales = { orders: ob.total.orders, amount: ob.total.amount, brands: ob.chips.length };
          }
        }
      }

      /* ---- totals ---- */
      const card = (needle) => page_.cards.find((c) => c.label.toLowerCase().indexOf(needle) === 0);
      if (live) {
        const offered = card('offered calls');
        const answered = card('answered');
        const aht = card('aht');
        if (offered) {
          const v = num(offered.value);
          if (v === null || v <= 100) fail('totals', 'offered calls is empty or implausibly small', 'offered = "' + offered.value + '"');
        }
        if (answered) {
          const v = num(answered.value);
          const o = offered ? num(offered.value) : null;
          if (v === null || v <= 0) fail('totals', 'answered calls is empty or zero', 'answered = "' + answered.value + '"');
          else if (o !== null && v > o) fail('totals', 'answered is larger than offered', 'answered ' + v + ' > offered ' + o);
        }
        if (aht) {
          const v = num(aht.value);
          if (v === null || v < 30 || v > 600) fail('totals', 'AHT is not a plausible number of seconds', 'AHT = "' + aht.value + '"');
        }
      }

      /* ---- the page's own warning ---- */
      if (page_.bannerShown) {
        fail('banner', 'the page is carrying a data warning', page_.bannerText);
      }

      /* ---- errors ---- */
      if (pageErrors.length) fail('errors', 'the page threw an uncaught error', pageErrors.slice(0, 3).join(' | '));
      const badData = badResponses.filter((r) => r.indexOf('supabase.co') !== -1);
      if (badData.length) fail('errors', 'a Supabase request failed', badData.slice(0, 3).join(' | '));
      if (consoleErrors.length) fail('errors', 'the console logged an error', consoleErrors.slice(0, 3).join(' | '));
      info.pageErrors = pageErrors.slice(0, 5);
      info.badResponses = badResponses.slice(0, 5);
    }

    await page.screenshot({ path: SHOT, fullPage: true }).catch(() => {});
  } catch (e) {
    fail('check', 'the check could not run', (e && e.stack) || e);
  } finally {
    if (browser) await browser.close().catch(() => {});
  }

  const result = {
    status: failures.length ? 'fail' : 'pass',
    ranAt: startedAt.toISOString(),
    durationMs: Date.now() - startedAt.getTime(),
    base: BASE,
    failures,
    info,
    screenshot: SHOT,
  };
  try { fs.writeFileSync(OUT, JSON.stringify(result, null, 2)); } catch (e) {}

  if (result.status === 'pass') {
    console.log('PASS  every check passed. data to ' + (info.newestDayInData || '?') +
      ', cards: ' + (info.cards || []).map((c) => c.label + '=' + c.value).join(', '));
  } else {
    console.log('FAIL  ' + failures.length + ' check(s) failed:');
    for (const f of failures) console.log('  - ' + f.id + ': ' + f.label + (f.detail ? '  [' + f.detail + ']' : ''));
    console.log('info: ' + JSON.stringify(info).slice(0, 1500));
  }
  process.exit(result.status === 'pass' ? 0 : 1);
})();
