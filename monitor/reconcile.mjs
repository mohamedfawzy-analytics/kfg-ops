/* Read the numbers the live page renders, so the daily reconciliation can hold
 * them against the workbook.
 *
 * What it does, in the order the page draws:
 *   1. signs in like a real user and waits until the page has read its tables
 *   2. opens the Project tab and reads the five KPI cards, the GCA by brand bars
 *      and the AHT by brand bars, with every day selected
 *   3. selects each of the newest RECON_DAYS days in the page's own day filter
 *      and reads the same figures for that day alone
 *   4. puts the filter back to all days and writes everything it read to
 *      RECON_OUT as JSON
 *
 * It decides nothing: pull/reconcile.py recomputes the same figures from the
 * workbook and names whatever differs. This file only reports what the page
 * actually shows, which is the point - a figure read from the tables would agree
 * with the tables even when the page draws something else.
 */
import fs from 'node:fs';
import { chromium } from 'playwright-core';

const BASE = (process.env.KFG_BASE || 'https://mohamedfawzy-analytics.github.io/kfg-ops').replace(/\/$/, '');
const EMAIL = process.env.KFG_MONITOR_EMAIL || '';
const PASSWORD = process.env.KFG_MONITOR_PASSWORD || '';
const OUT = process.env.RECON_OUT || '/tmp/page.json';
const DAYS = Number(process.env.RECON_DAYS || 8);
const LIVE_WAIT_MS = Number(process.env.RECON_LIVE_WAIT_MS || 180000);
const SETTLE_MS = Number(process.env.RECON_SETTLE_MS || 2500);
/* A pull writes its tables while the page is reading them, and a page read in
 * the middle of one carries a half-written day. So the reading waits for the
 * newest pull row to be this old before it starts, and reads each state twice:
 * a figure that moved between the two reads was not settled, and is read again
 * rather than compared. */
const QUIET_MS = Number(process.env.RECON_QUIET_MS || 90000);
const SUPA = 'https://lwoysbznsqjebkwpwjvb.supabase.co';
const PUBLISHABLE = 'sb_publishable_Zks0TPoQBCq1EIQFtyBrhw_7QioZEMU';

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

/* Everything below runs inside the page. It reads what is drawn: the KPI cards
 * the page counts up, the GCA bars with their axis labels, and the AHT-by-brand
 * bars. A value the page left blank is null, and null is compared as "the page
 * shows nothing here", never as zero. */
const READER = () => {
  const num = (s) => {
    const m = String(s == null ? '' : s).replace(/[^0-9.,-]/g, '').replace(/,/g, '');
    const v = parseFloat(m);
    return Number.isFinite(v) ? v : null;
  };
  const view = document.getElementById('v-project') || document;
  const out = { cards: {}, gca: {}, ahtbrand: {} };
  const cards = [...view.querySelectorAll('.card.kpi')].filter((c) => c.offsetParent !== null);
  for (const c of cards) {
    const head = ((c.querySelector('.khead') || {}).innerText || '').replace(/\s+/g, ' ').trim().toLowerCase();
    const val = ((c.querySelector('.kval') || {}).innerText || '').replace(/\s+/g, ' ').trim();
    if (head.indexOf('offered calls') === 0) out.cards.offered = num(val);
    else if (head.indexOf('answered') === 0) out.cards.answered = num(val);
    else if (head === 'aht' || head.indexOf('aht ') === 0) out.cards.aht = num(val);
    else if (head.indexOf('short calls') === 0) out.cards.short_calls = num(val);
    else if (head.indexOf('hold %') === 0) out.cards.hold_pct = num(val);
  }
  const axis = [...view.querySelectorAll('#gca .gaxis span')].map((s) => s.innerText.trim());
  const bars = [...view.querySelectorAll('#gca .gcol .gval')].map((s) => s.innerText.trim());
  axis.forEach((brand, i) => { if (brand) out.gca[brand] = num(bars[i]); });
  /* the Operators card: his case count and the amount on those cases */
  const opRow = view.querySelector('.opBrow .opBval');
  if (opRow) out.cards.op_mistakes = num(opRow.innerText);
  const opCost = view.querySelector('.opBcost b');
  if (opCost) out.cards.op_cost = num(opCost.innerText);
  for (const row of [...view.querySelectorAll('#ahtBrand .brow')]) {
    const b = ((row.querySelector('.bname') || {}).innerText || '').trim();
    const v = ((row.querySelector('.bval') || {}).innerText || '').trim();
    if (b) out.ahtbrand[b] = num(v);
  }
  return out;
};

(async () => {
  let browser;
  const result = { ranAt: new Date().toISOString(), base: BASE, days: {}, errors: [] };
  try {
    if (!EMAIL || !PASSWORD) throw new Error('KFG_MONITOR_EMAIL and KFG_MONITOR_PASSWORD must be set');
    browser = await launch();
    const context = await browser.newContext({ viewport: { width: 1440, height: 900 } });
    const page = await context.newPage();
    page.on('pageerror', (e) => result.errors.push(String(e && (e.message || e)).slice(0, 300)));

    await page.goto(BASE + '/index.html', { waitUntil: 'domcontentloaded', timeout: 60000 });
    await page.waitForSelector('#email', { timeout: 30000 });
    await page.fill('#email', EMAIL);
    await page.fill('#password', PASSWORD);
    await page.click('#go');
    await page.waitForURL(/app\.html/, { timeout: 45000 });
    await page.waitForFunction(() => window.__liveOk === true, null, { timeout: LIVE_WAIT_MS });

    /* the Project tab, so the cards and the two brand panels are the ones on screen */
    await page.evaluate(() => {
      const b = [...document.querySelectorAll('button,.tab')].find((x) => (x.textContent || '').trim().indexOf('Project Level') === 0);
      if (b) b.click();
    });

    /* the newest pull row, read with the page's own session: how long ago the
       last table was written, and an id that says whether one has landed since */
    const newestPull = () => page.evaluate(async (args) => {
      try {
        const s = JSON.parse(localStorage.getItem('kfg_session') || 'null');
        if (!s || !s.access_token) return null;
        const r = await fetch(args.supa + '/rest/v1/kfg_pull_log?select=id,ran_at&order=id.desc&limit=1',
          { headers: { apikey: args.key, Authorization: 'Bearer ' + s.access_token } });
        const j = r.ok ? await r.json() : null;
        return j && j[0] ? { id: Number(j[0].id), ranAt: j[0].ran_at } : null;
      } catch (e) { return null; }
    }, { supa: SUPA, key: PUBLISHABLE });

    const waitQuiet = async () => {
      for (let i = 0; i < 20; i++) {
        const p = await newestPull();
        if (!p || !p.ranAt) return;
        const age = Date.now() - Date.parse(p.ranAt);
        if (age >= QUIET_MS) return;
        await page.waitForTimeout(Math.min(15000, QUIET_MS - age + 1000));
      }
    };

    /* one state, read twice: identical reads are the page at rest, a moving
       figure means a pull or a late paint, so it is read again */
    const settle = async () => {
      let last = null;
      for (let i = 0; i < 4; i++) {
        await page.waitForTimeout(SETTLE_MS);
        const now = await page.evaluate(READER);
        if (last && JSON.stringify(last) === JSON.stringify(now)) return now;
        last = now;
      }
      return null;
    };

    /* every day at once */
    await waitQuiet();
    const pullBefore = await newestPull();
    const before = await page.evaluate(() => window.__liveAt);
    await page.evaluate(() => { window.KFG_DAYS.clear(); window.KFG_REREAD(); });
    await page.waitForFunction((prev) => window.__liveAt !== prev, before, { timeout: LIVE_WAIT_MS });
    result.liveAt = await page.evaluate(() => window.__liveAt);
    result.daysAvailable = await page.evaluate(() => (window.__KFG_DAYS_AVAIL || []).slice());
    result.window = await settle();
    result.pullAtRead = pullBefore && pullBefore.ranAt;
    const pullAfter = await newestPull();
    if (result.window) {
      /* settled means no import row landed between the two reads: a reader that
         saw one complete revision, not half of two */
      result.window._settled = (pullBefore && pullAfter) ? (pullBefore.id === pullAfter.id) : null;
      result.window._pullIds = [pullBefore && pullBefore.id, pullAfter && pullAfter.id];
    }
    if (pullAfter && pullBefore && pullAfter.id !== pullBefore.id) {
      /* a pull landed while the page was being read: read the window once more */
      const p2 = await page.evaluate(() => window.__liveAt);
      await page.evaluate(() => { window.KFG_DAYS.clear(); window.KFG_REREAD(); });
      await page.waitForFunction((p) => window.__liveAt !== p, p2, { timeout: LIVE_WAIT_MS });
      result.window = await settle();
      result.pullDuringRead = true;
    }

    /* the newest days, one at a time */
    const all = result.daysAvailable.slice();
    const pick = DAYS > 0 ? all.slice(-DAYS) : all;
    for (const day of pick) {
      await waitQuiet();
      const prev = await page.evaluate(() => window.__liveAt);
      await page.evaluate((d) => {
        window.KFG_DAYS.clear();
        window.KFG_DAYS.add(d);
        window.KFG_REREAD();
      }, day);
      try {
        const dayBefore = await newestPull();
        await page.waitForFunction((p) => window.__liveAt !== p, prev, { timeout: LIVE_WAIT_MS });
        const got = await settle();
        const dayAfter = await newestPull();
        if (got) {
          got._settled = (dayBefore && dayAfter) ? (dayBefore.id === dayAfter.id) : null;
          got._pullIds = [dayBefore && dayBefore.id, dayAfter && dayAfter.id];
        }
        result.days[day] = got;
      } catch (e) {
        result.days[day] = null;                 /* the day never drew: the comparison says so */
      }
    }

    /* leave the page the way he leaves it: all days */
    const prev = await page.evaluate(() => window.__liveAt);
    await page.evaluate(() => { window.KFG_DAYS.clear(); window.KFG_REREAD(); });
    await page.waitForFunction((p) => window.__liveAt !== p, prev, { timeout: LIVE_WAIT_MS }).catch(() => {});
  } catch (e) {
    result.fatal = String((e && e.stack) || e).slice(0, 1200);
  } finally {
    if (browser) await browser.close().catch(() => {});
  }

  fs.writeFileSync(OUT, JSON.stringify(result, null, 2));
  if (result.fatal) {
    console.log('the page could not be read: ' + result.fatal);
    process.exit(1);
  }
  const days = Object.keys(result.days);
  console.log('read the page: all days ' + JSON.stringify(result.window && result.window.cards) +
    '; days read: ' + (days.length ? days.join(', ') : 'none'));
  process.exit(days.length ? 0 : 1);
})();
