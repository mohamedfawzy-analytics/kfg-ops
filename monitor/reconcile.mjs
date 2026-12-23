/* Read the numbers the live page renders, so the daily reconciliation can hold
 * them against the workbook.
 *
 * The page is read the way a person reads it, tab by tab:
 *   - Project: the KPI cards, the GCA by brand and AHT by brand charts, the FTE
 *     per queue cells, the Workforce ring, Time on the floor, Activity log, the
 *     AHT breakdown stats, Key highlights and the Operators card.
 *   - AM, TL, Agent: every card for the person selected, and every row of every
 *     table under them - the TLs under an account manager, the agents under a
 *     team leader, one agent's own row and their day by day.
 * Then the same, day by day, through the page's own day filter.
 *
 * Two sweeps:
 *   window  every AM, every TL, every agent, all days at once. Every row of
 *           every table and every card for every selection, once per run.
 *   days    the newest day always, plus RECON_ROTATE older days picked by the
 *           run's own date, so the whole month is covered across a week. For
 *           each of those days the Project tab is read in full and each level
 *           tab is read for one person, the person rotating with the day, so
 *           the day filter is exercised on every tab and no person's day view
 *           stays unchecked for long.
 *
 * It decides nothing: pull/reconcile.py recomputes the same figures from the
 * workbook and names whatever differs. This file only reports what the page
 * actually shows, which is the point - a figure read from the tables would
 * agree with the tables even when the page draws something else.
 */
import fs from 'node:fs';
import { chromium } from 'playwright-core';

const BASE = (process.env.KFG_BASE || 'https://mohamedfawzy-analytics.github.io/kfg-ops').replace(/\/$/, '');
const EMAIL = process.env.KFG_MONITOR_EMAIL || '';
const PASSWORD = process.env.KFG_MONITOR_PASSWORD || '';
const OUT = process.env.RECON_OUT || '/tmp/page.json';
const ROTATE = Number(process.env.RECON_ROTATE || 5);
/* set by the run that found a difference: sweep this tab for every person on
 * every day read, so the next run says how far the difference goes */
const WIDE = String(process.env.RECON_WIDE || '').trim().toLowerCase();
const LIVE_WAIT_MS = Number(process.env.RECON_LIVE_WAIT_MS || 180000);
/* A pull rewrites every table under the page for a few minutes. Reading while it
   writes compares the page's last verified set against the newer workbook, which
   looks like differences that are not differences. Wait for the run marker to say
   the run has landed before reading, and refuse the read if one starts under it. */
const PULL_SETTLE_MS = Number(process.env.RECON_PULL_SETTLE_MS || 300000);
const SETTLE_MS = Number(process.env.RECON_SETTLE_MS || 900);
/* A pull writes its tables while the page is reading them, and a page read in
 * the middle of one carries a half-written day. So the reading waits for the
 * newest pull row to be this old before it starts, and reads each state twice:
 * a figure that moved between the two reads was not settled, and is read again
 * rather than compared. */
const QUIET_MS = Number(process.env.RECON_QUIET_MS || 90000);
const SUPA = 'https://lwoysbznsqjebkwpwjvb.supabase.co';
const PUBLISHABLE = 'sb_publishable_Zks0TPoQBCq1EIQFtyBrhw_7QioZEMU';

const TABS = [
  ['project', 'v-project', 'Project Level'],
  ['am', 'v-am', 'AM Level'],
  ['tl', 'v-tl', 'TL Level'],
  ['agent', 'v-agent', 'Agent Level'],
];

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

/* Everything below runs inside the page. It reads what is drawn: the cards, the
 * charts, the panels and every cell of every table. A value the page left blank
 * comes back as the text it drew (a dash), and the comparison treats a dash as
 * "nothing here", never as zero. */
const READ_VIEW = (viewId) => {
  const clean = (s) => String(s == null ? '' : s).replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
  const txt = (el) => (el ? clean(el.innerText || el.textContent) : '');
  const view = document.getElementById(viewId);
  if (!view) return null;
  const out = { cards: {}, tables: [], panels: {} };

  for (const c of view.querySelectorAll('.card.kpi')) {
    const head = c.querySelector('.khead');
    let label = '';
    if (head) {
      const cl = head.cloneNode(true);
      for (const junk of cl.querySelectorAll('.krng,.hint,.ico,.db')) junk.remove();
      label = clean(cl.innerText || cl.textContent);
    }
    if (!label) continue;
    const chips = [...c.querySelectorAll('.gchip')].map(txt).filter(Boolean);
    const rec = { value: txt(c.querySelector('.kval')), foot: txt(c.querySelector('.kfoot')) };
    if (chips.length) rec.chips = chips;
    out.cards[label.toLowerCase()] = rec;
  }

  for (const t of view.querySelectorAll('table.tbl')) {
    const heads = [...t.querySelectorAll('thead th')].map(txt);
    if (!heads.length) continue;
    const rows = [];
    for (const tr of t.querySelectorAll('tbody tr')) {
      if (tr.querySelector('.none')) continue;
      const cells = [];
      for (const td of tr.querySelectorAll('td')) {
        const chips = [...td.querySelectorAll('.gchip')].map(txt).filter(Boolean);
        cells.push(chips.length ? { chips: chips } : txt(td));
      }
      if (cells.length) rows.push(cells);
    }
    out.tables.push({ heads: heads, rows: rows });
  }

  const panel = (k, v) => { if (v && (!Array.isArray(v) || v.length)) out.panels[k] = v; };
  const gAxis = [...view.querySelectorAll('#gca .gaxis span')].map(txt);
  const gVals = [...view.querySelectorAll('#gca .gcol .gval')].map(txt);
  if (gAxis.length) panel('gca', Object.fromEntries(gAxis.map((b, i) => [b, gVals[i] || ''])));
  const aRows = [...view.querySelectorAll('#ahtBrand .brow')].map((r) => [txt(r.querySelector('.bname')), txt(r.querySelector('.bval'))]);
  if (aRows.length) panel('ahtbrand', Object.fromEntries(aRows));
  panel('fte', [...view.querySelectorAll('#fte .qcell')].map((c) => ({
    queue: txt(c.querySelector('b')), value: txt(c.querySelector('.qv')), tag: txt(c.querySelector('.fmet')),
  })));
  panel('workforce', [...view.querySelectorAll('.g4cell')].map((c) => ({
    name: txt(c.querySelector('.g4name')),
    value: clean(([...c.querySelectorAll('text')].map(txt)[0]) || ''),
    target: txt(c.querySelector('.g4tgt')),
  })));
  panel('timefloor', [...view.querySelectorAll('#timeFloor .brow')].map((r) => ({
    name: txt(r.querySelector('.bname')), value: txt(r.querySelector('.bval')),
  })));
  const act = view.querySelector('#activityLog');
  if (act) {
    panel('activity', {
      total: clean(([...act.querySelectorAll('text')].map(txt)[0]) || ''),
      brands: [...act.querySelectorAll('.dlrow')].map((r) => ({
        name: txt(r.querySelector('.dlname')), orders: txt(r.querySelector('.dlnum')), share: txt(r.querySelector('.dlshare')),
      })),
    });
  }
  panel('highlights', [...view.querySelectorAll('#keyHigh .erow')].map((r) => ({
    tag: txt(r.querySelector('.eipill')), name: txt(r.querySelector('.ename')), value: txt(r.querySelector('.efig')),
  })));
  panel('ahtstats', [...view.querySelectorAll('#trend .tstat')].map((s) => ({
    name: txt(s.querySelector('.tstat-l')), value: txt(s.querySelector('b')),
  })));
  panel('operators', [...view.querySelectorAll('.opBrow')].map((r) => ({
    name: txt(r.querySelector('.opBname')), value: txt(r.querySelector('.opBval')), pct: txt(r.querySelector('.opBpct')),
  })));
  const opCost = view.querySelector('.opBcost b');
  if (opCost) panel('op_cost', txt(opCost));
  return out;
};

(async () => {
  let browser;
  let markerAfter = null;
  const result = { ranAt: new Date().toISOString(), base: BASE, window: null, days: {}, coverage: {}, errors: [] };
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

    /* the run marker, read with the page's own session */
    const markerState = () => page.evaluate(async (args) => {
      try {
        const s = JSON.parse(localStorage.getItem('kfg_session') || 'null');
        if (!s || !s.access_token) return null;
        const r = await fetch(args.supa + '/rest/v1/kfg_pull_status?select=source,ok,workbook_through,note&source=eq.dashboard-release',
          { headers: { apikey: args.key, Authorization: 'Bearer ' + s.access_token } });
        if (!r.ok) return null;
        const rows = await r.json();
        const row = rows && rows[0];
        if (!row) return null;
        let note = null;
        try { note = JSON.parse(row.note || 'null'); } catch (e) { note = null; }
        return { state: note && note.state, run: note && note.run, through: row.workbook_through };
      } catch (e) { return null; }
    }, { supa: SUPA, key: PUBLISHABLE });

    let markerBefore = await markerState();
    const until = Date.now() + PULL_SETTLE_MS;
    while (markerBefore && markerBefore.state === 'pending' && Date.now() < until) {
      result.waitedOnPull = markerBefore.run || true;
      await page.waitForTimeout(5000);
      markerBefore = await markerState();
    }
    if (markerBefore && markerBefore.state === 'pending') {
      throw new Error('a workbook pull was still writing after ' + Math.round(PULL_SETTLE_MS / 1000) + 's; the page was not read');
    }
    /* reload so the read happens against the tables as the settled run left them */
    await page.reload({ waitUntil: 'domcontentloaded', timeout: 60000 });
    await page.waitForFunction(() => window.__liveOk === true, null, { timeout: LIVE_WAIT_MS });
    /* the Project tab is live first; the AM, TL and Agent tabs load their own
       tables a moment later. Reading the pickers before that finds them empty,
       which would silently leave every person unchecked. */
    await page.waitForFunction(() => window.__levelOk === true, null, { timeout: LIVE_WAIT_MS }).catch(() => {});
    await page.waitForFunction(() => {
      const s = document.querySelector('#amSelect');
      return s && [...s.options].filter((o) => o.value).length > 0;
    }, null, { timeout: 60000 }).catch(() => {});

    const newestPull = () => page.evaluate(async (args) => {
      try {
        const s = JSON.parse(localStorage.getItem('kfg_session') || 'null');
        if (!s || !s.access_token) return null;
        const r = await fetch(args.supa + '/rest/v1/kfg_pull_log?select=id,ran_at&order=id.desc&limit=1',
          { headers: { apikey: args.key, Authorization: 'Bearer ' + s.access_token } });
        const j = r.ok ? await r.json() : null;
        return j && j[0] ? { id: Number(j[0].id), ranAt: j[0].ran_at } : null;
      } catch (e) { return { error: String(e && (e.message || e)).slice(0, 200) }; }
    }, { supa: SUPA, key: PUBLISHABLE });

    const pickAgent = async (login) => {
      await page.evaluate((v) => {
        const el = document.querySelector('#agentSearch');
        if (!el) return;
        el.value = v;
        el.dispatchEvent(new Event('input', { bubbles: true }));
        el.dispatchEvent(new Event('change', { bubbles: true }));
      }, login);
      await page.waitForTimeout(450);
      const opts = await options('#agentPick');
      if (!opts.length) return null;
      const o = opts.find((x) => x.label.indexOf(login) >= 0) || opts[0];
      await pick('#agentPick', o.value);
      await waitForAgent(o.label);
      return o.label;
    };

    /* The grouping the page itself uses: which agents sit under which team
       leader, and which under which account manager. Names, logins and the two
       parent ids only - no figure comes from here. The workbook supplies every
       number; this supplies who belongs to whom. */
    const readOrg = () => page.evaluate(async (args) => {
      try {
        const s = JSON.parse(localStorage.getItem('kfg_session') || 'null');
        if (!s || !s.access_token) return { error: 'no session in the page' };
        const r = await fetch(args.supa + '/rest/v1/agents?select=id,name,login_id,team_leader_id,account_manager_id&limit=1000',
          { headers: { apikey: args.key, Authorization: 'Bearer ' + s.access_token } });
        if (!r.ok) return { error: 'agents read failed: ' + r.status + ' ' + (await r.text()).slice(0, 120) };
        const j = await r.json();
        return Array.isArray(j) ? j : { error: 'agents read returned ' + JSON.stringify(j).slice(0, 120) };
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

    const showTab = async (label) => {
      await page.evaluate((lbl) => {
        const b = [...document.querySelectorAll('button,.tab')].find((x) => (x.textContent || '').trim().indexOf(lbl) === 0);
        if (b) b.click();
      }, label);
      await page.waitForTimeout(250);
    };
    const readView = (viewId) => page.evaluate(READ_VIEW, viewId);
    const settleView = async (viewId) => {
      let last = null;
      for (let i = 0; i < 4; i++) {
        await page.waitForTimeout(SETTLE_MS);
        const now = await readView(viewId);
        if (last && JSON.stringify(last) === JSON.stringify(now)) return now;
        last = now;
      }
      return last;
    };
    /* Picking a person re-renders the tab a moment later. Two identical reads
       taken before that re-render are copies of the previous person's view, which
       is how a row ended up filed under the wrong name. Take a signature of the
       tab before the pick and wait until it changes, so the read is of the person
       we asked for. Six seconds is plenty for a re-render; if it never changes the
       view is read as it stands rather than holding the run up. */
    const waitForAgent = async (label) => {
      const want = String(label || '').split('\u00b7')[0].trim().toLowerCase();
      if (!want) return;
      await page.waitForFunction((w) => {
        const el = document.getElementById('v-agent');
        const p = el && el.querySelector('.pname');
        return !!(p && (p.textContent || '').toLowerCase().indexOf(w) >= 0);
      }, want, { timeout: 5000 }).catch(() => {});
    };
    const options = (sel) => page.evaluate((s) => {
      const el = document.querySelector(s);
      return el ? [...el.options].map((o) => ({ value: o.value, label: (o.textContent || '').trim() })).filter((o) => o.value) : [];
    }, sel);
    const pick = async (sel, value) => {
      await page.evaluate((args) => {
        const el = document.querySelector(args.s);
        if (!el) return;
        el.value = args.v;
        el.dispatchEvent(new Event('change', { bubbles: true }));
      }, { s: sel, v: value });
      await page.waitForTimeout(400);
    };

    const orgRes = await readOrg();
    if (Array.isArray(orgRes)) { result.org = orgRes; }
    else { result.org = null; result.orgError = (orgRes && orgRes.error) || 'unknown'; }
    console.log('agent list: ' + (result.org ? result.org.length + ' people' : 'NOT READ - ' + result.orgError));

    /* ---- the window: every selection, every row, all days --------------- */
    await waitQuiet();
    const pullBefore = await newestPull();
    const before = await page.evaluate(() => window.__liveAt);
    await page.evaluate(() => { window.KFG_DAYS.clear(); window.KFG_REREAD(); });
    await page.waitForFunction((prev) => window.__liveAt !== prev, before, { timeout: LIVE_WAIT_MS });
    result.liveAt = await page.evaluate(() => window.__liveAt);
    result.daysAvailable = await page.evaluate(() => (window.__KFG_DAYS_AVAIL || []).slice());
    result.pullAtRead = pullBefore && pullBefore.ranAt;

    const win = { project: null, am: {}, tl: {}, agent: {} };
    await showTab('Project Level');
    win.project = await settleView('v-project');
    await showTab('AM Level');
    for (const o of await options('#amSelect')) {
      await pick('#amSelect', o.value);
      win.am[o.label] = await settleView('v-am');
    }
    await showTab('TL Level');
    for (const o of await options('#tlSelect')) {
      await pick('#tlSelect', o.value);
      win.tl[o.label] = await settleView('v-tl');
    }
    await showTab('Agent Level');
    /* the agent tab is searched, not listed: every agent in the agent list is
       looked up by login, which is what the box accepts */
    const agentLogins = (result.org || []).map((a) => String(a.login_id || '')).filter(Boolean);
    if (agentLogins.length) {
      /* Reading all 169 agents takes forty-odd minutes on its own, which is more
         than the job is allowed. Read a rotating slice instead, the way the days
         rotate: every agent is still read, just not in the same run. */
      const perRun = Number(process.env.RECON_AGENTS || 45);
      let readList = agentLogins;
      if (perRun > 0 && agentLogins.length > perRun) {
        const doy = Math.floor((Date.now() - Date.UTC(new Date().getUTCFullYear(), 0, 0)) / 86400000);
        const start = (doy * perRun) % agentLogins.length;
        readList = [];
        for (let i = 0; i < perRun; i++) readList.push(agentLogins[(start + i) % agentLogins.length]);
        readList = [...new Set(readList)];
        console.log('agents read this run: ' + readList.length + ' of ' + agentLogins.length + ' (rotating)');
      }
      for (const login of readList) {
        const label = await pickAgent(login);
        if (label) win.agent[label] = await settleView('v-agent');
      }
    } else {
      for (const o of await options('#agentPick')) {
        await pick('#agentPick', o.value);
        win.agent[o.label] = await settleView('v-agent');
      }
    }
    /* the grouping exactly as the page drew it: which team leaders sit under
       each account manager, and which agents under each team leader. Used when
       the agent list itself cannot be read, and as a cross-check when it can. */
    const roster = { am: {}, tl: {} };
    for (const [label, v] of Object.entries(win.am)) {
      const t = (v && v.tables && v.tables[0]) || null;
      roster.am[label] = t ? t.rows.map((r) => String(r[0] || '').split(' \u00b7 ')[0].trim()).filter(Boolean) : [];
    }
    for (const [label, v] of Object.entries(win.tl)) {
      const t = (v && v.tables && v.tables[0]) || null;
      const key = String(label).split(' \u00b7 ')[0].trim();
      roster.tl[key] = t ? t.rows.map((r) => {
        const cell = String(r[0] || '').trim();
        const m = /^(.*?)\s+(\d{3,}|TL-\S+)$/.exec(cell);
        return m ? { name: m[1].trim(), login: m[2] } : { name: cell, login: null };
      }) : [];
    }
    result.roster = roster;
    result.window = win;
    result.coverage.window = {
      ams: Object.keys(win.am).length, tls: Object.keys(win.tl).length, agents: Object.keys(win.agent).length,
    };
    const pullAfter = await newestPull();
    result.window._settled = (pullBefore && pullAfter) ? (pullBefore.id === pullAfter.id) : null;
    result.window._pullIds = [pullBefore && pullBefore.id, pullAfter && pullAfter.id];
    if (pullAfter && pullBefore && pullAfter.id !== pullBefore.id) {
      result.pullDuringRead = true;
      await page.waitForTimeout(QUIET_MS);
    }

    /* ---- the days: newest always, older ones rotating with the run date -- */
    const all = (result.daysAvailable || []).slice().sort();
    const newest = all.slice(-1);
    const older = all.slice(0, Math.max(0, all.length - 1));
    let pickDays = newest.slice();
    if (ROTATE > 0 && older.length) {
      const dayOfYear = Math.floor((Date.now() - Date.UTC(new Date().getUTCFullYear(), 0, 0)) / 86400000);
      for (let i = 0; i < Math.min(ROTATE, older.length); i++) {
        pickDays.push(older[(dayOfYear + i * 3) % older.length]);
      }
      pickDays = [...new Set(pickDays)];
    }
    result.rotation = { newest: newest, picked: pickDays, pool: older.length, perRun: ROTATE, wide: WIDE || null };

    const ams = Object.keys(win.am);
    const tls = Object.keys(win.tl);
    const agents = Object.keys(win.agent);
    for (let di = 0; di < pickDays.length; di++) {
      const day = pickDays[di];
      await waitQuiet();
      const prev = await page.evaluate(() => window.__liveAt);
      await page.evaluate((d) => { window.KFG_DAYS.clear(); window.KFG_DAYS.add(d); window.KFG_REREAD(); }, day);
      const dayBefore = await newestPull();
      try {
        await page.waitForFunction((p) => window.__liveAt !== p, prev, { timeout: LIVE_WAIT_MS });
      } catch (e) { /* the day never drew: recorded as null below */ }
      const got = { project: null, am: {}, tl: {}, agent: {} };
      await showTab('Project Level');
      got.project = await settleView('v-project');
      /* one person per level tab, rotating with the day, so every tab's day
         filter is exercised and the people covered rotate too */
      for (const [tab, viewId, sel, labels] of [['am', 'v-am', '#amSelect', ams],
                                               ['tl', 'v-tl', '#tlSelect', tls]]) {
        if (!labels.length) continue;
        const wanted = (WIDE === tab) ? labels : [labels[di % labels.length]];
        await showTab(tab === 'am' ? 'AM Level' : 'TL Level');
        const opts = await options(sel);
        for (const who of wanted) {
          const o = opts.find((x) => x.label === who);
          if (!o) continue;
          await pick(sel, o.value);
          got[tab][who] = await settleView(viewId);
        }
      }
      if (agentLogins.length) {
        const wanted = (WIDE === 'agent') ? agentLogins : [agentLogins[di % agentLogins.length]];
        await showTab('Agent Level');
        for (const login of wanted) {
          const label = await pickAgent(login);
          if (label) got.agent[label] = await settleView('v-agent');
        }
      }
      const dayAfter = await newestPull();
      got._settled = (dayBefore && dayAfter) ? (dayBefore.id === dayAfter.id) : null;
      got._pullIds = [dayBefore && dayBefore.id, dayAfter && dayAfter.id];
      result.days[day] = got;
    }
    result.coverage.days = { read: Object.keys(result.days), rotate: ROTATE };

    /* leave the page the way he leaves it: all days */
    const prev2 = await page.evaluate(() => window.__liveAt);
    await page.evaluate(() => { window.KFG_DAYS.clear(); window.KFG_REREAD(); });
    await page.waitForFunction((p) => window.__liveAt !== p, prev2, { timeout: LIVE_WAIT_MS }).catch(() => {});

    /* A pull that started under the read makes the comparison straddle two revisions:
       say so, so the run is read again instead of reported as a difference. */
    markerAfter = await markerState();
    if (markerAfter && (markerAfter.state === 'pending' ||
        (markerBefore && markerAfter.run !== markerBefore.run))) {
      result.overlapped = { before: markerBefore, after: markerAfter };
    }
  } catch (e) {
    const msg = String((e && e.stack) || e);
    if (/was still writing after/.test(msg)) result.overlapped = result.overlapped || { stuck: true };
    else result.fatal = msg.slice(0, 1200);
  } finally {
    if (browser) await browser.close().catch(() => {});
  }

  fs.writeFileSync(OUT, JSON.stringify(result, null, 2));
  /* A read that straddled a pull is not a finding: it has to be taken again. */
  if (result.overlapped) {
    console.log('a workbook pull overlapped the read; the read has to be taken again');
    process.exit(2);
  }
  if (result.fatal) {
    console.log('the page could not be read: ' + result.fatal);
    process.exit(1);
  }
  const days = Object.keys(result.days);
  const cov = result.coverage || {};
  console.log('read the page: ' + JSON.stringify(cov.window) + '; days read: ' + (days.length ? days.join(', ') : 'none'));
  process.exit(days.length && result.window ? 0 : 1);
})();
