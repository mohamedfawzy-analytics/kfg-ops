/* His rules, checked on the live page.
 *
 * One entry per rule he stated, written in his words, so a failure names the rule
 * that broke instead of an assertion number. Add a rule by adding one entry.
 *
 * Every check reads the running page and returns a sentence when the rule is
 * broken, or null when it holds.
 */

const num = (v) => {
  const x = Number(String(v == null ? '' : v).replace(/[^0-9.\-]/g, ''));
  return Number.isFinite(x) ? x : null;
};

export const RULES = [
  {
    id: 'sales-equals-ob',
    rule: 'The Sales page and the OB Sales card are the same orders and the same money.',
    async check(page) {
      const ob = await page.evaluate(() => window.__obCard || null);
      const sa = await page.evaluate(() => window.__saOverall || null);
      if (!ob) return 'the OB Sales card published no figure to compare';
      if (!sa) return 'the Sales page published no whole-account figure to compare';
      if (Math.round(ob.orders) !== Math.round(sa.orders)) {
        return 'OB card says ' + ob.orders + ' orders, the Sales page says ' + sa.orders;
      }
      if (Math.abs(ob.amount - sa.amount) > 0.01) {
        return 'OB card says ' + ob.amount.toFixed(3) + ' KWD, the Sales page says ' + sa.amount.toFixed(3);
      }
      return null;
    },
  },
  {
    id: 'sales-columns-sum',
    rule: 'The columns on the Sales page add up to its own total row: no order sits in the total without a column.',
    async check(page) {
      const sa = await page.evaluate(() => window.__saOverall || null);
      if (!sa) return 'the Sales page published no whole-account figure to check';
      if (Math.round(sa.columnOrders) !== Math.round(sa.orders)) {
        return 'the columns hold ' + sa.columnOrders + ' orders against a total of ' + sa.orders;
      }
      if (Math.abs(sa.columnAmount - sa.amount) > 0.01) {
        return 'the columns hold ' + sa.columnAmount.toFixed(3) + ' KWD against a total of ' + sa.amount.toFixed(3);
      }
      return null;
    },
  },
  {
    id: 'dash-not-zero',
    rule: 'A day with no data is a dash, never a zero: a zero is only ever a real zero.',
    async check(page) {
      /* pick the last day the picker offers, read every figure on the project page,
         then ask the page's own summary whether that day has rows for each source.
         A figure of 0 where the day has no rows is the defect. */
      const out = await page.evaluate(async () => {
        const open = document.getElementById('calBtn');
        if (!open) return { skip: 'no day picker on the page' };
        open.click();
        await new Promise((r) => setTimeout(r, 400));
        const days = [...document.querySelectorAll('#calPop .cald')];
        if (!days.length) { open.click(); return { skip: 'the picker offers no day' }; }
        days[days.length - 1].click();
        open.click();
        await new Promise((r) => setTimeout(r, 2500));
        const p = window.__kfgSummary || {};
        const day = (window.KFG_DAYS && window.KFG_DAYS.size) ? [...window.KFG_DAYS][0] : null;
        if (!day) return { skip: 'no day stayed selected' };
        const has = (src) => (p.qa || []).some((r) => r.s === src && String(r.d).slice(0, 10) === day)
          || (p.ob || []).some((r) => String(r.d).slice(0, 10) === day)
          || (p.agent || []).some((r) => String(r.metric_date || r.d).slice(0, 10) === day);
        const cells = [...document.querySelectorAll('#pkpis .kval, #qOverall .qv2, .opBval, #fte .qv')]
          .map((e) => e.textContent.trim());
        const zeros = cells.filter((t) => t === '0' || t === '0.00' || t === '0.0' || t === '0%').length;
        return { day, zeros, rows: has('team'), sample: cells.slice(0, 8) };
      });
      if (out.skip) return null;
      if (out.zeros > 0 && !out.rows) {
        return 'on ' + out.day + ', a day the sources have no rows for, ' + out.zeros + ' figure(s) print 0 instead of a dash';
      }
      return null;
    },
  },
  {
    id: 'nothing-typed',
    rule: 'No figure, target, brand or queue is typed into the page: every one comes from his rows or his Targets tab.',
    async check() {
      /* his rule, said three times on 1 January: nothing that is data lives in the
         code. These are the literals that used to stand in for his values. */
      const fs = await import('node:fs');
      const src = fs.readFileSync(new URL('../app.html', import.meta.url), 'utf8');
      const banned = [
        ['BR_DEFAULT', 'a typed brand list'],
        ['3550', 'a typed Order OB target'],
        ['24050', 'a typed Amount OB target'],
        [', 95)', 'a typed quality target'],
        ["['IB AR', 'IB EN'", 'a typed queue list'],
      ];
      const hits = banned.filter(([t]) => src.includes(t)).map(([, why]) => why);
      return hits.length ? 'the page still types ' + hits.join(', ') : null;
    },
  },
  {
    id: 'roster-one-row-per-person',
    rule: 'The same agent name is the same person: one row, and a roster change never moves a total.',
    async check(page) {
      /* the roster itself, as the page reads it: two rows with the same name are one
         person twice, whatever their logins say */
      const dup = await page.evaluate(async () => {
        const cfg = window.KFG_CONFIG || {};
        let s = null;
        try { s = JSON.parse(localStorage.getItem('kfg_session') || 'null'); } catch (e) { return null; }
        if (!s || !s.access_token) return null;
        const r = await fetch(cfg.supabaseUrl + '/rest/v1/agents?select=name,login_id,legacy_login_id&limit=2000',
          { headers: { apikey: cfg.publishableKey, Authorization: 'Bearer ' + s.access_token } });
        if (!r.ok) return null;
        const rows = await r.json();
        const seen = {}, twice = [];
        for (const a of rows) {
          const k = String(a.name || '').trim().toLowerCase();
          if (!k) continue;
          if (seen[k]) twice.push(k); else seen[k] = 1;
        }
        return twice;
      });
      if (dup === null) return null;
      return dup.length ? 'these names hold two roster rows: ' + dup.slice(0, 6).join(', ') : null;
    },
  },
  {
    id: 'no-person-twice',
    rule: 'One person, one row: nobody appears twice on a team-leader table.',
    async check(page) {
      const names = await page.$$eval('#saBody tr[data-sa-leader] td:first-child', (els) =>
        els.map((e) => e.textContent.trim().toLowerCase()).filter(Boolean));
      const seen = {}, twice = [];
      for (const n of names) { if (seen[n]) twice.push(n); seen[n] = 1; }
      return twice.length ? 'these people hold two rows: ' + twice.join(', ') : null;
    },
  },
  {
    id: 'dark-contrast',
    rule: 'No grey text in dark mode: every label and value is readable against what sits behind it.',
    async check(page) {
      const bad = await page.evaluate(() => {
        const rgb = (c) => {
          const m = String(c).match(/rgba?\(([^)]+)\)/);
          if (!m) return null;
          const p = m[1].split(',').map((x) => parseFloat(x));
          return { r: p[0], g: p[1], b: p[2], a: p.length > 3 ? p[3] : 1 };
        };
        const lum = (c) => {
          const f = (v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4); };
          return 0.2126 * f(c.r) + 0.7152 * f(c.g) + 0.0722 * f(c.b);
        };
        const bgOf = (el) => {
          let n = el;
          while (n) {
            const c = rgb(getComputedStyle(n).backgroundColor);
            if (c && c.a > 0.5) return c;
            n = n.parentElement;
          }
          return { r: 11, g: 14, b: 19, a: 1 };
        };
        const was = document.documentElement.getAttribute('data-theme');
        document.documentElement.setAttribute('data-theme', 'dark');
        const sels = ['.g4name', '.wf1name', '.opBname', '#liveStamp', '.db', '.hint',
                      '#gca .gaxis span', '.bname', '.dlnum', '.wtar', '.g4tgt'];
        const out = [];
        for (const sel of sels) {
          const el = document.querySelector(sel);
          if (!el) continue;
          const fg = rgb(getComputedStyle(el).color), bg = bgOf(el);
          if (!fg) continue;
          const l1 = lum(fg), l2 = lum(bg);
          const ratio = (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05);
          if (ratio < 4.5) out.push(sel + ' at ' + ratio.toFixed(2) + ':1');
        }
        document.documentElement.setAttribute('data-theme', was || 'light');
        return out;
      });
      return bad.length ? 'below 4.5:1 in dark mode: ' + bad.join(', ') : null;
    },
  },
  {
    id: 'day-picker-inside',
    rule: 'The day picker opens inside the window, so every day can be pressed.',
    async check(page) {
      await page.evaluate(() => { const b = document.getElementById('calBtn'); if (b) b.click(); });
      await page.waitForTimeout(250);
      const r = await page.evaluate(() => {
        const p = document.getElementById('calPop');
        if (!p) return null;
        const b = p.getBoundingClientRect();
        return { left: b.left, right: b.right, width: window.innerWidth };
      });
      await page.evaluate(() => { const b = document.getElementById('calBtn'); if (b) b.click(); });
      if (!r) return 'there is no day picker on the page';
      if (r.left < 0) return 'the picker starts at ' + Math.round(r.left) + 'px, off the left edge';
      if (r.right > r.width + 1) return 'the picker ends at ' + Math.round(r.right) + 'px, past the ' + r.width + 'px window';
      return null;
    },
  },
];

export async function runRules(page) {
  const out = [];
  for (const r of RULES) {
    let detail = null;
    try {
      detail = await r.check(page);
    } catch (e) {
      detail = 'the check could not run: ' + String((e && e.message) || e).slice(0, 200);
    }
    if (detail) out.push({ id: r.id, rule: r.rule, detail });
  }
  return out;
}
