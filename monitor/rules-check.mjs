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
