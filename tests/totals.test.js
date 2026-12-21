// 金額加總與分類統計: totals and category breakdowns match numbers worked out independently from the data
const { test, before, after } = require('node:test'); const assert = require('node:assert/strict');
const { launch, open, bl } = require('./harness/open'); const { model, r2 } = require('./harness/expect'); const makeStore = require('./fixtures/make-store');
let b, page, errors; const store = makeStore(), M = model(store.ledgers.L1);
before(async () => { b = await launch(); ({ page, errors } = await open(b, store)); });
after(() => b?.close());

test('every month: income and spending = paid records, without 報銷 / 不記入收支 / 待繳 / 最近刪除', async () => {
  const months = [...new Set(M.all.map(e => e.date.slice(0, 7)))].sort();
  for (const ym of months) {
    const got = await bl(page, ym => { const r = window.__bl.monthReport(ym, 'all'); return { income: Math.round(r.cur.income * 100) / 100, spend: Math.round(r.cur.spend * 100) / 100 }; }, ym);
    assert.deepEqual(got, M.month(ym), ym);
  }
});
test('November 2026 leaves out the 報銷, 不記入收支, 待繳 and deleted records', async () => {
  const got = await bl(page, () => window.__bl.monthReport('2026-11', 'all').rows.map(e => e.name));
  for (const n of ['代墊聚餐', '代買', '只是記錄', '刪掉的']) assert.ok(!got.includes(n), n);
});
test('spending by category matches', async () => {
  for (const ym of ['2025-03', '2025-05', '2026-02', '2026-11']) {
    const got = await bl(page, ym => Object.fromEntries(window.__bl.monthReport(ym, 'all').spendCats.map(c => [c.id, Math.round(c.amount * 100) / 100])), ym);
    assert.deepEqual(got, M.byCat(ym), ym);
  }
});
test('the all-time net equals the sum of every counted record', async () => {
  const want = r2(M.all.filter(M.counts).reduce((t, e) => t + (M.isIn(e) ? e.amount : -e.amount), 0));
  const got = await bl(page, () => Math.round(window.__bl.net(window.__bl.paid()) * 100) / 100);
  assert.equal(got, want);
});
test('the list page total for a month says the same as the month report', async () => {
  await page.evaluate(() => { location.hash = 'list'; }); await page.waitForTimeout(400);
  const head = await page.$$eval('.gh', g => g.map(x => x.textContent).find(t => /2026 年 11 月/.test(t)) || '');
  const n = +head.replace(/2026 年 11 月/, '').replace(/[^0-9.\-−]/g, '').replace('−', '-');
  const m = M.month('2026-11'); assert.equal(n, r2(m.income - m.spend), head);
});
test('no page errors', () => assert.deepEqual(errors, []));
