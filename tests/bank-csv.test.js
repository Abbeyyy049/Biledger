// 銀行 CSV 解析: dates (impossible ones like 31/02 are rejected), amounts and signs, and import that only counts once fully written
const { test, before, after } = require('node:test'); const assert = require('node:assert/strict'); const fs = require('fs'), path = require('path');
const { launch, open, bl, toSetup, store } = require('./harness/open'); const makeStore = require('./fixtures/make-store');
let b, page, errors; const F = n => path.join(__dirname, 'fixtures/bank', n);
before(async () => { b = await launch(); ({ page, errors } = await open(b, makeStore())); });
after(() => b?.close());

test('bankDate: real dates in many formats, impossible ones rejected', async () => {
  const cases = { '31/02/2025': null, '29/02/2025': null, '31/04/2026': null, '2025-02-31': null, '20250231': null, '114/02/29': null, 'Feb 30, 2026': null, '32/01/2026': null,
    '29/02/2024': '2024-02-29', '113/02/29': '2024-02-29', '30/04/2026': '2026-04-30', '31/12/2026': '2026-12-31', '31 Jan 2026': '2026-01-31', '2026-01-05': '2026-01-05', '20260105': '2026-01-05', 'Jan 5, 2026': '2026-01-05' };
  const got = await bl(page, c => Object.fromEntries(Object.keys(c).map(k => [k, window.__bl.bankDate(k, 'dmy')])), cases);
  assert.deepEqual(got, cases);
  assert.equal(await bl(page, () => window.__bl.bankDate('02/03/2026', 'mdy')), '2026-02-03');
});
test('a CSV row with 31/02 is left out; the rest are read with the right signs', async () => {
  const rows = await bl(page, t => window.__bl.bankRows(t).map(r => [r.date, r.amount, r.desc]), fs.readFileSync(F('dmy.csv'), 'utf8'));
  assert.deepEqual(rows.map(r => r[0]).sort(), ['2024-02-29', '2026-12-04', '2026-12-05', '2026-12-07', '2026-12-08']);
  assert.ok(!rows.some(r => /FAKE DATE/.test(r[2])));
  assert.deepEqual(rows.find(r => /SUPERMARKET/.test(r[2])).slice(0, 2), ['2026-12-08', -45.2]);
  assert.deepEqual(rows.find(r => /Salary/.test(r[2])).slice(0, 2), ['2026-12-05', 2500]);
});
test('民國年 with separate 支出 / 存入 columns; 115/02/30 is left out', async () => {
  const rows = await bl(page, t => window.__bl.bankRows(t).map(r => [r.date, r.amount]), fs.readFileSync(F('roc.csv'), 'utf8'));
  assert.deepEqual(rows.sort(), [['2026-12-01', -1250], ['2026-12-05', 30000]]);
});
test('if the cloud refuses the import, it is not logged as done and nothing is left half-imported', async () => {
  const n0 = Object.keys((await store(page)).expenses).length;
  await page.evaluate(() => { window.__store.writes = 'fail'; });
  await toSetup(page, 'data'); await page.setInputFiles('#bankfile', F('dmy.csv')); await page.waitForTimeout(600);
  await page.evaluate(() => { const s = document.querySelector('#bkjar'); if (s) { s.value = 'jE'; s.dispatchEvent(new Event('change')); } });
  await page.click('#bkok'); await page.waitForTimeout(800);
  const L = await store(page);
  assert.equal(Object.keys(L.expenses).length, n0, 'no records written');
  assert.ok(!(L.cfg.bankImports || []).length, 'not logged in 匯入紀錄');
  assert.ok(await page.$('#bkok'), 'the import sheet stays open');
  assert.match(await page.textContent('body'), /匯入沒有成功.*可以再匯一次/);
  // the same file again once writes work: imported, not skipped as already done
  await page.evaluate(() => { window.__store.writes = null; });
  await page.click('#bkok'); await page.waitForTimeout(800);
  const L2 = await store(page), added = Object.values(L2.expenses).filter(e => e.imp).length + Object.values(L2.moves).filter(m => m.imp).length;
  assert.equal(added, 5); assert.equal(L2.cfg.bankImports.length, 1); assert.equal(L2.cfg.bankImports[0].to, '2026-12-08');
});
test('importing the same file again skips what is already there', async () => {
  await toSetup(page, 'data'); await page.setInputFiles('#bankfile', F('dmy.csv')); await page.waitForTimeout(600);
  const t = await page.textContent('#bkok'); assert.match(t, /匯入 0 筆/);
});
test('no page errors', () => assert.deepEqual(errors, []));
