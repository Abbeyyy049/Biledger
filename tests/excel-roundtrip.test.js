// Excel 匯出再匯入: export the full workbook, change the ledger, import it back → everything is exactly as before
const { test, before, after } = require('node:test'); const assert = require('node:assert/strict'); const fs = require('fs'), path = require('path'), os = require('os');
const ExcelJS = require('exceljs');
const { launch, open, toSetup, store } = require('./harness/open'); const makeStore = require('./fixtures/make-store');
let b, page, errors, original, file; const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'bl-'));
const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
function richStore() {
  const s = makeStore(), L = s.ledgers.L1, E = Object.values(L.expenses);
  E[0].files = [{ k: E[0].id, name: 'a.png', type: 'image/png' }, { k: E[0].id + '_2', name: 'b.png', type: 'image/png' }];
  s.rc = { [E[0].id]: { name: 'a.png', type: 'image/png', data: png }, [E[0].id + '_2']: { name: 'b.png', type: 'image/png', data: png } };
  L.comments = { c1: { exp: E[0].id, text: '我的留言', uid: 'u1', name: 'Me', at: 1 }, c2: { exp: E[1].id, text: '別人的留言', uid: 'u2', name: 'B', at: 2 } };
  L.icons = { i1: { name: '圖示', data: png } };
  Object.assign(L.cfg, { defAsset: 'aA', bankRules: { 'supermarket': { sub: 'grocery' } }, bankImports: [{ id: 'i0', at: 1, jar: 'jE', from: '2026-01-01', to: '2026-02-01', n: 3, file: 'x.csv' }] });
  return s;
}
// lastBackup and budget.cur are worked out by the app itself (export time, cached budget total), not data that is restored
const snapshot = L => { const cfg = JSON.parse(JSON.stringify(L.cfg)); delete cfg.lastBackup; if (cfg.budget) delete cfg.budget.cur;
  return JSON.parse(JSON.stringify({ expenses: L.expenses, moves: L.moves, comments: L.comments, icons: L.icons, cfg })); };
before(async () => { b = await launch(); ({ page, errors } = await open(b, richStore())); original = snapshot(await store(page)); });
after(() => { b?.close(); fs.rmSync(tmp, { recursive: true, force: true }); });

test('export holds records, moves, 最近刪除, comments, icons, receipts and settings', async () => {
  await toSetup(page, 'data');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('[data-act=exportx]')]);
  file = path.join(tmp, 'backup.xlsx'); await dl.saveAs(file);
  const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(file); const sh = wb.getWorksheet('_app'); let s = ''; for (let k = 1; k <= sh.rowCount; k++) s += sh.getCell(k, 1).value || '';
  const d = JSON.parse(s), L = original;
  assert.equal(d.expenses.length + d.trash.length, Object.keys(L.expenses).length);
  assert.equal(d.trash.length, 1); assert.equal(d.moves.length, Object.keys(L.moves).length);
  assert.equal(d.comments.length, 2); assert.equal(d.icons.length, 1); assert.equal(d.receipts.length, 2);
  assert.equal(d.cfg.defAsset, 'aA'); assert.ok(d.cfg.bankRules.supermarket); assert.equal(d.cfg.bankImports.length, 1);
  for (const sheet of ['總覽', '收支明細', '月度損益']) assert.ok(wb.getWorksheet(sheet), sheet);
});
test('change the ledger, import the file: everything is back exactly as it was', async () => {
  await page.evaluate(() => { const L = window.__store.ledgers.L1, ids = Object.keys(L.expenses);
    ids.slice(3, 20).forEach(id => delete L.expenses[id]); L.expenses.eNEW = { ...L.expenses[ids[0]], id: 'eNEW', name: '後來加的' };
    delete L.moves[Object.keys(L.moves)[0]]; delete L.comments.c1; L.comments.c9 = { exp: 'eNEW', text: '新的', uid: 'u1', at: 9 };
    delete L.icons.i1; L.cfg.defAsset = ''; L.cfg.bankRules = {}; window.__emit(); });
  await page.waitForTimeout(400);
  assert.notDeepEqual(snapshot(await store(page)), original);
  await toSetup(page, 'data'); await page.setInputFiles('#impfile', file); await page.waitForSelector('#imyes');
  assert.match(await page.textContent('#impwrap'), /2 則留言、1 筆最近刪除、2 個收據（完整備份）/);
  await page.click('#imyes'); await page.waitForTimeout(2000);
  assert.deepEqual(snapshot(await store(page)), original);
  assert.ok((await page.evaluate(() => window.__dlNames)).some(n => /_匯入前備份_/.test(n)), 'a backup was downloaded before the import');
});
test('the money adds up the same after the round trip', async () => {
  const net = await page.evaluate(() => Math.round(window.__bl.net(window.__bl.paid()) * 100) / 100);
  const fresh = await open(b, richStore()); const net0 = await fresh.page.evaluate(() => Math.round(window.__bl.net(window.__bl.paid()) * 100) / 100); await fresh.ctx.close();
  assert.equal(net, net0);
});
test('no page errors', () => assert.deepEqual(errors, []));
