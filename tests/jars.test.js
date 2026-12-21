// 存錢罐餘額: balances count every paid record from the jar (報銷 / 不記入收支 included) plus moves; partial 報銷 收回
const { test, before, after } = require('node:test'); const assert = require('node:assert/strict');
const { launch, open, bl, store } = require('./harness/open'); const { model, r2 } = require('./harness/expect'); const makeStore = require('./fixtures/make-store');
let b, page, errors; const S0 = makeStore(), M = model(S0.ledgers.L1);
const bal = jid => bl(page, j => Math.round(window.__bl.jarBalance(j) * 100) / 100, jid);
const rec = name => bl(page, n => { const e = window.__bl.state().expenses.find(x => x.name === n); return { got: window.__bl.rbGot(e), left: window.__bl.rbLeft(e), rb: e.rb }; }, name);
before(async () => { b = await launch(); ({ page, errors } = await open(b, S0)); });
after(() => b?.close());

test('every jar balance matches the independent sum', async () => {
  for (const j of S0.ledgers.L1.cfg.jars) assert.equal(await bal(j.id), M.jar(j.id), j.name);
});
test('報銷 and 不記入收支 records still come out of the jar; the deleted one does not', async () => {
  const L = S0.ledgers.L1, E = Object.values(L.expenses), withOut = E.filter(e => !e.deleted && e.status === 'paid' && e.src === 'jE' && !e.rb && !e.nc);
  const plain = r2(Object.values(L.moves).filter(m => m.jar === 'jE').reduce((t, m) => t + (m.kind === 'in' ? m.amount : -m.amount), 0) + withOut.reduce((t, e) => t + (M.isIn(e) ? e.amount : -e.amount), 0));
  assert.equal(await bal('jE'), r2(plain - 300 - 200 - 45.5));
});
async function collect(name, amount, waive) {
  await page.evaluate(() => { location.hash = 'home'; }); await page.waitForTimeout(300);
  const id = await bl(page, n => window.__bl.state().expenses.find(x => x.name === n).id, name);
  await page.click(`[data-act=rbdone][data-id="${id}"]`); await page.waitForTimeout(300);
  await page.fill('#rba', String(amount)); await page.dispatchEvent('#rba', 'input');
  await page.click('#rbj [data-v="jE"]');
  if (waive) await page.click('#rbw [data-v="1"]');
  const hint = await page.textContent('#rbpart');
  await page.click('#rbok'); await page.waitForTimeout(400);
  return hint;
}
test('part of a 報銷 received: the rest stays in 待收回', async () => {
  const before = await bal('jE');
  const hint = await collect('代墊聚餐', 100);
  assert.match(hint, /剩下的 \$200\.00 會繼續留在「待收回」/);
  const r = await rec('代墊聚餐'); assert.equal(r.got, 100); assert.equal(r.left, 200); assert.ok(!r.rb.done);
  assert.equal(await bal('jE'), r2(before + 100));
  await page.evaluate(() => { location.hash = 'home'; }); await page.waitForTimeout(300);
  const card = await page.textContent('section.card:has(h2:text("待收回"))'); assert.match(card, /代墊聚餐/); assert.match(card, /已收 \$100\.00/);
});
test('the rest received later: done, out of 待收回, two money-back entries', async () => {
  await collect('代墊聚餐', 200);
  const r = await rec('代墊聚餐'); assert.equal(r.left, 0); assert.ok(r.rb.done); assert.equal(r.rb.recv.length, 2);
  const card = await page.$('section.card:has(h2:text("待收回"))'); assert.ok(!card || !/代墊聚餐/.test(await card.textContent()));
});
test('part received and the rest marked 不用收了: done, the unpaid part is shown', async () => {
  const hint = await collect('代買', 100, true); // 200 − 50 already received = 150 owed
  assert.match(hint, /剩下的 \$50\.00 不收了/);
  const r = await rec('代買'); assert.ok(r.rb.done); assert.equal(r.got, 150); assert.equal(r.left, 50);
});
test('what was saved to the cloud matches', async () => {
  const L = await store(page); const e = Object.values(L.expenses).find(x => x.name === '代墊聚餐');
  assert.deepEqual(e.rb.recv.map(x => x.a), [100, 200]);
  assert.equal(Object.values(L.moves).filter(m => m.rb === e.id && !m.deleted).length, 2);
});
test('no page errors', () => assert.deepEqual(errors, []));
