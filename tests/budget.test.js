// 預算模型 and bill dates: forecasts, the yearly budget, and month-end due dates that don't drift (Jan 31 → Feb 28 → Mar 31)
const { test, before, after } = require('node:test'); const assert = require('node:assert/strict');
const { launch, open, bl } = require('./harness/open'); const makeStore = require('./fixtures/make-store');
let b, page, errors;
function budgetStore() {
  const s = makeStore(), L = s.ledgers.L1;
  L.cfg.budget = { buffer: 10, jar: '', every: 'month', days: 30, extra: 0, plans: {} };
  L.cfg.bills = [
    { id: 'b1', asset: 'aA', sub: 'internet', cycle: 'monthly', on: true, lead: 5, manual: 100, first: '2026-01-31' }, // fixed amount, due on the 31st
    { id: 'b2', asset: 'aA', sub: 'phone', cycle: 'monthly', on: true, lead: 5 },                                       // 2 payments so far → their average
    { id: 'b3', asset: 'aC', sub: 'rego', cycle: 'yearly', on: true, lead: 5, init: 800, first: '2027-03-15' },         // no payments yet → 初始預算
    { id: 'b4', asset: 'aA', sub: 'water', cycle: 'quarterly', on: false, lead: 5, manual: 500 },                       // turned off → not in the budget
  ];
  L.expenses = {}; L.moves = {};
  const e = (id, date, sub, amount, asset) => { L.expenses[id] = { id, date, sub, amount, asset, status: 'paid', src: 'none', name: '', note: '', ps: '', pe: '', extra: {} }; };
  e('p1', '2026-10-31', 'phone', 40, 'aA'); e('p2', '2026-11-30', 'phone', 50, 'aA');
  e('x1', '2026-08-01', 'grocery', 999, ''); // not a bill: not in the budget
  return s;
}
before(async () => { b = await launch(); ({ page, errors } = await open(b, budgetStore(), { clock: new Date('2026-12-21T10:00:00+10:00') })); });
after(() => b?.close());

test('today is the frozen test date', async () => assert.equal(await bl(page, () => window.__bl.today()), '2026-12-21'));
test('bill due on the 31st keeps the month end: Jul 31, Aug 31, Sep 30 … Feb 28, Mar 31', async () => {
  const d = await bl(page, () => window.__bl.occurrences(window.__bl.state().bills.find(x => x.id === 'b1'), '2027-06-30').map(o => o.date).filter(x => x >= '2026-07-01'));
  assert.deepEqual(d, ['2026-07-31', '2026-08-31', '2026-09-30', '2026-10-31', '2026-11-30', '2026-12-31', '2027-01-31', '2027-02-28', '2027-03-31', '2027-04-30', '2027-05-31', '2027-06-30']);
});
test('next due after a payment on Nov 30 (bill paid on the 31st before) is Dec 31, not Dec 30', async () => {
  assert.equal(await bl(page, () => window.__bl.nextDue(window.__bl.state().bills.find(x => x.id === 'b2')).date), '2026-12-31');
});
test('forecasts: manual amount, average of the payments so far, initial budget', async () => {
  const f = await bl(page, () => window.__bl.state().bills.map(x => [x.id, window.__bl.forecastFor(x, '2027-01-31')]).map(([id, r]) => [id, Math.round(r.amount * 100) / 100, r.method]));
  assert.deepEqual(f.slice(0, 3), [['b1', 100, 'manual'], ['b2', 45, 'avg'], ['b3', 800, 'init']]);
});
test('yearly budget = paid so far + what is still coming, plus the 10% buffer', async () => {
  const m = await bl(page, () => { const r = window.__bl.budgetModel(); const k = x => Math.round(x * 100) / 100; return { fy: r.fy, actual: k(r.actual), remaining: k(r.remaining), projected: k(r.projected), budget: k(r.budget), monthly: k(r.monthly), items: r.items.map(i => i.b.id) }; });
  // b1: 12 × 100 in this financial year (Jul 2026 – Jun 2027); b2: paid 40 + 50, then Dec 31 … Jun 30 = 7 × 45; b3: 800 on 2027-03-15; b4 is off
  assert.deepEqual(m.items, ['b1', 'b2', 'b3']);
  assert.equal(m.actual, 90); assert.equal(m.remaining, 1200 + 315 + 800); assert.equal(m.projected, 2405);
  assert.equal(m.budget, 2645.5); assert.equal(m.monthly, Math.round(2645.5 / 12 * 100) / 100);
});
test('no page errors', () => assert.deepEqual(errors, []));
