// Saving, dates and start-up: honest save messages, settings not lost when switching ledgers, a new day while the app
// sleeps, pinch zoom allowed, a clear message when the app cannot load, and push notifications without amounts.
const { test, before, after } = require('node:test'); const assert = require('node:assert/strict'); const fs = require('fs'), path = require('path');
const { launch, open, bl, store, toSetup, ROOT } = require('./harness/open'); const makeStore = require('./fixtures/make-store');
let b; before(async () => { b = await launch(); }); after(() => b?.close());
const toastText = page => page.evaluate(() => [...document.querySelectorAll('.toast')].map(t => t.textContent).join(' | '));
async function addRecord(page, amount) {
  await page.click('[data-act=add] >> visible=true'); await page.waitForTimeout(300);
  await page.fill('#xa', String(amount)); await page.click('#xsave');
}

test('記一筆: refused by the cloud → the form stays open with the error; saved once it works', async () => {
  const { page, errors, ctx } = await open(b, makeStore());
  const n0 = Object.keys((await store(page)).expenses).length;
  await page.evaluate(() => { window.__store.writes = 'fail'; });
  await addRecord(page, 12.34); await page.waitForTimeout(400);
  assert.ok(await page.$('#xsave'), 'form still open'); assert.match(await toastText(page), /沒有存到雲端.*可以再按一次/);
  assert.equal(await page.inputValue('#xa'), '12.34', 'what was typed is still there');
  await page.evaluate(() => { window.__store.writes = null; });
  await page.click('#xsave'); await page.waitForTimeout(500);
  assert.ok(!await page.$('#xsave'), 'form closed'); assert.match(await toastText(page), /已記下/);
  const L = await store(page); assert.equal(Object.keys(L.expenses).length, n0 + 1, 'saved once, not twice');
  assert.deepEqual(errors, []); await ctx.close();
});
test('記一筆 offline: says it is kept on this device, not that it is saved to the cloud', async () => {
  const { page, ctx } = await open(b, makeStore());
  await page.evaluate(() => { window.__store.writes = 'hang'; }); await ctx.setOffline(true);
  await addRecord(page, 8); await page.waitForTimeout(400);
  assert.match(await toastText(page), /已存在這台裝置，連上網路後會自動上傳/); assert.ok(!await page.$('#xsave'));
  await ctx.setOffline(false); await ctx.close();
});
test('a settings change made just before switching ledgers is written to the ledger it was made in', async () => {
  const s = makeStore(); s.ledgers.L2 = JSON.parse(JSON.stringify(s.ledgers.L1)); s.ledgers.L2.doc.name = '另一本';
  const { page, ctx } = await open(b, s);
  await bl(page, () => { const S = window.__bl.state(); S.jars[0].name = '改過的名字'; window.__bl.saveCfg(); window.__bl.openLedger('L2'); }); // switch at once, inside the 300 ms wait
  await page.waitForTimeout(600);
  const st = await page.evaluate(() => window.__store.ledgers);
  assert.equal(st.L1.cfg.jars[0].name, '改過的名字', 'kept in L1'); assert.notEqual(st.L2.cfg.jars[0].name, '改過的名字', 'not written to L2');
  await ctx.close();
});
test('the app left open past midnight moves "today" to the new day', async () => {
  const { page, ctx } = await open(b, makeStore(), { clock: new Date('2026-12-21T23:59:00+10:00') });
  assert.equal(await bl(page, () => window.__bl.today()), '2026-12-21');
  await page.clock.fastForward('02:00');
  await page.evaluate(() => document.dispatchEvent(new Event('visibilitychange')));
  assert.equal(await bl(page, () => window.__bl.today()), '2026-12-22');
  await ctx.close();
});
test('pinch zoom is allowed', async () => {
  const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8'), css = fs.readFileSync(path.join(ROOT, 'styles.css'), 'utf8');
  const vp = html.match(/name="viewport" content="([^"]+)"/)[1];
  assert.ok(!/user-scalable=no|maximum-scale=1\b/.test(vp), vp);
  assert.ok(!/touch-action:pan-x pan-y/.test(css));
  const { page, ctx } = await open(b, makeStore());
  const blocked = await page.evaluate(() => { const e = new Event('gesturestart', { cancelable: true }); document.dispatchEvent(e); const t = new Event('touchmove', { cancelable: true }); Object.defineProperty(t, 'touches', { value: [1, 2] }); document.dispatchEvent(t); return e.defaultPrevented || t.defaultPrevented; });
  assert.equal(blocked, false); await ctx.close();
});
test('the app files cannot be downloaded → an error and 重試, not 載入中… forever', async () => {
  const ctx = await b.newContext({ serviceWorkers: 'block' });
  await ctx.route('**/*', r => { const u = new URL(r.request().url()); if (u.host !== 'app.test') return r.abort(); if (u.pathname === '/' || u.pathname === '/index.html') return r.fulfill({ path: path.join(ROOT, 'index.html'), contentType: 'text/html' }); if (u.pathname === '/styles.css') return r.fulfill({ path: path.join(ROOT, 'styles.css'), contentType: 'text/css' }); return r.abort(); });
  const page = await ctx.newPage(); await page.goto('https://app.test/'); await page.waitForTimeout(1000);
  assert.match(await page.textContent('#gate'), /沒辦法載入比記本（程式下載失敗）/); assert.ok(await page.$('#gate button'));
  await ctx.close();
});
test('the cloud never answers → after 20 s an explanation and 重試 appear', async () => {
  const s = makeStore(); s.hangPrefs = true;
const page = await (async () => { const c = await b.newContext({ serviceWorkers: 'block' }); await c.addInitScript(x => { window.__store = x; window.__BILEDGER_TEST__ = true; }, s);
    await c.route('**/*', r => { const u = new URL(r.request().url()); if (u.host !== 'app.test') return r.abort(); const p = u.pathname === '/' ? '/index.html' : u.pathname;
      const f = p === '/js/backend.js' ? path.join(__dirname, 'harness/fake-backend.js') : path.join(ROOT, p); r.fulfill({ path: f, contentType: f.endsWith('.js') ? 'text/javascript' : f.endsWith('.css') ? 'text/css' : 'text/html' }); });
    const pg = await c.newPage(); await pg.clock.install(); await pg.goto('https://app.test/'); await pg.waitForTimeout(500); return pg; })();
  assert.match(await page.textContent('#gate'), /讀取資料中/); assert.ok(!await page.$('#gretry'));
  await page.clock.fastForward('00:21'); await page.waitForTimeout(200);
  assert.match(await page.textContent('#gate'), /載入得比平常久/); assert.ok(await page.$('#gretry'));
  await page.context().close();
});
test('push: 通知不顯示金額 hides names and amounts; the switch is saved', async () => {
  const { messageFor } = await import(path.join(ROOT, 'scripts/reminders.mjs'));
  const r = { bills: [{ date: '2026-12-25', days: 4, name: '電費・公寓', amount: 120, estimate: true }], jars: [{ name: '家用', balance: 10, alert: 500 }], budget: null, log: null, backup: null };
  const shown = messageFor('測試帳本', r, 'AUD'); assert.match(shown.body, /電費.*\$120\.00/); assert.match(shown.title, /測試帳本/);
  const hidden = messageFor('測試帳本', r, 'AUD', { hide: true });
  assert.equal(hidden.title, '比記本提醒'); assert.equal(hidden.body, '有帳單快到期\n有存錢罐餘額不足\n打開 App 看詳細內容');
  assert.ok(!/\$|電費|公寓|家用|測試帳本/.test(hidden.title + hidden.body));
  const notify = fs.readFileSync(path.join(ROOT, 'scripts/notify.mjs'), 'utf8'); assert.match(notify, /hide: !!p\.hideAmounts/);
  const { page, ctx } = await open(b, makeStore()); await toSetup(page, 'notify').catch(() => {});
  if (!await page.$('[data-phide]')) { for (const v of await page.$$eval('[data-act=stab]', s => s.map(x => x.dataset.v))) { await page.click(`[data-act=stab][data-v=${v}]`); await page.waitForTimeout(200); if (await page.$('[data-phide]')) break; } }
  await page.click('[data-phide="1"]'); await page.waitForTimeout(300);
  assert.equal(await page.evaluate(() => window.__store.push?.hideAmounts), true); await ctx.close();
});
