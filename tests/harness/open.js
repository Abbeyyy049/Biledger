// Opens the real app (index.html + js/) in headless Chromium with the fake backend, a given store and test hooks.
const { chromium, devices } = require('playwright');
const path = require('path'), fs = require('fs');
const ROOT = path.resolve(__dirname, '../..'), EXCELJS = require.resolve('exceljs/dist/exceljs.min.js');
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.mjs': 'text/javascript', '.css': 'text/css', '.png': 'image/png', '.json': 'application/json', '.webmanifest': 'application/json' };
const DESKTOP = { viewport: { width: 1280, height: 900 }, isMobile: false, hasTouch: false, deviceScaleFactor: 1 };

async function launch() { return chromium.launch(); }
// opts: context options (default: desktop); hash: first page; clock: a Date to freeze "now" at (time still runs)
async function open(browser, store, { ctx: ctxOpts = DESKTOP, hash = 'home', clock, init } = {}) {
  const ctx = await browser.newContext({ acceptDownloads: true, timezoneId: 'Australia/Brisbane', serviceWorkers: 'block', ...ctxOpts });
  await ctx.addInitScript(s => { window.__store = s; window.__BILEDGER_TEST__ = true; window.__dlNames = [];
    const c = HTMLAnchorElement.prototype.click; HTMLAnchorElement.prototype.click = function () { if (this.download) window.__dlNames.push(this.download); return c.call(this); }; }, store);
  if (init) await ctx.addInitScript(init);
  await ctx.route('**/*', route => {
    const u = new URL(route.request().url());
    if (u.host === 'cdnjs.cloudflare.com' && u.pathname.endsWith('exceljs.min.js')) return route.fulfill({ path: EXCELJS, contentType: 'text/javascript' });
    if (u.host !== 'app.test') return route.abort();
    const p = u.pathname === '/' ? '/index.html' : u.pathname;
    const file = p === '/js/backend.js' ? path.join(__dirname, 'fake-backend.js') : path.join(ROOT, p);
    if (!fs.existsSync(file)) return route.fulfill({ status: 404, body: '' });
    route.fulfill({ path: file, contentType: TYPES[path.extname(file)] || 'text/plain' });
  });
  const page = await ctx.newPage(); const errors = []; page.on('pageerror', e => errors.push(e.message));
  if (clock) await page.clock.install({ time: clock });
  await page.goto('https://app.test/#' + hash);
  await page.waitForFunction(() => window.__bl && document.getElementById('gate').hidden, null, { timeout: 15000 });
  await page.waitForTimeout(300);
  return { page, ctx, errors };
}
const bl = (page, fn, arg) => page.evaluate(fn, arg); // run code against window.__bl in the page
const toSetup = async (page, tab) => { await page.evaluate(() => { location.hash = 'setup'; }); await page.waitForTimeout(300); await page.click(`[data-act=stab][data-v=${tab}]`); await page.waitForTimeout(300); };
const store = page => page.evaluate(() => JSON.parse(JSON.stringify(window.__store.ledgers.L1)));
module.exports = { launch, open, bl, toSetup, store, ROOT, DESKTOP, devices };
