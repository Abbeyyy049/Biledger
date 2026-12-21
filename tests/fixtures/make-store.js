// A made-up two-year ledger for the tests (no real names, addresses or amounts).
// Deterministic: the same store every time. Includes 報銷 (rb), 不記入收支 (nc), 待繳, transfers and a 最近刪除 record.
const fs = require('fs'), path = require('path');
module.exports = function makeStore() {
  const cfg = JSON.parse(fs.readFileSync(path.join(__dirname, 'defcfg.json')));
  cfg.currency = 'AUD'; cfg.fyStart = 7;
  cfg.folders = [{ id: 'f_me', name: '個人' }, { id: 'f_fam', name: '家人' }];
  cfg.assets = [{ id: 'aA', name: '測試公寓 A', nick: '公寓', folder: 'f_me', kind: 'apartment' }, { id: 'aB', name: '測試老家 B', nick: '老家', folder: 'f_fam', kind: 'house' }, { id: 'aC', name: '測試小車', nick: '', folder: 'f_me', kind: 'car' }];
  cfg.jars = [{ id: 'jF', name: '家用', alert: 500, pin: true }, { id: 'jE', name: '日常帳戶', alert: 300, pin: true }, { id: 'jS', name: 'Saver', alert: 0, pin: false }];
  let n = 0; const id = p => p + (++n);
  const bills = [['aA', 'water', 'quarterly', 180], ['aA', 'elec', 'quarterly', 260], ['aA', 'council', 'quarterly', 420], ['aB', 'council', 'half', 760], ['aA', 'internet', 'monthly', 75], ['', 'phone', 'monthly', 45], ['aC', 'rego', 'yearly', 880], ['aC', 'carins', 'yearly', 1290]];
  cfg.bills = bills.map(([asset, sub, cycle]) => ({ id: id('b'), asset, sub, cycle, on: true, lead: 5, mode: 'post' }));
  const ex = {}, mv = {}, pad = x => String(x).padStart(2, '0');
  const add = (d, sub, amount, o = {}) => { const k = id('e'); ex[k] = { id: k, date: d, sub, amount: Math.round(amount * 100) / 100, status: 'paid', src: 'jF', asset: '', name: '', note: '', ps: '', pe: '', extra: {}, ...o }; return ex[k]; };
  const step = { monthly: 1, quarterly: 3, half: 6, yearly: 12 };
  let seed = 7; const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
  for (const [asset, sub, cycle, base] of bills) for (let m = 0; m < 23; m += step[cycle]) { const y = 2025 + Math.floor(m / 12), mo = m % 12 + 1;
    add(`${y}-${pad(mo)}-${pad(5 + (sub.length % 20))}`, sub, base * (0.9 + rnd() * 0.25), { asset, cycle, src: asset === 'aC' || sub === 'phone' ? 'jE' : 'jF' }); }
  for (let m = 0; m < 23; m++) { const y = 2025 + Math.floor(m / 12), mo = m % 12 + 1, d = `${y}-${pad(mo)}`;
    add(d + '-12', 'grocery', 180 + rnd() * 120, { src: 'jE' }); add(d + '-18', 'food', 90 + rnd() * 80, { src: 'jE' }); add(d + '-21', 'fuel', 70 + rnd() * 40, { asset: 'aC', src: 'jE' });
    add(d + '-28', 'interest', 14 + m * 0.6, { src: 'jS' }); add(d + '-15', 'salary', 2400, { src: 'jE' });
    const k = id('m'); mv[k] = { id: k, jar: 'jF', kind: 'in', amount: 1500, date: d + '-01', note: '家人匯入' };
    const x = id('x'), a = id('m'), b = id('m'); mv[a] = { id: a, xfer: x, kind: 'out', jar: 'jS', peer: 'jE', amount: 300, date: d + '-16' }; mv[b] = { id: b, xfer: x, kind: 'in', jar: 'jE', peer: 'jS', amount: 300, date: d + '-16' }; }
  const sk = id('m'); mv[sk] = { id: sk, jar: 'jS', kind: 'in', amount: 8000, date: '2025-01-01', note: '開戶存入' };
  add('2025-03-10', 'homerepair', 640, { asset: 'aA', name: '熱水器維修' }); add('2025-08-22', 'service', 420, { asset: 'aC', src: 'jE' });
  add('2025-05-02', 'furniture', 2300, { asset: 'aA', name: '沙發' }); add('2026-02-14', 'carrepair', 980, { asset: 'aC', src: 'jE', name: '更換輪胎' });
  add('2026-06-30', 'rentin', 520, { asset: 'aB', src: 'jF' });
  add('2026-11-10', 'water', 190, { asset: 'aA', status: 'due', due: '2026-11-10' });
  // 報銷 waiting (rb), 報銷 partly received, 不記入收支 (nc), and one in 最近刪除
  add('2026-11-03', 'food', 300, { name: '代墊聚餐', src: 'jE', rb: { who: '公司' } });
  const part = add('2026-11-04', 'shopping', 200, { name: '代買', src: 'jE', rb: { who: '家人', recv: [{ d: '2026-11-08', a: 50, mv: 'mrb1' }], got: 50 } });
  mv.mrb1 = { id: 'mrb1', jar: 'jE', kind: 'in', amount: 50, date: '2026-11-08', note: '報銷收回：代買', rb: part.id };
  add('2026-11-05', 'food', 45.5, { name: '只是記錄', src: 'jE', nc: true });
  add('2026-11-06', 'fun', 99, { name: '刪掉的', src: 'jE', deleted: Date.now() - 864e5 }); // deleted yesterday (after 30 days it would be purged)
  return { ledgers: { L1: { doc: { name: '測試帳本', owner: 'u1', members: { u1: 'owner' }, invites: {}, names: {} }, cfg, expenses: ex, moves: mv, receipts: {}, icons: {}, comments: {} } }, prefs: { last: 'L1', onboarded: true, askedPush: true } };
};
