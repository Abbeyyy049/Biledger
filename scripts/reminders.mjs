// What a reminder notification should say for one ledger on one day.
// Kept free of Firebase so it can be tested on its own. The amounts are the simple version of the
// app's forecast: a manual amount, else the average of the last three payments, else the initial budget.

const CYC_MONTHS = { monthly: 1, quarterly: 3, half: 6, yearly: 12 };
const SYMBOL = { AUD: '$', TWD: 'NT$', USD: 'US$', NZD: 'NZ$', CAD: 'C$', HKD: 'HK$', SGD: 'S$', JPY: '¥', CNY: '¥', KRW: '₩', EUR: '€', GBP: '£' };
const NO_JAR = 'none';

const parse = s => { const [y, m, d] = s.split('-').map(Number); return Date.UTC(y, m - 1, d); };
const iso = t => new Date(t).toISOString().slice(0, 10);
export const daysBetween = (a, b) => Math.round((parse(b) - parse(a)) / 864e5);
export function addMonths(s, n) {
  const [y, m, d] = s.split('-').map(Number);
  const first = new Date(Date.UTC(y, m - 1 + n, 1)), last = new Date(Date.UTC(first.getUTCFullYear(), first.getUTCMonth() + 1, 0)).getUTCDate();
  return iso(Date.UTC(first.getUTCFullYear(), first.getUTCMonth(), Math.min(d, last)));
}
const md = s => `${+s.slice(5, 7)}/${+s.slice(8)}`;

// local date ("YYYY-MM-DD") and hour in a time zone
export function localNow(now, tz) {
  const p = Object.fromEntries(new Intl.DateTimeFormat('en-CA', { timeZone: tz || 'UTC', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', hourCycle: 'h23' })
    .formatToParts(now).map(x => [x.type, x.value]));
  return { date: `${p.year}-${p.month}-${p.day}`, hour: +p.hour };
}

/**
 * @param ledger { name, cfg, expenses: [], moves: [] }
 * @param today  "YYYY-MM-DD" in the person's time zone
 * @param types  { bills: bool (recurring bills coming up), due: bool (records marked 待繳), jars: bool, log: days (0 = off),
 *                 budget: bool (yearly budget 90% used / over), backup: bool (monthly reminder to export Excel) }
 * @param ctx    { role: the person's role in this ledger, budgetSent: "fy:level" already announced }
 * @returns { bills: [{date, days, name, amount, estimate}], jars: [{name, balance, alert}], log: {days} | null, budget, backup }
 */
export function remindersFor(ledger, today, types = { bills: true, jars: true }, ctx = {}) {
  const cfg = ledger.cfg || {}, cats = cfg.cats || [], assets = cfg.assets || [];
  const subInfo = {}; cats.forEach(c => (c.subs || []).forEach(s => { subInfo[s.id] = { name: s.name, income: c.kind === 'in', cat: c.id }; }));
  const assetName = id => { const a = assets.find(x => x.id === id); return a ? (a.nick && ['house', 'apartment', 'land', 'shop', 'company', 'office', 'factory', 'barn'].includes(a.kind) ? a.nick : a.name) : ''; };
  const label = (sub, asset, name) => [name || subInfo[sub]?.name || '帳單', assetName(asset)].filter(Boolean).join('・');
  const paid = (ledger.expenses || []).filter(e => e.status === 'paid');
  const out = { bills: [], jars: [], log: null, budget: null, backup: null };
  const wantBills = types.bills !== false, wantDue = (types.due ?? types.bills) !== false;
  const due = (ledger.expenses || []).filter(e => e.status === 'due');

  if (wantDue) {
    for (const e of due) {
      const d = e.due || e.date, days = daysBetween(today, d);
      const lead = (cfg.bills || []).find(b => b.asset === e.asset && b.sub === e.sub)?.lead ?? 3;
      if (days <= lead && days >= -7) out.bills.push({ date: d, days, name: label(e.sub, e.asset, e.name), amount: +e.amount || 0, estimate: false });
    }
  }
  if (wantBills) {
    for (const b of cfg.bills || []) {
      const step = CYC_MONTHS[b.cycle];
      if (!b.on || !step || subInfo[b.sub]?.income) continue;
      if (due.some(e => e.asset === b.asset && e.sub === b.sub)) continue;
      const hist = paid.filter(e => !e.rb && !e.nc && e.asset === b.asset && e.sub === b.sub).sort((x, y) => (x.date < y.date ? -1 : 1));
      const next = hist.length ? addMonths(hist.at(-1).date, step) : b.first || null;
      if (!next) continue;
      const days = daysBetween(today, next);
      if (days > (b.lead ?? 5) || days < -7) continue;
      const recent = hist.slice(-3), amount = +b.manual > 0 ? +b.manual : recent.length ? recent.reduce((t, e) => t + +e.amount, 0) / recent.length : +b.init || 0;
      out.bills.push({ date: next, days, name: label(b.sub, b.asset), amount, estimate: !(+b.manual > 0) });
    }
  }
  out.bills.sort((a, b) => (a.date < b.date ? -1 : 1));
  // "remind me to log": nothing recorded for N days (then again every N days)
  const every = +types.log || 0;
  if (every > 0) {
    const iso = t => new Date(t).toISOString().slice(0, 10);
    const stamps = [...(ledger.expenses || []), ...(ledger.moves || [])].map(x => [x.date, x.at ? iso(x.at) : ''].sort().at(-1)).filter(Boolean).sort();
    const last = stamps.at(-1);
    if (last) { const days = daysBetween(last, today); if (days >= every && (days - every) % every === 0) out.log = { days, last }; }
  }
  if (types.jars !== false) {
    for (const j of cfg.jars || []) {
      if (!(+j.alert > 0)) continue;
      // credit cards never warn; investments only when they count as money you can use
      if (j.type === 'credit' || (j.type === 'invest' && !j.avail)) continue;
      const moves = (ledger.moves || []).filter(m => m.jar === j.id).reduce((t, m) => t + (m.kind === 'in' ? +m.amount : -m.amount), 0);
      const recs = paid.filter(e => e.src === j.id && e.src !== NO_JAR).reduce((t, e) => t + (subInfo[e.sub]?.income ? +e.amount : -e.amount), 0);
      const balance = Math.round((moves + recs) * 100) / 100;
      if (balance < +j.alert) out.jars.push({ name: j.name, balance, alert: +j.alert });
    }
  }
  // yearly budget: the app saves the current year's budget total in cfg.budget.cur; "used" is counted the same way as the app's 預算 page
  const bud = cfg.budget || {};
  if (types.budget !== false) {
    const fs = +cfg.fyStart || 1, y = +today.slice(0, 4), fy = +today.slice(5, 7) >= fs ? y : y - 1;
    const start = `${fy}-${String(fs).padStart(2, '0')}-01`, end = addMonths(start, 12);
    const total = +bud.plans?.[fy]?.total || (bud.cur?.fy === fy ? +bud.cur.total : 0);
    if (total > 0) {
      const inBudget = new Set((cfg.bills || []).filter(b => b.on && b.inBudget !== false && CYC_MONTHS[b.cycle] && !subInfo[b.sub]?.income).map(b => b.asset + '|' + b.sub));
      const anyBill = new Set((cfg.bills || []).map(b => b.asset + '|' + b.sub));
      const spend = paid.filter(e => !e.rb && !e.nc && !subInfo[e.sub]?.income && e.date >= start && e.date < end);
      let used = spend.filter(e => inBudget.has(e.asset + '|' + e.sub)).reduce((t, e) => t + +e.amount, 0);
      if (+bud.extra > 0) used += spend.filter(e => subInfo[e.sub]?.cat !== 'buy' && !anyBill.has(e.asset + '|' + e.sub)).reduce((t, e) => t + +e.amount, 0);
      const pct = used / total, level = pct >= 1 ? 100 : pct >= 0.9 ? 90 : 0;
      const [sFy, sLevel] = String(ctx.budgetSent || '').split(':').map(Number);
      if (level && !(sFy === fy && sLevel >= level)) out.budget = { level, pct, used, total, key: `${fy}:${level}` };
    }
  }
  // on the 1st of each month, people who can edit are reminded to export a backup if the last one is 25+ days old
  if (types.backup !== false && ['owner', 'editor'].includes(ctx.role) && today.slice(8) === '01' && (ledger.expenses || []).length) {
    const days = cfg.lastBackup ? daysBetween(iso(cfg.lastBackup), today) : null;
    if (days === null || days >= 25) out.backup = { days };
  }
  return out;
}

// The notification for one ledger, or null when there is nothing to say.
// opts.hide (設定「通知不顯示金額」): the lock screen shows only what kind of reminder it is — no ledger name, bill names or amounts.
export function messageFor(ledgerName, r, currency, opts = {}) {
  if (opts.hide) {
    const lines = [];
    if (r.bills.length) lines.push(r.bills.some(b => b.days < 0) ? '有帳單要繳了' : '有帳單快到期');
    if (r.jars.length) lines.push('有存錢罐餘額不足');
    if (r.budget) lines.push(r.budget.level >= 100 ? '支出超出預算' : '預算快用完了');
    if (r.log) lines.push('該記帳囉');
    if (r.backup) lines.push('記得備份帳本');
    if (!lines.length) return null;
    return { title: '比記本提醒', body: lines.join('\n') + '\n打開 App 看詳細內容' };
  }
  const sym = SYMBOL[currency] || '$', dp = ['TWD', 'JPY', 'KRW'].includes(currency) ? 0 : 2;
  const fmt = n => `${n < 0 ? '−' : ''}${sym}${Math.abs(n).toLocaleString('en-US', { minimumFractionDigits: dp, maximumFractionDigits: dp })}`;
  const when = d => (d === 0 ? '今天' : d === 1 ? '明天' : d > 0 ? `${d} 天後` : `已過 ${-d} 天`);
  const lines = [
    ...r.bills.map(b => `${b.name} ${md(b.date)}（${when(b.days)}）${b.estimate ? '約 ' : ''}${fmt(b.amount)}`),
    ...r.jars.map(j => `存錢罐「${j.name}」餘額 ${fmt(j.balance)}，低於 ${fmt(j.alert)}`),
  ];
  if (r.budget) lines.push(r.budget.level >= 100 ? `今年的支出已超出預算（${fmt(r.budget.used)}／預算 ${fmt(r.budget.total)}）` : `今年預算已經用了 ${Math.floor(r.budget.pct * 100)}%（${fmt(r.budget.used)}／${fmt(r.budget.total)}）`);
  if (r.log) lines.push(`已經 ${r.log.days} 天沒有記帳了（上次 ${md(r.log.last)}），記得把最近的收支補上`);
  if (r.backup) lines.push(r.backup.days === null ? '每月備份提醒：還沒有備份過，到「設定 → 帳號 → 備份到 iCloud」存一份' : `每月備份提醒：上次備份是 ${r.backup.days} 天前，到「設定 → 帳號 → 備份到 iCloud」存一份`);
  if (!lines.length) return null;
  const title = r.bills.length
    ? `${ledgerName}：${r.bills.length} 筆帳單${r.bills.some(b => b.days < 0) ? '要繳（含逾期）' : '快到期'}`
    : r.jars.length ? `${ledgerName}：存錢罐餘額不足` : r.budget ? `${ledgerName}：${r.budget.level >= 100 ? '支出超出預算' : '預算快用完了'}`
    : r.log ? `${ledgerName}：該記帳囉` : `${ledgerName}：記得備份`;
  const more = lines.length > 4 ? `\n…還有 ${lines.length - 4} 項，打開 App 看全部` : '';
  return { title, body: lines.slice(0, 4).join('\n') + more };
}
