// Independent reference numbers worked out from the raw store, without the app's code, to check the app against.
const r2 = n => Math.round(n * 100) / 100;
function model(L) {
  const sub = {}; L.cfg.cats.forEach(c => c.subs.forEach(s => { sub[s.id] = { cat: c.id, income: c.kind === 'in' }; }));
  const all = Object.values(L.expenses).filter(e => !e.deleted);
  const counts = e => e.status === 'paid' && !e.rb && !e.nc;           // 收支總額: paid, not 報銷, not 不記入收支
  const isIn = e => !!sub[e.sub]?.income;
  const total = list => ({ income: r2(list.filter(isIn).reduce((t, e) => t + e.amount, 0)), spend: r2(list.filter(e => !isIn(e)).reduce((t, e) => t + e.amount, 0)) });
  const month = ym => total(all.filter(e => counts(e) && e.date.startsWith(ym)));
  const byCat = ym => { const o = {}; all.filter(e => counts(e) && e.date.startsWith(ym) && !isIn(e)).forEach(e => { const c = sub[e.sub].cat; o[c] = r2((o[c] || 0) + e.amount); }); return o; };
  // jar balance: every paid record from the jar (報銷 and 不記入收支 included: the money really left), plus moves
  const jar = jid => r2(Object.values(L.moves).filter(m => !m.deleted && m.jar === jid).reduce((t, m) => t + (m.kind === 'in' ? m.amount : -m.amount), 0)
    + all.filter(e => e.status === 'paid' && e.src === jid).reduce((t, e) => t + (isIn(e) ? e.amount : -e.amount), 0));
  return { all, counts, isIn, month, byCat, jar, sub };
}
module.exports = { model, r2 };
