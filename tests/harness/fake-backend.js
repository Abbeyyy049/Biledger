// Test double for js/backend.js: keeps the ledger in window.__store instead of Firebase.
// window.__store.writes = 'fail' makes record/settings writes be refused (like a rules error);
// 'hang' keeps them waiting forever (like being offline: applied on this device, never confirmed).
const st = window.__store;
const clone = x => JSON.parse(JSON.stringify(x));
st.ledgers ??= {}; st.prefs ??= {};
if (!('legacy' in st)) { st.legacy = null; }
['cfg', 'expenses', 'moves', 'receipts', 'icons'].forEach(k => { delete st[k]; Object.defineProperty(st, k, { enumerable: true, configurable: true, get: () => (lid && st.ledgers[lid] ? st.ledgers[lid][k] : null) }); });
const user = st.user || { uid: 'u1', email: 'me@example.com', displayName: 'Abbey', emailVerified: true, providerData: [{ providerId: 'google.com' }] };
let lid = null, cbs = null, lcb = null;
export const ROLES = ['owner', 'editor', 'commenter', 'viewer'];
export const emailKey = e => String(e || '').trim().toLowerCase().replace(/\./g, ',');
export const keyEmail = k => String(k).replace(/,/g, '.');
export const providerLabel = id => ({ 'google.com': 'Google', 'github.com': 'GitHub', password: 'Email' })[id] || id;
export function onUser(cb) { setTimeout(() => cb(user), 10); return () => {}; }
export const login = async () => {}; export const emailLogin = async () => {}; export const resetPassword = async () => {}; export const addPassword = async () => {};
export const logout = async () => {}; export const linkProvider = async () => {}; export const sendVerify = async () => {}; export const refreshUser = async () => user;
const L = () => st.ledgers[lid];
const refused = () => Object.assign(new Error('Missing or insufficient permissions.'), { code: 'permission-denied' });
async function w(apply) { if (st.writes === 'fail') throw refused(); apply(); later(); if (st.writes === 'hang') await new Promise(() => {}); }
const vals = o => Object.values(o || {}).map(clone), ents = o => Object.entries(o || {}).map(([id, v]) => ({ id, ...clone(v) }));
function emitLedgers() { if (!lcb) return; const all = Object.entries(st.ledgers).map(([id, l]) => ({ id, ...clone(l.doc) })); lcb({ mine: all.filter(l => l.members[user.uid]), invites: [] }); }
function emit() { emitLedgers(); if (!cbs) return; const l = L(); if (!l) { cbs.onLedger?.(null); return; }
  cbs.onLedger?.({ id: lid, ...clone(l.doc) }); cbs.onExpenses(vals(l.expenses)); cbs.onMoves(vals(l.moves)); cbs.onIcons?.(ents(l.icons)); cbs.onComments?.(ents(l.comments));
  cbs.onConfig(l.cfg ? clone(l.cfg) : null, false); cbs.onSync?.(true, false); }
const later = () => setTimeout(emit, 5);
window.__emit = later; // tests change window.__store directly, then call this to send it to the app
export function watchLedgers(u, cb) { lcb = cb; setTimeout(emitLedgers, 5); return () => { lcb = null; }; }
export async function createLedger(name, cfg) { const id = 'L' + Math.random().toString(36).slice(2, 8);
  st.ledgers[id] = { doc: { name, owner: user.uid, members: { [user.uid]: 'owner' }, invites: {}, names: { [user.uid]: { name: user.displayName, email: user.email } }, created: Date.now() }, cfg: clone(cfg), expenses: {}, moves: {}, receipts: {}, icons: {}, comments: {} }; later(); return id; }
export async function renameLedger(name) { L().doc.name = name; later(); }
export async function invite() {} export async function cancelInvite() {} export async function setRole() {} export async function removeMember() {} export async function acceptInvite() {} export async function leaveLedger() {} export async function deleteLedger() {}
export async function getPrefs() { if (st.hangPrefs) await new Promise(() => {}); return clone(st.prefs); }
export async function setPrefs(uid, p) { Object.assign(st.prefs, p); }
export async function legacyData() { return null; }
export async function moveLegacy() {}
export function subscribe(id, c) { lid = id; cbs = c; later(); return () => { cbs = null; }; }
export async function saveConfig(c) { const l = L(); return w(() => { l.cfg = clone(c); st.cfgWrites = (st.cfgWrites || 0) + 1; }); }
export async function putExpense(e) { const l = L(); return w(() => { l.expenses[e.id] = clone(e); }); }
export async function delExpense(id) { delete L().expenses[id]; later(); }
export async function putMove(m) { const l = L(); return w(() => { l.moves[m.id] = clone(m); }); }
export async function delMove(id) { delete L().moves[id]; later(); }
export async function putIcon(id, ic) { L().icons[id] = clone(ic); later(); }
export async function delIcon(id) { delete L().icons[id]; later(); }
export async function addComment(exp, text) { const id = 'c' + Math.random().toString(36).slice(2, 10); L().comments[id] = { exp, text, uid: user.uid, name: user.displayName, at: Date.now() }; later(); } export async function delComment(id) { delete L().comments[id]; later(); }
export async function putReceipt(id, r) { (st.rc ??= {})[id] = clone(r); } export async function getReceipt(id) { return clone(st.rc?.[id] ?? null); } export async function delReceipt(id) { if (st.rc) st.rc[id] = undefined; (st.rcdel ??= []).push(id); }
export async function allReceipts() { return Object.entries(st.rc || {}).filter(([, v]) => v).map(([k, v]) => ({ k, ...clone(v) })); }
export async function clearAll(keep) { const l = L(); l.expenses = {}; l.moves = {}; l.comments = {}; st.rc = {}; if (!keep) { l.icons = {}; l.cfg = null; } st.cleared = (st.cleared || 0) + 1; later(); }
// mirrors backend.replaceAll: write first, then prune; st.failAfter = n makes it stop after n writes (dropped connection)
export async function replaceAll(cfg, expenses, moves, extra = {}) {
  const l = L(); let n = 0; const w = f => { if (st.failAfter != null && n++ >= st.failAfter) throw new Error('unavailable'); f(); };
  const oldE = Object.keys(l.expenses), oldM = Object.keys(l.moves), oldC = Object.keys(l.comments);
  const allE = [...expenses, ...(extra.trash || [])], allM = [...moves, ...(extra.movesTrash || [])], com = extra.comments || [];
  try {
    w(() => { l.cfg = clone(cfg); });
    allE.forEach(e => w(() => { l.expenses[e.id] = clone(e); })); allM.forEach(m => w(() => { l.moves[m.id] = clone(m); }));
    (extra.icons || []).forEach(({ id, ...ic }) => w(() => { l.icons[id] = clone(ic); }));
    (extra.receipts || []).forEach(({ k, ...r }) => w(() => { (st.rc ??= {})[k] = clone(r); }));
    com.filter(c => !oldC.includes(c.id)).forEach(({ id, ...c }) => w(() => { l.comments[id] = clone(c); }));
    const kE = new Set(allE.map(e => e.id)), kM = new Set(allM.map(m => m.id)), kC = new Set(com.map(c => c.id));
    oldE.forEach(id => { if (!kE.has(id)) w(() => { delete l.expenses[id]; }); }); oldM.forEach(id => { if (!kM.has(id)) w(() => { delete l.moves[id]; }); });
    oldC.forEach(id => { if (!kC.has(id)) w(() => { delete l.comments[id]; }); });
  } finally { later(); }
  return { commentsFailed: 0 };
}
export const VAPID_KEY = 'test-key';
export async function pushSupported() { return true; }
export async function enablePush() { return 'devA'; } export async function disablePush() {}
export const thisDeviceToken = () => null;
export async function getPush() { return clone(st.push || {}); } export async function setPush(uid, p) { st.push = { ...(st.push || {}), ...clone(p) }; }
export async function ledgerSnapshot(id) { const l = st.ledgers[id]; return { cfg: clone(l.cfg || {}), expenses: vals(l.expenses).filter(x => !x.deleted), moves: vals(l.moves).filter(x => !x.deleted) }; }
export async function myIcons() { return clone(Object.entries(st.myicons || {}).map(([id, v]) => ({ id, ...v }))); }
export async function putMyIcon(uid, id, ic) { (st.myicons ??= {})[id] = clone(ic); }
export async function delMyIcon(uid, id) { delete (st.myicons || {})[id]; }
