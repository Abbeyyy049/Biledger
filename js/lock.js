/* App 鎖: a passcode (and Face ID / Touch ID where the device offers it) asked when the app opens and
   after it has been in the background for a while. It is a privacy screen for this device only: the
   records themselves stay protected by the account sign-in. Forgetting the passcode = sign out and in again.
   Stored in localStorage as {len, salt, hash (PBKDF2), after (minutes), bio (credential id)}. */
const KEY = 'applock';
export const lockCfg = () => { try { return JSON.parse(localStorage.getItem(KEY)); } catch (e) { return null; } };
const save = c => { try { c ? localStorage.setItem(KEY, JSON.stringify(c)) : localStorage.removeItem(KEY); } catch (e) {} };
const b64 = u => btoa(String.fromCharCode(...new Uint8Array(u)));
const unb64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
async function hash(pin, salt) {
  const k = await crypto.subtle.importKey('raw', new TextEncoder().encode(pin), 'PBKDF2', false, ['deriveBits']);
  return b64(await crypto.subtle.deriveBits({ name: 'PBKDF2', salt: unb64(salt), iterations: 150000, hash: 'SHA-256' }, k, 256));
}
export const lockOn = () => !!lockCfg()?.hash;
export async function setPin(pin) {
  const salt = b64(crypto.getRandomValues(new Uint8Array(16))), c = lockCfg() || { after: 1 };
  save({ ...c, len: pin.length, salt, hash: await hash(pin, salt) });
}
export const checkPin = async pin => { const c = lockCfg(); return !!c?.hash && (await hash(pin, c.salt)) === c.hash; };
export const setLockOpt = o => { const c = lockCfg(); if (c) save({ ...c, ...o }); };
export const clearLock = () => save(null);

export async function bioAvailable() {
  try { return !!window.PublicKeyCredential && await PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable(); } catch (e) { return false; }
}
export async function bioRegister() {
  const cred = await navigator.credentials.create({ publicKey: {
    challenge: crypto.getRandomValues(new Uint8Array(32)), rp: { name: 'Biledger' },
    user: { id: crypto.getRandomValues(new Uint8Array(16)), name: 'biledger', displayName: '比記本' },
    pubKeyCredParams: [{ type: 'public-key', alg: -7 }, { type: 'public-key', alg: -257 }],
    authenticatorSelection: { authenticatorAttachment: 'platform', userVerification: 'required', residentKey: 'discouraged' }, timeout: 60000 } });
  setLockOpt({ bio: b64(cred.rawId) });
}
async function bioCheck() {
  const c = lockCfg(); if (!c?.bio) return false;
  await navigator.credentials.get({ publicKey: { challenge: crypto.getRandomValues(new Uint8Array(32)),
    allowCredentials: [{ type: 'public-key', id: unb64(c.bio) }], userVerification: 'required', timeout: 60000 } });
  return true;
}

const LOCK_SVG = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg>';
const FACE_SVG = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 8V6a2 2 0 0 1 2-2h2M16 4h2a2 2 0 0 1 2 2v2M20 16v2a2 2 0 0 1-2 2h-2M8 20H6a2 2 0 0 1-2-2v-2M9 9v1M15 9v1M12 9v4h-1M9.5 16a3.5 3.5 0 0 0 5 0"/></svg>';
let el = null, hiddenAt = 0;
export const isLocked = () => !!el;

// a keypad that collects `len` digits, then calls done(pin); shared by the lock screen and the 設定密碼 sheet
export function keypad(host, len, done, extra = '') {
  let pin = '';
  host.innerHTML = `<div class="lkdots">${'<i></i>'.repeat(len)}</div><div class="lkmsg" aria-live="polite"></div>
    <div class="lkpad">${[1, 2, 3, 4, 5, 6, 7, 8, 9].map(n => `<button type="button" data-n="${n}">${n}</button>`).join('')}${extra || '<span></span>'}<button type="button" data-n="0">0</button><button type="button" data-n="del" aria-label="刪除">⌫</button></div>`;
  const dots = () => host.querySelectorAll('.lkdots i').forEach((d, i) => d.classList.toggle('on', i < pin.length));
  const press = n => { if (host.dataset.wait) return; if (n === 'del') pin = pin.slice(0, -1); else if (pin.length < len) pin += n; dots();
    if (pin.length === len) { const p = pin; pin = ''; setTimeout(() => { dots(); done(p); }, 120); } };
  host.querySelectorAll('[data-n]').forEach(b => b.onclick = () => press(b.dataset.n));
  const key = ev => { if (!host.isConnected) { document.removeEventListener('keydown', key); return; }
    if (el && !el.contains(host)) return; // the lock screen takes the keys while it is up
    if (/^[0-9]$/.test(ev.key)) press(ev.key); else if (ev.key === 'Backspace') press('del'); };
  if (host._kd) document.removeEventListener('keydown', host._kd);
  host._kd = key; document.addEventListener('keydown', key);
  return { msg: (t, bad) => { const m = host.querySelector('.lkmsg'); m.textContent = t; if (bad) { const d = host.querySelector('.lkdots'); d.classList.remove('shake'); void d.offsetWidth; d.classList.add('shake'); } } };
}

export function showLock(onForgot) {
  const c = lockCfg(); if (!c?.hash || el) return;
  document.documentElement.classList.add('locked');
  el = document.createElement('div'); el.className = 'lockscr'; el.setAttribute('role', 'dialog'); el.setAttribute('aria-label', '比記本已上鎖');
  el.innerHTML = `<div class="lkbox"><div class="lkic">${LOCK_SVG}</div><b>輸入密碼</b><div class="lkhost"></div><button type="button" class="lkforgot">忘記密碼</button></div>`;
  document.body.appendChild(el);
  let fails = 0;
  const unlock = () => { el?.remove(); el = null; document.documentElement.classList.remove('locked'); };
  const tryBio = () => bioCheck().then(ok => ok && unlock()).catch(() => {});
  const host = el.querySelector('.lkhost');
  const kp = keypad(host, c.len || 4, async pin => {
    if (await checkPin(pin)) { unlock(); return; }
    fails++;
    if (fails >= 5) { host.dataset.wait = 1; kp.msg('錯太多次，30 秒後再試', true); setTimeout(() => { delete host.dataset.wait; fails = 0; kp.msg(''); }, 30000); }
    else kp.msg('密碼不對', true);
  }, c.bio ? `<button type="button" class="lkbio" aria-label="Face ID／Touch ID">${FACE_SVG}</button>` : '');
  const bb = el.querySelector('.lkbio'); if (bb) bb.onclick = tryBio;
  el.querySelector('.lkforgot').onclick = () => {
    if (!confirm('忘記密碼的話，要登出再重新登入帳號，App 鎖會關閉，之後可以重新設定。資料都在雲端，不會不見。要登出嗎？')) return;
    clearLock(); unlock(); onForgot?.();
  };
  if (c.bio && !document.hidden) tryBio();
}

export function initLock(onForgot) {
  if (lockOn()) showLock(onForgot); else document.documentElement.classList.remove('locked');
  document.addEventListener('visibilitychange', () => {
    const c = lockCfg(); if (!c?.hash) return;
    if (document.hidden) { hiddenAt = Date.now(); if (!c.after) showLock(onForgot); return; }
    if (el) { if (c.bio && !el.dataset.bioTried) { el.dataset.bioTried = 1; bioCheck().then(ok => { if (ok) { el?.remove(); el = null; document.documentElement.classList.remove('locked'); } }).catch(() => {}); } return; }
    if (hiddenAt && Date.now() - hiddenAt >= (c.after ?? 1) * 60000) showLock(onForgot);
  });
}
