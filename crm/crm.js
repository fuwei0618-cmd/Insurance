/* 工作手冊：案件、掃描、遮罩、理賠參考、SOP、快查、範本
 * 資料加密後存在使用者自己的 OneDrive（應用程式 › Work › Cathay），裝置上只暫存加密檔。
 * 原圖永遠保留；遮罩是另外存的框，分享時才畫進新圖。
 */
(() => {
'use strict';
const CFG = window.CRM_CONFIG || {};
const FOLDER = (CFG.FOLDER || 'Cathay').replace(/^\/+|\/+$/g, '');
const $ = (id) => document.getElementById(id);
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const MOCK = (() => { try { if (/[?&]test\b/.test(location.search)) localStorage.setItem('crm:mock', '1'); if (/[?&]real\b/.test(location.search)) localStorage.removeItem('crm:mock'); return localStorage.getItem('crm:mock') === '1'; } catch (e) { return false; } })();
let toastT;
function toast(m, ms = 2600) { const t = $('toast'); t.textContent = m; t.hidden = false; clearTimeout(toastT); toastT = setTimeout(() => (t.hidden = true), ms); }

/* ================= 加密 ================= */
const enc = new TextEncoder(), dec = new TextDecoder();
const b64 = (u8) => { let s = ''; const a = new Uint8Array(u8); for (let i = 0; i < a.length; i += 0x8000) s += String.fromCharCode.apply(null, a.subarray(i, i + 0x8000)); return btoa(s); };
const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
async function deriveKey(pw, salt) {
  const base = await crypto.subtle.importKey('raw', enc.encode(pw), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey({ name: 'PBKDF2', salt, iterations: 310000, hash: 'SHA-256' }, base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
}
async function seal(key, bytes) { const iv = crypto.getRandomValues(new Uint8Array(12)); const ct = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, bytes)); const out = new Uint8Array(12 + ct.length); out.set(iv); out.set(ct, 12); return out; }
async function unseal(key, bytes) { const u = new Uint8Array(bytes); return new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: u.slice(0, 12) }, key, u.slice(12))); }

/* ================= 本機暫存（IndexedDB，只放加密檔） ================= */
const Cache = {
  db: null,
  async init() {
    if (this.db) return this.db;
    this.db = await new Promise((ok, bad) => { const r = indexedDB.open('work-cache', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => ok(r.result); r.onerror = () => bad(r.error); });
    return this.db;
  },
  async get(k) { try { const db = await this.init(); return await new Promise((ok) => { const r = db.transaction('kv').objectStore('kv').get(k); r.onsuccess = () => ok(r.result); r.onerror = () => ok(undefined); }); } catch (e) { return undefined; } },
  async set(k, v) { try { const db = await this.init(); await new Promise((ok) => { const t = db.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k); t.oncomplete = ok; t.onerror = ok; }); } catch (e) { } },
  async del(k) { try { const db = await this.init(); await new Promise((ok) => { const t = db.transaction('kv', 'readwrite'); t.objectStore('kv').delete(k); t.oncomplete = ok; t.onerror = ok; }); } catch (e) { } },
  async keys(prefix) { try { const db = await this.init(); const ks = await new Promise((ok) => { const r = db.transaction('kv').objectStore('kv').getAllKeys(); r.onsuccess = () => ok(r.result || []); r.onerror = () => ok([]); }); return ks.filter((k) => typeof k === 'string' && k.startsWith(prefix)); } catch (e) { return []; } },
};

/* ================= OneDrive（Microsoft Graph，應用程式資料夾） ================= */
const SCOPES = ['Files.ReadWrite.AppFolder', 'User.Read'];
const Drive = {
  msal: null, account: null,
  async init() {
    if (MOCK) { this.account = { username: '測試模式（資料只在這台裝置）' }; return; }
    this.msal = new msal.PublicClientApplication({
      auth: { clientId: CFG.CLIENT_ID, authority: 'https://login.microsoftonline.com/consumers', redirectUri: location.origin + location.pathname.replace(/index\.html$/, '') },
      cache: { cacheLocation: 'localStorage' },
    });
    await this.msal.initialize();
    const r = await this.msal.handleRedirectPromise().catch((e) => { console.warn(e); return null; });
    this.account = (r && r.account) || this.msal.getAllAccounts()[0] || null;
  },
  signIn() { return this.msal.loginRedirect({ scopes: SCOPES, prompt: 'select_account' }); },
  async signOut() { if (MOCK) { try { localStorage.removeItem('crm:mock'); } catch (e) { } location.reload(); return; } const a = this.account; this.account = null; await this.msal.logoutRedirect({ account: a }); },
  async token() {
    try { return (await this.msal.acquireTokenSilent({ scopes: SCOPES, account: this.account })).accessToken; }
    catch (e) { if (e instanceof msal.InteractionRequiredAuthError) { await this.msal.acquireTokenRedirect({ scopes: SCOPES, account: this.account }); } throw e; }
  },
  async api(path, opts = {}) { const t = await this.token(); return fetch('https://graph.microsoft.com/v1.0' + path, { ...opts, headers: { Authorization: 'Bearer ' + t, ...(opts.headers || {}) } }); },
  item: (p) => '/me/drive/special/approot:/' + (FOLDER + '/' + p).split('/').map(encodeURIComponent).join('/') + ':',
  async getMeta(p) {
    if (MOCK) return Mock.getMeta(p);
    const r = await this.api(this.item(p) + '?select=id,eTag,size,@microsoft.graph.downloadUrl');
    if (r.status === 404) return null;
    if (!r.ok) throw new Error('OneDrive ' + r.status);
    const j = await r.json(); return { eTag: j.eTag, size: j.size, url: j['@microsoft.graph.downloadUrl'] };
  },
  async download(p) {
    if (MOCK) return Mock.download(p);
    const m = await this.getMeta(p); if (!m) return null;
    const r = await fetch(m.url); if (!r.ok) throw new Error('下載失敗 ' + r.status);
    return { bytes: new Uint8Array(await r.arrayBuffer()), eTag: m.eTag };
  },
  async upload(p, bytes, eTag) { // eTag：只有在雲端版本沒被別台改過時才覆蓋
    if (MOCK) return Mock.upload(p, bytes, eTag);
    const headers = { 'Content-Type': 'application/octet-stream' };
    if (eTag) headers['If-Match'] = eTag;
    if (bytes.length <= 3.8 * 1024 * 1024) {
      const r = await this.api(this.item(p) + '/content', { method: 'PUT', body: bytes, headers });
      if (r.status === 412) { const e = new Error('conflict'); e.conflict = true; throw e; }
      if (!r.ok) throw new Error('上傳失敗 ' + r.status);
      return (await r.json()).eTag;
    }
    const s = await this.api(this.item(p) + '/createUploadSession', { method: 'POST', headers: { 'Content-Type': 'application/json', ...(eTag ? { 'If-Match': eTag } : {}) }, body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'replace' } }) });
    if (s.status === 412) { const e = new Error('conflict'); e.conflict = true; throw e; }
    if (!s.ok) throw new Error('上傳失敗 ' + s.status);
    const url = (await s.json()).uploadUrl, CH = 3276800; let last;
    for (let i = 0; i < bytes.length; i += CH) {
      const part = bytes.subarray(i, Math.min(i + CH, bytes.length));
      last = await fetch(url, { method: 'PUT', body: part, headers: { 'Content-Range': `bytes ${i}-${i + part.length - 1}/${bytes.length}` } });
      if (!last.ok && last.status !== 202) throw new Error('上傳失敗 ' + last.status);
    }
    return (await last.json()).eTag;
  },
  async remove(p) { if (MOCK) return Mock.remove(p); const r = await this.api(this.item(p), { method: 'DELETE' }); return r.ok || r.status === 404; },
  async list(dir) { // 資料夾裡的檔名
    if (MOCK) return Mock.list(dir);
    const out = []; let url = this.item(dir) + '/children?select=name,size&$top=200';
    while (url) { const r = url.startsWith('http') ? await fetch(url, { headers: { Authorization: 'Bearer ' + (await this.token()) } }) : await this.api(url); if (r.status === 404) return out; if (!r.ok) throw new Error('OneDrive ' + r.status); const j = await r.json(); (j.value || []).forEach((x) => out.push(x.name)); url = j['@odata.nextLink'] || null; }
    return out;
  },
};
/* 測試模式：假雲端，資料只存在這台裝置的瀏覽器（網址加 ?test 開啟，?real 關閉） */
const Mock = {
  async getMeta(p) { const v = await Cache.get('mock:' + p); return v ? { eTag: v.eTag, size: v.bytes.length } : null; },
  async download(p) { const v = await Cache.get('mock:' + p); return v ? { bytes: v.bytes, eTag: v.eTag } : null; },
  async upload(p, bytes, eTag) { const v = await Cache.get('mock:' + p); if (eTag && v && v.eTag !== eTag) { const e = new Error('conflict'); e.conflict = true; throw e; } const t = uid(); await Cache.set('mock:' + p, { bytes, eTag: t }); return t; },
  async remove(p) { await Cache.del('mock:' + p); return true; },
  async list(dir) { const pre = 'mock:' + dir + '/'; return (await Cache.keys(pre)).map((k) => k.slice(pre.length)).filter((n) => !n.includes('/')); },
};

/* ================= 資料庫（記憶體中明文，存檔時加密） ================= */
const COLLS = ['cases', 'notes', 'files', 'clients', 'settings', 'calls', 'rels', 'gevents', 'gifts', 'logs'];
const emptyDb = () => Object.fromEntries([['v', 1], ...COLLS.map((c) => [c, {}])]);
const PILL_LABEL = { synced: '✓ 已儲存', saving: '儲存中…', pending: '儲存中…', offline: '⚠ 離線，已存在這台裝置', editing: '編輯中…（離開欄位就會儲存）' };
function savePill(s) {
  let el = document.getElementById('savePill');
  if (!el) { el = document.createElement('div'); el.id = 'savePill'; el.setAttribute('role', 'status'); el.setAttribute('aria-live', 'polite'); document.body.appendChild(el); }
  if (!Vault.key) { el.hidden = true; return; }
  el.hidden = false; el.dataset.s = s; el.textContent = PILL_LABEL[s] || '';
  clearTimeout(savePill.t); if (s === 'synced') savePill.t = setTimeout(() => { el.dataset.s = 'idle'; }, 2500);
}
const SYNC_LABEL = { synced: '已同步 OneDrive', saving: '同步中…', pending: '待同步…', offline: '離線中，連上網路會自動同步', idle: '—' };
const Vault = {
  key: null, salt: null, db: null, eTag: null, dirty: false, saving: false, state: 'idle',
  async load(pw, saved) { // 'ok'，密碼錯誤時丟出錯誤；saved＝這台裝置記住的鑰匙
    let raw = null, fromCache = false;
    try { raw = await Drive.download('data.enc'); } catch (e) { const c = await Cache.get('data'); if (c) { raw = c; fromCache = true; } else throw e; }
    if (!raw) { const c = await Cache.get('data'); if (c) { raw = c; fromCache = true; } else return 'new'; }
    const env = JSON.parse(dec.decode(raw.bytes));
    const salt = unb64(env.salt); if (saved && saved.salt !== env.salt) { const err = new Error('密碼換過了'); err.badPassword = true; throw err; }
    const key = saved ? saved.key : await deriveKey(pw, salt);
    let plain;
    try { plain = await unseal(key, unb64(env.data)); } catch (e) { const err = new Error('密碼不正確'); err.badPassword = true; throw err; }
    this.key = key; this.salt = salt; this.db = { ...emptyDb(), ...JSON.parse(dec.decode(plain)) }; this.eTag = raw.eTag;
    if (!fromCache) { await Cache.set('data', raw); this.raw = raw; } // 留著做今天的備份
    const pend = await Cache.get('pending');
    if (pend) { try { const local = JSON.parse(dec.decode(await unseal(key, pend))); this.db = merge(this.db, local); this.markDirty(); } catch (e) { } }
    this.setState(fromCache ? 'offline' : 'synced');
    return 'ok';
  },
  async create(pw) {
    this.salt = crypto.getRandomValues(new Uint8Array(16)); this.key = await deriveKey(pw, this.salt); this.db = emptyDb(); this.eTag = null;
    this.dirty = true; await this.save(true);
  },
  async envelope() { const data = await seal(this.key, enc.encode(JSON.stringify(this.db))); return enc.encode(JSON.stringify({ v: 1, salt: b64(this.salt), data: b64(data), at: new Date().toISOString() })); },
  markDirty() { this.dirty = true; this.setState('pending'); clearTimeout(this.t); this.t = setTimeout(() => this.save(), 1200); const k = this.key; seal(k, enc.encode(JSON.stringify(this.db))).then((b) => { if (this.key === k) Cache.set('pending', b); }); },
  async save(force) {
    if (!this.key || (this.saving && !force)) return;
    if (!this.dirty && !force) return;
    this.saving = true; this.setState('saving');
    try {
      for (let tries = 0; tries < 4; tries++) {
        const bytes = await this.envelope();
        try {
          this.eTag = await Drive.upload('data.enc', bytes, this.eTag);
          this.dirty = false; await Cache.set('data', { bytes, eTag: this.eTag }); await Cache.del('pending');
          this.setState('synced'); break;
        } catch (e) {
          if (!e.conflict) throw e;
          await this.pull(true); // 別台裝置改過：合併後再存
        }
      }
    } catch (e) { console.warn(e); this.setState('offline'); clearTimeout(this.retry); this.retry = setTimeout(() => this.save(), 30000); }
    finally { this.saving = false; if (this.dirty && this.state === 'synced') this.save(); }
  },
  async pull(force) { // 讀回別台裝置的更新
    if (!this.key) return;
    try {
      if (!force) { const m = await Drive.getMeta('data.enc'); if (!m || m.eTag === this.eTag) return; }
      const remote = await Drive.download('data.enc'); if (!remote) return;
      const env = JSON.parse(dec.decode(remote.bytes));
      const other = JSON.parse(dec.decode(await unseal(this.key, unb64(env.data))));
      this.db = merge(other, this.db); this.eTag = remote.eTag;
      if (!this.dirty) { await Cache.set('data', remote); this.setState('synced'); }
      App.render();
    } catch (e) { if (force) throw e; }
  },
  setState(s) { this.state = s; document.querySelectorAll('.sync').forEach((el) => { el.textContent = SYNC_LABEL[s] || s; el.dataset.s = s; }); savePill(s); },
  lock() { this.key = null; this.db = null; this.salt = null; this.eTag = null; this.dirty = false; },
  put(coll, rec) { const now = new Date().toISOString(); if (!rec.id) rec.id = uid(); if (!rec.createdAt) rec.createdAt = now; rec.updatedAt = now; this.db[coll][rec.id] = rec; this.markDirty(); return rec; },
  del(coll, id) { if (!this.db[coll][id]) return; this.db[coll][id] = { id, deleted: true, updatedAt: new Date().toISOString() }; this.markDirty(); },
  all(coll) { return Object.values(this.db?.[coll] || {}).filter((r) => !r.deleted); },
  get(coll, id) { const r = this.db?.[coll]?.[id]; return r && !r.deleted ? r : null; },
};
function merge(a, b) { // 依每筆資料的 updatedAt 取較新的
  const out = emptyDb();
  COLLS.forEach((c) => { const A = a[c] || {}, B = b[c] || {}; new Set([...Object.keys(A), ...Object.keys(B)]).forEach((id) => { const x = A[id], y = B[id]; out[c][id] = !x ? y : !y ? x : ((x.updatedAt || '') >= (y.updatedAt || '') ? x : y); }); });
  return out;
}

/* ================= 圖片（加密後存 OneDrive files/） ================= */
const fpath = (id) => 'files/' + id + '.enc';
const Files = {
  mem: new Map(),
  async add(blob, name) {
    const id = uid(), bytes = new Uint8Array(await blob.arrayBuffer());
    const sealed = await seal(Vault.key, bytes);
    await Cache.set('file:' + id, sealed);
    Vault.put('files', { id, type: blob.type || 'image/jpeg', size: bytes.length, name });
    this.mem.set(id, URL.createObjectURL(blob));
    Drive.upload(fpath(id), sealed).then(() => Cache.set('file-up:' + id, 1)).catch(() => toast('圖片已存在這台裝置，連上網路後會再上傳'));
    return id;
  },
  async url(id) {
    if (this.mem.has(id)) return this.mem.get(id);
    let sealed = await Cache.get('file:' + id);
    const meta = Vault.get('files', id) || { id };
    if (!sealed) { const r = await Drive.download(fpath(id)); if (!r) return null; sealed = r.bytes; Cache.set('file:' + id, sealed); Cache.set('file-up:' + id, 1); }
    const u = URL.createObjectURL(new Blob([await unseal(Vault.key, sealed)], { type: meta.type || 'image/jpeg' }));
    this.mem.set(id, u); return u;
  },
  // 刪除＝先放「最近刪除」30 天，之後才真的從 OneDrive 移除；ctx 記住原本在哪，才放得回去
  remove(id, ctx) { const r = Vault.get('files', id); if (!r) return; r.trashedAt = new Date().toISOString(); if (ctx) r.trashCtx = ctx; Vault.put('files', r); },
  trashed() { return Vault.all('files').filter((f) => f.trashedAt).sort((a, b) => b.trashedAt.localeCompare(a.trashedAt)); },
  restore(id) {
    const r = Vault.get('files', id); if (!r) return false; const x = r.trashCtx; const target = x && Vault.get(x.coll, x.recId);
    if (!target) return false;
    target.docs = target.docs || []; target.docs.push(x.doc); if (x.doc.folder && target.folders && !target.folders.includes(x.doc.folder)) target.folders.push(x.doc.folder);
    delete r.trashedAt; delete r.trashCtx; Vault.put('files', r); Vault.put(x.coll, target); return true;
  },
  async purge() { // 超過 30 天的才真的刪
    const cut = new Date(Date.now() - 30 * 864e5).toISOString();
    for (const f of this.trashed().filter((f) => f.trashedAt < cut)) { try { if (await Drive.remove(fpath(f.id))) { Vault.del('files', f.id); await Cache.del('file:' + f.id); } } catch (e) { return; } }
  },
  async retryUploads() {
    for (const f of Vault.all('files')) {
      if (await Cache.get('file-up:' + f.id)) continue;
      const s = await Cache.get('file:' + f.id); if (!s) continue;
      try { const m = await Drive.getMeta(fpath(f.id)); if (!m) await Drive.upload(fpath(f.id), s); await Cache.set('file-up:' + f.id, 1); } catch (e) { return; }
    }
  },
  clear() { this.mem.forEach((u) => URL.revokeObjectURL(u)); this.mem.clear(); },
};
const imgCache = new Map();
function loadImg(src) { return new Promise((r) => { const i = new Image(); i.onload = () => r(i); i.onerror = () => r(null); i.src = src; }); }
function getImg(fileId) { if (!imgCache.has(fileId)) imgCache.set(fileId, Files.url(fileId).then((u) => (u ? loadImg(u) : null)).catch(() => null)); return imgCache.get(fileId); }

/* ================= 選項 ================= */
const ICON = {
  log: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="5" width="16" height="16" rx="2"/><path d="M4 10h16M9 3v4M15 3v4M8 14h5M8 17h8"/></svg>',
  more: '<svg viewBox="0 0 24 24" fill="currentColor"><circle cx="5" cy="12" r="1.8"/><circle cx="12" cy="12" r="1.8"/><circle cx="19" cy="12" r="1.8"/></svg>',
  shield: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3l7 3v6c0 4.5-3 7.5-7 9-4-1.5-7-4.5-7-9V6z"/><path d="M9 12l2 2 4-4"/></svg>',
  gift: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="8" width="18" height="4" rx="1"/><path d="M5 12v8h14v-8M12 8v12M12 8c-1.5-3-5-4-5-1.5S9.5 8 12 8zm0 0c1.5-3 5-4 5-1.5S14.5 8 12 8z"/></svg>',
  scan: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 8V6a2 2 0 0 1 2-2h2M16 4h2a2 2 0 0 1 2 2v2M20 16v2a2 2 0 0 1-2 2h-2M8 20H6a2 2 0 0 1-2-2v-2M4 12h16"/></svg>',
  bolt: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M13 3 4 14h7l-1 7 9-11h-7l1-7z"/></svg>',
  folder: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 6a2 2 0 0 1 2-2h4l2 2h6a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2z"/></svg>',
  book: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 5a2 2 0 0 1 2-2h13v16H6a2 2 0 0 0-2 2zM4 21V5M8 7h7"/></svg>',
  list: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M9 6h11M9 12h11M9 18h11M4 6l1 1 2-2M4 12l1 1 2-2M4 18l1 1 2-2"/></svg>',
  phone: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M5 4h4l2 5-2.5 1.5a11 11 0 0 0 5 5L15 13l5 2v4a2 2 0 0 1-2 2A16 16 0 0 1 3 6a2 2 0 0 1 2-2"/></svg>',
  user: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="8" r="4"/><path d="M4 21a8 8 0 0 1 16 0"/></svg>',
  quiz: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 8l1.5 1.5L12 7M8 14l1.5 1.5L12 13M14 8.5h3M14 14.5h3"/></svg>',
  calc: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="5" y="3" width="14" height="18" rx="2"/><path d="M8 7h8M8 11h2M12 11h2M8 15h2M12 15h2M8 18h2M12 18h4"/></svg>',
  print: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M7 9V3h10v6M7 17H5a2 2 0 0 1-2-2v-4a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v4a2 2 0 0 1-2 2h-2"/><rect x="7" y="14" width="10" height="7" rx="1"/></svg>',
  msg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 5h16v11H9l-5 4z"/></svg>',
};
const NAV = [['quick', '快查', 'bolt'], ['clients', '客戶', 'user'], ['cases', '案件', 'folder'], ['calls', '服務件', 'phone'], ['log', '紀錄', 'log'], ['refs', '理賠參考', 'book'], ['uw', '核保重點', 'shield'], ['quiz', '練習', 'quiz'], ['dm', 'DM', 'print'], ['calc', '試算', 'calc'], ['sop', 'SOP', 'list'], ['tpl', '範本', 'msg'], ['gifts', '送禮', 'gift']];
const DEFAULT_CATS = ['理賠', '建議書', '新契約', '保全', '保費', '保校', '服務', '其他'];
const CATS = [...DEFAULT_CATS]; // 可以在 App 裡自己改，存在設定裡
// 分類分兩層：大類（照公司拜訪事件）› 小類（案件、SOP、範本共用）
const DEFAULT_GROUPS = [['關係／觀念建立', []], ['需求分析', ['保單健檢']], ['建議書／促約', ['建議書', '新契約']], ['客戶服務', ['理賠', '保全', '保費', '保校', '服務']], ['其他', ['其他']]];
let GROUPS = DEFAULT_GROUPS.map(([name, cats]) => ({ name, cats: [...cats] }));
function syncCats() {
  const st = Vault.get('settings', 'catgroups')?.list;
  let groups;
  if (st?.length) groups = st.map((g) => ({ name: g.name, cats: [...(g.cats || [])] }));
  else { // 還沒設定過兩層：用舊的類別清單套進預設大類
    const old = Vault.get('settings', 'cats')?.list, flat = old?.length ? old : DEFAULT_CATS;
    groups = DEFAULT_GROUPS.map(([name, cats]) => ({ name, cats: cats.filter((c) => flat.includes(c) || !DEFAULT_CATS.includes(c)) }));
    const placed = new Set(groups.flatMap((g) => g.cats));
    flat.filter((c) => !placed.has(c)).forEach((c) => groups[groups.length - 1].cats.push(c));
  }
  GROUPS = groups; const next = groups.flatMap((g) => g.cats);
  if (next.join('|') !== CATS.join('|')) CATS.splice(0, CATS.length, ...next);
}
const groupOf = (cat) => GROUPS.find((g) => g.cats.includes(cat))?.name || '';
const catOptions = (sel, withNone) => (withNone ? `<option value=""${!sel ? ' selected' : ''}>${esc(withNone)}</option>` : '') + GROUPS.filter((g) => g.cats.length).map((g) => `<optgroup label="${esc(g.name)}">${g.cats.map((k) => `<option${k === sel ? ' selected' : ''}>${esc(k)}</option>`).join('')}</optgroup>`).join('');
function openCatEditor() {
  let gs = GROUPS.map((g) => ({ old: g.name, name: g.name, cats: g.cats.map((c) => ({ old: c, name: c })) }));
  const used = (n) => cases().filter((c) => c.cat === n).length + notes().filter((x) => (x.kind === 'sop' || x.kind === 'tpl') && catsOf(x).includes(n)).length;
  const draw = () => {
    $('ceList').innerHTML = gs.map((g, gi) => `<div class="cegroup"><div class="cerow cehead"><input data-gn="${gi}" value="${esc(g.name)}" aria-label="大類名稱"><span class="sub">大類</span><button class="btn" data-gu="${gi}" aria-label="上移" ${gi ? '' : 'disabled'}>↑</button><button class="btn" data-gd="${gi}" aria-label="下移" ${gi < gs.length - 1 ? '' : 'disabled'}>↓</button><button class="btn" data-gx="${gi}" aria-label="刪除大類">✕</button></div>
      ${g.cats.map((r, i) => `<div class="cerow cesub"><input data-cn="${gi}:${i}" value="${esc(r.name)}" aria-label="小類名稱"><span class="sub">${r.old ? used(r.old) + ' 筆' : '新的'}</span><select data-cm="${gi}:${i}" aria-label="移到大類">${gs.map((x, xi) => `<option value="${xi}"${xi === gi ? ' selected' : ''}>${esc(x.name || '（未命名）')}</option>`).join('')}</select><button class="btn" data-cu="${gi}:${i}" aria-label="上移" ${i ? '' : 'disabled'}>↑</button><button class="btn" data-cd="${gi}:${i}" aria-label="下移" ${i < g.cats.length - 1 ? '' : 'disabled'}>↓</button><button class="btn" data-cx="${gi}:${i}" aria-label="刪除">✕</button></div>`).join('')}
      <div class="cerow cesub"><input data-cadd="${gi}" placeholder="＋ 在「${esc(g.name)}」新增小類，打完按 Enter" aria-label="新增小類"></div></div>`).join('');
  };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>編輯分類</h2><button class="btn" id="ceX">取消</button><button class="btn pri" id="ceSave">儲存</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:640px;margin:0 auto;width:100%">
   <div class="note">大類照公司的拜訪事件分，小類是案件、SOP、範本共用的分類。改小類名字，用到它的案件、SOP、範本會一起改過去；有東西在用的小類不能刪。<br>「理賠」「新契約」「建議書」有專屬功能，建議保留原名。</div>
   <div id="ceList"></div>
   <div class="actions"><input class="search" id="ceNewG" placeholder="新大類名稱" style="flex:1"><button class="btn" id="ceAddG">＋ 新增大類</button></div></div></div>`;
  draw();
  const at = (k) => k.split(':').map(Number);
  $('ceList').oninput = (e) => { const d = e.target.dataset; if (d.gn != null) gs[+d.gn].name = e.target.value; if (d.cn) { const [g, i] = at(d.cn); gs[g].cats[i].name = e.target.value; } };
  $('ceList').onchange = (e) => { const d = e.target.dataset; if (d.cm) { const [g, i] = at(d.cm); const [r] = gs[g].cats.splice(i, 1); gs[+e.target.value].cats.push(r); draw(); } };
  $('ceList').onkeydown = (e) => {
    const d = e.target.dataset; if (d.cadd == null || e.key !== 'Enter') return; e.preventDefault();
    const v = e.target.value.trim(); if (!v) return; if (gs.some((g) => g.cats.some((r) => r.name.trim() === v))) { toast('已經有這個小類'); return; }
    gs[+d.cadd].cats.push({ old: '', name: v }); draw(); $('ceList').querySelector(`[data-cadd="${d.cadd}"]`)?.focus();
  };
  $('ceList').onclick = (e) => {
    const b = e.target.closest('button'); if (!b) return; const d = b.dataset;
    if (d.gu) { const i = +d.gu; [gs[i - 1], gs[i]] = [gs[i], gs[i - 1]]; }
    if (d.gd) { const i = +d.gd; [gs[i + 1], gs[i]] = [gs[i], gs[i + 1]]; }
    if (d.gx) { const g = gs[+d.gx]; if (g.cats.length) { toast(`「${g.name}」裡還有小類，先把它們移到別的大類或刪掉`); return; } gs.splice(+d.gx, 1); }
    if (d.cu) { const [g, i] = at(d.cu); const a = gs[g].cats; [a[i - 1], a[i]] = [a[i], a[i - 1]]; }
    if (d.cd) { const [g, i] = at(d.cd); const a = gs[g].cats; [a[i + 1], a[i]] = [a[i], a[i + 1]]; }
    if (d.cx) { const [g, i] = at(d.cx); const r = gs[g].cats[i]; if (r.old && used(r.old)) { toast(`「${r.old}」還有 ${used(r.old)} 筆在用，先把它們改到別的小類`); return; } gs[g].cats.splice(i, 1); }
    draw();
  };
  const addG = () => { const v = $('ceNewG').value.trim(); if (!v) return; if (gs.some((g) => g.name.trim() === v)) { toast('已經有這個大類'); return; } gs.push({ old: '', name: v, cats: [] }); $('ceNewG').value = ''; draw(); };
  $('ceAddG').onclick = addG; $('ceNewG').onkeydown = (e) => { if (e.key === 'Enter') addG(); };
  $('ceX').onclick = () => (ov.innerHTML = '');
  $('ceSave').onclick = () => {
    const gnames = gs.map((g) => g.name.trim()), all = gs.flatMap((g) => g.cats), names = all.map((r) => r.name.trim());
    if (gnames.some((n) => !n) || names.some((n) => !n)) { toast('名稱不能空白'); return; }
    if (new Set(gnames).size !== gnames.length) { toast('有重複的大類名稱'); return; }
    if (new Set(names).size !== names.length) { toast('有重複的小類名稱'); return; }
    if (!names.length) { toast('至少要留一個小類'); return; }
    const m = new Map(all.filter((r) => r.old && r.old !== r.name.trim()).map((r) => [r.old, r.name.trim()]));
    if (m.size) {
      cases().forEach((c) => { if (m.has(c.cat)) { c.cat = m.get(c.cat); saveCase(c); } });
      notes().forEach((n) => { if (n.kind !== 'sop' && n.kind !== 'tpl') return; const k = catOf(n), al = n.alsoCats || []; if (m.has(k) || al.some((x) => m.has(x))) { if (m.has(k)) n.cat = m.get(k); n.alsoCats = al.map((x) => m.get(x) || x); if (n.kind === 'sop') n.v2 = true; Vault.put('notes', n); } });
      const st = Vault.get('settings', 'steps'); if (st?.map) { m.forEach((b, a) => { if (st.map[a]) { st.map[b] = st.map[a]; delete st.map[a]; } else if (STEPS[a] && !st.map[b]) st.map[b] = STEPS[a]; }); Vault.put('settings', st); }
      if (m.has(S.cat)) S.cat = m.get(S.cat); if (m.has(S.sc)) S.sc = m.get(S.sc);
    }
    Vault.put('settings', { id: 'catgroups', list: gs.map((g) => ({ name: g.name.trim(), cats: g.cats.map((r) => r.name.trim()) })) });
    Vault.put('settings', { id: 'cats', list: names }); // 給還沒更新的裝置用
    syncCats(); if (S.sg !== '全部' && S.sg !== '通用' && !GROUPS.some((g) => g.name === S.sg)) S.sg = '全部';
    ov.innerHTML = ''; App.render(); toast('分類已更新');
  };
}
// SOP、範本的分類與標籤（舊的 SOP 還沒重新存過時，從原本的「壽險·保費」這類分類推出來，不改動原資料）
const LEGACY_T = '商品·T字障';
function mapGroup(g) { if (!g) return ''; if (g === LEGACY_T) return CATS.includes('建議書') ? '建議書' : ''; const k = String(g).replace(/^壽險·/, ''); return CATS.includes(k) ? k : ''; }
const catOf = (n) => (n.kind === 'sop' && !n.v2 ? mapGroup(n.group) : n.cat || '');
const catsOf = (n) => [...new Set([catOf(n), ...(n.alsoCats || [])].filter(Boolean))]; // SOP、範本可以同時放在好幾個小類
const catsLabel = (n) => catsOf(n).join('、') || '通用';
const kindsOf = (n) => n.kinds || [];
const toolsOf = (n) => n.tools || (n.kind === 'sop' && !n.v2 && n.group === LEGACY_T ? ['T字障'] : []);
const TAGS = { kinds: { label: '壽險險種', def: ['壽險', '醫療', '儲蓄', '意外', '年金', '投資型', '旅平'], of: kindsOf }, pkinds: { label: '產險險種', def: ['車險', '住火', '旅綜', '寵物險'], of: (n) => n.pkinds || [] }, mkinds: { label: '整合行銷項目', def: ['房貸', '證券', '信用卡', '開戶', '推薦連結'], of: (n) => n.mkinds || [] }, tools: { label: '講解工具', def: ['T字障', '四象限', '帆船理論', '金三角', '28000天'], of: toolsOf } };
const sopsOf = (t) => t.sopIds || (t.sopId ? [t.sopId] : []); // 一則範本可以掛在好幾個 SOP 底下
const chOf = (n) => n.channels || (n.group ? [n.group] : []); // 範本可以同時用在 LINE、簡訊、信件…
const chPills = (n) => chOf(n).map((g) => `<span class="pill p-go">${esc(g)}</span>`).join('');
const tagList = (key) => { const l = Vault.get('settings', 'tag-' + key)?.list; return l?.length ? l : TAGS[key].def; };
function openTagEditor(key) {
  const T = TAGS[key]; let rows = tagList(key).map((n) => ({ old: n, name: n }));
  const used = (t) => notes().filter((n) => T.of(n).includes(t)).length;
  const draw = () => { $('ceList').innerHTML = rows.map((r, i) => `<div class="cerow"><input data-ci="${i}" value="${esc(r.name)}" aria-label="名稱"><span class="sub">${r.old ? used(r.old) + ' 筆' : '新的'}</span><button class="btn" data-cu="${i}" aria-label="上移" ${i ? '' : 'disabled'}>↑</button><button class="btn" data-cd="${i}" aria-label="下移" ${i < rows.length - 1 ? '' : 'disabled'}>↓</button><button class="btn" data-cx="${i}" aria-label="刪除">✕</button></div>`).join(''); };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>編輯${T.label}</h2><button class="btn" id="ceX">取消</button><button class="btn pri" id="ceSave">儲存</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:560px;margin:0 auto;width:100%"><div class="note">改名字，貼了這個標籤的筆記會一起改過去；還有筆記在用的不能刪。</div><div id="ceList"></div>
   <div class="actions"><input class="search" id="ceNew" placeholder="新增${T.label}" style="flex:1"><button class="btn" id="ceAdd">＋ 新增</button></div></div></div>`;
  draw();
  $('ceList').oninput = (e) => { const i = e.target.dataset.ci; if (i != null) rows[+i].name = e.target.value; };
  $('ceList').onclick = (e) => {
    const b = e.target.closest('button'); if (!b) return; const d = b.dataset;
    if (d.cu) { const i = +d.cu; [rows[i - 1], rows[i]] = [rows[i], rows[i - 1]]; }
    if (d.cd) { const i = +d.cd; [rows[i + 1], rows[i]] = [rows[i], rows[i + 1]]; }
    if (d.cx) { const r = rows[+d.cx]; if (r.old && used(r.old)) { toast(`還有 ${used(r.old)} 筆貼了「${r.old}」，先把標籤拿掉`); return; } rows.splice(+d.cx, 1); }
    draw();
  };
  const add = () => { const v = $('ceNew').value.trim(); if (!v) return; if (rows.some((r) => r.name.trim() === v)) { toast('已經有了'); return; } rows.push({ old: '', name: v }); $('ceNew').value = ''; draw(); };
  $('ceAdd').onclick = add; $('ceNew').onkeydown = (e) => { if (e.key === 'Enter') add(); };
  $('ceX').onclick = () => (ov.innerHTML = '');
  $('ceSave').onclick = () => {
    const names = rows.map((r) => r.name.trim());
    if (names.some((n) => !n)) { toast('名稱不能空白'); return; }
    if (new Set(names).size !== names.length) { toast('有重複的名稱'); return; }
    const m = new Map(rows.filter((r) => r.old && r.old !== r.name.trim()).map((r) => [r.old, r.name.trim()]));
    if (m.size) notes().forEach((n) => { const cur = T.of(n); if (cur.some((t) => m.has(t))) { n[key] = cur.map((t) => m.get(t) || t); Vault.put('notes', n); } });
    const fk = { kinds: 'sk', pkinds: 'spk', mkinds: 'smk', tools: 'st' }[key]; if (m.has(S[fk])) S[fk] = m.get(S[fk]);
    Vault.put('settings', { id: 'tag-' + key, list: names }); ov.innerHTML = ''; App.render(); toast(T.label + '已更新');
  };
}
const STATUS = ['進行中', '待回覆', '已結案'];
const DEFAULT_ITEMS = { 壽險: ['住院醫療', '實支實付', '住院日額', '手術', '意外醫療', '意外失能', '骨折', '重大傷病', '癌症', '長照失能', '門診'], 產險: ['車險', '住火', '旅綜', '寵物險'] , 整合行銷: ['房貸', '證券', '信用卡', '開戶', '推薦連結'] };
const LINES = ['壽險', '產險', '整合行銷'];
const MK_WORDS = ['房貸', '證券', '信用卡', '開戶', '推薦連結', '銀行'];
const P_WORDS = ['車險', '住火', '旅綜', '旅平', '寵物', '頭家壓箱寶', '產險'];
const isPItem = (x) => P_WORDS.some((w) => String(x).includes(w));
const DEFAULT_CAUSE = { '疾病': ['感染症（病毒、細菌）', '消化系統', '呼吸系統', '心血管', '腦血管／神經', '骨科／肌肉骨骼', '泌尿／腎臟', '婦科／產科', '內分泌／代謝', '腫瘤', '眼耳鼻喉', '皮膚', '牙科', '身心科', '其他疾病'], '意外': ['交通事故', '跌倒／滑倒', '運動傷害', '職業傷害', '燒燙傷', '割傷／刺傷', '撞擊／夾傷', '動物咬抓傷', '其他意外'] };
const ITEMS = { 壽險: [...DEFAULT_ITEMS.壽險], 產險: [...DEFAULT_ITEMS.產險], 整合行銷: [...DEFAULT_ITEMS.整合行銷] }, CAUSE = Object.fromEntries(Object.entries(DEFAULT_CAUSE).map(([k, v]) => [k, [...v]]));
function syncRefLists() { // 險種項目、原因可以自己改，存在設定裡
  const set = (arr, l) => { const next = l?.length ? l : null; if (next && next.join('|') !== arr.join('|')) arr.splice(0, arr.length, ...next); };
  const old = Vault.get('settings', 'items')?.list; // 舊版只有一份：產險字樣的歸產險，其他歸壽險
  LINES.forEach((ln) => { let l = Vault.get('settings', 'items-' + ln)?.list; if (!l && old && ln !== '整合行銷') l = ln === '產險' ? [...new Set([...old.filter(isPItem).map((x) => x.replace(/^產險-/, '')), ...DEFAULT_ITEMS.產險])] : old.filter((x) => !isPItem(x)); set(ITEMS[ln], l || DEFAULT_ITEMS[ln]); });
  Object.keys(CAUSE).forEach((k) => set(CAUSE[k], Vault.get('settings', 'cause-' + k)?.list || DEFAULT_CAUSE[k]));
}
// 通用的清單編輯器（改名會一起改到用到它的資料；有在用的不能刪）
function openListEditor({ title, note, list, used, rename, save }) {
  let rows = list.map((n) => ({ old: n, name: n }));
  const draw = () => { $('ceList').innerHTML = rows.map((r, i) => `<div class="cerow"><input data-ci="${i}" value="${esc(r.name)}" aria-label="名稱"><span class="sub">${r.old ? used(r.old) + ' 筆' : '新的'}</span><button class="btn" data-cu="${i}" aria-label="上移" ${i ? '' : 'disabled'}>↑</button><button class="btn" data-cd="${i}" aria-label="下移" ${i < rows.length - 1 ? '' : 'disabled'}>↓</button><button class="btn" data-cx="${i}" aria-label="刪除">✕</button></div>`).join(''); };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${esc(title)}</h2><button class="btn" id="ceX">取消</button><button class="btn pri" id="ceSave">儲存</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:560px;margin:0 auto;width:100%"><div class="note">${note || '改名字，用到它的資料會一起改過去；還有資料在用的不能刪。'}</div><div id="ceList"></div>
   <div class="actions"><input class="search" id="ceNew" placeholder="新增一項，打完按 Enter" style="flex:1"><button class="btn" id="ceAdd">＋ 新增</button></div></div></div>`;
  draw();
  $('ceList').oninput = (e) => { const i = e.target.dataset.ci; if (i != null) rows[+i].name = e.target.value; };
  $('ceList').onclick = (e) => {
    const b = e.target.closest('button'); if (!b) return; const d = b.dataset;
    if (d.cu) { const i = +d.cu; [rows[i - 1], rows[i]] = [rows[i], rows[i - 1]]; }
    if (d.cd) { const i = +d.cd; [rows[i + 1], rows[i]] = [rows[i], rows[i + 1]]; }
    if (d.cx) { const r = rows[+d.cx]; if (r.old && used(r.old)) { toast(`還有 ${used(r.old)} 筆在用「${r.old}」，先把它們改掉`); return; } rows.splice(+d.cx, 1); }
    draw();
  };
  const add = () => { const v = $('ceNew').value.trim(); if (!v) return; if (rows.some((r) => r.name.trim() === v)) { toast('已經有了'); return; } rows.push({ old: '', name: v }); $('ceNew').value = ''; draw(); };
  $('ceAdd').onclick = add; $('ceNew').onkeydown = (e) => { if (e.key === 'Enter') add(); };
  $('ceX').onclick = () => (ov.innerHTML = '');
  $('ceSave').onclick = () => {
    const names = rows.map((r) => r.name.trim());
    if (!names.length) { toast('至少要留一項'); return; }
    if (names.some((n) => !n)) { toast('名稱不能空白'); return; }
    if (new Set(names).size !== names.length) { toast('有重複的名稱'); return; }
    const m = new Map(rows.filter((r) => r.old && r.old !== r.name.trim()).map((r) => [r.old, r.name.trim()]));
    if (m.size) rename(m);
    save(names); ov.innerHTML = ''; App.render(); toast(title.replace(/^編輯/, '') + '已更新');
  };
}
// 壽險／產險是每筆資料的屬性（不是分類）：案件分壽險、產險；SOP、範本多一個「通用」
const NLINES = ['壽險', '產險', '整合行銷', '通用'];
const lineN = (n) => n.line || ((n.pkinds || []).length && !(n.kinds || []).length ? '產險' : (n.mkinds || []).length && !(n.kinds || []).length ? '整合行銷' : '通用');
const TAG_LINE = { kinds: '壽險', tools: '壽險', pkinds: '產險', mkinds: '整合行銷' }; // 每排標籤屬於哪一邊
const tagShown = (key, ln) => !ln || ln === '通用' || TAG_LINE[key] === ln;
const lineOk = (n, want) => !want || lineN(n) === want || lineN(n) === '通用';
const linePill = (ln) => (ln && ln !== '通用' ? `<span class="pill ${ln === '產險' ? 'p-wait' : ln === '整合行銷' ? 'p-mk' : 'p-go'}">${ln}</span>` : '');
const lineSeg = (cur, attr, opts) => `<div class="stseg lineseg" role="group" aria-label="壽險或產險">${opts.map((ln) => `<button type="button" class="${cur === ln ? 'on st-go' : ''}" data-${attr}="${ln}">${ln}</button>`).join('')}</div>`;
const lineOf = (c) => c.line || ((c.items || []).some((x) => ITEMS.產險.includes(x) || isPItem(x)) ? '產險' : (c.items || []).some((x) => ITEMS.整合行銷.includes(x)) ? '整合行銷' : '壽險');
function editItems(ln) {
  openListEditor({ title: `編輯${ln}的險種項目`, list: ITEMS[ln], used: (n) => cases().filter((c) => (c.items || []).includes(n)).length,
    rename: (m) => cases().forEach((c) => { if ((c.items || []).some((x) => m.has(x))) { c.items = c.items.map((x) => m.get(x) || x); saveCase(c); } }),
    save: (names) => { Vault.put('settings', { id: 'items-' + ln, list: names }); syncRefLists(); } });
}
function editCause(type) {
  openListEditor({ title: `編輯「${type}」的原因`, list: CAUSE[type], used: (n) => cases().filter((c) => c.causeType === type && c.causeDetail === n).length,
    rename: (m) => cases().forEach((c) => { if (c.causeType === type && m.has(c.causeDetail)) { c.causeDetail = m.get(c.causeDetail); saveCase(c); } }),
    save: (names) => { Vault.put('settings', { id: 'cause-' + type, list: names }); syncRefLists(); } });
}
const TPLGROUPS = ['LINE', '簡訊', '信件', '通話', '其他'];
const linkify = (html) => html.replace(/(https?:\/\/[^\s<]+)/g, (u) => `<a href="${u}" target="_blank" rel="noopener">${u.length > 60 ? u.slice(0, 57) + '…' : u}</a>`);

/* ================= 狀態與畫面 ================= */
const S = { ccolHide: (() => { try { return localStorage.getItem('crm-ccolhide') === '1'; } catch (e) { return false; } })(), railMini: (() => { try { return localStorage.getItem('crm-railmini') === '1'; } catch (e) { return false; } })(), ginvOpen: false, gview: 'table', kcolHide: (() => { try { return localStorage.getItem('crm-kcolhide') === '1'; } catch (e) { return false; } })(), kfold: (() => { try { return localStorage.getItem('crm-kfold') === '1'; } catch (e) { return false; } })(), ktable: true, kprog: '全部', kmark: '全部', ksort: 'no', kview: 'prog', kedit: false, kfromTable: false, kar: '全部', klv: '全部', gev: null, gtype: '全部', gst: '全部', gedit: false, view: 'calls' /* 年底服務件期間：打開先到服務件總表；之後改回 'cases' */, showHealth: false, tplGroup: '全部', tplCat: '全部', ksel: null, kst: '全部', kres: '', script: null, ccat: '全部', csel: null, showIds: false, sel: null, refSel: null, cat: '全部', q: '', refItem: '全部', refCause: '全部', cg: '全部', tg: '全部', sg: '全部', sc: '全部', sk: '', st: '', showDetail: false };
const NAV_KEYS = ['lgMode', 'lgF', 'lgYM', 'lgDay', 'kdtab', 'view', 'ktable', 'kview', 'ksel', 'showDetail', 'kcalling', 'khist', 'kqSnap', 'kcur', 'kmark', 'kar', 'klv', 'kprog', 'kst', 'kfromTable', 'sel', 'csel']; // 更新或重開後回到原本的頁面（30 分鐘內）
try { const nv = JSON.parse(localStorage.getItem('crm-nav') || 'null'); if (nv && Date.now() - nv.t < 30 * 60000) NAV_KEYS.forEach((k) => { if (k in nv) S[k] = nv[k]; }); } catch (e) { }
const cases = () => Vault.all('cases');
const localDay = (d = new Date()) => { const t = new Date(d); return `${t.getFullYear()}-${String(t.getMonth() + 1).padStart(2, '0')}-${String(t.getDate()).padStart(2, '0')}`; };
const nowHM = () => { const d = new Date(); return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0'); };
const cbWait = (k) => !!k.nextDate && (k.nextDate > localDay() || (k.nextDate === localDay() && !!k.nextTime && k.nextTime > nowHM())); // 還沒到約好回撥的時間
function checkCallbacks() { // 約好幾點回撥：時間到就跳提醒（畫面開著的時候）
  let due = []; try { const t = localDay(), hm = nowHM(); due = calls().filter((k) => k.nextDate === t && k.nextTime && k.nextTime <= hm && k.cbSeen !== t + ' ' + k.nextTime); } catch (e) { return; }
  let el = document.getElementById('cbAlert'); if (!due.length) { if (el) el.remove(); return; }
  if (!el) { el = document.createElement('div'); el.id = 'cbAlert'; document.body.appendChild(el); }
  el.innerHTML = due.map((k) => `<div class="cbrow">⏰ 該回撥 <b>${esc(k.name || '未填')}</b>（約 ${esc(k.nextTime)}）<button class="btn sm pri" data-cbgo="${k.id}">打開</button><button class="btn sm" data-cbx="${k.id}">知道了</button></div>`).join('');
  el.onclick = (e) => { const b = e.target.closest('button'); if (!b) return; const k = Vault.get('calls', b.dataset.cbgo || b.dataset.cbx); if (!k) return; k.cbSeen = k.nextDate + ' ' + k.nextTime; Vault.put('calls', k); if (b.dataset.cbgo) { S.view = 'calls'; S.ksel = k.id; S.ktable = false; S.showDetail = true; S.kdtab = 'call'; App.render(); window.scrollTo(0, 0); } checkCallbacks(); };
}
setInterval(checkCallbacks, 20000);
const caseDate = (c) => c.date || (c.createdAt ? localDay(c.createdAt) : '');
const byDate = (a, b) => caseDate(b).localeCompare(caseDate(a)) || (b.updatedAt || '').localeCompare(a.updatedAt || '');
const fmtDay = (d) => (d ? d.replace(/-/g, '/') : '');
const notes = () => Vault.all('notes');
const cur = () => Vault.get('cases', S.sel);
const clients = () => Vault.all('clients');
const curClient = () => Vault.get('clients', S.csel);
const saveCase = (c) => Vault.put('cases', c);
const app = $('app');
const pillCls = (s) => (s === '已結案' ? 'st-done' : s === '待回覆' ? 'st-wait' : 'st-go');
const itemCls = (s) => (s === '已結案' ? ' is-done' : s === '待回覆' ? ' is-wait' : ' is-go');
const syncHTML = (cls = '') => `<span class="sync ${cls}" data-s="${Vault.state}">${SYNC_LABEL[Vault.state] || ''}</span>`;

const App = {
  render() {
    if (App._defer) { clearTimeout(App._dt); App._dt = setTimeout(() => App.render(), 0); return; } // 改完一格跳到下一格時，等游標到新格子再重畫
    if (!Vault.db) return;
    syncCats(); syncRefLists(); if (S.cat !== '全部' && !CATS.includes(S.cat)) S.cat = '全部'; if (S.cg !== '全部' && !GROUPS.some((g) => g.name === S.cg)) S.cg = '全部';
    const v = S.view;
    app.className = 'app' + ((v === 'cases' || v === 'refs' || v === 'clients' || (v === 'calls' && !S.ktable)) ? '' : ' single') + (S.showDetail ? ' showdetail' : '') + (MOCK ? ' test' : '') + (S.railMini ? ' railmini' : '') + ((v === 'calls' && !S.ktable && S.kcolHide) || (v === 'cases' && S.ccolHide) ? ' colhide' : '');
    let h = MOCK ? '<div class="testbar">測試模式：資料只存在這台裝置，不會上傳 OneDrive</div>' : '';
    h += railHTML();
    if (v === 'clients') h += clientListHTML() + '<section class="detail split">' + clientDetailHTML() + '</section>';
    else if (v === 'cases') h += caseListHTML() + '<section class="detail split">' + caseDetailHTML() + '</section>';
    else if (v === 'calls' && S.ktable) h += '<section class="wide">' + callTableHTML() + '</section>';
    else if (v === 'calls') h += callListHTML() + '<section class="detail split">' + callDetailHTML() + '</section>';
    else if (v === 'refs') h += refListHTML() + '<section class="detail split">' + refDetailHTML() + '</section>';
    else if (v === 'uw') h += '<section class="wide">' + uwHTML() + '</section>';
    else if (v === 'quiz') h += '<section class="wide">' + quizHTML() + '</section>';
    else if (v === 'dm') h += '<section class="wide">' + dmHTML() + '</section>';
    else if (v === 'calc') h += '<section class="wide">' + calcHTML() + '</section>';
    else if (v === 'log') h += '<section class="wide">' + logHTML() + '</section>';
    else if (v === 'sop') h += '<section class="wide">' + notesHTML('sop') + '</section>';
    else if (v === 'quick') h += '<section class="wide">' + quickHTML() + '</section>';
    else if (v === 'tpl') h += '<section class="wide">' + notesHTML('tpl') + '</section>';
    else if (v === 'gifts') h += '<section class="wide">' + giftsHTML() + '</section>';
    else if (v === 'binder') h += '<section class="wide">' + binderHTML() + '</section>';
    else if (v === 'rings') h += '<section class="wide">' + ringsHTML() + '</section>';
    h += tabsHTML();
    const ae = document.activeElement, keep = ae?.id, pos = ae?.selectionStart, pos2 = ae?.selectionEnd; // 重畫後把游標放回原本那格，鍵盤才不會收起來
    const typing = ae && app.contains(ae) && (ae.tagName === 'TEXTAREA' || (ae.tagName === 'INPUT' && !['checkbox', 'radio', 'file', 'button'].includes(ae.type)));
    const keepSel = typing ? (keep ? '#' + CSS.escape(keep) : [...ae.attributes].filter((x) => x.name.startsWith('data-')).map((x) => `[${x.name}="${CSS.escape(x.value)}"]`).join('')) : '';
    const dOpen = new Map([...app.querySelectorAll('details[data-dk]')].map((d) => [d.dataset.dk, d.open])); // 點了東西重畫，收合的區塊維持原樣
    const sc = [...app.querySelectorAll('section, .list, .ktablewrap')].map((el) => [el.className, el.scrollTop, el.scrollLeft]), wy = window.scrollY; // 重畫後回到原本的捲動位置
    app.innerHTML = h;
    if (v === 'quiz' || v === 'dm') requestAnimationFrame(qzFit);
    try { const nv = { t: Date.now() }; NAV_KEYS.forEach((k) => { nv[k] = S[k]; }); localStorage.setItem('crm-nav', JSON.stringify(nv)); } catch (e) { }
    app.querySelectorAll('details[data-dk]').forEach((d) => { if (dOpen.has(d.dataset.dk)) d.open = dOpen.get(d.dataset.dk); });
    const pk = [S.view, S.sel, S.csel, S.ksel, S.rsel, S.showDetail].join('|'), same = App._pk === pk; App._pk = pk;
    if (same) { const els = [...app.querySelectorAll('section, .list, .ktablewrap')]; sc.forEach(([cn, t, l]) => { const el = els.find((e) => e.className === cn); if (el && t) el.scrollTop = t; if (el && l) el.scrollLeft = l; }); if (wy) window.scrollTo(0, wy); }
    if (keepSel && (same || keep === 'q')) { const el = app.querySelector(keepSel); if (el) { el.focus({ preventScroll: true }); try { el.setSelectionRange(pos, pos2 ?? pos); } catch (e) { } } }
    drawThumbs(); fitNotes();
    if (v === 'gifts' && S.gedit) giftSortWire();
    if (v === 'binder') binderWire();
    if (v === 'clients' && curClient()) drawEgo(curClient());
  },
};
function railHTML() {
  return `<nav class="rail" aria-label="主選單"><div class="brand"><i></i><span class="bt">工作手冊</span><button class="railtog" data-act="railtog" title="${S.railMini ? '展開選單' : '收合選單'}" aria-label="${S.railMini ? '展開選單' : '收合選單'}">${S.railMini ? '»' : '«'}</button></div>
  <button class="scanbtn" data-act="scan" title="掃描">${ICON.scan}<span class="nl">掃描</span></button>
  ${NAV.map(([k, l, i]) => `<button class="nav${S.view === k ? ' on' : ''}" data-nav="${k}" title="${l}">${ICON[i]}<span class="nl">${l}</span></button>`).join('')}
  <div class="foot">${syncHTML()}<div style="margin-top:8px">${esc(Drive.account?.username || '')}</div></div>
  <button class="nav" data-act="lock">鎖定</button></nav>`;
}
function tabsHTML() {
  const nv = (k) => NAV.find((x) => x[0] === k), t = [NAV[0], NAV[1], NAV[2], ['scan', '掃描', 'scan'], NAV[3], nv('sop'), nv('tpl'), ['more', '更多', 'more']];
  const extra = NAV.filter((x) => !t.some((y) => y[0] === x[0])), inExtra = extra.some((x) => x[0] === S.view); // 手機底下放不下的分頁收在「更多」
  return `${S.tabMore ? `<div class="tabmore">${extra.map(([k, l, i]) => `<button class="${S.view === k ? 'on' : ''}" data-nav="${k}">${ICON[i]}${l}</button>`).join('')}</div>` : ''}<nav class="tabs" aria-label="分頁">${t.map(([k, l, i]) => k === 'more' ? `<button class="tab${inExtra || S.tabMore ? ' on' : ''}" data-tabmore="1">${ICON.more}${inExtra && !S.tabMore ? esc(extra.find((x) => x[0] === S.view)[1]) : l}</button>` : k === 'scan' ? `<button class="tab scan" data-act="scan"><span class="c">${ICON.scan}</span>${l}</button>` : `<button class="tab${S.view === k ? ' on' : ''}" data-nav="${k}">${ICON[i]}${l}</button>`).join('')}</nav>`;
}
function caseSummary(c) { const a = [c.cat]; if ((c.people || []).length > 1) a.push(c.people.length + ' 人'); if (c.items?.length) a.push(c.items.slice(0, 2).join('、')); if (c.causeType) a.push(c.causeType + (c.causeDetail ? '›' + c.causeDetail : '')); return a.join(' · '); }
function filteredCases() {
  const q = S.q.trim();
  const g = S.cg !== '全部' && GROUPS.find((x) => x.name === S.cg);
  return cases().filter((c) => (!S.cline || lineOf(c) === S.cline) && (S.cat !== '全部' ? c.cat === S.cat : !g || g.cats.includes(c.cat)) && (!q || [c.client, c.title, c.notes, c.diag, c.next, ...(c.people || []).map((p) => Vault.get('clients', p.clientId)?.name || '')].join(' ').includes(q))).sort(byDate);
}
const lineFilter = (key) => `<div class="chips linefilter">${['全部', ...LINES].map((x) => `<button class="chip${(S[key] || '全部') === x ? ' on' : ''}" data-lf="${key}:${x}">${x}</button>`).join('')}</div>`;
function caseChipsHTML() { // 先選大類，再出現它的小類；只列有案件的
  const all = cases().filter((c) => !S.cline || lineOf(c) === S.cline), n = (cats) => all.filter((c) => cats.includes(c.cat)).length;
  const gs = GROUPS.filter((g) => n(g.cats)), g = GROUPS.find((x) => x.name === S.cg);
  const subs = g ? g.cats.filter((k) => n([k])) : [];
  return `${lineFilter('cline')}<div class="chips">${[['全部', all.length], ...gs.map((x) => [x.name, n(x.cats)])].map(([x, k]) => `<button class="chip${S.cg === x ? ' on' : ''}" data-cg="${esc(x)}">${esc(x)} <span class="cnt">${k}</span></button>`).join('')}<button class="chip chipedit" data-act="editcats" aria-label="編輯分類">⚙</button></div>
  ${subs.length > 1 ? `<div class="chips subchips">${[['全部', n(g.cats)], ...subs.map((k) => [k, n([k])])].map(([x, k]) => `<button class="chip${S.cat === x ? ' on' : ''}" data-cat="${esc(x)}">${esc(x)} <span class="cnt">${k}</span></button>`).join('')}</div>` : ''}`;
}
function caseListHTML() {
  const list = filteredCases();
  return `<section class="col"><div class="colhead"><h1>案件 <span style="display:flex;gap:6px"><button class="btn" data-act="ccol" title="收起名單，右邊變寬">«</button><button class="btn" data-act="newcase">＋ 新增</button></span></h1>
  <div class="mobsync">${syncHTML()}</div>
  <input class="search" id="q" placeholder="搜尋客戶、案件、備註" value="${esc(S.q)}" autocomplete="off">
  ${caseChipsHTML()}</div>
  <div class="list">${list.length ? list.map((c) => `<button class="item${c.id === S.sel ? ' on' : ''}${itemCls(c.status)}" data-sel="${c.id}" title="${esc((c.client || '') + ' · ' + (c.title || ''))}"><span class="t"><span>${esc(c.client || '未填客戶')} · ${esc(c.title || '未命名')}</span><span class="pill ${pillCls(c.status)}">${c.status}</span></span><span class="s">${fmtDay(caseDate(c))} · ${esc(caseSummary(c))}${latestStep(c) ? ' · 最新：' + esc(latestStep(c).title) : ''}</span></button>`).join('') : `<div class="empty">${cases().length ? '沒有符合的案件。' : '還沒有案件。按「＋ 新增」，或按「掃描」直接拍文件建案。'}</div>`}</div></section>`;
}
// 某些類別的案件一打開就有固定資料夾（只在還沒有任何資料夾時加，刪掉了不會再自己長回來）
const DEFAULT_FOLDERS = { 理賠: ['理賠文件', '理賠明細'], 新契約: ['準備資料'], 建議書: ['準備資料'] };
function ensureFolders(c) {
  if (c.foldersCat && c.foldersCat !== c.cat) { // 換了類別：原本的預設資料夾還是空的，就換成新類別的預設
    const old = DEFAULT_FOLDERS[c.foldersCat] || [], fs = c.folders || [];
    if (fs.length && fs.every((f) => old.includes(f) && !(c.docs || []).some((d) => d.folder === f))) { c.folders = [...(DEFAULT_FOLDERS[c.cat] || [])]; }
    c.foldersCat = c.cat; Vault.put('cases', c);
  }
  const def = DEFAULT_FOLDERS[c.cat]; if (!def) return;
  if (c.foldersInit && !c.foldersV2) { // 上一版不管有沒有自己設過都加了：已經有自己資料夾的，把加進去、還是空的預設資料夾拿掉
    c.foldersV2 = true; const own = (c.folders || []).filter((f) => !def.includes(f));
    if (own.length) c.folders = c.folders.filter((f) => !def.includes(f) || c.docs.some((d) => d.folder === f));
    Vault.put('cases', c); return;
  }
  if (c.foldersInit) return;
  c.foldersInit = c.foldersV2 = true; c.foldersCat = c.cat;
  if (!(c.folders || []).length) c.folders = [...def]; // 只有完全沒設過資料夾的才自動建
  Vault.put('cases', c);
}
function caseDetailHTML() {
  const c = cur();
  if (!c) return '<div class="empty">從左邊選一個案件，或按「掃描」直接拍文件建案。</div>';
  ensureFolders(c);
  const isClaim = c.cat === '理賠';
  const cost = +c.cost || 0, ratio = +c.ratio || 0, auto = cost && ratio ? Math.round(cost * ratio / 100) : 0;
  return `${S.ccolHide ? '<button class="btn sm kcolshow" data-act="ccol">» 名單</button>' : ''}<button class="back" data-act="back">‹ 案件列表</button>
  <div class="dhead"><input class="title" id="f_title" data-f="title" value="${esc(c.title)}" placeholder="案件名稱" aria-label="案件名稱"><span class="pill ${pillCls(c.status)}">${c.status}</span></div>
  ${c.convertedAt ? `<div class="note">由建議書轉成新契約 · ${esc(c.convertedAt)}</div>` : ''}
  ${c.cat === '建議書' && c.outcome !== '成交' ? `<div class="sec banner"><div><div style="font-weight:500">成交了嗎？</div><div class="sub">會另外開一件新契約，帶入客戶和要保人／被保險人。建議書的準備筆記留在這裡，不會混進新契約。</div></div><button class="btn pri" data-act="convert">成交，建立新契約</button></div>` : ''}
  ${c.cat === '建議書' && c.outcome === '成交' ? `<div class="note">已成交，轉成新契約${(c.links || []).map((id) => Vault.get('cases', id)).filter((x) => x && x.fromProposal === c.id).map((x) => ` <button class="linkbtn" data-gocase="${x.id}">${esc(x.title || '新契約')} ›</button>`).join('')}</div>` : ''}
  ${c.cat === '新契約' && c.status !== '已結案' && c.clientId && !casePeople(c).some((p) => (Vault.get('clients', p.clientId)?.disclosures || []).some((r) => r.caseId === c.id)) ? `<div class="sec banner warnbanner"><div><div style="font-weight:500">記得記錄告知資料</div><div class="sub">送件時填的財務、身高體重存起來，下次就不用再問。</div></div><button class="btn" data-act="casedisc">記錄告知</button></div>` : ''}
  ${c.fromProposal && Vault.get('cases', c.fromProposal) ? `<div class="note">來自建議書 <button class="linkbtn" data-gocase="${c.fromProposal}">${esc(Vault.get('cases', c.fromProposal).title || '建議書')} ›</button></div>` : ''}
  <div class="sec"><h2>基本資料</h2><div class="grid2">
   <label class="f">客戶${c.clientId && Vault.get('clients', c.clientId) ? ` <button class="clientchip" data-goclient="${c.clientId}">👤 看客戶資料 ›</button>` : ''}<input id="f_client" data-f="client" list="clientNames" autocomplete="off" value="${esc(c.client)}" placeholder="打名字，會自動帶出或建立客戶"><datalist id="clientNames">${clients().map((x) => `<option value="${esc(x.name)}">`).join('')}</datalist></label>
   <label class="f">日期<input type="date" id="f_date" data-f="date" value="${esc(caseDate(c))}"></label>
   <div class="f">類別<div class="catpick">${(() => { const g = GROUPS.find((x) => x.cats.includes(c.cat)); const gs = GROUPS.filter((x) => x.cats.length); return `<select data-catgroup aria-label="大類">${g ? '' : '<option selected>（請選大類）</option>'}${gs.map((x) => `<option${x === g ? ' selected' : ''}>${esc(x.name)}</option>`).join('')}</select><select id="f_cat" data-f="cat" aria-label="小類">${g ? '' : `<option selected>${esc(c.cat)}</option>`}${(g ? g.cats : []).map((k) => `<option${k === c.cat ? ' selected' : ''}>${esc(k)}</option>`).join('')}</select>`; })()}</div></div>
   <div class="f">業務別${lineSeg(lineOf(c), 'line', LINES)}</div>
   <div class="f">狀態<div class="stseg" role="group" aria-label="狀態">${STATUS.map((x) => `<button class="${x === c.status ? 'on ' + pillCls(x) : ''}" data-setst="${x}" aria-pressed="${x === c.status}">${x}</button>`).join('')}</div></div>
   <label class="f">下一步<input id="f_next" data-f="next" value="${esc(c.next)}" placeholder="例如：補診斷書正本"></label></div></div>
  ${lineOf(c) === '整合行銷' ? `<div class="sec"><h2>整合行銷項目</h2><div class="tags">${[...ITEMS.整合行銷, ...(c.items || []).filter((x) => !ITEMS.整合行銷.includes(x))].map((x) => `<button class="tag${(c.items || []).includes(x) ? ' on' : ''}" data-item="${esc(x)}">${esc(x)}</button>`).join('')}<button class="tag tagedit" data-edititems="整合行銷">⚙ 編輯</button></div></div>` : ''}
  ${peopleHTML(c)}
  ${timelineHTML(c)}
  ${isClaim ? `<div class="sec"><h2>理賠分類</h2>
   <div class="sub">${lineOf(c)}險種項目（可複選，上面「壽險／產險」切換）</div><div class="tags">${(() => { const L = ITEMS[lineOf(c)]; return [...L, ...c.items.filter((x) => !L.includes(x))]; })().map((x) => `<button class="tag${c.items.includes(x) ? ' on' : ''}" data-item="${esc(x)}">${esc(x)}</button>`).join('')}<button class="tag tagedit" data-edititems="${lineOf(c)}">⚙ 編輯</button></div>
   ${lineOf(c) === '產險' ? '' : `<div class="sub">原因</div><div class="tags">${Object.keys(CAUSE).map((x) => `<button class="tag${c.causeType === x ? ' on' : ''}" data-ctype="${x}">${x}</button>`).join('')}</div>
   ${c.causeType && CAUSE[c.causeType] ? `<div class="tags">${[...CAUSE[c.causeType], ...(c.causeDetail && !CAUSE[c.causeType].includes(c.causeDetail) ? [c.causeDetail] : [])].map((x) => `<button class="tag${c.causeDetail === x ? ' on' : ''}" data-cdet="${esc(x)}">${esc(x)}</button>`).join('')}<button class="tag tagedit" data-editcause="${esc(c.causeType)}">⚙ 編輯</button></div>` : ''}`}
   <label class="f">診斷／受傷情況<input id="f_diag" data-f="diag" value="${esc(c.diag)}" placeholder="例如：腳踝扭傷併骨裂，打石膏"></label></div>
  <div class="sec"><h2>理賠計算</h2><div class="calc">
   <label class="f">實際花費<input id="f_cost" inputmode="numeric" data-f="cost" value="${esc(c.cost)}" placeholder="76600"></label><span class="op">×</span>
   <label class="f">給付比例 %<input id="f_ratio" inputmode="numeric" data-f="ratio" value="${esc(c.ratio)}" placeholder="65"></label><span class="op">=</span>
   <span class="res">${auto ? auto.toLocaleString() : '—'}</span></div>
   <label class="f">實際理賠金額（有不同再填）<input id="f_payout" inputmode="numeric" data-f="payout" value="${esc(c.payout)}"></label></div>` : ''}
  ${caseDocsHTML(c)}
  ${linksHTML(c)}
  ${caseTplHTML(c)}
  ${['新契約', '建議書'].includes(c.cat) ? ncCaseHTML(c) : ''}
  <div class="sec"><h2>備註</h2><textarea id="f_notes" class="grow" data-f="notes" rows="4" aria-label="備註">${esc(c.notes)}</textarea></div>
  <div class="actions"><button class="btn pri savebtn" data-act="savenow">儲存</button>${isClaim ? `<button class="btn${c.isRef ? ' on' : ''}" data-act="ref">${c.isRef ? '✓ 已在理賠參考' : '做成理賠參考'}</button>` : ''}${c.clientId && ['新契約', '建議書', '保全', '產險'].includes(c.cat) ? '<button class="btn" data-act="casedisc">記錄財務／體況告知</button>' : ''}<button class="btn danger" data-act="delcase">刪除案件</button></div>`;
}
/* ================= 電訪 ================= */
const calls = () => Vault.all('calls');
const curCall = () => Vault.get('calls', S.ksel);
const CALL_ST = ['待撥', '再聯絡', '已約訪', '結案'];
const RESULTS = [['未接', '再聯絡'], ['已接・聊過', '再聯絡'], ['同戶已聯絡', '再聯絡'], ['約訪成功', '已約訪'], ['請我再打', '再聯絡'], ['拒絕', '結案'], ['空號／錯號', '結案'], ['其他', '再聯絡']];
const noCmp = (a, b) => { const x = parseInt(a.no, 10), y = parseInt(b.no, 10); return (isNaN(x) ? 1e9 : x) - (isNaN(y) ? 1e9 : y) || (a.name || '').localeCompare(b.name || '', 'zh-Hant'); };
const NO_ANSWER = ['未接', '空號／錯號', '其他']; // 「其他」：講不清楚、斷線…下一輪再打
const PROGS = ['未打', '未接', '已接通', '已排訪', '已見面', '不經營'];
function callProg(k) { // 這個人走到哪一關
  const logs = k.logs || [];
  if (k.met) return '已見面';
  if (k.visitDate || k.status === '已約訪') return '已排訪';
  if (k.status === '結案') return '不經營';
  if (logs.some((l) => !NO_ANSWER.includes(l.result))) return '已接通';
  return logs.length ? '未接' : '未打';
}
function callSlots(k) { // 三個時段：上午、下午、晚上，各打過沒、接了沒
  const m = { 上午: '', 下午: '', 晚上: '' };
  (k.logs || []).filter((l) => l.at).forEach((l) => { const h = new Date(l.at).getHours(), s = h < 12 ? '上午' : h < 18 ? '下午' : '晚上'; if (l.result === '同戶已聯絡' || l.result === 'LINE 已聯絡') return; if (!NO_ANSWER.includes(l.result)) m[s] = 'ok'; else if (!m[s]) m[s] = 'no'; });
  return m;
}
function callGift(k) { const gs = Vault.all('gifts').filter((g) => g.who?.type === 'call' && g.who?.id === k.id); if (gs.length) return gs.every((g) => g.status === '已送') ? '已送' : '預備'; return k.giftWith ? '同戶一份' : k.giftSkip ? '不送' : +k.giftQty > 0 || k.giftTbd ? '要' : ''; }
const CALL_FLOW = { // 服務件流程：上面三欄照時間排，中間小抄，下面收起來的設定與後續
  cols: [
    ['打之前', ['一通電話**只做三件事**：顧關係、聽一個線索、約見面。**不在電話裡賣東西。**', '**先在「標記」點年齡組**（從 60以上往下），再按「📞 開始打電話」，只帶這一組。', '**一次只打一區**，之後排拜訪才順。', '看一眼他的功課：住址、保單、年齡組。', '已加 LINE 的：**先傳 LINE 再打**：「年底準備了年曆想送您，什麼時間方便打給您？」']],
    ['電話中（四步，2～3 分鐘）', ['① 問候、身分、目的：「我是國泰的○○，負責您的保單服務。年底了，打來**確認一下您的資料**，也準備了**年曆要送您**。」', '② 確認資料、保單一句話：地址、電話、家戶、職業。保單**只講現況**：「您目前有醫療和意外，都正常有效。」意外險升級的人在這裡順帶提。', '③ 關心、聽、關鍵字：「**快年底了，今年過得還好嗎？**」**聽**到生活上的變化，順口**只提一樣**（看下面小抄），說完就停。', '④ 年曆約時間、加 LINE：「年曆想親自拿給您，**哪天方便？**我**加您 LINE** 好聯絡。」不要就道謝結束，**不追**。', '接到同戶的人：家人的資料一起問；記錄後同戶其他人會自動標「同戶已聯絡」，撥打時跳過。']],
    ['掛電話後（30 秒內記完）', ['**30 秒內記完**：結果（未接、已接・聊過、約訪成功…）。', '分級；勾家戶、職業確認。', '年曆：要、份數或不送；LINE 點一下。', '**線索寫進備註**，見面前翻需求地圖。', '按「**下一位 ›**」。', '沒接：**換時段再打**（灰＝還沒打、紅＝沒接、綠＝接了）；傳簡訊或 LINE，這一輪先跳過，**下一輪再打**；沒接的不寄年曆。']],
  ],
  cheats: [
    ['聽到線索提什麼', [['#車和出門'], ['換車、常騎車', '車險、強制險'], ['要出國', '旅綜險'], ['#家和事業'], ['買房、颱風', '住宅險'], ['自己開店', '頭家壓箱保'], ['#健康和家人'], ['家人住院、自費貴', '實支實付'], ['朋友得癌、經濟支柱', '癌症、重大傷病'], ['爸媽年紀大', '長照(失能)'], ['#人生階段'], ['結婚、小孩、房貸', '保單整理'], ['快退休', '每年有錢領'], ['#錢'], ['定存到期、領年終', '存錢'], ['想存錢又怕生病', '存錢＋保一種病'], ['在玩股票', '證券'], ['#什麼都沒聽到'], ['沒聽到線索', '保單整理（免費整理成一張表）']], '**一次只提一樣**；缺口等客戶自己問「這樣夠嗎？」再談。'],
    ['年齡挑話題', [['20-29', '實支、意外'], ['30-44', '壽險、重大疾病、癌症'], ['45-59', '長照(失能)、儲蓄'], ['60以上', '意外升級；受益人只當約見面理由']], '60以上白天打；其他晚上七、八點或假日打。'],
    ['極端客戶怎麼接', [['#不信保險'], ['「保險都是騙人的」', '不辯論，只當理賠窗口'], ['#覺得夠了'], ['「我保很多了」', '「那更需要整理，看有沒有重複繳的。」'], ['#只在意錢'], ['「我只想存錢」', '直接談存錢（保險手冊第四章）'], ['「我只做投資」', '順著談，有需要再介紹證券']], '**認同感受，不爭結論**；只賣適合他、他聽得懂的（金融消費者保護法第 9 條）。'],
  ],
  folds: [
    ['只做一次的設定', ['匯入名單：「⋯ 更多」→ 匯入名單，選公司的 PDF。', '主管給的名單：「⋯ 更多」→ 名單加標籤（意外險升級、年齡組）。', '補一位：「⋯ 更多」→ 📷 拍照新增。', '送禮專區建好年曆活動和品項。']],
    ['之後：排拜訪、送年曆、每週看一次', ['年曆到貨後，總表點「已排訪」，同一區排同一天，半天三到四家。', '見到面勾「已見面」，送禮勾「已送」；A、B 開建議書案件；有人買了再「轉成客戶」。', '每週看一次總表最上面的進度條。']],
  ],
  levels: '<b>A</b> VIP 高度優先・<b>B</b> 有預算有促約機會・<b>C-1</b> 有關鍵人物預算不夠・<b>C-2</b> 關係好觀念還沒到・<b>C-3</b> 排斥忙沒需求，用寄的',
};
const cfEm = (x) => esc(x).replace(/\*\*(.+?)\*\*/g, '<b class="cfk">$1</b>');
const cfBody = (pr) => { const F = CALL_FLOW;
  return `<div class="cf3">${F.cols.map(([h, l], i) => `<div class="cfcol"><h2>${esc(h)}</h2>${i === 1 ? `<div class="cfsteps">${l.map((x) => `<div>${cfEm(x)}</div>`).join('')}</div>` : `<ul>${l.map((x) => `<li>${cfEm(x)}</li>`).join('')}</ul>`}</div>`).join('')}</div>
   <div class="cflv">分級：${F.levels}</div>
   <div class="cfcheat">${F.cheats.map(([h, rows, foot]) => `<div class="cfcard"><h3>${esc(h)}</h3><table>${rows.map(([a, b]) => b == null ? `<tr class="cfgh"><th colspan="2">${esc(a.slice(1))}</th></tr>` : `<tr><td>${esc(a)}</td><td>→ ${esc(b)}</td></tr>`).join('')}</table><div class="cffoot">${cfEm(foot)}</div></div>`).join('')}</div>
   ${F.folds.map(([h, l]) => pr ? `<div class="cffold"><b>${esc(h)}</b><ul>${l.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></div>` : `<details class="cffold"><summary>${esc(h)}</summary><ul>${l.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`).join('')}`; };
const CALL_HEART = { goal: '今天的目標：約到 2 個願意見面聊的人', prayer: '請讓我今天打的每一通電話，都遇到願意好好說話的人。讓我聽得到他們真正需要的東西，說出口的話剛剛好，不多也不少。結果交給祢，我只負責把每一通打好。' };
const KSVC_KINDS = ['拜訪', '保全變更', '理賠', '繳費', '契約變更', '新契約', '其他'];
const KSVC_STEPS = { 拜訪: ['未訪件確認', '觀念宣導', '受益人', '保單健檢', '建議書'], 新契約: ['需求確認', '建議書', '要保書簽名', '送件', '照會補件', '承保'] }; // 選了這兩項，下面出現可以勾的步驟
function kSvcSectionHTML(k) { // 服務件幫忙辦的事（保全、理賠…）＋ 照片、PDF 備份；不用轉成客戶
  const L = (k.services || []).slice().sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  return `<details class="sec" data-dk="ksvc"${L.length ? ' open' : ''}><summary><h2 style="display:inline">辦理紀錄</h2> <span class="sub">${L.length ? L.length + ' 筆' : '幫他辦保全、理賠時，資料和照片放這裡'}</span></summary>
   ${L.map((r) => `<div class="ksvcit"><div class="ksvch"><b>${esc(fmtDay(r.date))}</b> <span class="pill p-go">${esc(r.kind || '')}</span><span style="flex:1"></span><button class="linkbtn" data-ksvc="${r.id}">編輯</button></div>${(r.done || []).length ? `<div class="ksvcdone">${r.done.map((x) => `<span class="pill p-done">✓ ${esc(x)}</span>`).join('')}</div>` : ''}${r.note ? `<div class="ksvcn">${esc(r.note)}</div>` : ''}${(r.files || []).length ? `<div class="nimgs">${r.files.map((f, i) => `<button class="nimg${f.type === 'pdf' ? ' pdfmini' : ''}" data-ksvcv="${r.id}:${i}">${f.type === 'pdf' ? 'PDF' : `<img data-fid="${f.fileId}" alt="">`}</button>`).join('')}</div>` : ''}</div>`).join('')}
   <div class="actions"><button class="btn" data-ksvc="">＋ 新增辦理紀錄</button></div></details>`;
}
function kSvcView(f) { Files.url(f.fileId).then((u) => { if (!u) { toast('檔案還沒下載下來，等一下再試'); return; } const v = document.createElement('div'); v.innerHTML = `<div class="ov" style="z-index:30"><div class="ovhead"><h2>${esc(f.name || '')}</h2><button class="btn pri">關閉</button></div>${f.type === 'pdf' ? `<iframe src="${u}" style="flex:1;width:100%;border:0;background:#fff"></iframe>` : `<div class="ovbody" style="justify-content:center"><img src="${u}" style="max-width:100%;height:auto"></div>`}</div>`; document.body.appendChild(v); v.querySelector('button').onclick = () => v.remove(); }); }
function openKSvc(k, id, draft, addedIn) {
  const old = (k.services || []).find((x) => x.id === id), r = draft || (old ? JSON.parse(JSON.stringify(old)) : { id: uid(), date: localDay(), kind: '拜訪', note: '', files: [], done: [] }), added = addedIn || [];
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${old ? '編輯' : '新增'}辦理紀錄 · ${esc(k.name || '')}</h2>${old ? '<button class="btn danger" id="svDel">刪除</button>' : ''}<button class="btn" id="svX">取消</button><button class="btn pri" id="svOk">儲存</button></div>
   <div class="ovbody" style="flex-direction:column;max-width:760px;margin:0 auto;width:100%">
    <div class="grid2"><label class="f">日期<input type="date" id="svDate" value="${esc(r.date)}"></label><label class="f">項目<select id="svKind">${KSVC_KINDS.map((x) => `<option${x === r.kind ? ' selected' : ''}>${x}</option>`).join('')}</select></label></div>
    <div id="svSteps"></div>
    <label class="f">辦了什麼<textarea id="svNote" class="grow" rows="3" placeholder="例：變更收費地址、受益人改成女兒；11/20 送件">${esc(r.note)}</textarea></label>
    <div class="sec"><h2>照片、PDF 備份 <span class="sub">申請書、證件影本會加密存在你的雲端硬碟</span></h2><div class="nimgs edit" id="svFiles"></div>
     <div class="actions"><button class="btn pri" id="svScan">📷 掃描文件</button><label class="btn">＋ 加照片或 PDF<input type="file" id="svAdd" accept="image/*,application/pdf,.pdf" multiple hidden></label><button class="btn" id="svPaste">📋 貼上</button></div><div class="sub">「掃描文件」會把拍歪的文件拉正、裁掉背景、字變清楚；已經拍好的照片也可以在裡面選「從相簿選」。</div></div></div></div>`;
  const draw = () => { const box = $('svFiles'); box.innerHTML = r.files.map((f, i) => `<div class="nimgwrap"><button class="nimg${f.type === 'pdf' ? ' pdfmini' : ''}" data-v="${i}">${f.type === 'pdf' ? 'PDF' : `<img data-fid="${f.fileId}" alt="">`}</button><button class="nimgdel" data-d="${i}" aria-label="移除">✕</button></div>`).join('') || '<span class="sub">還沒有附件</span>';
    box.querySelectorAll('img[data-fid]').forEach(async (im) => { const u = await Files.url(im.dataset.fid).catch(() => null); if (u && im.isConnected) im.src = u; });
    box.querySelectorAll('[data-v]').forEach((b) => (b.onclick = () => kSvcView(r.files[+b.dataset.v])));
    box.querySelectorAll('[data-d]').forEach((b) => (b.onclick = () => { const [f] = r.files.splice(+b.dataset.d, 1); if (f) Files.remove(f.fileId); draw(); })); };
  const addFiles = async (fs) => { for (const f of fs) { const pdf = f.type === 'application/pdf' || /\.pdf$/i.test(f.name || ''); if (!pdf && !/^image\//.test(f.type)) continue;
    const blob = pdf ? new Blob([await f.arrayBuffer()], { type: 'application/pdf' }) : await shrink(f); if (!blob) continue;
    const fileId = await Files.add(blob, f.name || '辦理資料'); added.push(fileId); r.files.push({ fileId, name: f.name || '辦理資料', type: pdf ? 'pdf' : 'img' }); draw(); } };
  draw();
  const steps = () => { const L = KSVC_STEPS[$('svKind').value] || []; r.done = r.done || []; const box = $('svSteps');
    box.innerHTML = L.length ? `<div class="f">做了哪些 <span class="sub">點一下打勾</span></div><div class="ksvcsteps">${L.map((x) => `<button type="button" class="chip${r.done.includes(x) ? ' on' : ''}" data-st="${esc(x)}">${r.done.includes(x) ? '✓ ' : ''}${esc(x)}</button>`).join('')}</div>` : '';
    box.querySelectorAll('[data-st]').forEach((b) => (b.onclick = () => { const x = b.dataset.st; r.done = r.done.includes(x) ? r.done.filter((y) => y !== x) : [...r.done, x]; steps(); })); };
  steps(); $('svKind').onchange = () => { r.done = (r.done || []).filter((x) => (KSVC_STEPS[$('svKind').value] || []).includes(x)); steps(); };
  $('svAdd').onchange = (e) => { const fs = [...e.target.files]; e.target.value = ''; addFiles(fs); };
  $('svScan').onclick = () => { r.date = $('svDate').value || r.date; r.kind = $('svKind').value; r.note = $('svNote').value; ov.onpaste = null; const back = () => openKSvc(k, id, r, added);
    openScanner(k, { names: [r.kind === '理賠' ? '理賠申請書' : '保全申請書', '附件'], filter: 'color', onCancel: back,
      onDone: async (pages) => { for (const p of pages) { const fileId = await Files.add(p.blob, p.name || '掃描'); added.push(fileId); r.files.push({ fileId, name: p.name || '掃描', type: 'img' }); if (p.url) URL.revokeObjectURL(p.url); } back(); } }); };
  $('svPaste').onclick = async () => { const fs = await clipFiles(); if (fs.length) addFiles(fs); };
  ov.onpaste = (e) => { const fs = [...(e.clipboardData?.files || [])]; if (fs.length) { e.preventDefault(); addFiles(fs); } };
  $('svX').onclick = () => { added.forEach((id) => Files.remove(id)); ov.onpaste = null; ov.innerHTML = ''; };
  if (old) $('svDel').onclick = (e) => { const b = e.currentTarget; if (!b.dataset.confirm) { b.dataset.confirm = 1; b.textContent = '再按一次確定刪除'; setTimeout(() => { if (b.isConnected) { delete b.dataset.confirm; b.textContent = '刪除'; } }, 4000); return; } r.files.forEach((f) => Files.remove(f.fileId)); k.services = k.services.filter((x) => x.id !== r.id); Vault.put('calls', k); ov.onpaste = null; ov.innerHTML = ''; App.render(); toast('已刪除'); };
  $('svOk').onclick = () => { r.date = $('svDate').value || localDay(); r.kind = $('svKind').value; r.note = $('svNote').value.trim(); r.done = (r.done || []).filter((x) => (KSVC_STEPS[r.kind] || []).includes(x)); k.services = [...(k.services || []).filter((x) => x.id !== r.id), r]; Vault.put('calls', k); ov.onpaste = null; ov.innerHTML = ''; App.render(); toast('辦理紀錄已儲存'); };
}
function kMarkSms(k, title) { // 「已傳簡訊」記在這通電話上；還沒點結果就先當作「未接」
  let cl = S.kcur?.k === k.id ? (k.logs || []).find((l) => l.id === S.kcur.l) : null;
  if (!cl) { kSetResult(k, '未接'); cl = (k.logs || []).find((l) => l.id === S.kcur?.l); }
  if (cl) { cl.sms = title || '簡訊'; Vault.put('calls', k); }
}
// 手機「上一頁」：開了全螢幕視窗時多記一筆瀏覽紀錄，按返回或左滑就關掉視窗，不會離開工作手冊
// iPad／iPhone 鍵盤：全螢幕視窗的高度跟著「鍵盤上面看得到的範圍」縮，打字的地方才不會被鍵盤蓋住
function kbFit() {
  const vv = window.visualViewport; if (!vv) return;
  const set = () => { const r = document.documentElement.style; r.setProperty('--vvh', vv.height + 'px'); r.setProperty('--vvt', vv.offsetTop + 'px'); document.body.classList.toggle('kbopen', innerHeight - vv.height > 120); };
  vv.addEventListener('resize', set); vv.addEventListener('scroll', set); set();
  const keep = (el) => { // 游標那一行保持在看得到的地方
    const body = el.closest('.ovbody'); if (!body) return;
    const er = el.getBoundingClientRect(), br = body.getBoundingClientRect();
    if (el.tagName === 'TEXTAREA') { if (el.selectionStart >= el.value.length - 1 && er.bottom > br.bottom - 12) body.scrollTop += er.bottom - br.bottom + 24; else if (er.top > br.bottom - 60) body.scrollTop += er.top - br.top - br.height / 3; }
    else if (er.top < br.top || er.bottom > br.bottom - 12) body.scrollTop += er.top - br.top - br.height / 3;
  };
  document.addEventListener('focusin', (e) => { const el = e.target; if (el.matches && el.matches('.ov input, .ov textarea')) setTimeout(() => keep(el), 350); });
  document.addEventListener('input', (e) => { const el = e.target; if (el.matches && el.matches('.ov textarea')) requestAnimationFrame(() => keep(el)); });
}
let OVH = false;
function ovWatch() {
  new MutationObserver(() => { const open = !!ov.innerHTML.trim(); if (open && !OVH) { OVH = true; history.pushState({ ov: 1 }, ''); } else if (!open && OVH) { OVH = false; if (history.state && history.state.ov) history.back(); } }).observe(ov, { childList: true });
  addEventListener('popstate', () => { if (OVH) { OVH = false; ov.innerHTML = ''; if (typeof GV !== 'undefined') GV = null; } });
}
function openSmsPicker(k) { // 選一則範本，改好再傳（iPad 會用 iPhone 的門號傳）
  const num = (k.phone || '').replace(/[^0-9+]/g, ''), fill = (t) => String(t || '').replace(/\{姓名\}/g, k.name || '');
  const rank = (n) => (chOf(n).includes('簡訊') ? 0 : chOf(n).includes('LINE') ? 1 : 2);
  const all = notes().filter((n) => n.kind === 'tpl'), cats = [...new Set(all.flatMap(catsOf))].sort((x, y) => x.localeCompare(y)), chs = TPLGROUPS.filter((c) => all.some((n) => chOf(n).includes(c)));
  let fch = '全部', fcat = '全部';
  const chipRow = (lab, list, cur, key) => `<div class="chips"><span class="sub" style="align-self:center">${lab}</span>${['全部', ...list].map((x) => `<button class="chip${cur === x ? ' on' : ''}" data-${key}="${esc(x)}">${esc(x)}</button>`).join('')}</div>`;
  const draw = () => { const q = ($('smsQ')?.value || '').trim();
    const ts = all.filter((n) => (fch === '全部' || chOf(n).includes(fch)) && (fcat === '全部' || catsOf(n).includes(fcat)) && (!q || (n.title + n.body).includes(q))).sort((a, b) => rank(a) - rank(b) || (a.title || '').localeCompare(b.title || ''));
    $('smsChips').innerHTML = chipRow('管道', chs, fch, 'smsch') + (cats.length ? chipRow('分類', cats, fcat, 'smscat') : '');
    $('smsList').innerHTML = ts.length ? ts.map((n) => `<div class="smsit"><div style="flex:1;min-width:0"><b>${esc(n.title || '未命名')}</b> <span class="sub">${esc(chOf(n).join('、'))}${catsOf(n).length ? '・' + esc(catsLabel(n)) : ''}</span><textarea class="smsbody" id="smsb_${n.id}" rows="4">${esc(fill(n.body))}</textarea></div><div class="smsgo"><button class="btn pri" data-sms="${n.id}">傳簡訊</button><button class="btn lineb" data-smsline="${n.id}">傳 LINE</button><button class="btn" data-smscp="${n.id}">只複製</button></div></div>`).join('') : '<div class="sub">沒有符合的範本。到「範本」新增一則，管道勾「簡訊」，就會排在最前面。</div>'; };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>傳簡訊給 ${esc(k.name || '')}　<span class="sub">${esc(k.phone || '')}</span></h2><button class="btn pri" id="smsX">關閉</button></div>
   <div class="ovbody" style="flex-direction:column;max-width:860px;margin:0 auto;width:100%"><input id="smsQ" placeholder="搜尋範本，例如：LINE、年曆" autocomplete="off"><div id="smsChips"></div><div class="sub">內容可以直接在框裡改（例如把「先生/小姐」改掉），改完再按「傳簡訊」。這裡改的不會動到原本的範本。按「傳簡訊」只會打開簡訊、帶入內容，還要你自己按傳送。</div><div id="smsList"></div></div></div>`;
  draw(); $('smsQ').oninput = draw; $('smsX').onclick = () => { ov.innerHTML = ''; };
  $('smsChips').onclick = (e) => { const b = e.target.closest('button'); if (!b) return; if (b.dataset.smsch) fch = b.dataset.smsch; if (b.dataset.smscat) fcat = b.dataset.smscat; draw(); };
  $('smsList').onclick = async (e) => { const b = e.target.closest('button'); if (!b) return; const id = b.dataset.sms || b.dataset.smscp || b.dataset.smsline; const text = $('smsb_' + id)?.value || '';
    try { await navigator.clipboard.writeText(text); } catch (er) { }
    if (b.dataset.smscp) { toast('已複製，可以貼到 LINE 或簡訊'); return; }
    if (b.dataset.smsline) { kMarkSms(k, 'LINE・' + (Vault.get('notes', id)?.title || '訊息')); App.render(); location.href = 'https://line.me/R/share?text=' + encodeURIComponent(text); toast('已打開 LINE，選好朋友再按傳送'); return; }
    kMarkSms(k, Vault.get('notes', id)?.title || '簡訊'); App.render();
    location.href = `sms:${num}${/iPad|iPhone|Mac/.test(navigator.userAgent) ? '&' : '?'}body=${encodeURIComponent(text)}`; toast('已打開簡訊，確認後再按傳送'); };
}

function openTagPicker(k) { // 點一下就幫這位加／拿掉標籤；標籤會變成總表上的篩選
  const draw = () => { const all = [...new Set([...callTags(), ...(k.tags || [])])].filter((t) => !isAgeTag(t)).sort((a, b) => a.localeCompare(b));
    $('tgList').innerHTML = all.length ? all.map((t) => `<button class="chip${(k.tags || []).includes(t) ? ' on' : ''}" data-tg="${esc(t)}">${(k.tags || []).includes(t) ? '✓ ' : ''}${esc(t)}</button>`).join('') : '<span class="sub">還沒有標籤，在下面打一個新的</span>'; };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${esc(k.name || '')} 的標籤</h2><button class="btn pri" id="tgX">好了</button></div>
   <div class="ovbody" style="flex-direction:column;max-width:720px;margin:0 auto;width:100%"><div class="sub">點一下加上，再點一下拿掉。加了標籤，總表「標記」那排就能一鍵篩出這群人。</div><div class="chips" id="tgList"></div>
   <div style="display:flex;gap:8px"><input id="tgNew" placeholder="新標籤，例如：姿慧姊姊的件" autocomplete="off" style="flex:1"><button class="btn" id="tgAdd">加上</button></div></div></div>`;
  const tog = (t) => { const has = (k.tags || []).includes(t); k.tags = has ? k.tags.filter((x) => x !== t) : [...new Set([...(k.tags || []), t])]; Vault.put('calls', k); draw(); };
  const add = () => { const t = $('tgNew').value.trim(); if (!t) return; if (!(k.tags || []).includes(t)) tog(t); $('tgNew').value = ''; };
  draw(); $('tgList').onclick = (e) => { const b = e.target.closest('[data-tg]'); if (b) tog(b.dataset.tg); };
  $('tgAdd').onclick = add; $('tgNew').onkeydown = (e) => { if (e.key === 'Enter' && !e.isComposing) add(); };
  $('tgX').onclick = () => { ov.innerHTML = ''; App.render(); };
}

const CLUEQ_DEFAULT = { foot: '電話裡只問、只聽、只記，**不提商品**。聽到就說：「這個我幫您整理一下，**送年曆時順便跟您說**。」\n什麼都沒聽到：「我幫您把保單**免費整理成一張表**，送年曆時帶給您。」', qs: [
  { id: 'q_addr', kind: 'base', title: '地址', ask: '「還住這邊嗎？是自己的房子嗎？」', opts: [['沒變', ''], ['搬家', '住址要更新'], ['買房', '住宅險、房貸保障'], ['租房', '']] },
  { id: 'q_job', kind: 'base', title: '職業', ask: '「還在○○上班嗎？」', opts: [['沒變', ''], ['換工作', '職業類別要更新；團保可能變少 → 實支實付'], ['自己開店', '頭家壓箱保'], ['快退休', '年金（退休後每年領）'], ['已退休', '長照（失能）、存錢']] },
  { id: 'q_home', kind: 'base', title: '家戶', ask: '「年曆寄給您，還是家裡其他人收？家裡幾個人住？」', opts: [['剛結婚', '保單整理'], ['有小孩', '保單整理、小孩的保障'], ['有房貸', '壽險（房貸保障）'], ['爸媽年紀大', '長照（失能）']] },
  { id: 'q_car', kind: 'base', title: '交通', ask: '「平常出門是騎車還是開車？」', opts: [['騎車', '車險、強制險、意外'], ['開車', '車險、強制險'], ['大眾運輸', ''], ['常出國', '旅綜險']] },
  { id: 'q_other', kind: 'pol', title: '其他公司', ask: '「除了國泰，其他公司還有保險嗎？我可以**一起幫您整理成一張表**。」', opts: [['沒有', ''], ['有，不清楚內容', '保單整理（可請他用「保險存摺」查全部保單）'], ['有，想一起整理', '保單整理：見面時帶保單或拍照'], ['不想談', '']] },
  { id: 'q_a20', kind: 'age', age: '20-29', title: '20-29', ask: '「這張是爸媽幫您保的吧？現在自己在工作了嗎？」', opts: [['剛出社會', '實支實付、意外'], ['還在讀書', ''], ['騎車通勤', '意外、車險']] },
  { id: 'q_a30', kind: 'age', age: '30-44', title: '30-44', ask: '「這幾年家裡有新成員嗎？」', opts: [['結婚', '保單整理'], ['有小孩', '保單整理、小孩的保障'], ['買房、房貸', '壽險（房貸保障）、住宅險']] },
  { id: 'q_a45', kind: 'age', age: '45-59', title: '45-59', ask: '「爸媽身體都還好嗎？」', opts: [['爸媽年紀大', '長照（失能）'], ['爸媽住院過', '實支實付、長照'], ['快退休', '年金（退休後每年領）']] },
  { id: 'q_a60', kind: 'age', age: '60以上', title: '60以上', ask: '「最近還常出門走走嗎？」', opts: [['常出門', '意外升級'], ['有孫子', '存錢給孫'], ['身體有狀況', '長照（失能）']] },
  { id: 'q_hear', kind: 'hear', title: '保障', ask: '聽到才點：身體、家人的擔心', opts: [['家人住院、自費貴', '實支實付'], ['朋友得癌', '癌症、重大傷病'], ['家裡經濟支柱', '壽險、癌症、重大傷病']] },
  { id: 'q_hear2', kind: 'hear', title: '理財', ask: '聽到才點：錢的規劃', opts: [['定存到期、領年終', '存錢'], ['想存錢又怕生病', '存錢＋保一種病'], ['在玩股票', '證券'], ['自己開店', '頭家壓箱保']] },
  { id: 'q_act', kind: 'end', title: '⑥ 單位活動邀約', ask: '「我們通訊處**每個月都有客戶活動**，像手作 DIY、舒壓日、美食趴，最近一場是 **12/6 聖誕花圈 DIY**。歡迎您和家人一起來，**活動資訊我用 LINE 傳您**？」', opts: [['有興趣', '傳年度活動表、幫他報名'], ['看時間', '有喜歡的主題再約'], ['帶家人來', '轉介紹機會'], ['不用', '']] },
  { id: 'q_unv', kind: 'tag', tag: '未訪件', title: '⑦ 未訪件確認', ask: '前面都婉拒的話：「沒關係！年底前公司要完成**保戶聯繫確認**，不然會**再換人打給您**。可以請您在國泰人壽 App 幫我按個確認嗎？**我傳步驟圖給您**。」', opts: [['願意用 App 確認', '傳 App 步驟圖'], ['加 LINE 再說', '加 LINE、傳步驟圖'], ['願意見面', '排訪'], ['都不要', '記下來，不再追']] }] };
const KQX = { q_addr: ['產險'], q_job: ['產險', '團險'], q_home: ['銀行'], q_car: ['車險', '旅平險'], q_a20: ['車險'], q_a30: ['產險', '銀行'], q_hear2: ['銀行', '證券', '信用卡', '投信'] }; // 題目旁的小符號：這題聽到的可以轉介集團哪條線
CLUEQ_DEFAULT.qs.forEach((q) => { if (KQX[q.id]) q.x = [...KQX[q.id]]; });
const XICON = { 車險: '🚗', 產險: '🏠', 旅平險: '✈️', 銀行: '🏦', 證券: '📈', 信用卡: '💳', 投信: '📊', 團險: '👥' };
const kqxHTML = (q) => (q.x || []).length ? `<span class="kqx">${q.x.map((n) => `<span class="kqxb">${XICON[n] || '🔗'}${esc(n)}</span>`).join('')}</span>` : '';
const kqxParse = (s) => String(s || '').split(/[、,，\s]+/).map((x) => x.trim()).filter(Boolean);
const clueQ = () => { const q = Vault.get('settings', 'clueq'); if (!q) return CLUEQ_DEFAULT;
  if (!q.x1) { q.qs.forEach((x) => { if (x.x === undefined && KQX[x.id]) x.x = [...KQX[x.id]]; }); q.x1 = true; Vault.put('settings', q); }
  if (!q.hear2) { const h = q.qs.find((x) => x.id === 'q_hear'); if (h && !q.qs.some((x) => x.id === 'q_hear2')) { const money = /定存|年終|存錢|股票|開店|錢/; const m = h.opts.filter(([l, x]) => money.test(l + (x || ''))); // 聽到才點分成保障、理財
      h.opts = h.opts.filter((o) => !m.includes(o)); h.title = '保障'; h.ask = '聽到才點：身體、家人的擔心'; q.qs.splice(q.qs.indexOf(h) + 1, 0, { id: 'q_hear2', kind: 'hear', title: '理財', ask: '聽到才點：錢的規劃', opts: m }); }
    q.hear2 = true; Vault.put('settings', q); }
  if (!q.end1) { if (!q.qs.some((x) => x.id === 'q_act')) { const i = q.qs.findIndex((x) => x.kind === 'tag'); q.qs.splice(i < 0 ? q.qs.length : i, 0, { id: 'q_act', kind: 'end', title: '⑥ 單位活動邀約', ask: '「我們通訊處**每個月都有客戶活動**，像手作 DIY、舒壓日、美食趴，最近一場是 **12/6 聖誕花圈 DIY**。歡迎您和家人一起來，**活動資訊我用 LINE 傳您**？」', opts: [['有興趣', '傳年度活動表、幫他報名'], ['看時間', '有喜歡的主題再約'], ['帶家人來', '轉介紹機會'], ['不用', '']] }); } const u = q.qs.find((x) => x.id === 'q_unv'); if (u && u.title === '⑥ 未訪件確認') u.title = '⑦ 未訪件確認'; q.end1 = true; Vault.put('settings', q); } // ⑥ 單位活動邀約；未訪件確認改成⑦
  if (!q.tag1) { if (!q.qs.some((x) => x.id === 'q_unv')) q.qs.push({ id: 'q_unv', kind: 'tag', tag: '未訪件', title: '⑦ 未訪件確認', ask: '前面都婉拒的話：「沒關係！年底前公司要完成**保戶聯繫確認**，不然會**再換人打給您**。可以請您在國泰人壽 App 幫我按個確認嗎？**我傳步驟圖給您**。」', opts: [['願意用 App 確認', '傳 App 步驟圖'], ['加 LINE 再說', '加 LINE、傳步驟圖'], ['願意見面', '排訪'], ['都不要', '記下來，不再追']] }); q.tag1 = true; Vault.put('settings', q); } // 只給「未訪件」的人：⑥ 未訪件確認
  if (!q.pol1) { if (!q.qs.some((x) => x.id === 'q_other')) { const i = q.qs.findIndex((x) => x.kind === 'age'); q.qs.splice(i < 0 ? q.qs.length : i, 0, { id: 'q_other', kind: 'pol', title: '其他公司', ask: '「除了國泰，其他公司還有保險嗎？我可以**一起幫您整理成一張表**。」', opts: [['沒有', ''], ['有，不清楚內容', '保單整理（可請他用「保險存摺」查全部保單）'], ['有，想一起整理', '保單整理：見面時帶保單或拍照'], ['不想談', '']] }); } q.pol1 = true; Vault.put('settings', q); } // 保單現況：加一題「其他公司的保險」
  return q; };
const KQKIND = { base: '每個人都問', pol: '保單現況（③ 後面，每個人都問）', end: '⑤ 後面，每個人都問（例如活動邀約）', tag: '只給某個標籤的人（⑤ 後面）', age: '照年齡（只出現他那組）', hear: '聽到才點（保障、理財）' };
function kqRowHTML(k, q) { // 客戶頁：一題一列，點選＋自己打字
  const a = (k.clues || {})[q.id] || {}, sel = (a.sel || []).map((x) => x[0]), hints = (a.sel || []).map((x) => x[1]).filter(Boolean);
  return `<div class="kq"><div class="kqh"><b>${esc(q.title)}</b>${kqxHTML(q)} <span class="kqask">${cfEm(q.ask || '')}</span></div><div class="kqo">${q.opts.map(([l]) => `<button class="tag sm${sel.includes(l) ? ' on' : ''}" data-kq="${q.id}" data-ko="${esc(l)}">${esc(l)}</button>`).join('')}<input class="kqn" data-kqn="${q.id}" value="${esc(a.note || '')}" placeholder="其他／補充"></div>${hints.length ? `<div class="kqhint">見面可聊：${hints.map(esc).join('；')}</div>` : ''}</div>`;
}
const kVisits = (k) => (k.visits || []).slice().sort((a, b) => (b.date || '').localeCompare(a.date || ''));
const kLastVisit = (k) => kVisits(k)[0];
function kVisitHTML(k) { // 記錄分頁：拜訪紀錄，一次拜訪一筆
  const vs = kVisits(k);
  return `<details class="sec" data-dk="kvisit" open><summary><h2 style="display:inline">拜訪紀錄</h2> <span class="sub">${vs.length ? `${vs.length} 次・最近 ${fmtDay(vs[0].date)}` : '還沒拜訪過'}</span></summary>
   <div class="kvlist">${vs.map((v) => `<div class="kvit"><div class="kvh"><b>${fmtDay(v.date)}</b>${v.place ? `<span class="sub">${esc(v.place)}</span>` : ''}${(v.gifts || []).map((g) => `<span class="pill">${esc(g)}</span>`).join('')}<span style="flex:1"></span><button class="linkbtn" data-kvedit="${v.id}">修改</button><button class="linkbtn" data-kvdel="${v.id}">刪除</button></div>${v.talk ? `<div class="kvt">${esc(v.talk)}</div>` : ''}${v.next ? `<div class="kvn">下一步：${esc(v.next)}</div>` : ''}</div>`).join('')}</div>
   <button class="btn sm pri" data-act="kvadd">＋ 記一次拜訪</button></details>`;
}
function openVisitForm(k, v) {
  const isNew = !v; v = v ? { ...v } : { id: uid(), date: localDay(), place: '', gifts: [], talk: '', next: '' };
  const G = ['年曆', '禮物', '資料', '保單健檢'];
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${isNew ? '記一次拜訪' : '修改拜訪紀錄'} · ${esc(k.name || '')}</h2><button class="btn" id="kvX">取消</button><button class="btn pri" id="kvS">儲存</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:620px;margin:0 auto;width:100%">
   <div class="grid2"><label class="f">日期<input type="date" id="kv_date" value="${esc(v.date)}"></label><label class="f">地點<input id="kv_place" value="${esc(v.place)}" placeholder="例如：家裡、公司、咖啡廳"></label></div>
   <div class="f"><span>帶了什麼</span><div class="tags" id="kv_g">${G.map((g) => `<button type="button" class="tag${v.gifts.includes(g) ? ' on' : ''}" data-g="${g}">${v.gifts.includes(g) ? '✓ ' : ''}${g}</button>`).join('')}</div></div>
   <label class="f">聊了什麼<textarea id="kv_talk" class="grow" rows="5" placeholder="例如：女兒明年結婚；想了解長照；對美元保單有興趣">${esc(v.talk)}</textarea></label>
   <label class="f">下一步<input id="kv_next" value="${esc(v.next)}" placeholder="例如：一月初帶建議書再去一次"></label>
   <label class="f">下次聯絡（會出現在名單的「下次」）<input type="date" id="kv_nd" value="${esc(k.nextDate || '')}"></label>
  </div></div>`;
  fitNotes();
  $('kv_talk').oninput = (e) => fitNote(e.target);
  $('kv_g').onclick = (e) => { const b = e.target.closest('[data-g]'); if (!b) return; const on = b.classList.toggle('on'); b.textContent = (on ? '✓ ' : '') + b.dataset.g; };
  $('kvX').onclick = () => (ov.innerHTML = '');
  $('kvS').onclick = () => {
    v.date = $('kv_date').value || localDay(); v.place = $('kv_place').value.trim(); v.talk = $('kv_talk').value.trim(); v.next = $('kv_next').value.trim();
    v.gifts = [...$('kv_g').querySelectorAll('.tag.on')].map((b) => b.dataset.g);
    k.visits = [...(k.visits || []).filter((x) => x.id !== v.id), v]; k.met = true; if (!k.visitDate) k.visitDate = v.date;
    if ($('kv_nd').value !== (k.nextDate || '')) k.nextDate = $('kv_nd').value;
    Vault.put('calls', k); ov.innerHTML = ''; App.render(); toast(isNew ? '已記下這次拜訪' : '已修改');
  };
}
function kqAnswersHTML(k) { // 記錄分頁：問卷答案（題目改過或刪掉也照樣留著）
  const C = Object.entries(k.clues || {}).filter(([, a]) => (a.sel || []).length || a.note); if (!C.length) return '';
  return `<div class="sec kqans"><h2>問到的線索</h2>${C.map(([, a]) => `<div><b>${esc(a.t || '')}</b>：${(a.sel || []).map((x) => esc(x[0]) + (x[1] ? `<span class="sub">（${esc(x[1])}）</span>` : '')).join('、')}${a.note ? `${(a.sel || []).length ? '；' : ''}${esc(a.note)}` : ''}</div>`).join('')}</div>`;
}
const KQPYR = [ // 由上往下畫，最底層是醫療；用「見面可聊」的字自動分類
  ['證券', '（三）證券投資', /證券|股票/], ['產險', '（二）產險：住宅、車、旅行、店家', /車險|強制|旅綜|旅平|住宅|火險|地震|頭家|壓箱|寵物|責任/],
  ['壽儲', '④ 壽險・儲蓄・投資・傳承', /壽險|存錢|儲蓄|年金|投資型|傳承|給孫|教育/], ['長照', '③ 長照（失能）', /長照|失能/], ['重傷', '② 重大傷病・癌症', /癌|重大傷病|保一種病/], ['醫療', '① 醫療・意外（實支實付）', /實支|醫療|意外/],
  ['服務', '服務：資料更新、保單整理', /保單整理|更新|團保|職業類別/]];
function kqTemplateHTML() { // 流程頁：問卷一覽，一題一張小卡
  const Q = clueQ(), grp = (kind) => Q.qs.filter((q) => q.kind === kind);
  const card = (q) => `<div class="kqc"><div class="kqct">${esc(q.title)}${kqxHTML(q)}</div><div class="kqca">${cfEm(q.ask || '')}</div>${q.opts.map(([l, h]) => `<div class="kqco"><span class="kqcl">${esc(l)}</span>${h ? `<span class="kqch">${esc(h)}</span>` : ''}</div>`).join('')}</div>`;
  const V = S.kqv || '金字塔', seg = `<div class="kqvseg"><span class="sub">檢視</span>${['金字塔', '總表', '分組'].map((v) => `<button class="tag sm${V === v ? ' on' : ''}" data-kqv="${v}">${v}</button>`).join('')}</div>`;
  const foot = Q.foot ? `<div class="kclue3">${String(Q.foot).split('\n').map((x) => `<div>${cfEm(x)}</div>`).join('')}</div>` : '';
  if (V === '總表') return seg + `<table class="cftab kqtab"><tr><th>類型</th><th>題目</th><th>怎麼問</th><th>他如果說 → 見面可聊</th></tr>${Q.qs.map((q) => `<tr class="kqr-${q.kind}"><td>${esc({ base: '每個人', age: '照年齡', hear: '聽到才點' }[q.kind] || '')}</td><td><b>${esc(q.title)}</b></td><td>${cfEm(q.ask || '')}</td><td>${q.opts.map(([l, h]) => `<span class="kqcl">${esc(l)}</span>${h ? `<span class="kqch">${esc(h)}</span>` : ''}`).join('　')}</td></tr>`).join('')}</table>` + foot;
  if (V === '金字塔') { // 表頭兩層：基本資料（地址、職業…）｜照年齡（各組一欄）｜聽到才點
    const G = [['基本資料', Q.qs.filter((q) => q.kind === 'base').map((q) => [q.title, q])], ['保單現況', Q.qs.filter((q) => q.kind === 'pol').map((q) => [q.title, q])], ['⑤ 後面', Q.qs.filter((q) => q.kind === 'end').map((q) => [q.title, q])], ['只給標籤', Q.qs.filter((q) => q.kind === 'tag').map((q) => [q.title + '（' + (q.tag || '') + '）', q])], ['照年齡', Q.qs.filter((q) => q.kind === 'age').map((q) => [q.age || q.title, q])], ['聽到才點', Q.qs.filter((q) => q.kind === 'hear').map((q) => [q.title, q])]].filter(([, c]) => c.length);
    const cols = G.flatMap(([g, c]) => c.map(([t, q], i) => ({ g, t, q, first: i === 0 })));
    const cell = (re, q) => q.opts.filter(([, h]) => re.test(h || '')).map(([l]) => `<span class="kqcl">${esc(l)}</span>`).join('');
    const sub = G.every(([g, c]) => c.length === 1 && !c[0][0]);
    return seg + `<div class="sub" style="margin:2px 0 4px">由下往上看：最底層先補醫療；客戶說的話對到哪一層，見面就聊那一層</div><div class="scroll"><table class="cftab kqpyr"><tr><th rowspan="2" class="kqpl">見面可聊</th>${G.map(([g, c]) => `<th class="kqgh kqgh-${g}" colspan="${c.length}"${c.length === 1 && !c[0][0] ? ' rowspan="2"' : ''}>${esc(g)}</th>`).join('')}</tr>
     <tr>${cols.filter((c) => c.t).map((c) => `<th class="kqsh${c.first ? ' kqgs' : ''}">${esc(c.t)}</th>`).join('')}</tr>${sub ? '' : ''}
     ${KQPYR.map(([k, lab, re]) => `<tr class="kqp-${k}"><td class="kqpl"><b>${esc(lab)}</b></td>${cols.map((c) => `<td class="${c.first ? 'kqgs' : ''}">${cell(re, c.q)}</td>`).join('')}</tr>`).join('')}</table></div>` + foot; }
  if (V === '依商品') { const m = new Map(); Q.qs.forEach((q) => q.opts.forEach(([l, h]) => String(h || '').split(/[、；;]|→/).map((x) => x.replace(/（[^）]*）|\([^)]*\)/g, '').trim()).filter(Boolean).forEach((pr) => { if (!m.has(pr)) m.set(pr, []); m.get(pr).push(`${q.kind === 'hear' ? '' : q.title + '：'}${l}`); })));
    return seg + `<div class="sub" style="margin:2px 0 4px">想聊某個商品，看他回答什麼會帶到它</div><table class="cftab kqtab"><tr><th>見面可聊</th><th>哪些回答會帶到</th></tr>${[...m].sort((a, b) => b[1].length - a[1].length).map(([pr, ls]) => `<tr><td><b class="cfk">${esc(pr)}</b></td><td>${ls.map((x) => `<span class="kqcl">${esc(x)}</span>`).join(' ')}</td></tr>`).join('')}</table>` + foot; }
  return seg + ['base', 'age', 'hear'].filter((x) => grp(x).length).map((kind) => `<div class="kqg kqg-${kind}"><div class="kqgt">${KQKIND[kind]}</div><div class="kqcs">${grp(kind).map(card).join('')}</div></div>`).join('') + (Q.foot ? `<div class="kclue3">${String(Q.foot).split('\n').map((x) => `<div>${cfEm(x)}</div>`).join('')}</div>` : '');
}
const KQAG = ['20-29', '30-44', '45-59', '60以上'];
const kqEdRow = (q) => `<div class="kqed" data-qid="${esc(q.id)}"><div class="cfebh"><select class="qk">${Object.entries(KQKIND).map(([v, l]) => `<option value="${v}"${q.kind === v ? ' selected' : ''}>${l}</option>`).join('')}</select><select class="qa"${q.kind === 'age' ? '' : ' style="display:none"'}>${KQAG.map((a) => `<option${q.age === a ? ' selected' : ''}>${a}</option>`).join('')}</select><select class="qg"${q.kind === 'tag' ? '' : ' style="display:none"'}>${[...new Set([q.tag, ...callTags().filter((t) => !isAgeTag(t))].filter(Boolean))].map((t) => `<option${q.tag === t ? ' selected' : ''}>${esc(t)}</option>`).join('')}</select><input class="qt" value="${esc(q.title)}" placeholder="題目"><span style="flex:1"></span><button type="button" class="btn sm" data-qmv="-1">↑</button><button type="button" class="btn sm" data-qmv="1">↓</button><button type="button" class="btn sm danger" data-qrm>✕</button></div>
  <input class="qq" value="${esc(q.ask)}" placeholder="怎麼問，例如：「還住這邊嗎？」"><input class="qx" value="${esc((q.x || []).join('、'))}" placeholder="小符號（集團轉介）：車險、產險、銀行、證券、信用卡、投信"><textarea class="qo" rows="${Math.max(2, q.opts.length)}" placeholder="一行一個選項：選項 → 見面可聊">${esc(q.opts.map(([l, h]) => (h ? `${l} → ${h}` : l)).join('\n'))}</textarea></div>`;
function kqEdWire(root) { // 排版裡的問卷：上下移、刪除、改類型
  root.onclick = (e) => { const b = e.target.closest('button'); if (!b) return; const row = b.closest('.kqed');
    if (b.dataset.qmv && row) { const sib = b.dataset.qmv === '-1' ? row.previousElementSibling : row.nextElementSibling; if (sib?.classList.contains('kqed')) b.dataset.qmv === '-1' ? sib.before(row) : sib.after(row); }
    else if ('qrm' in b.dataset && row) { if (!b.dataset.ok) { b.dataset.ok = 1; b.textContent = '確定刪？'; return; } row.remove(); }
    else if ('qadd' in b.dataset) { b.insertAdjacentHTML('beforebegin', kqEdRow({ id: 'q_' + uid(), kind: 'base', title: '', ask: '', opts: [] })); b.previousElementSibling.querySelector('.qt').focus(); } };
  root.onchange = (e) => { if (e.target.classList.contains('qk')) { const r = e.target.closest('.kqed'); r.querySelector('.qa').style.display = e.target.value === 'age' ? '' : 'none'; const g = r.querySelector('.qg'); if (g) g.style.display = e.target.value === 'tag' ? '' : 'none'; } };
}
function kqEdRead(root) { return { foot: root.querySelector('.qfoot')?.value || '', qs: [...root.querySelectorAll('.kqed')].map((el) => { const kind = el.querySelector('.qk').value, age = kind === 'age' ? el.querySelector('.qa').value : '', tag = kind === 'tag' ? el.querySelector('.qg')?.value || '' : '';
  return { id: el.dataset.qid, kind, age, ...(tag ? { tag } : {}), title: el.querySelector('.qt').value.trim() || age, ask: el.querySelector('.qq').value.trim(), x: kqxParse(el.querySelector('.qx')?.value), opts: el.querySelector('.qo').value.split('\n').map((x) => x.trim()).filter(Boolean).map((x) => { const [l, ...h] = x.split(/\s*→\s*/); return [l.trim(), h.join(' → ').trim()]; }) }; }).filter((q) => q.title) }; }
function editClueQ() { // 問卷題目編輯：改這裡不會動到已經填好的客戶答案
  const Q = JSON.parse(JSON.stringify(clueQ())), AG = ['20-29', '30-44', '45-59', '60以上'];
  const row = (q, i) => `<div class="cfeb" data-i="${i}"><div class="cfebh"><select class="qk">${Object.entries(KQKIND).map(([v, l]) => `<option value="${v}"${q.kind === v ? ' selected' : ''}>${l}</option>`).join('')}</select><select class="qa"${q.kind === 'age' ? '' : ' style="display:none"'}>${AG.map((a) => `<option${q.age === a ? ' selected' : ''}>${a}</option>`).join('')}</select><input class="cfet qt" value="${esc(q.title)}" placeholder="題目，例如：地址"><span style="flex:1"></span><button class="btn sm" data-mv="-1"${i ? '' : ' disabled'}>↑</button><button class="btn sm" data-mv="1"${i < Q.qs.length - 1 ? '' : ' disabled'}>↓</button><button class="btn sm danger" data-rm>✕</button></div>
    <input class="cfex qq" value="${esc(q.ask)}" placeholder="怎麼問，例如：「還住這邊嗎？」" style="margin-bottom:6px"><input class="cfex qx" value="${esc((q.x || []).join('、'))}" placeholder="小符號（集團轉介）：車險、產險、銀行、證券、信用卡、投信" style="margin-bottom:6px"><textarea class="cfex qo" rows="${Math.max(3, q.opts.length + 1)}" placeholder="一行一個選項：選項 → 見面可聊">${esc(q.opts.map(([l, h]) => (h ? `${l} → ${h}` : l)).join('\n'))}</textarea></div>`;
  const draw = () => { ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>問卷題目</h2><button class="btn" id="qRe">還原預設</button><button class="btn" id="qC">取消</button><button class="btn pri" id="qS">完成</button></div>
   <div class="ovbody" style="flex-direction:column;max-width:900px;margin:0 auto;width:100%"><div class="note">這裡是標準模板，每個客戶的「電訪」分頁都照這裡出題。選項一行一個，寫成「選項 → 見面可聊」。<b>改這裡不會動到已經填好的客戶答案。</b></div>
   ${Q.qs.map(row).join('')}<div class="actions"><button class="btn" id="qAdd">＋ 新增一題</button></div>
   <label class="f">最下面的提醒<textarea class="cfex" id="qFoot" rows="3">${esc(Q.foot || '')}</textarea></label></div></div>`;
    ov.querySelectorAll('.cfeb').forEach((el) => { const i = +el.dataset.i;
      el.querySelector('.qk').onchange = (e) => { el.querySelector('.qa').style.display = e.target.value === 'age' ? '' : 'none'; };
      el.querySelectorAll('[data-mv]').forEach((x) => (x.onclick = () => { read(); const j = i + +x.dataset.mv; [Q.qs[i], Q.qs[j]] = [Q.qs[j], Q.qs[i]]; draw(); }));
      el.querySelector('[data-rm]').onclick = (e) => { const x = e.currentTarget; if (!x.dataset.ok) { x.dataset.ok = 1; x.textContent = '確定刪？'; return; } read(); Q.qs.splice(i, 1); draw(); }; });
    $('qAdd').onclick = () => { read(); Q.qs.push({ id: 'q_' + uid(), kind: 'base', title: '', ask: '', opts: [] }); draw(); };
    $('qC').onclick = openCallFlow;
    $('qRe').onclick = (e) => { const x = e.currentTarget; if (!x.dataset.ok) { x.dataset.ok = 1; x.textContent = '再按一次還原'; return; } Vault.del('settings', 'clueq'); openCallFlow(); toast('問卷已還原成預設'); };
    $('qS').onclick = () => { read(); Q.qs = Q.qs.filter((q) => q.title.trim()); Vault.put('settings', { id: 'clueq', ...Q, x1: true }); openCallFlow(); toast('問卷題目已儲存'); }; };
  const read = () => { ov.querySelectorAll('.cfeb').forEach((el) => { const q = Q.qs[+el.dataset.i]; q.kind = el.querySelector('.qk').value; q.age = q.kind === 'age' ? el.querySelector('.qa').value : ''; q.title = el.querySelector('.qt').value.trim() || (q.kind === 'age' ? q.age : '');
    q.ask = el.querySelector('.qq').value.trim(); q.x = kqxParse(el.querySelector('.qx')?.value); q.opts = el.querySelector('.qo').value.split('\n').map((x) => x.trim()).filter(Boolean).map((x) => { const [l, ...h] = x.split(/\s*→\s*/); return [l.trim(), h.join(' → ').trim()]; }); }); const f = $('qFoot'); if (f) Q.foot = f.value; };
  draw();
}

function cfDefaultBlocks() { // 流程頁預設內容：改成一塊一塊，可以自己排
  const F = CALL_FLOW, B = [], add = (title, text, o = {}) => B.push({ id: uid(), title, text, w: 1, ...o });
  F.cols.forEach(([h, l]) => add(h, l.join('\n')));
  add('聊天話題鉤子', '紅利（民國 93 年前的保單）\n職業變更\n受益人\n理賠抵繳');
  add('見面待做', '未訪件 App');
  add('分級', 'A → VIP，高度優先\nB → 有預算、有促約機會\nC-1 → 有關鍵人物，預算不夠\nC-2 → 關係好，觀念還沒到\nC-3 → 排斥、忙、沒需求，用寄的');
  add('問線索', '', { w: 2, q: true });
  F.cheats.filter(([h]) => !['聽到線索提什麼', '年齡挑話題'].includes(h)).forEach(([h, rows, foot]) => add(h, rows.map((r) => (r.length === 1 ? r[0] : r[0] + ' → ' + r[1])).join('\n') + (foot ? '\n' + foot : '')));
  F.folds.forEach(([h, l]) => add(h, l.join('\n'), { fold: true }));
  return B;
}
const CF_CLUE = { title: '從確認資料問線索', w: 2, text: `#確認資料＝問線索（每個人都適用）
要確認的 | 順口多問半句 | 他如果說… | 再提
地址 | 「還住這邊嗎？是自己的房子嗎？」 | 搬家、買房 | **住宅險、房貸保障**
職業 | 「還在○○上班嗎？」 | 換工作、開店、快退休 | **職業類別要改**；**頭家壓箱保**；**每年有錢領**
家戶 | 「年曆寄給您，還是家裡其他人收？家裡幾個人住？」 | 結婚、小孩、跟爸媽住 | **保單整理**
受益人 | 電話裡不問 | — | 當見面理由：「要本人簽名，見面時順便更新」
#照年齡多問一句
年齡 | 從資料看到 | 多問一句 | 線索 → 提什麼
20-29 | 保單多是爸媽保的 | 「這張是爸媽幫您保的吧？現在自己在工作了嗎？」 | 騎車通勤 → **意外**；剛出社會 → **實支**
30-44 | 保單買很多年了 | 「這幾年家裡有新成員嗎？」 | 結婚、小孩、房貸 → **保單整理**
45-59 | 多是醫療險 | 「爸媽身體都還好嗎？」 | 爸媽年紀大 → **長照**；快退休 → **每年有錢領**
60以上 | 有「意外險升級」標籤 | 「最近還常出門走走嗎？」 | 常出門 → **意外升級**；孫子 → **存錢給孫**
#聽到就記，不急著講
寫進「備註／線索」，只說：「這個我幫您整理一下，**送年曆時順便跟您說**。」
什麼都沒聽到：「我幫您把保單**免費整理成一張表**，送年曆時帶給您。」` };
function cfMigrate() { // 一次性：把「聽到線索提什麼」「年齡挑話題」換成合併版，其他區塊不動
  const st = Vault.get('settings', 'cflow'); if (!st?.blocks || st.mig1) return;
  const old = ['聽到線索提什麼', '年齡挑話題'], i = st.blocks.findIndex((b) => old.includes((b.title || '').trim()));
  const blocks = st.blocks.filter((b) => !old.includes((b.title || '').trim())); if (i >= 0) blocks.splice(Math.min(i, blocks.length), 0, { id: uid(), ...CF_CLUE });
  Vault.put('settings', { ...st, blocks, mig1: true });
}
function cfMigrate3() { // 線索那塊改成問卷（題目在「問卷題目」裡改）
  const st = Vault.get('settings', 'cflow'); if (!st?.blocks || st.mig3) return;
  st.blocks = st.blocks.map((b) => (/線索/.test(b.title || '') ? { id: b.id, title: '問線索', q: true, w: Math.max(b.w || 1, 2), fold: b.fold } : b));
  Vault.put('settings', { ...st, mig3: true });
}
function cfMigrate2() { // 線索那塊改成表格版
  const st = Vault.get('settings', 'cflow'); if (!st?.blocks || st.mig2) return;
  st.blocks.forEach((b) => { if ((b.title || '').trim() === CF_CLUE.title) { b.text = CF_CLUE.text; delete b.html; b.w = Math.max(b.w || 1, 2); } });
  Vault.put('settings', { ...st, mig2: true });
}
const cfBlocks = () => Vault.get('settings', 'cflow')?.blocks || cfDefaultBlocks();
const cfTables = (rows, cell) => { const out = []; let tb = null; rows.forEach((r) => { if (r.includes('|')) { const cs = r.split('|').map((c) => c.trim()); if (!tb) { tb = []; out.push(tb); } tb.push(cs); } else { tb = null; out.push(r); } });
  return out.map((x) => (Array.isArray(x) ? `<table class="cftab">${x.map((cs, i) => `<tr>${cs.map((c) => `<${i ? 'td' : 'th'}>${cell(c)}</${i ? 'td' : 'th'}>`).join('')}</tr>`).join('')}</table>` : x)); };
const cfLines = (t) => cfTables(String(t || '').split('\n').map((x) => x.trim()).filter(Boolean), cfEm).map((x) => x.startsWith('<table') ? x : x.startsWith('#') ? `<div class="cfh">${cfEm(x.slice(1).trim())}</div>`
  : x.includes('→') && x.split('→')[0].trim().length <= 16 ? (([a, ...r]) => `<div class="cfr"><span>${cfEm(a.trim())}</span><span>→ ${cfEm(r.join('→').trim())}</span></div>`)(x.split('→'))
  : /^[①②③④⑤⑥⑦⑧⑨⑩0-9]/.test(x) ? `<div class="cfn">${cfEm(x)}</div>` : `<div class="cfl">${cfEm(x)}</div>`).join('');
function cfClean(html) { // 只留粗體、顏色、換行，其他格式拿掉
  const d = new DOMParser().parseFromString(`<div>${html || ''}</div>`, 'text/html').body.firstChild;
  const walk = (n) => [...n.childNodes].map((c) => { if (c.nodeType === 3) return esc(c.textContent); if (c.nodeType !== 1) return ''; const t = c.tagName.toLowerCase(), inner = walk(c);
    if (t === 'br') return '<br>'; if (['table', 'tbody', 'thead', 'tr', 'td', 'th'].includes(t)) return t === 'tbody' || t === 'thead' ? inner : t === 'table' ? `<table class="cftab">${inner}</table>` : `<${t}>${inner}</${t}>`; if (t === 'div' || t === 'p') return `<div>${inner || '<br>'}</div>`;
    const col = (c.getAttribute('color') || c.style?.color || '').replace(/[^#a-z0-9(), .]/gi, ''), bold = ['b', 'strong'].includes(t) || /bold|[6-9]00/.test(c.style?.fontWeight || ''), und = t === 'u' || /underline/.test(c.style?.textDecoration || c.style?.textDecorationLine || '');
    let o = inner; if (col) o = `<span style="color:${col}">${o}</span>`; if (bold) o = `<b>${o}</b>`; if (und) o = `<u>${o}</u>`; return o; }).join('');
  return walk(d);
}
const cfPlainHtml = (t) => cfTables(String(t || '').split('\n'), (c) => cfEm(c).replace(/<b class="cfk">(.*?)<\/b>/g, '<b><span style="color:#C0392B">$1</span></b>')).map((x) => x.startsWith('<table') ? x : `<div>${x.trim() ? (x.trim().startsWith('#') ? `<b>${cfEm(x.trim().replace(/^#\s*/, ''))}</b>` : cfEm(x.trim())).replace(/<b class="cfk">(.*?)<\/b>/g, '<b><span style="color:#C0392B">$1</span></b>') : '<br>'}</div>`).join('');
const cfRichBody = (b) => (b.html != null ? `<div class="cfrich">${cfClean(b.html)}</div>` : cfLines(b.text));
const cfView = (pr) => `<div class="cfgridx">${cfBlocks().map((b) => b.q ? `<div class="cfb w3"><h2>${esc(b.title)} <span class="sub">按「✎ 排版」直接改</span></h2>${kqTemplateHTML()}</div>` : b.fold && !pr ? `<details class="cfb w${b.w || 1}"><summary><h2>${esc(b.title)}</h2></summary>${cfRichBody(b)}</details>` : `<div class="cfb w${b.w || 1}"><h2>${esc(b.title)}</h2>${cfRichBody(b)}</div>`).join('')}</div>`;
function openCallFlow() {
  cfMigrate(); cfMigrate2(); cfMigrate3();
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>服務件流程</h2><button class="btn" id="cfE">✎ 排版</button><button class="btn" id="cfP">🖨 印一頁 A4</button><button class="btn pri" id="cfX">關閉</button></div>
  <div class="ovbody cfone" style="flex-direction:column;margin:0 auto;width:100%">
   <div class="cfheart">🎯 <b>${esc(CALL_HEART.goal)}</b>　🙏 ${esc(CALL_HEART.prayer)}</div>
   ${cfView(false)}</div></div>`;
  $('cfX').onclick = () => { ov.innerHTML = ''; document.body.classList.remove('printing'); const pa = document.getElementById('printArea'); if (pa) pa.className = ''; };
  $('cfP').onclick = printCallFlow; $('cfE').onclick = () => editCallFlow(); ov.querySelectorAll('[data-kqv]').forEach((b) => (b.onclick = () => { S.kqv = b.dataset.kqv; const sc = ov.querySelector('.ovbody')?.scrollTop; openCallFlow(); const bd = ov.querySelector('.ovbody'); if (bd && sc) bd.scrollTop = sc; }));
}
function editCallFlow() { // 原地排版：畫面跟平常一樣，直接改字；按住 ⠿ 拖曳換位置；窄／中／整行調寬度
  const B = JSON.parse(JSON.stringify(cfBlocks())), W = [[1, '窄'], [2, '中'], [3, '整行']];
  const blk = (b) => `<div class="cfb w${b.w || 1} cfeb2${b.fold ? ' folded' : ''}" data-id="${b.id || uid()}"${b.q ? ' data-q="1"' : ''}><div class="cfbar"><span class="cfdrag" title="按住拖曳">⠿</span><input class="cfet" value="${esc(b.title)}" placeholder="標題"></div>
    ${b.q ? `<div class="cfex cfqed"><div class="sub">一題一格；選項一行一個，寫「選項 → 見面可聊」。改題目不會動到客戶已經填好的答案。</div>${clueQ().qs.map(kqEdRow).join('')}<button type="button" class="btn sm" data-qadd>＋ 新增一題</button><label class="f">最下面的提醒<textarea class="qfoot" rows="2">${esc(clueQ().foot || '')}</textarea></label></div>` : `<div class="cfex cfrich" contenteditable="true">${b.html != null ? cfClean(b.html) : cfPlainHtml(b.text)}</div>`}
    <div class="cftools">${W.map(([v, l]) => `<button class="cfw${(b.w || 1) === v ? ' on' : ''}" data-w="${v}">${l}</button>`).join('')}<button class="cff${b.fold ? ' on' : ''}" data-f>收起來</button><span style="flex:1"></span><button class="cfrm" data-rm>刪除</button></div></div>`;
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>流程排版</h2><button class="btn" id="cfRe">還原預設</button><button class="btn" id="cfC">取消</button><button class="btn pri" id="cfS">完成</button></div>
  <div class="ovbody cfone" style="flex-direction:column;margin:0 auto;width:100%">
   <div class="note">直接點字修改。按住左上角 <b>⠿</b> 拖到想放的位置。選取文字，再按上面的按鈕改粗細、顏色。</div>
   <div class="cffmt" id="cfFmt"><span class="sub">選取文字後：</span><button data-fx="bold"><b>粗體</b></button><button data-fx="underline"><u>底線</u></button><button data-fx="#C0392B" style="color:#C0392B">紅</button><button data-fx="#2E6FB5" style="color:#2E6FB5">藍</button><button data-fx="#4E7A3A" style="color:#4E7A3A">綠</button><button data-fx="#D9822B" style="color:#D9822B">橘</button><button data-fx="#888888" style="color:#888">灰</button><button data-fx="clear">清除格式</button><span class="sub" style="margin-left:8px">插入：</span>${'①②③④⑤⑥⑦⑧⑨⑩→✓'.split('').map((c) => `<button data-ins="${c}">${c}</button>`).join('')}</div>
   <div class="cfgridx cfediting" id="cfG">${B.map(blk).join('')}<button class="cfb cfadd" id="cfAdd">＋ 新增一塊</button></div></div></div>`;
  const G = $('cfG');
  $('cfFmt').onpointerdown = (e) => { const ins = e.target.closest('[data-ins]'); if (ins) { e.preventDefault(); document.execCommand('insertText', false, ins.dataset.ins); return; } const x = e.target.closest('[data-fx]'); if (!x) return; e.preventDefault(); const f = x.dataset.fx; // 按鈕不搶走游標，選取才不會不見
    if (f === 'bold' || f === 'underline') document.execCommand(f); else if (f === 'clear') document.execCommand('removeFormat'); else document.execCommand('foreColor', false, f); };
  const wire = (el) => {
    const t = el.querySelector('.cfex');
    el.querySelectorAll('[data-w]').forEach((x) => (x.onclick = () => { el.className = el.className.replace(/\bw\d\b/, 'w' + x.dataset.w); el.querySelectorAll('[data-w]').forEach((y) => y.classList.toggle('on', y === x)); }));
    el.querySelector('[data-f]').onclick = (e) => { e.currentTarget.classList.toggle('on'); el.classList.toggle('folded'); };
    el.querySelector('[data-rm]').onclick = (e) => { const x = e.currentTarget; if (!x.dataset.ok) { x.dataset.ok = 1; x.textContent = '再按一次刪除'; setTimeout(() => { if (x.isConnected) { delete x.dataset.ok; x.textContent = '刪除'; } }, 3000); return; } el.remove(); };
    el.querySelector('.cfdrag').onpointerdown = (e) => { e.preventDefault(); el.classList.add('dragging'); const sy = window.scrollY;
      const mv = (ev) => { ev.preventDefault(); el.style.visibility = 'hidden'; const tg = document.elementFromPoint(ev.clientX, ev.clientY)?.closest('.cfeb2, .cfadd'); el.style.visibility = '';
        if (tg && tg !== el && G.contains(tg)) { if (tg.classList.contains('cfadd')) tg.before(el); else { const all = [...G.children]; all.indexOf(el) < all.indexOf(tg) ? tg.after(el) : tg.before(el); } }
        const body = ov.querySelector('.ovbody'); if (body) { if (ev.clientY < 90) body.scrollTop -= 12; else if (ev.clientY > window.innerHeight - 60) body.scrollTop += 12; } };
      const up = () => { window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up); el.classList.remove('dragging'); void sy; };
      window.addEventListener('pointermove', mv, { passive: false }); window.addEventListener('pointerup', up); window.addEventListener('pointercancel', up); };
  };
  G.querySelectorAll('.cfeb2').forEach(wire); G.querySelectorAll('.cfqed').forEach(kqEdWire);
  $('cfAdd').onclick = () => { const d = document.createElement('div'); d.innerHTML = blk({ id: uid(), title: '新的一塊', text: '', w: 1 }); const el = d.firstElementChild; $('cfAdd').before(el); wire(el); el.querySelector('.cfet').select(); };
  $('cfC').onclick = openCallFlow;
  $('cfRe').onclick = (e) => { const x = e.currentTarget; if (!x.dataset.ok) { x.dataset.ok = 1; x.textContent = '再按一次還原'; return; } Vault.del('settings', 'cflow'); openCallFlow(); toast('已還原成預設'); };
  $('cfS').onclick = () => { const qe = G.querySelector('.cfqed'); if (qe) Vault.put('settings', { id: 'clueq', ...kqEdRead(qe), hear2: true, pol1: true, tag1: true, end1: true, x1: true }); const out = [...G.querySelectorAll('.cfeb2')].map((el) => el.dataset.q ? { id: el.dataset.id, title: el.querySelector('.cfet').value.trim() || '問線索', q: true, text: 'q', w: +(el.className.match(/\bw(\d)\b/) || [0, 2])[1], fold: el.classList.contains('folded') } : ({ id: el.dataset.id, title: el.querySelector('.cfet').value.trim(), html: cfClean(el.querySelector('.cfex').innerHTML), text: el.querySelector('.cfex').innerText, w: +(el.className.match(/\bw(\d)\b/) || [0, 1])[1], fold: el.classList.contains('folded') })).filter((b) => b.title || b.text.trim());
    Vault.put('settings', { id: 'cflow', blocks: out, mig1: true, mig2: true, mig3: true }); openCallFlow(); toast('排版已儲存'); };
}
function printCallFlow() { // 一頁 A4：只印流程，不印 app 畫面
  let pa = document.getElementById('printArea'); if (!pa) { pa = document.createElement('div'); pa.id = 'printArea'; document.body.appendChild(pa); }
  pa.innerHTML = `<div class="cfprint"><h1>服務件流程</h1><div class="cfheart">🎯 <b>${esc(CALL_HEART.goal)}</b>　🙏 ${esc(CALL_HEART.prayer)}</div>${cfView(true)}</div>`;
  pa.className = 'on'; document.body.classList.add('printing'); // iPad 會提早觸發列印結束，所以等關掉流程視窗才收回
  setTimeout(() => window.print(), 80);
}
const normAddr = (x) => (x || '').replace(/\s+/g, '').replace(/台/g, '臺').replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));
const hhKey = (k) => (k.hh ? 'h:' + k.hh : normAddr(k.addr) ? 'a:' + normAddr(k.addr) : 'n:' + k.id);
function callHouseholds(all) { const m = new Map(); all.forEach((k) => { const key = hhKey(k); m.has(key) ? m.get(key).push(k) : m.set(key, [k]); }); return m; }
const hhPending = (g) => g.length > 1 && !g.every((k) => k.hhOk);
const addrParts = (k) => { const m = normAddr(k.addr).match(/^(\d{3,6})?(.*)$/); return [m[1] ? parseInt(m[1].slice(0, 3), 10) : 1e6, m[2] || '']; };
const addrCmp = (a, b) => { const [za, ra] = addrParts(a), [zb, rb] = addrParts(b); return (!ra) - (!rb) || za - zb || ra.localeCompare(rb, 'zh-Hant', { numeric: true }) || noCmp(a, b); };
function linkHH(a, b) { // 把 b 拉進 a 那一戶，不用決定戶長
  const all = calls(), nm = a.hh || b.hh || '戶' + (a.no || a.name || '');
  [a.hh, b.hh].filter((x) => x && x !== nm).forEach((old) => all.filter((k) => k.hh === old).forEach((k) => { k.hh = nm; Vault.put('calls', k); }));
  [a, b].forEach((k) => { k.hh = nm; k.hhOk = true; Vault.put('calls', k); }); return nm;
}
const phoneDigits = (x) => (x || '').replace(/\D/g, '');
function hhCandidates(k) { const ad = normAddr(k.addr), hp = phoneDigits(k.home), [z] = addrParts(k), sn = (k.name || '').slice(0, 1);
  return calls().filter((o) => o.id !== k.id && !(k.hh && o.hh === k.hh)).map((o) => [o, ad && normAddr(o.addr) === ad ? '同地址' : hp.length >= 7 && phoneDigits(o.home) === hp ? '同住家電話' : sn && o.name?.[0] === sn && z < 1e6 && addrParts(o)[0] === z ? '同姓・同郵遞區號' : '']).filter(([, w]) => w); }
function callHHSectionHTML(k) {
  const mem = k.hh ? calls().filter((o) => o.hh === k.hh && o.id !== k.id).sort(noCmp) : [], cand = hhCandidates(k);
  const row = (o, btn) => `<div class="khrow"><span><span class="kno">${esc(o.no || '')}</span><button class="linkbtn khname" data-ksel="${o.id}" title="打開${esc(o.name || '')}">${esc(o.name || '未填')} ›</button> <span class="sub">${esc(o.addr || '')}</span></span>${btn}</div>`;
  const hq = (S.hhq || '').trim(), found = hq ? calls().filter((o) => o.id !== k.id && !(k.hh && o.hh === k.hh) && [o.name, o.phone, o.home, o.addr].join(' ').includes(hq)).slice(0, 8) : [];
  return `<details class="sec" id="khhsec" data-dk="khh"${S.hhOpen ? ' open' : ''}><summary><h2 style="display:inline">家戶</h2> <span class="sub">${k.hh ? esc(k.hh) + `・${mem.length + 1} 人` : '還沒拉家戶'}</span></summary>
   <label class="f">找人加進這一戶<input id="kHhQ" value="${esc(S.hhq || '')}" placeholder="打姓名、電話或地址" autocomplete="off"></label>
   ${found.map((o) => row(o, `<button class="btn sm" data-khadd="${o.id}">＋ 同一戶</button>`)).join('')}${hq && !found.length ? '<div class="sub">找不到。</div>' : ''}
   ${mem.map((o) => row(o, `<button class="btn sm" data-khout="${o.id}">移出</button>`)).join('')}
   ${cand.length ? `<div class="sub" style="margin:6px 0 4px">可能同一戶，電話中問到就按「＋ 同一戶」：</div>${cand.map(([o, w]) => row(o, `<span class="pill">${w}</span><button class="btn sm" data-khadd="${o.id}">＋ 同一戶</button>`)).join('')}` : mem.length ? '' : '<div class="sub">沒有找到同地址、同住家電話的人。</div>'}
   ${k.hh ? `<div class="actions" style="margin:6px 0 0"><button class="linkbtn" data-khout="${k.id}">把自己移出這一戶</button></div>` : ''}</details>`;
}
const KSKIP = ['自己家人', '同事的件', '保經', '保單停效、解約', '其他'];
const skipWhy = (k) => k.otherWhy || '同事的件';
const KMARKS = ['全部', '今天打過', '待補結果', '已傳簡訊', '已加 LINE', '年曆未回', 'LINE 從沒回', '年曆待問', '未加 LINE', '沒電話', '退件', '不追蹤', '家戶待確認'];
const LMSG = ['', '年曆未回', '已回', '從沒回'], lmsg = (k) => (k.lineMsg === '未回' ? '年曆未回' : k.lineMsg || ''); // 舊的「未回」當成年曆未回
const klmBtn = (k) => { if (!k.line) return `<button class="klm klm-add" data-klm="${k.id}" title="點一下：已加 LINE">＋</button>`; const m = lmsg(k); return `<button class="klm klm-${({ 年曆未回: 'no', 已回: 'ok', 從沒回: 'never' })[m] || 'on'}" data-klm="${k.id}" title="點一下換：✓ → 年曆未回 → 已回 → 從沒回">${m || '✓'}</button>`; };
function callGiftSheetHTML(list, ev, evs) { // 服務件專區裡的送禮表：一列一位，一欄一個品項，填數字就自動記到送禮專區
  if (!ev) return '<div class="empty">還沒有送禮活動。先到「送禮」按「＋ 新活動」建一個，例如「2027 年曆」，再回來這裡填。</div>';
  const items = giftItemsSorted(ev.items || []), cats = []; items.forEach((it) => { const c = it.cat || '未分類'; const l = cats[cats.length - 1]; l && l.c === c ? l.n++ : cats.push({ c, n: 1 }); });
  const gmap = new Map(giftsOf(ev.id).filter((g) => g.who?.type === 'call').map((g) => [g.who.id, g])), tot = (id) => list.reduce((a, k) => a + (gmap.get(k.id)?.items?.[id] || 0), 0);
  const sent = list.filter((k) => gmap.get(k.id)?.status === '已送').length, want = list.filter((k) => gmap.has(k.id)).length;
  return `${evs.length > 1 ? `<div class="chips"><span class="sub" style="align-self:center">活動</span>${evs.map((x) => `<button class="chip${x.id === ev.id ? ' on' : ''}" data-kgev="${x.id}">${esc(x.name || '未命名')}</button>`).join('')}</div>` : ''}
  <div class="note">「${esc(ev.name || '')}」：要的勾「要」；說了幾份就填「份數」（款式還沒決定也沒關係）；決定款式後，再到品項格子填。說不用的，勾「不送」。備註直接打，點別的地方就存好。上面的篩選、排序一樣能用。</div>
  <div class="ktablewrap"><table class="ktable gsheet"><thead>
   <tr><th rowspan="2" class="gstick">序號・姓名</th><th rowspan="2">地區</th><th rowspan="2">分級</th><th rowspan="2">LINE</th><th rowspan="2">要</th><th rowspan="2">份數</th><th rowspan="2">不送</th><th rowspan="2">備註</th><th rowspan="2">送法</th><th rowspan="2">已送</th>${cats.map((c) => `<th colspan="${c.n}" class="gcath">${esc(c.c)}</th>`).join('')}</tr>
   <tr>${items.map((it) => `<th class="gith">${giftThumb(it)}<div>${esc(it.name || it.code || '品項')}</div></th>`).join('')}</tr></thead><tbody>
   ${list.map((k) => { const g = gmap.get(k.id); return `<tr class="${g?.status === '已送' ? 'gdone' : ''}${k.other || k.giftSkip ? ' kother' : ''}"><td class="gstick"><span class="kno">${esc(k.no || '')}</span><button class="linkbtn" data-ksel="${k.id}">${esc(k.name || '未填')}</button>${k.giftWith ? ` <span class="pill p-off">跟${esc(Vault.get('calls', k.giftWith)?.name || '同戶')}一份</span>` : ''}${k.other ? ` <span class="pill p-off">${esc(skipWhy(k))}</span>` : ''}${k.mailBack ? ' <span class="pill p-off">退件</span>' : ''}</td><td>${esc(k.area || '')}</td><td>${k.level ? `<b class="lvl lv-${esc(k.level)}">${esc(k.level)}</b>` : ''}</td><td>${klmBtn(k)}</td>
     <td style="text-align:center"><input type="checkbox" data-kte="${k.id}" data-kfield="giftTbd"${(k.giftTbd || +k.giftQty > 0) && !g ? ' checked' : ''}${g ? ' disabled title="已填款式數量"' : ''}></td><td><input class="gcell gn" inputmode="numeric" data-kte="${k.id}" data-kfield="giftQty" value="${esc(k.giftQty || '')}"${g ? ' disabled' : ''}></td>
     <td style="text-align:center"><input type="checkbox" data-kte="${k.id}" data-kfield="giftSkip"${k.giftSkip ? ' checked' : ''}></td>
     <td><input class="nctxt gnote" data-kte="${k.id}" data-kfield="note" value="${esc(k.note || '')}" placeholder="例：LINE 說要 2 本"></td>
     <td><select class="gcell" data-kgm="${k.id}">${['', '當面', '寄送', '放管理室'].map((m) => `<option${(g?.method || '') === m ? ' selected' : ''}>${m}</option>`).join('')}</select></td>
     <td style="text-align:center"><input type="checkbox" class="gchk" data-kgd="${k.id}"${g?.status === '已送' ? ' checked' : ''}></td>
     ${items.map((it) => `<td><input class="gcell gn" inputmode="numeric" data-kgq="${k.id}:${it.id}" value="${g?.items?.[it.id] || ''}"></td>`).join('')}</tr>`; }).join('')}
   <tr class="gtot"><td class="gstick">合計（${want} 位要送）</td><td></td><td></td><td></td><td>${list.filter((k) => !gmap.has(k.id) && (k.giftTbd || +k.giftQty > 0)).length}</td><td>${list.reduce((a, k) => a + (gmap.has(k.id) ? 0 : +k.giftQty || 0), 0) || ''}</td><td>${list.filter((k) => k.giftSkip).length}</td><td></td><td></td><td>${sent}/${want}</td>${items.map((it) => `<td>${tot(it.id) || ''}</td>`).join('')}</tr>
  </tbody></table>${list.length ? '' : '<div class="empty">沒有符合的對象。</div>'}</div>`;
}
function kgRec(callId) { // 找這位在目前活動的送禮紀錄，沒有就建一筆
  const k = Vault.get('calls', callId); let g = giftsOf(S.gev).find((x) => x.who?.type === 'call' && x.who.id === callId);
  if (!g && k) g = Vault.put('gifts', { eventId: S.gev, who: { type: 'call', id: callId, name: k.name || '' }, group: '', items: {}, method: '', status: '預備', note: '' });
  return g;
}
function kgWants(k) { return !!k && !k.giftSkip && !k.giftWith && (k.giftTbd || +k.giftQty > 0); }
function kgTidy(g) { const k = g?.who?.type === 'call' ? Vault.get('calls', g.who.id) : null; if (g && !kgWants(k) && !Object.keys(g.items || {}).length && !g.method && g.status !== '已送' && !g.note) Vault.del('gifts', g.id); else if (g) Vault.put('gifts', g); }
function kgSync(k) { // 勾了「要」年曆：送禮專區就有他一列；取消或不送、而且沒填任何東西：拿掉
  if (!S.gev || !Vault.get('gevents', S.gev)) S.gev = gevents()[0]?.id || null; if (!S.gev || !k) return;
  if (kgWants(k)) kgRec(k.id); else { const g = giftsOf(S.gev).find((x) => x.who?.type === 'call' && x.who.id === k.id); if (g) kgTidy(g); }
}
const AREA_ORDER = ['桃園區', '八德區', '龜山區', '蘆竹區', '大園區', '觀音區', '新屋區', '楊梅區', '平鎮區', '中壢區', '龍潭區', '大溪區', '復興區', '林口區', '鶯歌區', '樹林區', '三峽區', '新莊區', '泰山區', '五股區', '板橋區', '土城區', '淡水區']; // 桃園由市區往外繞一圈，再接新北
const kArea = (k) => k.area || areaOf(k.addr) || '';
const areaRank = (a) => { const i = AREA_ORDER.indexOf(a); return i < 0 ? (a ? 100 : 999) : i; };
const areaSort = (a, b) => areaRank(a) - areaRank(b) || a.localeCompare(b, 'zh-Hant');
const callTags = () => [...new Set(calls().flatMap((k) => k.tags || []))];
function normAgeTags() { // 「60以上」和「60歲以上」是同一組：統一寫成「60歲以上」
  calls().forEach((k) => { if (!(k.tags || []).some((t) => /^\d{1,2}\s*以上$/.test(t))) return; k.tags = [...new Set(k.tags.map((t) => t.replace(/^(\d{1,2})\s*以上$/, '$1歲以上')))]; Vault.put('calls', k); });
}
const isAgeTag = (t) => /^\d{1,2}\s*[-~～－]\s*\d{1,2}(歲)?$|^\d{1,2}\s*歲?以上$/.test(t); // 20-29、60以上、60歲以上
const ageRank = (k) => { const t = (k.tags || []).find(isAgeTag); if (!t) return 50; return -parseInt(t, 10); }; // 年紀大的組先打
const callRank = (k) => (k.other ? 9 : (k.tags || []).some((t) => !isAgeTag(t)) ? 0 : k.line ? 1 : 2);
function openCallTagImport() { // 主管給的名單：貼序號或姓名，一次加上標籤
  const tags = callTags();
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>名單加標籤</h2><button class="btn" id="ktX">取消</button><button class="btn pri" id="ktGo">加上標籤</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:760px;margin:0 auto;width:100%">
   <div class="note">例如主管推薦的意外險升級名單：把<b>序號或姓名</b>貼進來（一行一個，或用空格、逗號隔開都可以），會找出對應的人加上標籤。只加標籤，不改其他資料。有標籤的人在「撥打順序」會排最前面。</div>
   <label class="f">標籤名稱<input id="ktName" value="${esc(tags[0] || '意外險升級')}" list="ktList"><datalist id="ktList">${tags.map((t) => `<option value="${esc(t)}">`).join('')}</datalist></label>
   <div class="actions" style="margin:0"><label class="btn">選 PDF 名單<input type="file" id="ktPdf" accept="application/pdf,.pdf" hidden></label><span class="sub" id="ktMsg"></span></div>
   <label class="ncit" style="font-size:14px"><input type="checkbox" id="ktNo" checked> 數字當作我名單的序號（別份名單編號不一樣時，請取消，改用姓名＋電話比對）</label>
   <label class="f">序號或姓名<textarea id="ktText" rows="8" placeholder="015&#10;032&#10;王小明"></textarea></label><div class="sub" id="ktRes"></div><label class="ncit" id="ktAddL" style="font-size:14px;display:none"><input type="checkbox" id="ktAdd" checked> <span id="ktAddT"></span></label>
   ${tags.length ? `<div class="sub" style="margin-top:8px">要清掉整個標籤：${tags.map((t) => `<button class="linkbtn" data-ktclear="${esc(t)}">清掉「${esc(t)}」</button>`).join(' ')}</div>` : ''}</div></div>`;
  let rows = null; // 從 PDF 讀到的人：不看對方編號，用姓名對，同名再用電話、地址分
  const match = () => { const all = calls(), hit = new Set(), miss = [], dup = [];
    if (rows) { rows.forEach((r) => { let f = all.filter((k) => k.name && k.name === r.name); if (f.length > 1) { const ph = phoneDigits(r.phone), hm = phoneDigits(r.home), ad = normAddr(r.addr); const g = f.filter((k) => (ph && phoneDigits(k.phone) === ph) || (hm && phoneDigits(k.home) === hm) || (ad && normAddr(k.addr) === ad)); if (g.length) f = g; else { dup.push(r.name); return; } } f.length ? f.forEach((k) => hit.add(k)) : miss.push(r.name || r.phone || '?'); }); return { hit: [...hit], miss, dup }; }
    const useNo = $('ktNo').checked, toks = $('ktText').value.split(/[\s,，、]+/).map((x) => x.trim()).filter(Boolean);
    toks.forEach((t) => { if (/^\d+$/.test(t) && !useNo) return; const f = /^\d+$/.test(t) ? all.filter((k) => parseInt(k.no, 10) === parseInt(t, 10)) : all.filter((k) => k.name === t); f.length ? f.forEach((k) => hit.add(k)) : miss.push(t); }); return { hit: [...hit], miss, dup }; };
  const show = () => { const m = match(); $('ktRes').innerHTML = m.hit.length || m.miss.length || m.dup.length ? `對到 <b>${m.hit.length}</b> 位${m.miss.length ? `・你名單裡找不到 ${m.miss.length} 位：${esc(m.miss.slice(0, 20).join('、'))}${m.miss.length > 20 ? '…' : ''}` : ''}${m.dup.length ? `・同名分不出來 ${m.dup.length} 位：${esc(m.dup.join('、'))}（請手動加）` : ''}${m.hit.length ? `<div style="margin-top:6px">會加上標籤的人（照你的序號）：${esc(m.hit.sort(noCmp).map((k) => (k.no || '') + ' ' + (k.name || '')).join('、'))}</div>` : ''}` : ''; };
  const show0 = show, missRows = () => { const m = match(), nm = m.miss.filter((x) => !/^\d+$/.test(x) && x !== '?'); return nm.map((n) => (rows || []).find((r) => r.name === n) || { name: n }); };
  const show2 = () => { show0(); const mr = missRows(); $('ktAddL').style.display = mr.length ? '' : 'none'; $('ktAddT').textContent = `找不到的 ${mr.length} 位直接新增到服務件名單，一起加上標籤${rows ? '（帶入 PDF 上的電話、地址）' : '（只有姓名，電話之後再補）'}`; };
  $('ktText').oninput = () => { rows = null; show2(); }; $('ktNo').onchange = show2;
  $('ktPdf').onchange = async (e) => { const f = e.target.files[0]; e.target.value = ''; if (!f) return; $('ktMsg').textContent = '讀取中…'; try { const ls = await pdfToRows(f); rows = ls.map((l) => { const r = parseCallRow(l); return r.name ? r : parseCallRow(l.replace(/\t+/g, ' ')); }).filter((r) => r.name && !/\d/.test(r.name)); $('ktText').value = rows.map((r) => r.name).join('\n'); $('ktNo').checked = false; $('ktMsg').textContent = `讀到 ${rows.length} 位，用姓名比對（同名再看電話、地址），不看這份的編號`; show2(); } catch (err) { console.warn(err); $('ktMsg').textContent = '讀不了這個 PDF'; } };
  $('ktX').onclick = () => (ov.innerHTML = '');
  ov.querySelectorAll('[data-ktclear]').forEach((b) => (b.onclick = () => { if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = '再按一次確定清掉'; return; } const t = b.dataset.ktclear; calls().forEach((k) => { if ((k.tags || []).includes(t)) { k.tags = k.tags.filter((x) => x !== t); Vault.put('calls', k); } }); ov.innerHTML = ''; App.render(); toast('已清掉'); }));
  $('ktGo').onclick = () => { const t = $('ktName').value.trim(), m = match(); if (!t) { toast('先填標籤名稱'); return; } const add = $('ktAdd').checked && $('ktAddL').style.display !== 'none' ? missRows() : []; if (!m.hit.length && !add.length) { toast('沒有找到人'); return; } m.hit.forEach((k) => { k.tags = [...new Set([...(k.tags || []), t])]; Vault.put('calls', k); });
    let no = Math.max(0, ...calls().map((k) => parseInt(k.no, 10) || 0)); add.forEach((r) => { no += 1; Vault.put('calls', { no: String(no).padStart(3, '0'), name: r.name, phone: r.phone || '', home: r.home || '', addr: r.addr || '', note: r.note || '', tags: [t], source: `新增（${t}名單）`, status: '待撥', nextDate: '', logs: [] }); });
    ov.innerHTML = ''; S.ksort = 'call'; S.ktable = true; App.render(); toast(`已加上「${t}」${m.hit.length} 位${add.length ? `，新增 ${add.length} 位` : ''}`); };
}
const VSLOTS = ['平日上午', '平日下午', '平日晚上', '假日']; // 客戶願意被拜訪的時段
const vslotChips = () => VSLOTS.filter((v) => calls().some((k) => (k.visitSlots || []).includes(v))).map((v) => '可拜訪・' + v);
const kFunnel = () => [['名單', () => true], ['打過', (k) => (k.logs || []).length], ['接通', (k) => ['已接通', '已排訪', '已見面'].includes(callProg(k))], ['要年曆', (k) => ['待問', '要', '預備', '已送'].includes(callGift(k))], ['加 LINE', (k) => k.line], ['排訪', (k) => ['已排訪', '已見面'].includes(callProg(k))], ['見面', (k) => k.met], ['年曆已送', (k) => callGift(k) === '已送']]; // 上面那排數字：點一格就只看那一群
const kMarkOkFn = (hhs) => (k) => (S.kmark.startsWith('可拜訪・') ? (k.visitSlots || []).includes(S.kmark.slice(4)) : false) || (k.tags || []).includes(S.kmark) || ({ 全部: true, 今天打過: (k.logs || []).some((l) => l.date === localDay() && l.result !== '同戶已聯絡'), 已傳簡訊: !!k.smsSent || (k.logs || []).some((l) => l.sms), 待補結果: !k.other && !(k.logs || []).length && !!(k.level || k.note || k.giftTbd || +k.giftQty > 0 || k.giftSkip || k.giftWith || k.lineMsg || k.met || k.visitDate), '已加 LINE': !!k.line, 年曆未回: !!k.line && lmsg(k) === '年曆未回', 'LINE 從沒回': !!k.line && lmsg(k) === '從沒回', 年曆待問: !!k.giftTbd && !(+k.giftQty > 0) && !Vault.all('gifts').some((g) => g.who?.type === 'call' && g.who?.id === k.id && Object.keys(g.items || {}).length), '未加 LINE': !k.line, 沒電話: !hasTel(k), 退件: !!k.mailBack, 不追蹤: !!k.other, 家戶待確認: hhPending(hhs.get(hhKey(k))) })[S.kmark];
const hasTel = (k) => /\d{6,}/.test((k.phone || '') + ' ' + (k.home || '').replace(/\D/g, '')) || /\d{6,}/.test((k.phone || '').replace(/\D/g, '')); // 沒電話的不帶進撥打
const kFilterOk = () => { const all = calls(), mk = kMarkOkFn(callHouseholds(all)); return (k) => (S.kar === '全部' || kArea(k) === S.kar) && (S.klv === '全部' || (S.klv === '未分級' ? !k.level : k.level === S.klv)) && mk(k); }; // 開始打電話也照總表上點的標記、地區、分級
const kRound = () => Vault.get('settings', 'kround') || { id: 'kround', n: 1, start: '2026-11-01' }; // 一輪：這一輪打過的（不管接沒接）先不再帶，整輪打完再開下一輪
const kInRound = (k) => { const st = kRound().start; return (k.logs || []).some((l) => (l.at || l.date || '') >= st && l.result !== '同戶已聯絡'); };
const kDecided = (k) => !!(k.giftSkip || k.giftWith || k.giftTbd || +k.giftQty > 0 || (k.line && lmsg(k) === '已回')); // 年曆已經講好（要／不送／跟家人一份）或 LINE 已回＝聯絡過了，撥打時跳過
const kQueue = () => { const ok = kFilterOk(); const today = localDay(); return calls().filter((k) => !k.other && !kDecided(k) && hasTel(k) && ['未打', '未接'].includes(callProg(k)) && /* 勾了「不送」年曆＝這位不用打 */ !cbWait(k) && ok(k)).sort((a, b) => callRank(a) - callRank(b) || ageRank(a) - ageRank(b) || areaSort(kArea(a), kArea(b)) || addrCmp(a, b)); };
function kSetResult(k, r) { // 點「結果」就直接記下來；同一次再點別的會改掉，再點同一個會取消
  const cur = S.kcur?.k === k.id ? (k.logs || []).find((l) => l.id === S.kcur.l) : null, today = localDay();
  const dropHH = () => calls().forEach((o) => { if (o.id === k.id) return; const n = (o.logs || []).filter((l) => !(l.via === k.id && l.date === today)); if (n.length !== (o.logs || []).length) { o.logs = n; Vault.put('calls', o); } });
  if (cur && cur.result === r) { k.logs = k.logs.filter((l) => l !== cur); S.kcur = null; dropHH(); const last = k.logs[k.logs.length - 1], st = last && RESULTS.find(([x]) => x === last.result); k.status = st ? st[1] : '待撥'; Vault.put('calls', k); return { removed: true }; }
  if (cur) { cur.result = r; cur.at = new Date().toISOString(); } else { const l = { id: uid(), date: today, at: new Date().toISOString(), result: r, note: '' }; k.logs = [...(k.logs || []), l]; S.kcur = { k: k.id, l: l.id }; }
  const res = RESULTS.find(([x]) => x === r); if (res) { k.status = res[1]; if (res[1] === '結案') k.nextDate = ''; }
  Vault.put('calls', k); dropHH(); let hn = 0;
  if (['已接・聊過', '約訪成功'].includes(r)) { const g = callHouseholds(calls()).get(hhKey(k)) || []; g.filter((o) => o.id !== k.id && !o.other && ['未打', '未接'].includes(callProg(o))).forEach((o) => { o.logs = [...(o.logs || []), { id: uid(), date: today, at: new Date().toISOString(), result: '同戶已聯絡', note: `跟 ${k.name || '同戶'} 講過`, via: k.id }]; Vault.put('calls', o); hn++; }); }
  return { hn };
}
function kStartCalling(fromId) { // 照撥打順序找下一位：今天打過的先跳過。順序在按「開始打電話」時就固定，中途改 LINE、分級也不會亂跳
  const q = kQueue(), today = localDay(), fresh = (k) => !kInRound(k), byId = new Map(q.map((k) => [k.id, k]));
  let snap = fromId && (S.kqSnap || []).includes(fromId) ? S.kqSnap : q.map((k) => k.id);
  const known = new Set(snap); snap = [...snap, ...q.filter((k) => !known.has(k.id)).map((k) => k.id)]; // 中途新加進名單的人排在最後
  const start = fromId ? snap.indexOf(fromId) + 1 : 0;
  const nx = snap.slice(start).map((id) => byId.get(id)).find((k) => k && fresh(k));
  if (!nx) { const fl = S.kmark !== '全部' ? `「${S.kmark}」` : ''; toast(q.length ? `${fl}第 ${kRound().n} 輪打完了；要再打沒接的，到總表按「第 ${kRound().n} 輪」開始下一輪` : fl ? `${fl}這組都打過了，換下一個標記` : '都打過了'); S.kcalling = false; App.render(); return; }
  if (!fromId) S.khist = []; else if (S.ksel) (S.khist = S.khist || []).push(S.ksel); // 記住走過的人，可以按「上一位」回去
  S.kqSnap = snap; S.kcalling = true; S.view = 'calls'; S.ktable = false; S.kfromTable = false; S.ksel = nx.id; S.kres = ''; S.showDetail = true; App.render(); window.scrollTo(0, 0);
}

function kCallBarHTML(k) {
  if (!S.kcalling) return ''; const q = kQueue(), r = callRank(k), lab = r === 0 ? '① ' + (k.tags || []).filter((t) => !isAgeTag(t)).join('、') : r === 1 ? '② 已加 LINE' : r === 2 ? '③ 其他' : '';
  const same = q.filter((x) => callRank(x) === r && kArea(x) === kArea(k)), pos = same.findIndex((x) => x.id === k.id);
  const td = new Date().toDateString(), met = calls().filter((x) => (x.logs || []).some((l) => l.result === '約訪成功' && l.at && new Date(l.at).toDateString() === td)).length;
  return `<div class="kcallbar"><span><b>📞 撥打中</b>　${S.kmark !== '全部' ? `<span class="pill p-go">${esc(S.kmark)}</span> ` : ''}${esc(lab)}・${esc(kArea(k) || '沒有地區')}${pos >= 0 ? `　第 ${pos + 1}／${same.length} 位` : ''}<span class="sub">　第 ${kRound().n} 輪還剩 <b>${q.filter((x) => !kInRound(x)).length}</b> 位・整份還有 ${q.length} 位沒接通</span>　🎯 約到 <b>${met}</b>／2${met >= 2 ? ' 🎉' : ''}</span><span style="display:flex;gap:6px"><button class="btn sm" data-act="kstop">結束</button>${(S.khist || []).length ? '<button class="btn sm" data-act="kprev">‹ 上一位</button>' : ''}<button class="btn sm pri" data-act="knext">下一位 ›</button></span></div>`;
}
function callTableHTML() {
  const all = calls(), q = S.q.trim(), hhs = callHouseholds(all), grpOf = (k) => hhs.get(hhKey(k));
  const areas = [...new Set(all.map(kArea).filter(Boolean))].sort(areaSort); if (S.kar !== '全部' && !areas.includes(S.kar)) S.kar = '全部';
  normAgeTags();
  const tags = [...callTags(), ...vslotChips()]; if (!['全部', ...KMARKS, ...tags].includes(S.kmark)) S.kmark = '全部';
  const markOk = kMarkOkFn(hhs);
  const funF = S.kfun && (kFunnel().find((x) => x[0] === S.kfun) || [])[1];
  let list = all.filter((k) => (!funF || (!k.other && funF(k))) && (S.kprog === '全部' || callProg(k) === S.kprog) && (S.kar === '全部' || kArea(k) === S.kar) && (S.klv === '全部' || (S.klv === '未分級' ? !k.level : k.level === S.klv)) && markOk(k) && (!q || [k.no, k.name, k.phone, k.home, k.addr, k.area, k.note, k.hh, k.otherWho].join(' ').includes(q))).sort(noCmp);
  if (S.ksort === 'addr') list.sort(addrCmp);
  if (S.ksort === 'call') list.sort((a, b) => callRank(a) - callRank(b) || ageRank(a) - ageRank(b) || areaSort(kArea(a), kArea(b)) || addrCmp(a, b));
  if (S.ksort === 'co') list.sort((a, b) => (a.ord2 ?? 1e9) - (b.ord2 ?? 1e9) || noCmp(a, b));
  if (S.ksort === 'hh') { const first = new Map(); list.forEach((k, i) => { const key = hhKey(k); if (!first.has(key)) first.set(key, i); }); list = list.map((k, i) => [k, i]).sort((x, y) => first.get(hhKey(x[0])) - first.get(hhKey(y[0])) || x[1] - y[1]).map(([k]) => k); }
  const mine = all.filter((k) => !k.other), n = (f) => mine.filter(f).length, na = (f) => all.filter(f).length, prog = (k) => callProg(k);
  const funnel = kFunnel().map(([l, f]) => [l, n(f)]);
  const dot = (v, l) => `<span class="kdot ${v}" title="${l}${v === 'ok' ? '接了' : v === 'no' ? '沒接' : '還沒打'}">${l[0]}</span>`;
  const chip = (key, x, c) => `<button class="chip${S[key] === x ? ' on' : ''}" data-${{ kprog: 'kprog', klv: 'klvf', kar: 'kar', kmark: 'kmark' }[key]}="${esc(x)}">${esc(x)} <span class="cnt">${c}</span></button>`;
  const KG = S.kview === 'gift', gevs = KG ? gevents() : []; if (KG && !gevs.some((x) => x.id === S.gev)) S.gev = gevs[0]?.id || null; const gev = KG ? Vault.get('gevents', S.gev) : null;
  const E = S.kedit && !KG, ti = (k, f, w, ph) => `<input class="nctxt" data-kte="${k.id}" data-kfield="${f}" value="${esc(k[f])}" style="width:${w}px"${ph ? ` placeholder="${ph}"` : ''}>`, cb = (k, f) => `<input type="checkbox" data-kte="${k.id}" data-kfield="${f}"${k[f] ? ' checked' : ''}>`;
  const cols = E ? ['序號', '姓名', '地區', '分級', '家戶', 'LINE', '退件', '不追蹤', '排訪日期', '見面', '重要事項', '']
    : ['序號', '姓名', '地區', '分級', '家戶', '三時段', '進度', '最近結果', '年曆', 'LINE', '排訪', '見面', '重要事項'];
  let prevKey = null, maxNo = -1, jumps = 0;
  const rows = list.map((k, ri) => { const nn = parseInt(k.no, 10), jump = (S.ksort === 'addr' || S.ksort === 'co') && !isNaN(nn) && nn < maxNo; if (jump) jumps++; if (!isNaN(nn)) maxNo = Math.max(maxNo, nn);
    const prevK = list[ri - 1], linked = prevK && k.hh && prevK.hh === k.hh, lk = S.ksort !== 'no' && prevK ? `<button class="klink${linked ? ' on' : ''}" data-klink="${k.id}" data-kprev="${prevK.id}" title="${linked ? '已跟上一位同一戶，再按一下拆開' : '跟上一位同一戶'}">${linked ? '🔗' : '＋🔗'}</button>` : ''; const sl = callSlots(k), l = logsOf(k)[0], gf = callGift(k), pg = prog(k), g = grpOf(k), key = hhKey(k);
    let head = '';
    if (S.ksort === 'call') { const ck = callRank(k) + '|' + kArea(k), pk2 = prevK ? callRank(prevK) + '|' + kArea(prevK) : ''; if (ck !== pk2) { const r = callRank(k), lab = r === 0 ? '① ' + (k.tags || []).filter((t) => !isAgeTag(t)).join('、') : r === 1 ? '② 已加 LINE' : r === 2 ? '③ 其他' : '不追蹤', cnt = list.filter((x) => callRank(x) + '|' + kArea(x) === ck).length; head = `<tr class="khh"><td colspan="${cols.length}"><b>${esc(lab)}</b>・${esc(kArea(k) || '沒有地區')} <span class="sub">${cnt} 位</span></td></tr>`; } }
    if (S.ksort === 'hh' && key !== prevKey && g.length > 1) { const pend = hhPending(g); head = `<tr class="khh"><td colspan="${cols.length}"><b>家戶・${esc(g.find((x) => x.hh)?.hh || '同地址')}</b> <span class="sub">${g.length} 人・${esc(g[0].addr || '')}</span> ${pend ? `<span class="pill p-wait">待電話確認</span> <button class="btn sm" data-khhok="${esc(key)}">✓ 確認同一戶</button>` : '<span class="pill p-done">已確認</span>'}</td></tr>`; }
    prevKey = key;
    const hhCell = k.hh ? esc(k.hh) : g.length > 1 ? `<span class="sub">同地址 ${g.length} 人</span>` : '';
    const badges = `${k.mailBack ? '<span class="pill p-off">退件</span>' : ''}${k.other ? `<span class="pill p-off">${esc(skipWhy(k))}${k.otherWho ? '・' + esc(k.otherWho) : ''}</span>` : ''}`;
    if (E) return head + `<tr class="kedit${k.other ? ' kother' : ''}${linked ? ' klinked' : ''}"><td class="sub">${lk}${esc(k.no || '')}${jump ? '<span class="kjump" title="序號比上一位小">↰</span>' : ''}</td><td>${ti(k, 'name', 90)} <button class="linkbtn" data-ksel="${k.id}">開</button></td><td>${ti(k, 'area', 70)}</td>
      <td><select data-kte="${k.id}" data-kfield="level"><option value=""></option>${LEVELS.map((x) => `<option${k.level === x ? ' selected' : ''}>${x}</option>`).join('')}</select></td><td>${ti(k, 'hh', 80, g.length > 1 ? '同地址' : '')}</td>
      <td>${cb(k, 'line')}</td><td>${cb(k, 'mailBack')}</td><td>${cb(k, 'other')} ${k.other ? `<select data-kte="${k.id}" data-kfield="otherWhy">${KSKIP.map((x) => `<option${skipWhy(k) === x ? ' selected' : ''}>${x}</option>`).join('')}</select> ${ti(k, 'otherWho', 70, skipWhy(k) === '同事的件' ? '哪位同事' : '補充')}` : ''}</td>
      <td><input type="date" data-kte="${k.id}" data-kfield="visitDate" value="${esc(k.visitDate)}"></td><td>${cb(k, 'met')}</td><td>${ti(k, 'note', 180)}</td><td>${badges}</td></tr>`;
    return head + `<tr data-ksel="${k.id}" class="kp-${pg}${k.other ? ' kother' : ''}${linked ? ' klinked' : ''}">
     <td class="sub">${lk}${esc(k.no || '')}${jump ? '<span class="kjump" title="序號比上一位小">↰</span>' : ''}</td><td><b>${esc(k.name || '未填')}</b> ${(k.tags || []).map((t) => `<span class="pill p-go">${esc(t)}</span>`).join('')}${badges}</td><td>${esc(kArea(k))}</td><td>${k.level ? `<b class="lvl lv-${esc(k.level)}">${esc(k.level)}</b>` : ''}</td><td>${hhCell}</td>
     <td><span class="kdots">${dot(sl['上午'], '上午')}${dot(sl['下午'], '下午')}${dot(sl['晚上'], '晚上')}</span></td><td><span class="kprog">${pg}</span></td>
     <td>${l ? `${esc(l.result)}<span class="sub"> ${fmtDay(l.date).slice(5)}</span>` : ''}</td><td>${gf ? `<span class="kg kg-${gf}">${gf === '要' ? `要 ${esc(k.giftQty)} 份` : gf}</span>` : ''}</td><td>${klmBtn(k)}</td>
     <td>${k.visitDate ? fmtDay(k.visitDate).slice(5) : pg === '已排訪' ? '✓' : ''}</td><td>${kLastVisit(k) ? fmtDay(kLastVisit(k).date).slice(5) + ((k.visits || []).length > 1 ? `<span class="sub"> ×${k.visits.length}</span>` : '') : k.met ? '✓' : ''}</td><td class="knote">${esc((k.note || l?.note || '').slice(0, 40))}</td></tr>`; }).join('');
  const tableHTML = KG ? callGiftSheetHTML(list, gev, gevs) : `<div class="ktablewrap"><table class="ktable${E ? ' editing' : ''}"><thead><tr>${cols.map((c) => `<th>${c}</th>`).join('')}</tr></thead><tbody>${rows}</tbody></table>${list.length ? '' : '<div class="empty">沒有符合的對象。</div>'}</div>`;
  const fsum = [S.q.trim() && '搜尋「' + S.q.trim() + '」', S.kfun && S.kfun !== '名單' && S.kfun, S.kprog !== '全部' && S.kprog, S.klv !== '全部' && S.klv, S.kmark !== '全部' && S.kmark, S.kar !== '全部' && S.kar].filter(Boolean);
  return `<div class="colhead${S.kfold ? ' kfolded' : ''}"><h1>服務件總表 <span style="display:flex;gap:6px;flex-wrap:wrap"><span class="seg2"><button class="btn sm${KG ? '' : ' pri'}" data-kview="prog">進度</button><button class="btn sm${KG ? ' pri' : ''}" data-kview="gift">🎁 送禮</button></span><span class="seg2">${[['call', '撥打順序'], ['no', '序號'], ['addr', '地址'], ...(all.some((k) => k.ord2 != null) ? [['co', '公司順序']] : []), ['hh', '家戶']].map(([v, l]) => `<button class="btn sm${S.ksort === v ? ' pri' : ''}" data-ksort="${v}">${l}</button>`).join('')}</span>${KG ? '' : `<button class="btn${E ? ' pri' : ''}" data-act="kedit">${E ? '✓ 改好了' : '✎ 直接修改'}</button>`}<button class="btn" data-act="kfold">${S.kfold ? '▾ 展開篩選' : '▴ 收起篩選'}</button><button class="btn" data-act="klist">‹ 名單</button><details class="kmore"><summary class="btn">⋯ 更多</summary><div class="kmenu"><button class="btn" data-act="cflow">流程（可印 A4）</button><button class="btn" data-act="importcalls">匯入名單</button><button class="btn" data-act="kphoto">📷 拍照新增</button><button class="btn" data-act="newcall">＋ 新增一位</button><button class="btn" data-act="ktagimp">名單加標籤</button><button class="btn" data-act="korder">匯入另一種排序</button></div></details>${(() => { const r = kRound(), left = kQueue().filter((k) => !kInRound(k)).length; return `<button class="btn" data-act="knewround" title="這一輪打過的人先不再帶，按這裡開始下一輪">第 ${r.n} 輪・剩 ${left} 位</button>${r.n > 1 && String(r.start).slice(0, 10) >= new Date(Date.now() - 3 * 864e5).toISOString().slice(0, 10) ? `<button class="btn" data-act="kundoround" title="不小心按到下一輪，按這裡回去">← 回第 ${r.n - 1} 輪</button>` : ''}`; })()}<button class="btn pri" data-act="kstart">📞 開始打電話</button></span></h1>
   ${S.kfold ? `<div class="kfoldsum">篩選：${fsum.length ? esc(fsum.join('・')) : '全部'}　<b>${list.length}</b> 位　<button class="linkbtn" data-act="kfold">展開</button></div>` : ''}
   <div class="kfunnel">${funnel.map(([l, v]) => `<button class="${S.kfun === l || (!S.kfun && l === '名單') ? 'on' : ''}" data-kfun="${esc(l)}"><span>${l}</span><b>${v}</b></button>`).join('<i>›</i>')}</div>
   <input class="search" id="q" placeholder="搜尋序號、姓名、電話、地址、家戶" value="${esc(S.q)}" autocomplete="off">
   <div class="chips"><span class="sub" style="align-self:center">進度</span>${['全部', ...PROGS].map((x) => chip('kprog', x, x === '全部' ? all.length : na((k) => prog(k) === x))).join('')}</div>
   <div class="chips"><span class="sub" style="align-self:center">分級</span>${['全部', ...LEVELS, '未分級'].map((x) => chip('klv', x, x === '全部' ? all.length : x === '未分級' ? na((k) => !k.level) : na((k) => k.level === x))).join('')}</div>
   ${(() => { const mc = (x) => chip('kmark', x, all.filter((k) => { const o = S.kmark; S.kmark = x; const r = markOk(k); S.kmark = o; return r; }).length), ut = callTags(), row = (lab, xs, cls) => xs.length ? `<div class="chips${cls ? ' ' + cls : ''}"><span class="sub" style="align-self:center">${lab}</span>${xs.map(mc).join('')}</div>` : '';
     return row('名單', ['全部', ...ut.filter((t) => !isAgeTag(t))], 'kmain') + row('年齡', ut.filter(isAgeTag)) + row('聯絡', ['今天打過', '待補結果', '已傳簡訊', '家戶待確認']) + row('LINE', ['已加 LINE', '未加 LINE', 'LINE 從沒回', '年曆未回', '年曆待問']) + row('可拜訪', vslotChips()) + row('其他', ['沒電話', '退件', '不追蹤']); })()}
   ${areas.length ? `<div class="chips"><span class="sub" style="align-self:center">地區</span>${['全部', ...areas].map((x) => chip('kar', x, x === '全部' ? all.length : na((k) => kArea(k) === x))).join('')}</div>` : ''}</div>
  ${S.ksort === 'co' ? `<div class="note">照你匯入的公司排序。${jumps ? `有 <b>${jumps}</b> 位的序號比上一位小（標 ↰），就是公司排得跟序號不一樣的地方。` : '跟序號順序完全一樣。'}${all.some((k) => k.ord2 == null) ? `另外有 ${all.filter((k) => k.ord2 == null).length} 位不在那份排序裡，放在最後。` : ''} <button class="linkbtn" data-act="korder">重新匯入排序</button></div>` : ''}
  ${S.ksort === 'call' ? `<div class="note">撥打順序：① 有標籤的（例如主管推薦的意外險升級）→ ② 已加 LINE → ③ 其他；每一組裡再照地區由近到遠、地址排。不追蹤的放最後。搭配上面「進度：未打」「地區」一起用，一次打完一區。</div>` : ''}
  ${S.ksort === 'addr' ? `<div class="note">照郵遞區號、地址排。${jumps ? `有 <b>${jumps}</b> 位的序號比上一位小（標 ↰），那些就是跟你原本順序不一樣的地方。` : '跟你原本的序號順序完全一樣。'}地址相鄰、看起來同一戶的，按序號前面的「＋🔗」就跟上一位拉成同一戶，再按一下拆開。</div>` : S.ksort === 'hh' ? '<div class="note">同一戶的排在一起。沒拉過的，地址一樣也會先放一起，標「待電話確認」。</div>' : ''}
  ${E ? '<div class="note">直接修改模式：改完一格點別的地方就存好。序號不能改，維持名單原本的編號。家戶那格打一樣的名字（例如「王家」），地址不同也會排在一起。</div>' : ''}
  ${tableHTML}
  <div class="sub" style="margin-top:8px">三時段：灰色＝還沒打、紅色＝打了沒接、綠色＝接了。點任何一列打開這個人。不追蹤的（同事的件、保經…）不算進上面的進度條。換排序只是換顯示順序，序號不會變。</div>`;
}
const LEVELS = ['A', 'B', 'C-1', 'C-2', 'C-3'];
const LEVEL_TIP = { A: 'VIP，高度優先', B: '有預算、有促約機會', 'C-1': '有關鍵人物，預算不夠', 'C-2': '關係好，觀念還沒到', 'C-3': '排斥、忙、沒需求，用寄的' };
const CALL_CHECKS = [['chkAgent', '服務人員確認'], ['chkHouse', '家戶確認'], ['chkJob', '職業類別確認']];
const WEEK = '日一二三四五六';
const slotOf = (iso) => { const t = new Date(iso), h = t.getHours(), wk = t.getDay(); return (wk === 0 || wk === 6 ? '假日' : '平日') + (h < 12 ? '上午' : h < 18 ? '下午' : '晚上'); };
const callWhen = (iso) => { const t = new Date(iso); return `週${WEEK[t.getDay()]} ${String(t.getHours()).padStart(2, '0')}:${String(t.getMinutes()).padStart(2, '0')}`; };
function answerStatsHTML(k) { // 每通電話自動記下撥打時間，算出什麼時段比較會接
  const logs = (k.logs || []).filter((l) => l.at); if (!logs.length) return '';
  const m = {}; logs.forEach((l) => { const s = slotOf(l.at); m[s] = m[s] || { ok: 0, no: 0 }; ['未接', '空號／錯號'].includes(l.result) ? m[s].no++ : m[s].ok++; });
  return `<div class="sec"><h2>接聽時段 <span class="sub">照每通電話的撥打時間自動統計</span></h2><div class="tags">${Object.entries(m).sort((a, b) => b[1].ok - a[1].ok).map(([s, v]) => `<span class="tag${v.ok ? ' on' : ''}" style="cursor:default">${s}：接 ${v.ok}・未接 ${v.no}</span>`).join('')}</div></div>`;
}
const scripts = () => notes().filter((n) => n.kind === 'script').sort((a, b) => (a.createdAt || '').localeCompare(b.createdAt || ''));
const logsOf = (k) => (k.logs || []).slice().sort((a, b) => (b.date || '').localeCompare(a.date || '') || (b.at || '').localeCompare(a.at || ''));
const stCls = (st) => (st === '已約訪' ? 'p-done' : st === '結案' ? 'p-off' : st === '再聯絡' ? 'p-wait' : 'p-go');
const SAMPLE_SCRIPT = '1. 問候、身分、目的\n您好，請問是○○先生／小姐嗎？我是國泰人壽的馥瑋，負責您的保單服務。現在講電話方便嗎？大概兩三分鐘。\n年底了，打來確認一下您的資料，也準備了年曆要送您。\n\n2. 確認資料、保單一句話\n地址還是○○嗎？電話是這支嗎？\n→ 順便問：保單上的家人還住一起嗎？要不要也幫他們準備一份？工作有沒有換？職業類別不一樣，意外險的理賠可能會受影響。\n保單只講現況：您目前有醫療和意外，都正常有效。（細節留到見面）\n\n3. 關心、聽、關鍵字\n快年底了，今年過得還好嗎？\n→ 對方回什麼就順著聊：最近工作還是很忙嗎？孩子都好嗎？\n→ 聽：說到生活上的變化就是線索，不打斷，不急著接商品；邊聽邊判斷分級 A／B／C-1／C-2／C-3。\n→ 只順口提一樣，說完就停。例如：您保單也好幾年了，我可以免費幫您整理成一張表，看哪裡重複、哪裡不夠。\n\n4. 年曆約時間、加 LINE\n年曆想親自拿給您，哪天方便？我加您 LINE，到時候好聯絡。\n說好：那我○月○日把年曆送過去，順便把整理好的表帶給您看。\n說不用：好的，謝謝您。有任何保單的問題都可以直接找我。（不追）';
function callListHTML() {
  const q = S.q.trim(), all = calls(), today = localDay();
  const rank = (k) => ({ 再聯絡: 0, 待撥: 1, 已約訪: 2, 結案: 3 }[k.status] ?? 1);
  const areas = [...new Set(all.map(kArea).filter(Boolean))].sort(areaSort);
  if (S.kar !== '全部' && !areas.includes(S.kar)) S.kar = '全部';
  const list = all.filter((k) => (S.kst === '全部' || k.status === S.kst) && (S.kar === '全部' || kArea(k) === S.kar) && (S.klv === '全部' || (S.klv === '未分級' ? !k.level : k.level === S.klv)) && (!q || [k.name, k.phone, k.source, k.note, k.addr, k.area].join(' ').includes(q)))
    .sort((a, b) => rank(a) - rank(b) || (a.nextDate || '9999').localeCompare(b.nextDate || '9999') || noCmp(a, b));
  const fsum = [q && '搜尋「' + q + '」', S.kst !== '全部' && S.kst, S.klv !== '全部' && S.klv, S.kar !== '全部' && S.kar].filter(Boolean);
  return `<section class="col"><div class="colhead${S.kfold ? ' kfolded' : ''}"><h1>服務件 <span style="display:flex;gap:6px"><button class="btn" data-act="kcol" title="收起名單，右邊變寬">«</button><button class="btn" data-act="ktable">總表</button><details class="kmore"><summary class="btn">⋯ 更多</summary><div class="kmenu"><button class="btn" data-act="cflow">流程（可印 A4）</button><button class="btn" data-act="importcalls">匯入名單</button><button class="btn" data-act="kphoto">📷 拍照新增</button><button class="btn" data-act="newcall">＋ 新增一位</button><button class="btn" data-act="ktagimp">名單加標籤</button><button class="btn" data-act="korder">匯入另一種排序</button></div></details></span></h1>
  ${S.kcalling ? '' : '<button class="btn pri kstartbig" data-act="kstart">📞 開始打電話<span>照順序一位一位帶你打</span></button>'}
  ${S.kfold ? `<div class="kfoldsum">篩選：${fsum.length ? esc(fsum.join('・')) : '全部'}　<b>${list.length}</b> 位　<button class="linkbtn" data-act="kfold">▾ 展開篩選</button></div>` : ''}
  <div class="mobsync">${syncHTML()}</div>
  <input class="search" id="q" placeholder="搜尋姓名、電話、地址、來源" value="${esc(S.q)}" autocomplete="off">
  <div class="chips">${['全部', ...CALL_ST].map((x) => `<button class="chip${S.kst === x ? ' on' : ''}" data-kst="${x}">${x} <span class="cnt">${x === '全部' ? all.length : all.filter((k) => k.status === x).length}</span></button>`).join('')}</div>
  <div class="chips subchips"><span class="sub" style="align-self:center">分級</span>${['全部', ...LEVELS, '未分級'].map((x) => `<button class="chip${S.klv === x ? ' on' : ''}" data-klvf="${x}">${x} <span class="cnt">${x === '全部' ? all.length : x === '未分級' ? all.filter((k) => !k.level).length : all.filter((k) => k.level === x).length}</span></button>`).join('')}</div>
  ${areas.length ? `<div class="chips subchips"><span class="sub" style="align-self:center">地區</span>${['全部', ...areas].map((x) => `<button class="chip${S.kar === x ? ' on' : ''}" data-kar="${esc(x)}">${esc(x)} <span class="cnt">${x === '全部' ? all.length : all.filter((k) => kArea(k) === x).length}</span></button>`).join('')}</div>` : ''}
  ${S.kfold ? '' : '<button class="linkbtn kfoldbtn" data-act="kfold">▴ 收起篩選</button>'}</div>
  <div class="list">${list.length ? list.map((k) => { const l = logsOf(k)[0], due = k.nextDate && k.status !== '結案' && k.nextDate <= today; return `<button class="item${k.id === S.ksel ? ' on' : ''}" data-ksel="${k.id}"><span class="t"><span>${k.no ? `<span class="kno">${esc(k.no)}</span>` : ''}${esc(k.name || '未填姓名')}</span><span class="pill ${stCls(k.status)}">${esc(k.status)}</span></span><span class="s">${k.level ? `<b class="lvl lv-${esc(k.level)}">${esc(k.level)}</b> ` : ''}${k.area ? esc(k.area) + ' · ' : ''}${l ? `上次 ${fmtDay(l.date).slice(5)} ${esc(l.result)}` : '還沒打過'}${k.nextDate && k.status !== '結案' ? ` · <span class="${due ? 'due' : ''}">下次 ${fmtDay(k.nextDate).slice(5)}${k.nextTime ? ' ' + esc(k.nextTime) : ''}</span>` : ''}${k.source ? ' · ' + esc(k.source) : ''}</span></button>`; }).join('') : `<div class="empty">${all.length ? '沒有符合的對象。' : '還沒有服務件名單。按「匯入名單」一次貼上很多人，或「＋ 新增」一個一個加。'}</div>`}</div></section>`;
}
const PTYPES = ['住院', '手術', '意外', '實支', '壽險', '癌症', '重大傷病', '長照', '儲蓄／年金', '投資型'];
const kAgeOpts = () => { const cnt = new Map(); calls().forEach((o) => (o.tags || []).filter(isAgeTag).forEach((t) => { const n = ageNorm(t); const m = cnt.get(n) || new Map(); m.set(t, (m.get(t) || 0) + 1); cnt.set(n, m); }));
  ['20-29', '30-44', '45-59', '60以上'].forEach((n) => { if (!cnt.has(n)) cnt.set(n, new Map([[n, 0]])); });
  return [...cnt].map(([n, m]) => [n, [...m].sort((a, b) => b[1] - a[1])[0][0]]).sort((a, b) => parseInt(a[0], 10) - parseInt(b[0], 10)); };
const PTB = (x) => { const k = curCall(); return `<button class="tag sm${(k?.ptypes || []).includes(x) ? ' on' : ''}" data-kpt="${x}">${x}</button>`; };
const kTab = () => S.kdtab || (S.kcalling ? 'call' : 'rec');
const ageNorm = (x) => String(x || '').replace(/\s|歲/g, '').replace(/[~～－]/g, '-');
function kCallPrepHTML(k, logs) { // 電訪分頁：流程模板套進這個人的資料
  cfMigrate(); cfMigrate2(); cfMigrate3(); const B = cfBlocks(), find = (re) => B.find((b) => re.test(b.title || ''));
  const age = (k.tags || []).filter(isAgeTag).map(ageNorm)[0] || '', last = logs[0];
  const facts = [['年齡', age || '未標'], ['地址', k.addr || ''], ['職業', k.job || ''], ['保單', k.policy || ''], ['備註', k.note || ''], ['上次', last ? `${String(last.date || '').slice(5).replace('-', '/')} ${last.result}${last.note ? '（' + last.note + '）' : ''}` : '還沒打過'], ['住址觀察', k.addrNote || '']].filter(([, v]) => v);
  const pre = find(/^打之前/), mid = find(/^電話中/), Q = clueQ();
  const dom = (h) => new DOMParser().parseFromString(`<div>${h}</div>`, 'text/html').body.firstChild;
  let midHTML = mid ? cfRichBody(mid) : '';
  { // 問卷拆進電話中：每個人都問的放在③前面，他那個年齡組＋聽到才點放在④前面，提醒放最後
    const baseQ = Q.qs.filter((q) => q.kind === 'base'), ageQ = Q.qs.filter((q) => q.kind === 'age' && (!age || ageNorm(q.age) === age)), hearQ = Q.qs.filter((q) => q.kind === 'hear'), polQ = Q.qs.filter((q) => q.kind === 'pol'), tagQ = Q.qs.filter((q) => q.kind === 'tag' && (k.tags || []).includes(q.tag)), endQ = Q.qs.filter((q) => q.kind === 'end');
    const confBox = baseQ.length ? `<div class="kqbox"><div class="kqbt">確認資料時順口問一句 <span class="sub">挑一兩題就好</span></div>${baseQ.map((q) => kqRowHTML(k, q)).join('')}</div>` : '';
    const ageBox = polQ.length || ageQ.length || hearQ.length ? `<div class="kqbox kqage">${polQ.map((q) => kqRowHTML(k, { ...q, title: '📋 ' + q.title })).join('')}${ageQ.map((q) => kqRowHTML(k, { ...q, title: '🎯 ' + q.title })).join('')}${hearQ.map((q) => kqRowHTML(k, q)).join('')}</div>` : '';
    const tagBox = (endQ.length ? `<div class="kqbox kqend">${endQ.map((q) => kqRowHTML(k, q)).join('')}</div>` : '') + (tagQ.length ? `<div class="kqbox kqtag">${tagQ.map((q) => kqRowHTML(k, q) + (q.id === 'q_unv' ? '<button class="btn sm kcways" data-cways="1">📋 不用見面的方法・步驟圖</button>' : '')).join('')}</div>` : '');
    const tailBox = Q.foot ? `<div class="kclue3">${String(Q.foot).split('\n').map((x) => `<div>${cfEm(x)}</div>`).join('')}</div>` : '';
    const m = dom(midHTML), kids = [...(m.querySelector('.cfrich') || m).children], at = (ch) => kids.find((x) => x.textContent.trim().startsWith(ch));
    const put = (ch, html) => { if (!html) return false; const el = at(ch); if (!el) return false; el.insertAdjacentHTML('beforebegin', html); return true; };
    const okC = put('③', confBox), okA = put('④', ageBox);
    { const e5 = at('⑤'); if (e5) { e5.classList.add('kstep5'); e5.insertAdjacentHTML('beforeend', k.line ? ` <button class="k5add on" data-k5off="${k.id}" title="點錯了？再點一下取消">✓ 已加 LINE</button>` : ` <button class="k5add" data-klm="${k.id}">＋ 已加 LINE</button>`); } }
    let okT = false; if (tagBox) { const e5 = at('⑤'); if (e5) { let n = e5; while (n.nextElementSibling && /^(接到|同戶)/.test(n.nextElementSibling.textContent.trim())) n = n.nextElementSibling; n.insertAdjacentHTML('afterend', tagBox); okT = true; } }
    midHTML = m.innerHTML + (okC ? '' : confBox) + (okA ? '' : ageBox) + (okT ? '' : tagBox) + tailBox;
  }
  return `<div class="kprep">
   <div class="sec kpbox kpre"><div class="kpgrid">
    <div class="kpleft"><div class="kprow"><b class="kph">打之前</b><span class="klab">年齡</span>${kAgeOpts().map(([n, raw]) => `<button class="tag sm${age === n ? ' on' : ''}" data-kage="${esc(raw)}">${esc(n)}</button>`).join('')}</div>
     <div class="kprow"><b class="kph"></b><span class="klab">要確認</span><button class="tag sm${k.needBen ? ' on' : ''}" data-kchk="needBen">受益人</button><button class="tag sm${k.needJob ? ' on' : ''}" data-kchk="needJob">職業類別</button>${pre ? `<button class="linkbtn" data-act="kpretip">${S.kpretip ? '收起提醒' : '提醒'}</button>` : ''}</div>
     <div class="kprow"><b class="kph"></b><span class="klab">備註</span><input class="kpnote" id="kf_prepNote" data-kf="prepNote" value="${esc(k.prepNote)}" placeholder="打之前想到的，例如：保單快滿期"></div></div>
    <div class="kptri"><span class="klab">已有</span><div class="kptri3"><div>${['長照'].map(PTB).join('')}<b>失能</b></div><div>${['重大傷病', '癌症'].map(PTB).join('')}</div><div>${[...((curCall()?.ptypes || []).includes('醫療') ? ['醫療'] : []), '住院', '手術', '意外', '實支'].map(PTB).join('')}</div></div></div>
    <div class="kpside">${['壽險', '儲蓄／年金', '投資型'].map(PTB).join('')}</div>
   </div>
    ${pre && S.kpretip ? `<div class="kpretip">${cfRichBody(pre)}</div>` : ''}</div>
   <div class="sec kpbox kmid"><h2>電話中</h2><div class="kopen">開口：「請問是 <b>${esc(k.name || '')}</b> 嗎？」</div>${midHTML}</div>
  </div>`;
}
function kCallMoreHTML() { // 電訪分頁最下面：其他小抄收起來
  const skip = /^(打之前|電話中|掛電話後|只做一次|之後)|線索|分級/; const rest = cfBlocks().filter((b) => !skip.test(b.title || ''));
  return rest.length ? `<details class="sec" data-dk="kpmore"><summary><h2 style="display:inline">其他小抄</h2> <span class="sub">${rest.map((b) => esc(b.title)).join('、')}</span></summary><div class="cfgridx">${rest.map((b) => `<div class="cfb w${b.w || 1}"><h2>${esc(b.title)}</h2>${cfRichBody(b)}</div>`).join('')}</div></details>` : '';
}
function callDetailHTML() { // 一張「這通電話」卡從上點到下；很少改的收起來
  const k = curCall();
  if (!k) return '<div class="empty">從左邊選一位要撥打的對象。</div>';
  const scs = scripts(); if (!scs.some((x) => x.id === S.script)) S.script = scs[0]?.id || null; const sc = Vault.get('notes', S.script);
  const cl = k.clientId && Vault.get('clients', k.clientId), logs = logsOf(k);
  const evs = gevents(); if (!evs.some((x) => x.id === S.gev)) S.gev = evs[0]?.id || null; const ev = S.gev && Vault.get('gevents', S.gev);
  const g = ev && giftsOf(ev.id).find((x) => x.who?.type === 'call' && x.who.id === k.id), gItems = g && Object.keys(g.items || {}).length;
  const tel = (x, lab) => x ? `<a class="ktel" href="tel:${esc(x.replace(/[^0-9+#*]/g, ''))}"><span>${lab}</span>📞 ${esc(x)}</a>` : '';
  return `${S.kcolHide ? '<button class="btn sm kcolshow" data-act="kcol">» 名單</button>' : ''}${kCallBarHTML(k)}<button class="back" data-act="back">‹ 服務件名單</button>${S.kfromTable ? '<button class="btn sm" data-act="ktable" style="margin-bottom:8px">‹ 回總表</button>' : ''}
  <div class="ktop">  <div class="dhead"><input class="title" id="kf_name" data-kf="name" style="width:${Math.max(3, (k.name || '').length + 1)}em" value="${esc(k.name)}" placeholder="姓名" aria-label="姓名">${logs.length ? '' : '<span class="khist0">📞 還沒打過</span>'}<button class="btn sm" data-act="kphotoin">📷 拍照帶入</button><span class="pill ${stCls(k.status)}">${esc(k.status)}</span></div>
  <div class="khero">${tel(k.phone, '手機')}${/^09/.test((k.phone || '').replace(/\D/g, '')) ? '<button class="ktel ksms" data-act="ksms"><span>簡訊</span>💬 選範本傳</button>' : ''}${tel(k.home, '住家')}${!k.phone && !k.home ? '<span class="sub">沒有電話：到「聯絡資料」補，或用寄的</span>' : ''}
   <span class="khtags">${(k.tags || []).map((t) => `<span class="pill p-go">${esc(t)}</span>`).join(' ')}<button class="linkbtn" data-act="ktagpick" style="margin:0 6px">＋ 標籤</button></span>
   ${k.addr ? `<div class="sub khaddr">${esc(k.addr)}${k.hh ? '・' + esc(k.hh) : ''}</div>` : ''}
   ${(() => { const oth = (callHouseholds(calls()).get(hhKey(k)) || []).filter((o) => o.id !== k.id); return `<div class="khhrow"><span class="sub">同戶</span>${oth.map((o) => { const gf = callGift(o), pg = callProg(o); return `<button class="tag" data-ksel="${o.id}">${esc(o.name || '未填')}<span class="sub">　${esc(pg)}${gf ? '・年曆' + esc(gf === '要' ? '要' : gf) : ''}</span> ›</button>`; }).join('')}<button class="linkbtn" data-act="hhopen">${oth.length ? '＋ 再連結家人' : '＋ 連結家人'}</button></div>`; })()}
   <div class="khskip"><button class="tag${k.other ? ' on' : ''}" data-kchk="other">${k.other ? '✓ ' : ''}不追蹤</button>${k.other ? `<select data-kf="otherWhy" id="kf_otherWhy2" aria-label="原因">${KSKIP.map((x) => `<option${skipWhy(k) === x ? ' selected' : ''}>${x}</option>`).join('')}</select><input data-kf="otherWho" id="kf_otherWho2" value="${esc(k.otherWho)}" placeholder="${skipWhy(k) === '同事的件' ? '哪位同事' : '補充'}">` : ''}<button class="tag${k.mailBack ? ' on' : ''}" data-kchk="mailBack">寄信退件</button></div></div>
  ${(() => { const tb = kTab(); return `<div class="seg2 kdtabs"><button class="btn sm${tb === 'call' ? ' pri' : ''}" data-kdtab="call">📞 電訪</button><button class="btn sm${tb === 'rec' ? ' pri' : ''}" data-kdtab="rec">📋 記錄</button></div>`; })()}</div>
  ${(() => { if (!logs.length) return ''; const one = (l) => `${String(l.date || '').slice(5).replace('-', '/')}${l.at ? ' ' + callWhen(l.at) : ''} <b>${esc(l.result)}</b>${l.sms ? ' 💬' : ''}${l.note ? `<span class="sub">（${esc(l.note)}）</span>` : ''}`;
    return `<details class="khist" data-dk="khist"><summary>📞 打過 <b>${logs.length}</b> 次：${logs.slice(0, 3).map(one).join('　・　')}${logs.length > 3 ? '　…' : ''} <span class="linkbtn">看全部／補備註</span></summary>
     <div class="tl">${logs.map((l) => `<div class="tli"><span class="tldot"></span><div class="tlrow"><span class="tldate" style="padding:3px 6px">${fmtDay(l.date)}${l.at ? ' ' + callWhen(l.at) : ''}</span><span class="tltitle" style="padding:3px 6px">${esc(l.result)}${l.sms ? '・💬 ' + esc(l.sms) : ''}</span><button class="tldel" data-kdel="${l.id}" aria-label="刪除這通">✕</button></div><input class="klnote" id="klnote2_${l.id}" data-klognote="${l.id}" value="${esc(l.note || '')}" placeholder="這通的備註（可補寫）"></div>`).join('')}</div>${answerStatsHTML(k)}</details>`; })()}
  ${kTab() === 'call' ? kCallPrepHTML(k, logs) : ''}
  <div class="sec kcard"><h2>${kTab() === 'call' ? '掛電話後' : '這通電話'}</h2>
   <div class="krow"><span class="klab">結果</span><div class="tags">${(() => { const cr = S.kcur?.k === k.id ? (k.logs || []).find((l) => l.id === S.kcur.l)?.result : ''; return RESULTS.map(([r]) => `<button class="tag${cr === r ? ' on' : ''}" data-kres="${r}">${r}</button>`).join('') + (cr ? '<span class="sub">　✓ 已記錄</span>' : ''); })()}</div></div>
   ${(() => { const cl = S.kcur?.k === k.id ? (k.logs || []).find((l) => l.id === S.kcur.l) : null; return cl ? `<div class="krow"><span class="klab">這通</span><div><button class="tag${cl.sms ? ' on' : ''}" data-act="ksmsmark">${cl.sms ? '✓ 有傳簡訊' : '💬 有傳簡訊'}</button>${cl.sms ? `<span class="sub">　${esc(cl.sms)}</span>` : ''}<input class="klnote" id="klnote_${cl.id}" data-klognote="${cl.id}" value="${esc(cl.note || '')}" placeholder="這通電話的備註，例：女兒接的，媽媽在上班，晚上再打"></div></div>` : ''; })()}
   <div class="krow"><span class="klab">分級</span><div class="tags">${LEVELS.map((x) => `<button class="tag lvtag${k.level === x ? ' on' : ''}" data-klv="${x}" title="${esc(LEVEL_TIP[x])}"><b>${x}</b> <span class="lvtip">${LEVEL_TIP[x]}</span></button>`).join('')}</div></div>
   ${(() => { const oth = (callHouseholds(calls()).get(hhKey(k)) || []).filter((o) => o.id !== k.id && !o.giftWith); if (!oth.length && !k.giftWith) return ''; const w = k.giftWith && Vault.get('calls', k.giftWith); return `<div class="krow"><span class="klab">同戶</span><div class="kgift"><span class="seg2">${[['', '分開送'], ...oth.map((o) => [o.id, '跟 ' + (o.name || '家人') + ' 一份'])].map(([v, l]) => `<button class="btn sm${(k.giftWith || '') === v ? ' pri' : ''}" data-kgw="${v}">${esc(l)}</button>`).join('')}</span>${w ? `<span class="sub">${esc(w.name || '')}：年曆${esc(callGift(w) || '還沒記')}</span>` : ''}</div></div>`; })()}
   ${k.giftWith ? '' : `<div class="krow"><span class="klab">年曆</span><div class="kgift">${gItems ? `<span>已選款式：${esc(giftItemsText(g, ev))}</span>` : `<label><input type="checkbox" data-kte="${k.id}" data-kfield="giftTbd"${k.giftTbd || +k.giftQty > 0 ? ' checked' : ''}> 要</label><label>份數 <input class="gcell gn" inputmode="numeric" data-kte="${k.id}" data-kfield="giftQty" value="${esc(k.giftQty || '')}"></label>`}<label><input type="checkbox" data-kte="${k.id}" data-kfield="giftSkip"${k.giftSkip ? ' checked' : ''}> 不送</label>${ev ? `<label>送法 <select class="gcell" data-kgm="${k.id}">${['', '當面', '寄送', '放管理室'].map((m) => `<option${(g?.method || '') === m ? ' selected' : ''}>${m}</option>`).join('')}</select></label><label><input type="checkbox" class="gchk" data-kgd="${k.id}"${g?.status === '已送' ? ' checked' : ''}> 已送</label>` : ''}</div></div>`}
   ${k.giftWith ? '' : `<details class="kgiftmore" data-dk="kgift"><summary class="sub">挑款式、送禮細節</summary>${giftSectionHTML('call', k.id, k.name)}</details>`}
   <div class="krow"><span class="klab">可拜訪</span><div class="tags">${VSLOTS.map((v) => `<button class="tag${(k.visitSlots || []).includes(v) ? ' on' : ''}" data-kvs="${v}">${(k.visitSlots || []).includes(v) ? '✓ ' : ''}${v}</button>`).join('')}</div></div>
   <div class="krow"><span class="klab">LINE</span><div>${klmBtn(k)}</div></div>
   <div class="krow"><span class="klab">確認</span><div class="tags">${CALL_CHECKS.map(([key, l]) => `<button class="tag${k[key] ? ' on' : ''}" data-kchk="${key}">${k[key] ? '✓ ' : ''}${l}</button>`).join('')}<input id="kf_job" data-kf="job" value="${esc(k.job)}" placeholder="職業／工作" style="max-width:14em"></div></div>
   <label class="f">備註／線索<textarea id="kf_note" class="grow" data-kf="note" rows="2" placeholder="例：LINE 說要 2 本；最近換工作；女兒要結婚…">${esc(k.note)}</textarea></label>
   <div class="grid2"><label class="f">下次聯絡<span class="kndt"><input type="date" id="kf_nextDate" data-kf="nextDate" value="${esc(k.nextDate)}"><input type="time" id="kf_nextTime" data-kf="nextTime" value="${esc(k.nextTime || '')}"></span><span class="knq">${[['m30', '30 分鐘後'], ['m60', '1 小時後'], ['eve', '今晚 7 點']].map(([d, l]) => `<button type="button" class="tag sm" data-knext="${d}">${l}</button>`).join('')}${[[1, '明天'], [3, '3 天後'], [7, '1 週後'], [14, '2 週後'], [30, '1 個月後']].map(([d, l]) => `<button type="button" class="tag sm" data-knext="${d}">${l}</button>`).join('')}${k.nextDate ? '<button type="button" class="linkbtn" data-knext="0">清除</button>' : ''}</span>${k.nextTime && k.nextDate === localDay() ? `<span class="sub">${k.nextTime > nowHM() ? `${esc(k.nextTime)} 前撥打會先跳過他；時間到會跳提醒（畫面要開著）` : `已到 ${esc(k.nextTime)}，可以回撥了`}</span>` : k.nextDate && k.nextDate > localDay() ? '<span class="sub">到這天之前，撥打時會先跳過他</span>' : ''}</label><label class="f">約訪日期<input type="date" id="kf_visitDate" data-kf="visitDate" value="${esc(k.visitDate)}"></label></div>
   <div class="actions kcardgo"><button class="tag${k.met ? ' on' : ''}" data-kchk="met">${k.met ? '✓ ' : ''}已見面</button><span style="flex:1"></span>${S.kcalling ? '<button class="btn pri" data-act="knext">下一位 ›</button>' : ''}</div></div>
  ${kTab() === 'call' ? kCallMoreHTML() : `${kVisitHTML(k)}${kqAnswersHTML(k)}${kSvcSectionHTML(k)}
  <details class="sec" data-dk="kdata"><summary><h2 style="display:inline">資料</h2> <span class="sub">聯絡、功課、家戶</span></summary><div class="grid2">
   <label class="f">手機<input id="kf_phone" data-kf="phone" inputmode="tel" value="${esc(k.phone)}"></label>
   <label class="f">住家電話<input id="kf_home" data-kf="home" inputmode="tel" value="${esc(k.home)}"></label>
   <label class="f">狀態<select id="kf_status" data-kf="status">${CALL_ST.map((x) => `<option${x === k.status ? ' selected' : ''}>${x}</option>`).join('')}</select></label>
   <label class="f">來源／名單<input id="kf_source" data-kf="source" value="${esc(k.source)}" placeholder="例如：10 月服務件"></label>
   <label class="f">序號<input id="kf_no" data-kf="no" value="${esc(k.no)}" placeholder="名單上的編號"></label>
   <label class="f">行政區<input id="kf_area" data-kf="area" value="${esc(k.area)}" placeholder="例如：桃園區"></label>
   <label class="f">方便聯絡時段<input id="kf_slot" data-kf="slot" value="${esc(k.slot)}" placeholder="例如：平日晚上"></label></div>
   <label class="f">地址<input id="kf_addr" data-kf="addr" value="${esc(k.addr)}"></label>
   <div class="tags"><button class="tag${k.hhOk ? ' on' : ''}" data-kchk="hhOk">${k.hhOk ? '✓ ' : ''}家戶電話確認過</button></div>
   <label class="f">家人備註（同住的人、保單上的人）<input id="kf_house" data-kf="house" value="${esc(k.house)}"></label>
   <label class="f">住址觀察<input id="kf_addrNote" data-kf="addrNote" value="${esc(k.addrNote)}" placeholder="例如：電梯大樓、透天、社區"></label>
   <label class="f">保單概況<textarea id="kf_policy" class="grow" data-kf="policy" rows="2" placeholder="有哪些保單、繳費狀況…">${esc(k.policy)}</textarea></label>
   ${callHHSectionHTML(k)}
   <div class="actions">${cl ? `<button class="btn sm" data-goclient="${cl.id}">看客戶資料 ›</button>` : '<button class="btn sm" data-act="tocliient">轉成客戶</button>'}<button class="btn sm danger" data-act="delcall">刪除這位</button></div></details>`}
`;
}

const areaOf = (addr) => { const m = String(addr || '').replace(/\s+/g, '').match(/^\d{0,5}(?:[^市縣]{1,3}[市縣])?([^市縣區鄉鎮]{1,3}[區鄉鎮市])/); return m ? m[1] : ''; };
function parseCallRow(line) { // 一行一個人：序號、姓名、行動電話、住家電話、地址、備註（從 Excel 貼上或 PDF 讀進來都可以）
  if (line.includes('\t')) { const c = line.split('\t').map((x) => x.trim().replace(/^[-－—]+$/, '')); if (c.length >= 5 && /^\d{0,5}$/.test(c[0]) && !/\d/.test(c[1] || '')) { const r = { no: c[0], name: c[1], phone: c[2].replace(/\s/g, ''), home: c[3].replace(/\s/g, ''), addr: c[4], note: c.slice(5).join(' ').trim() }; r.area = areaOf(r.addr); return r; } }
  const cells = line.includes('\t') ? line.split('\t').map((x) => x.trim()) : line.split(/[,，]|\s+/).map((x) => x.trim());
  const r = { no: '', name: '', phone: '', home: '', addr: '', note: '' }; const rest = [];
  for (let i = 0; i < cells.length; i++) {
    let t = cells[i]; if (!t || /^[-－—]+$/.test(t)) continue;
    if (!r.no && !r.name && /^\d{1,4}$/.test(t) && !(cells[i + 1] && /[市縣]/.test(cells[i + 1]) && t.length === 3 && r.name)) { r.no = t; continue; }
    if (/^\d{3,5}$/.test(t) && cells[i + 1] && /[市縣區鄉鎮]/.test(cells[i + 1])) { t = t + ' ' + cells[++i]; }
    if (!r.phone && /^09\d{2}[-\s]?\d{3}[-\s]?\d{3}$/.test(t)) { r.phone = t; continue; }
    if (!r.home && /^0\d{1,2}[-\s]?\d{6,8}(#\d+)?$/.test(t)) { r.home = t; continue; }
    if (!r.addr && /[市縣].*[路街巷弄號段村里鄰]|^\d{3,5}\s*\S+[市縣]/.test(t)) { r.addr = t; continue; }
    if (!r.name && !/\d/.test(t) && t.length <= 12) { r.name = t; continue; }
    rest.push(t);
  }
  r.note = rest.join(' '); r.area = areaOf(r.addr); return r;
}
async function pdfToRows(file) { // 讀名單 PDF：先把同一列、靠在一起的字黏回來，再照表頭（序號、姓名、電話、地址…）的位置切成欄位
  const lib = await loadPdfjs(); const pdf = await lib.getDocument({ data: new Uint8Array(await file.arrayBuffer()), cMapUrl: 'vendor/pdfjs/cmaps/', cMapPacked: true }).promise; const lines = [];
  const HEADS = [['序號', '編號'], ['姓名', '客戶姓名', '名稱'], ['行動電話', '手機', '行動'], ['住家電話', '市話', '電話'], ['地址', '住址', '通訊地址'], ['備註']];
  let cols = null; // 表頭位置，下一頁沒有表頭就沿用
  for (let n = 1; n <= pdf.numPages; n++) {
    const tc = await (await pdf.getPage(n)).getTextContent();
    const items = tc.items.filter((x) => x.str.trim()).map((x) => ({ s: x.str.trim(), x: x.transform[4], y: x.transform[5], w: x.width || 0, h: Math.abs(x.transform[3]) || 10 }));
    const rows = []; items.sort((a, b) => b.y - a.y || a.x - b.x).forEach((it) => { const r = rows.find((r) => Math.abs(r.y - it.y) < Math.max(3, it.h * 0.4)); r ? r.items.push(it) : rows.push({ y: it.y, items: [it] }); });
    rows.forEach((r) => r.items.sort((a, b) => a.x - b.x));
    const head = rows.find((r) => { const t = r.items.map((i) => i.s).join('').replace(/\s/g, ''); return /姓名|名稱/.test(t) && /地址|住址|電話/.test(t); });
    if (head) { // 每個字的位置攤開，找表頭每個標題的起點和終點
      const ch = []; head.items.forEach((i) => { const t = i.s.replace(/\s/g, ''), cw = t.length ? i.w / t.length : 0; [...t].forEach((c, k) => ch.push({ c, x0: i.x + k * cw, x1: i.x + (k + 1) * cw })); });
      const txt = ch.map((c) => c.c).join(''); const found = [];
      HEADS.forEach((alts, ci) => { for (const a of alts) { const at = txt.indexOf(a); if (at >= 0 && !found.some((f) => at < f.end && at + a.length > f.at)) { found.push({ ci, at, end: at + a.length, mid: (ch[at].x0 + ch[at + a.length - 1].x1) / 2 }); break; } } });
      if (found.length >= 2) cols = found.sort((a, b) => a.mid - b.mid);
    }
    rows.filter((r) => r !== head && (!head || r.y < head.y)).forEach((r) => {
      if (!cols) { // 沒有表頭：靠在一起的字黏起來，中間有空隙就當成不同欄
        const parts = []; r.items.forEach((i) => { const last = parts[parts.length - 1]; if (last && i.x - last.end < i.h * 0.8) { last.s += i.s; last.end = i.x + i.w; } else parts.push({ s: i.s, end: i.x + i.w }); });
        lines.push(parts.map((x) => x.s).join('\t')); return;
      }
      const chunks = []; r.items.forEach((i) => { const last = chunks[chunks.length - 1]; if (last && i.x - last.end < i.h * 1.2) { last.s += (i.x - last.end > i.h * 0.3 ? ' ' : '') + i.s; last.end = i.x + i.w; } else chunks.push({ s: i.s, x: i.x, end: i.x + i.w }); });
      const cells = Array.from({ length: 6 }, () => []);
      chunks.forEach((i) => { const mid = (i.x + i.end) / 2; let best = cols[0], bd = 1e9; cols.forEach((c) => { const d = Math.abs(c.mid - mid); if (d < bd) { bd = d; best = c; } }); cells[best.ci].push(i.s); });
      lines.push(cells.map((x) => x.join(' ')).join('\t'));
    });
  }
  return lines.filter((l) => l.replace(/\t/g, '').trim());
}
function openCallImport() {
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>匯入服務件名單</h2><button class="btn" id="ciCancel">取消</button><button class="btn pri" id="ciGo">匯入</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:760px;margin:0 auto;width:100%">
   <div class="note">一行一個人，順序是：序號、姓名、行動電話、住家電話、地址、備註（沒有的可以空著）。可以從 Excel 整列複製貼上，或直接選公司給的 PDF 名單，讀完會先列在下面讓你檢查。行政區會從地址自動抓。</div>
   <div class="actions" style="margin:0"><label class="btn">選 PDF 名單<input type="file" id="ciPdf" accept="application/pdf,.pdf" hidden></label><span class="sub" id="ciPdfMsg"></span></div>
   <label class="f">來源／名單名稱<input id="ciSrc" placeholder="例如：10 月服務件" value="${new Date().getMonth() + 1} 月服務件"></label>
   <label class="f">名單<textarea id="ciText" rows="10" placeholder="001\t王小明\t0912345678\t03-1234567\t330 桃園市桃園區某某路1號"></textarea></label>
   <div class="sub" id="ciCount"></div><div id="ciPrev"></div></div></div>`;
  const parse = () => $('ciText').value.split('\n').map((l) => l.replace(/\s+$/, '')).filter((l) => l.trim()).map(parseCallRow).filter((x) => x.name || x.phone || x.home);
  const exist = calls(); const dup = (r) => exist.some((k) => k.name === r.name && (r.no ? k.no === r.no : (k.phone || '') === (r.phone || '')));
  const show = () => { const rows = parse(), d = rows.filter(dup).length; $('ciCount').textContent = rows.length ? `讀到 ${rows.length} 位${d ? `，其中 ${d} 位已經在名單裡，會略過` : ''}。下面是前 8 位，請檢查欄位有沒有對：` : '';
    $('ciPrev').innerHTML = rows.length ? `<table class="gtable"><thead><tr><th>序號</th><th>姓名</th><th>行動</th><th>住家</th><th>行政區</th><th>地址</th></tr></thead><tbody>${rows.slice(0, 8).map((r) => `<tr><td>${esc(r.no)}</td><td>${esc(r.name)}</td><td>${esc(r.phone)}</td><td>${esc(r.home)}</td><td>${esc(r.area)}</td><td>${esc(r.addr)}</td></tr>`).join('')}</tbody></table>` : ''; };
  $('ciText').oninput = show;
  $('ciPdf').onchange = async (e) => { const f = e.target.files[0]; e.target.value = ''; if (!f) return; $('ciPdfMsg').textContent = '讀取中…'; try { const ls = await pdfToRows(f); $('ciText').value = ls.join('\n'); $('ciPdfMsg').textContent = `讀到 ${ls.length} 列`; show(); } catch (err) { console.warn(err); $('ciPdfMsg').textContent = '讀不了這個 PDF，請改用 Excel 複製貼上'; } };
  $('ciCancel').onclick = () => (ov.innerHTML = '');
  $('ciGo').onclick = () => { const rows = parse().filter((r) => !dup(r)); if (!rows.length) { toast('沒有新的人可以匯入'); return; } const src = $('ciSrc').value.trim(); rows.forEach((r) => Vault.put('calls', { ...r, source: src, status: '待撥', nextDate: '', logs: [] })); ov.innerHTML = ''; S.kst = '全部'; S.ktable = true; App.render(); toast(`已匯入 ${rows.length} 位`); };
  setTimeout(() => $('ciText')?.focus(), 50);
}
function openCallOrderImport() { // 同一份名單、不同排列：只照序號對回去，記下順序，不新增人、不改資料
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>匯入另一種排序</h2><button class="btn" id="coX">取消</button><button class="btn pri" id="coGo">套用排序</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:760px;margin:0 auto;width:100%">
   <div class="note">選公司排好的那份 PDF（序號一樣、排列不一樣的）。這裡只會照<b>序號</b>把人對回去、記下順序，不會新增人，也不會改任何資料或序號。套用後總表排序多一個「公司順序」。</div>
   <div class="actions" style="margin:0"><label class="btn">選 PDF<input type="file" id="coPdf" accept="application/pdf,.pdf" hidden></label><span class="sub" id="coMsg"></span></div>
   <label class="f">或貼上（一行一個人，第一欄是序號）<textarea id="coText" rows="8"></textarea></label><div class="sub" id="coRes"></div></div></div>`;
  const match = () => { const rows = $('coText').value.split('\n').filter((l) => l.trim()).map(parseCallRow).filter((r) => r.no), all = calls(), byNo = new Map(all.map((k) => [String(parseInt(k.no, 10)), k]));
    const hit = [], miss = [], diff = []; rows.forEach((r, i) => { const k = byNo.get(String(parseInt(r.no, 10))); if (!k) { miss.push(r.no); return; } if (r.name && k.name && r.name !== k.name) { diff.push(r.no); return; } if (!hit.some(([x]) => x === k)) hit.push([k, i]); });
    return { rows, hit, miss, diff, rest: all.length - hit.length }; };
  const show = () => { const m = match(); $('coRes').innerHTML = m.rows.length ? `讀到 ${m.rows.length} 列：對到 <b>${m.hit.length}</b> 位${m.miss.length ? `・序號找不到 ${m.miss.length} 位（${esc(m.miss.slice(0, 10).join('、'))}${m.miss.length > 10 ? '…' : ''}）` : ''}${m.diff.length ? `・序號一樣但名字不同 ${m.diff.length} 位（${esc(m.diff.slice(0, 10).join('、'))}），先不套用` : ''}${m.rest ? `・你名單裡有 ${m.rest} 位不在這份，會排在最後` : ''}` : ''; };
  $('coText').oninput = show;
  $('coPdf').onchange = async (e) => { const f = e.target.files[0]; e.target.value = ''; if (!f) return; $('coMsg').textContent = '讀取中…'; try { const ls = await pdfToRows(f); $('coText').value = ls.join('\n'); $('coMsg').textContent = `讀到 ${ls.length} 列`; show(); } catch (err) { console.warn(err); $('coMsg').textContent = '讀不了這個 PDF'; } };
  $('coX').onclick = () => (ov.innerHTML = '');
  $('coGo').onclick = () => { const m = match(); if (!m.hit.length) { toast('沒有對到任何人'); return; } calls().forEach((k) => { if (k.ord2 != null) { delete k.ord2; Vault.put('calls', k); } }); m.hit.forEach(([k, i]) => { k.ord2 = i; Vault.put('calls', k); }); ov.innerHTML = ''; S.ksort = 'co'; S.ktable = true; App.render(); toast(`已套用 ${m.hit.length} 位的排序`); };
}
/* ================= 送禮專區：每個活動（年曆、中秋、出國伴手禮…）各有品項庫存和送禮名單 ================= */
const GIFT_TYPES = [['client', '現有客戶'], ['call', '服務件'], ['other', '親友']];
const gevents = () => Vault.all('gevents').sort((a, b) => (b.createdAt || '').localeCompare(a.createdAt || ''));
const giftsOf = (evId) => Vault.all('gifts').filter((g) => g.eventId === evId);
const giftCid = (g) => { const id = g.who?.type === 'call' ? Vault.get('calls', g.who.id)?.clientId : g.who?.cid; return id && Vault.get('clients', id) ? id : ''; }; // 服務件、親友連到的客戶資料
const giftWho = (g) => (g.who?.type === 'client' ? Vault.get('clients', g.who.id)?.name : g.who?.type === 'call' ? Vault.get('calls', g.who.id)?.name : '') || g.who?.name || '未填';
function giftTableHTML(all, ev) { // 像試算表：一列一個人，一欄一個品項，直接改數量；服務件合成一列，點開可在下面展開
  const fold = S.gtype === '全部', svc = fold ? all.filter((g) => g.who?.type === 'call') : [], list = fold ? all.filter((g) => g.who?.type !== 'call') : all;
  const items = giftItemsSorted(ev.items || []); const cats = []; items.forEach((it) => { const c = it.cat || '未分類'; const last = cats[cats.length - 1]; last && last.c === c ? last.n++ : cats.push({ c, n: 1 }); });
  const tot = (id) => all.reduce((a, g) => a + (g.items?.[id] || 0), 0), stot = (id) => svc.reduce((a, g) => a + (g.items?.[id] || 0), 0);
  const row = (g, sub) => `<tr class="${g.status === '已送' ? 'gdone' : ''}${sub ? ' gsvcrow' : ''}"><td class="gstick"><span class="gname">${sub ? '　' : ''}<input class="gcell gnm" data-gname="${g.id}" value="${esc(giftWho(g) === '未填' ? '' : giftWho(g))}" placeholder="打名字" aria-label="名字"><button class="linkbtn" data-gopen="${g.id}" title="打開完整資料">›</button>${(g.who?.type || 'other') !== 'client' ? `<button class="linkbtn gcl${giftCid(g) ? ' on' : ''}" data-gcl="${g.id}" title="到他的客戶資料（還沒有就建一筆）">👤</button>` : ''}</span></td>
     <td style="text-align:center"><input type="checkbox" class="gchk" data-gdone="${g.id}"${g.status === '已送' ? ' checked' : ''}></td>
     <td><select class="gcell gtype" data-gwho="${g.id}">${GIFT_TYPES.map(([t, l]) => `<option value="${t}"${(g.who?.type || 'other') === t ? ' selected' : ''}>${l}</option>`).join('')}</select></td>
     <td><select class="gcell gw" data-gg="${g.id}:group">${['', ...giftGroups(), ...(g.group && !giftGroups().includes(g.group) ? [g.group] : [])].map((x) => `<option${(g.group || '') === x ? ' selected' : ''}>${esc(x)}</option>`).join('')}<option value="__edit">✎ 編修分類…</option></select></td>
     <td><select class="gcell" data-gg="${g.id}:method">${['', '當面', '寄送', '放管理室'].map((m) => `<option${(g.method || '') === m ? ' selected' : ''}>${m}</option>`).join('')}</select></td>
     ${items.map((it) => `<td><input class="gcell gn" inputmode="numeric" data-gq2="${g.id}:${it.id}" value="${g.items?.[it.id] || ''}"></td>`).join('')}
     <td><input class="gcell gw2" data-gg="${g.id}:note" value="${esc(g.note)}"></td></tr>`;
  return `<div class="ktablewrap"><table class="ktable gsheet"><thead>
   <tr><th rowspan="2" class="gstick">名字</th><th rowspan="2">已送</th><th rowspan="2">類型</th><th rowspan="2">分類</th><th rowspan="2">送法</th>${cats.map((c) => `<th colspan="${c.n}" class="gcath">${esc(c.c)}</th>`).join('')}<th rowspan="2">備註</th></tr>
   <tr>${items.map((it) => `<th class="gith">${giftThumb(it)}<div>${esc(it.name || it.code || '品項')}</div></th>`).join('')}</tr></thead><tbody>
   ${list.map((g) => row(g)).join('')}
   ${fold && calls().length ? `<tr class="gsvc"><td class="gstick"><button class="linkbtn" data-act="gsvctog">${S.gsvcOpen ? '▾' : '▸'} 服務件（${svc.length} 位）</button></td><td style="text-align:center">${svc.filter((g) => g.status === '已送').length}/${svc.length}</td><td class="sub">服務件</td><td></td><td></td>${items.map((it) => `<td style="text-align:center">${stot(it.id) || ''}</td>`).join('')}<td class="sub">${S.gsvcOpen ? '' : '點左邊展開'}　<button class="linkbtn" data-act="kgiftgo">到服務件送禮表 ›</button></td></tr>
   ${S.gsvcOpen ? svc.map((g) => row(g, true)).join('') : ''}` : ''}
   <tr class="gtot"><td class="gstick">合計</td><td>${all.filter((g) => g.status === '已送').length}/${all.length}</td><td></td><td></td><td></td>${items.map((it) => `<td>${tot(it.id) || ''}</td>`).join('')}<td></td></tr>
  </tbody></table></div><div class="sub" style="margin-top:6px">格子可以直接改，名字也能直接改，改完點別的地方就會存。點名字旁邊的「›」可以打開完整資料。</div>`;
}
function giftThumb(it, edit) { // 品項小圖；編修時點一下可以換圖
  const img = it.img ? `<img class="gthumbimg" data-fid="${it.img}" alt="">` : '';
  if (edit) return `<button type="button" class="gthumb${it.img ? '' : ' empty'}" data-gimg="${it.id}" title="放圖片">${img || '＋圖'}</button>`;
  return it.img ? `<button type="button" class="gthumb" data-gpic="${it.img}" title="看大圖">${img}</button>` : '<span class="gthumb none"></span>';
}
let jszipReady = null;
const loadJSZip = () => window.JSZip ? Promise.resolve(window.JSZip) : (jszipReady ||= new Promise((ok, no) => { const sc = document.createElement('script'); sc.src = 'vendor/jszip.min.js'; sc.onload = () => ok(window.JSZip); sc.onerror = () => { jszipReady = null; no(new Error('load')); }; document.head.appendChild(sc); }));
async function giftBulkImages(files) { // 一次放很多張：照檔名裡的代號（或品名）對到品項；可以選壓縮檔
  const ev = Vault.get('gevents', S.gev); if (!ev || !(ev.items || []).length) { toast('先加品項'); return; }
  toast('讀取中…'); const pics = [];
  for (const f of files) {
    if (/\.zip$/i.test(f.name || '') || /zip/.test(f.type)) { try { const Z = await loadJSZip(); const z = await Z.loadAsync(f); for (const e of Object.values(z.files)) { if (!e.dir && /\.(jpe?g|png|webp|gif)$/i.test(e.name) && !/__MACOSX/.test(e.name)) pics.push({ name: e.name.split('/').pop(), blob: await e.async('blob') }); } } catch (err) { toast('壓縮檔打不開'); } }
    else if (/^image\//.test(f.type)) pics.push({ name: f.name || '', blob: f });
  }
  const norm = (t) => String(t || '').toUpperCase().replace(/[\s_\-－]/g, '');
  const items = [...ev.items].sort((a, b) => norm(b.code).length - norm(a.code).length); let n = 0; const used = new Set();
  for (const p of pics) {
    const nm = norm(p.name); const it = items.find((x) => !used.has(x.id) && ((x.code && nm.includes(norm(x.code))) || (!x.code && x.name && nm.includes(norm(x.name)))));
    if (!it) continue; used.add(it.id);
    const b = await shrink(p.blob, 800, 0.85); if (!b) continue; const old = it.img; it.img = await Files.add(b, it.name || it.code || '品項'); if (old) Files.remove(old); n++;
  }
  if (n) { Vault.put('gevents', ev); App.render(); }
  const miss = ev.items.filter((x) => !x.img).map((x) => x.name || x.code);
  toast(n ? `已放上 ${n} 張圖${miss.length ? '，還沒有圖：' + miss.slice(0, 4).join('、') + (miss.length > 4 ? '…' : '') : ''}` : '沒有對到任何品項：檔名要有品項代號，例如 A03、CAWP-014');
}
function giftItemImage(itemId) { // 選照片：可以直接用，或拉四個角裁出一個品項
  const ev = Vault.get('gevents', S.gev); const it = ev?.items.find((x) => x.id === itemId); if (!it) return;
  const save = async (blob) => { const old = it.img; it.img = await Files.add(blob, it.name || it.code || '品項'); if (old) Files.remove(old); Vault.put('gevents', ev); App.render(); toast('已放上圖片'); };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${esc(it.name || it.code || '品項')} 的圖片</h2><button class="btn" id="giX">取消</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:560px;margin:0 auto;width:100%">
   <div class="note">選一張照片或截圖。如果是整張型錄，選「裁切」拉四個角框出這一個品項。</div>
   <div class="actions"><label class="btn pri">選照片（直接用）<input type="file" id="giPick" accept="image/*" hidden></label><label class="btn">選照片再裁切<input type="file" id="giCrop" accept="image/*" hidden></label><button class="btn" id="giPaste">📋 貼上</button>${it.img ? '<button class="btn danger" id="giDel">拿掉圖片</button>' : ''}</div></div></div>`;
  $('giX').onclick = () => (ov.innerHTML = '');
  $('giPick').onchange = async (e) => { const f = e.target.files[0]; if (!f) return; ov.innerHTML = ''; const b = await shrink(f, 800, 0.85); if (b) save(b); };
  $('giPaste').onclick = async () => { const fs = await clipFiles(); if (!fs.length) return; ov.innerHTML = ''; const b = await shrink(fs[0], 800, 0.85); if (b) save(b); };
  $('giCrop').onchange = (e) => { const f = e.target.files[0]; if (!f) return; openScanner({ docs: [] }, { filter: 'color', names: [it.name || '品項'], onDone: async (pages) => { if (pages[0]) save(pages[0].blob); else App.render(); }, onCancel: () => App.render() }); onFiles([f]); };
  if ($('giDel')) $('giDel').onclick = () => { Files.remove(it.img); delete it.img; Vault.put('gevents', ev); ov.innerHTML = ''; App.render(); };
}
function giftGroups() { // 分類清單：設定裡的順序在前，用過但沒在清單裡的接在後面
  const set = Vault.get('settings', 'giftGroups')?.list || []; const used = [...new Set(Vault.all('gifts').map((g) => g.group).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'zh-Hant'));
  return [...set, ...used.filter((x) => !set.includes(x))];
}
function openGiftGroupEditor() { // 編修分類：改名（已經用的人一起改）、刪除、新增、拖曳排序
  let rows = giftGroups().map((g) => ({ id: uid(), old: g, name: g })); const v = document.createElement('div'); document.body.appendChild(v);
  const render = () => {
    v.innerHTML = `<div class="ov" style="z-index:30"><div class="ovhead"><h2>編修分類</h2><button class="btn" id="ggX">取消</button><button class="btn pri" id="ggOk">儲存</button></div>
    <div class="ovbody" style="flex-direction:column;max-width:520px;margin:0 auto;width:100%">
     <div class="note">改名字的話，已經選了這個分類的人會一起改。刪掉的分類，用過的人會變成空白。按住 ⠿ 拖曳排順序。</div>
     <div data-sec="gg"><div class="ncgrp" data-gi="0"><div class="ncbody">${rows.map((r) => `<div class="ncrow" data-iid="${r.id}"><span class="ncdrag">⠿</span><input class="nctxt" data-ggn="${r.id}" value="${esc(r.name)}"><button class="btn sm ncdel" data-ggd="${r.id}">✕</button></div>`).join('')}</div></div></div>
     <button class="btn sm" id="ggAdd" style="align-self:flex-start">＋ 新增分類</button></div></div>`;
    v.querySelector('#ggX').onclick = () => v.remove();
    v.querySelectorAll('[data-ggn]').forEach((x) => (x.oninput = () => { rows.find((r) => r.id === x.dataset.ggn).name = x.value.trim(); }));
    v.querySelectorAll('[data-ggd]').forEach((b) => (b.onclick = () => { if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = '刪？'; return; } rows = rows.filter((r) => r.id !== b.dataset.ggd); render(); }));
    v.querySelector('#ggAdd').onclick = () => { const r = { id: uid(), old: '', name: '' }; rows.push(r); render(); v.querySelector(`[data-ggn="${r.id}"]`)?.focus(); };
    makeSortable(v, () => { const m = Object.fromEntries(rows.map((r) => [r.id, r])); rows = [...v.querySelectorAll('.ncrow')].map((el) => m[el.dataset.iid]).filter(Boolean); render(); });
    v.querySelector('#ggOk').onclick = () => {
      const keep = rows.filter((r) => r.name); const map = {}; keep.forEach((r) => { if (r.old) map[r.old] = r.name; });
      const gone = giftGroups().filter((g) => !keep.some((r) => r.old === g));
      Vault.all('gifts').forEach((g) => { if (!g.group) return; if (map[g.group] && map[g.group] !== g.group) { g.group = map[g.group]; Vault.put('gifts', g); } else if (gone.includes(g.group)) { g.group = ''; Vault.put('gifts', g); } });
      Vault.put('settings', { id: 'giftGroups', list: [...new Set(keep.map((r) => r.name))] }); v.remove(); App.render(); toast('分類已儲存');
    };
  };
  render();
}
const giftItemsSorted = (items) => { const order = []; items.forEach((it) => { const c = it.cat || ''; if (!order.includes(c)) order.push(c); }); return order.flatMap((c) => items.filter((it) => (it.cat || '') === c)); }; // 照自己排的順序，同分類放一起
const giftCatsSorted = (items) => { const m = new Map(); giftItemsSorted(items).forEach((it) => { const c = it.cat || ''; m.has(c) ? m.get(c).push(it) : m.set(c, [it]); }); return [...m]; };
function giftCatRow(cat, arr, cnt) { const its = arr.filter((x) => (x.cat || '') === cat), sum = (f) => its.reduce((a, it) => a + f(it), 0); const q = sum((it) => it.qty || 0), pl = sum((it) => cnt[it.id]?.plan || 0), dn = sum((it) => cnt[it.id]?.done || 0);
  const hv = its.filter((it) => it.have != null), hs = hv.reduce((a, it) => a + it.have, 0), df = hv.reduce((a, it) => a + giftDiff(it, cnt), 0);
  return `<tr class="gcat"><td colspan="3">${esc(cat || '未分類')}</td><td>${q}</td><td>${pl}</td><td>${dn}</td><td class="${q - pl - dn < 0 ? 'gneg' : ''}">${q - pl - dn}</td><td>${hv.length ? hs : ''}</td><td>${hv.length ? giftDiffTxt(df) : ''}</td></tr>`; }
const giftDiff = (it, cnt) => it.have - ((it.qty || 0) - (cnt[it.id]?.done || 0)); // 手上實際 − 帳上應該還在手上的（數量 − 已送）
const giftDiffTxt = (d) => (d === 0 ? '<span class="sub">對得上</span>' : `<span class="gneg">${d > 0 ? '多 ' + d : '少 ' + -d}</span>`);
const giftItemsText = (g, ev) => Object.entries(g.items || {}).filter(([, n]) => n > 0).map(([id, n]) => { const it = ev?.items.find((x) => x.id === id); return `${it ? it.name || it.code || '品項' : '已刪品項'}×${n}`; }).join('、');
function giftCounts(ev) {
  const out = {}; (ev.items || []).forEach((it) => (out[it.id] = { plan: 0, done: 0 }));
  giftsOf(ev.id).forEach((g) => Object.entries(g.items || {}).forEach(([id, n]) => { if (!out[id]) return; out[id][g.status === '已送' ? 'done' : 'plan'] += n; }));
  return out;
}
const GCY_SEED = { id: 'gcycle', year: 2027,
  rows: [
    { k: 'hol', name: '🎉 節日', items: [[2, '農曆年 2/6'], [5, '母親節 5/9'], [6, '端午 6/9'], [8, '父親節 8/8'], [9, '中秋 9/15'], [9, '教師節 9/28']] },
    { k: 'prep', name: '🛒 準備', items: [[1, '春聯、紅包袋'], [4, '訂花'], [5, '訂粽子'], [7, '訂父親節禮'], [8, '預購中秋禮'], [9, '教師節小禮']] },
    { k: 'cal', name: '📅 年曆', items: [[8, '8/31 前全部訂完'], [9, '列送年曆名單'], [10, '10/15 前全部到貨'], [11, '送年曆'], [12, '送年曆']] },
    { k: 'biz', name: '💼 業務', items: [[1, '出國旅平險'], [3, '保費扣除額'], [5, '報稅季'], [7, '暑假旅平險'], [12, '年底保單健檢']] },
  ],
  vendors: [['彩豐', '掛軸年曆、月曆', ''], ['達標', '桌曆、筆記本', ''], ['國泰公版', '筆記本', ''], ['同事團訂（廠商待查）', '筆記本，5 本以上可印名字', '']],
  vnote: '全部 8/31 前訂完、10/15 前到貨',
  tiers: [['A 小心意', '100 以內', '生活圈：狗友、鄰居店家', '年曆、春聯、小包餅乾'], ['B 一般', '100–300', '一般客戶、親友', '小盆花、護手霜、粽子、小月餅盒'], ['C 重要', '300–600', '長期往來、會轉介紹的人', '精緻禮盒、文旦、蛋黃酥'], ['D 特別', '600 以上', '極少數、特別感謝', '看情況']],
  tnote: '禮物是平常的問候，不跟投保綁在一起（不說「買就送」）。',
  pocket: [['聖誕髮箍', '小朋友、同事、店家', '12 月', '結緣用，便宜又有氣氛，當場戴上最好玩'], ['獨立包裝小零食', '小朋友', '全年', '小包餅乾、軟糖；給之前先問爸媽能不能吃'], ['貼紙、小文具', '國小小朋友', '全年', '不怕過敏，最安全'], ['小包茶包、咖啡', '大人、長輩', '全年', '輕、不佔空間'], ['護手霜小條', '女性長輩', '秋冬', '天冷最實用']],
  pnote: '包包裡常備 3 份；出門前看一眼，用掉就補' };
function gcyData() { const r = Vault.get('settings', 'gcycle'); if (!(r && r.rows)) return JSON.parse(JSON.stringify(GCY_SEED)); if (!r.pocket) { r.pocket = JSON.parse(JSON.stringify(GCY_SEED.pocket)); r.pnote = GCY_SEED.pnote; } return r; }
function gcySave(d) { Vault.put('settings', { ...d, id: 'gcycle' }); }
function gcycleHTML() {
  const d = gcyData(), nowM = new Date().getMonth() + 1, M = [...Array(12)].map((_, i) => i + 1);
  const hasEv = (t) => gevents().find((x) => x.name === d.year + ' ' + t.replace(/\s*\d+\/\d+.*$/, ''));
  const cell = (r, m) => `<div class="gcyc${m === nowM ? ' now' : ''}" data-gcyc="${r.k}|${m}">${r.items.filter((x) => x[0] === m).map((x) => r.k === 'hol' ? `<button type="button" class="gcyp hol${hasEv(x[1]) ? ' has' : ''}" data-gcyev="${esc(x[1])}" title="點一下：建成送禮活動">${esc(x[1])}</button>` : `<span class="gcyp ${r.k}">${esc(x[1])}</span>`).join('')}</div>`;
  const tbl = (key, head, rows) => `<table class="gcyt"><thead><tr>${head.map((h) => `<th>${h}</th>`).join('')}</tr></thead><tbody>${rows.map((row, i) => `<tr>${row.map((v, j) => `<td><input data-gcyt="${key}|${i}|${j}" value="${esc(v)}"></td>`).join('')}</tr>`).join('')}</tbody></table>`;
  return `<div class="colhead"><h1>送禮專區 <span style="display:flex;gap:6px"><button class="btn" data-act="gcyoff">← 回送禮</button></span></h1></div>
  <div class="gcyhead"><b>📅 ${d.year} 年度週期</b><span class="sub">點格子改內容；點節日建成送禮活動（綠色＝已建）</span></div>
  <div class="gcywrap"><div class="gcygrid"><div class="gcyh"></div>${M.map((m) => `<div class="gcyh${m === nowM ? ' now' : ''}">${m} 月</div>`).join('')}
   ${d.rows.map((r) => `<div class="gcyn">${esc(r.name)}</div>${M.map((m) => cell(r, m)).join('')}`).join('')}</div></div>
  <details class="gcymid"${S.gcyMid ? ' open' : ''}><summary>年曆・贈品廠商、伴手禮價格分級 <span class="sub">${S.gcyMid ? '點這裡收起' : '點這裡展開'}</span></summary><div class="gcybot"><div><h3>年曆・贈品廠商 <span class="sub"><input data-gcyt="vnote" value="${esc(d.vnote || '')}"></span></h3>${tbl('vendors', ['廠商', '品項', '備註'], d.vendors)}</div>
   <div><h3>伴手禮價格分級</h3>${tbl('tiers', ['等級', '價格', '給誰', '例子'], d.tiers)}<div class="sub gcynote">⚠ <input data-gcyt="tnote" value="${esc(d.tnote || '')}"></div></div></div></details>
   <div class="gcybot"><div class="gcypocket"><h3>🎒 隨身小禮物 <span class="sub"><input data-gcyt="pnote" value="${esc(d.pnote || '')}"></span><button class="linkbtn" data-act="gcypadd">＋ 加一列</button></h3>${tbl('pocket', ['品項', '給誰', '季節', '備註'], d.pocket)}</div></div>`;
}
function gcyEdit(key) {
  const d = gcyData(), [rk, m] = key.split('|'), r = d.rows.find((x) => x.k === rk); if (!r) return;
  const cur = r.items.filter((x) => x[0] === +m).map((x) => x[1]).join('\n');
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${esc(r.name)} · ${m} 月</h2><button class="btn" id="gcX">取消</button><button class="btn pri" id="gcOk">儲存</button></div>
   <div class="ovbody" style="flex-direction:column;max-width:560px;margin:0 auto;width:100%"><label class="f">一行一件事${rk === 'hol' ? '（例：中秋 9/15）' : ''}<textarea id="gcT" class="grow" rows="6">${esc(cur)}</textarea></label></div></div>`;
  $('gcX').onclick = () => (ov.innerHTML = '');
  $('gcOk').onclick = () => { const lines = $('gcT').value.split('\n').map((x) => x.trim()).filter(Boolean); r.items = [...r.items.filter((x) => x[0] !== +m), ...lines.map((t) => [+m, t])]; gcySave(d); ov.innerHTML = ''; App.render(); };
  setTimeout(() => $('gcT')?.focus(), 30);
}
function gcyToEvent(t) {
  const d = gcyData(), name = d.year + ' ' + t.replace(/\s*\d+\/\d+.*$/, ''); let ev = gevents().find((x) => x.name === name);
  if (!ev) { ev = Vault.put('gevents', { name, note: '', items: [] }); toast('已建立「' + name + '」'); }
  S.gcycle = false; S.gev = ev.id; S.gedit = !(ev.items || []).length; App.render();
}
/* ================= 生日小卡：客戶生日快到了，做一張電子小卡傳 LINE ================= */
const BD_MSGS = ['新的一歲，祝你身體健康、平安順心，每天都有好心情！',
  '謝謝你一直以來的信任，祝你新的一年健康、快樂、萬事如意。',
  '今天是屬於你的日子！願你被溫柔對待，所求皆如願。',
  '今天記得好好犒賞自己，祝福你和家人平安健康、幸福滿滿。'];
const BD_STYLES = [['cake', '暖暖蛋糕'], ['flower', '花朵'], ['simple', '簡約米白'], ['night', '星空']];
function bdInfo(c, today = new Date()) { // 下一次生日：還有幾天、會滿幾歲
  const m = String(c.birthday || '').match(/^(\d{4})-(\d{2})-(\d{2})/); if (!m) return null;
  const t0 = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  let next = new Date(t0.getFullYear(), +m[2] - 1, +m[3]); if (next < t0) next = new Date(t0.getFullYear() + 1, +m[2] - 1, +m[3]);
  return { y: +m[1], mo: +m[2], d: +m[3], days: Math.round((next - t0) / 864e5), age: next.getFullYear() - +m[1], year: next.getFullYear() };
}
const bdCall = (name) => { const n = String(name || '').trim(); return n.length === 3 ? n.slice(1) : n; }; // 三個字的名字預設叫後兩個字
function bdayHTML() {
  const list = clients().map((c) => [c, bdInfo(c)]).filter(([, b]) => b), win = S.bdWin || 60;
  const shown = (win === 'all' ? list : list.filter(([, b]) => b.days <= win)).sort((a, b) => a[1].days - b[1].days || a[0].name.localeCompare(b[0].name, 'zh-Hant'));
  const sent = (c, b) => (c.bdSent || {})[b.year];
  const row = ([c, b]) => `<div class="bdrow${sent(c, b) ? ' done' : ''}${b.days === 0 ? ' today' : ''}"><div class="bdd"><b>${b.mo}/${b.d}</b><small>${b.days === 0 ? '🎉 今天' : b.days === 1 ? '明天' : b.days + ' 天後'}</small></div>
    <div class="bdn"><b>${esc(c.name)}</b><span class="sub">滿 ${b.age} 歲${sent(c, b) ? `・✓ ${sent(c, b).slice(5).replace('-', '/')} 已傳` : ''}</span></div>
    <button class="btn sm pri" data-bdcard="${c.id}">🎂 做小卡</button><button class="btn sm${sent(c, b) ? ' pri' : ''}" data-bdsent="${c.id}">${sent(c, b) ? '✓ 已傳' : '標已傳'}</button><button class="btn sm ghost" data-bdopen="${c.id}">資料</button></div>`;
  return `<div class="colhead"><h1>生日小卡 <span style="display:flex;gap:6px"><button class="btn" data-act="bdoff">← 回送禮</button></span></h1>
   <div class="chips">${[[7, '7 天內'], [30, '30 天內'], [60, '60 天內'], ['all', '全部']].map(([k, l]) => `<button class="chip${win === k ? ' on' : ''}" data-bdwin="${k}">${l} <span class="cnt">${k === 'all' ? list.length : list.filter(([, b]) => b.days <= k).length}</span></button>`).join('')}</div></div>
   <div class="sub" style="margin:-4px 0 10px">只列有填生日的客戶（共 ${list.length} 位）。小卡是問候，不提保單、不推商品。</div>
   ${shown.length ? `<div class="bdlist">${shown.map(row).join('')}</div>` : `<div class="empty">${list.length ? '這段期間沒有人生日。' : '客戶資料都還沒填生日。到客戶資料頁填「生日」就會出現在這裡。'}</div>`}`;
}
function bdDraw(cv, o) { // 畫小卡：1080×1350（IG／LINE 直式）
  const W = 1080, H = 1350, x = cv.getContext('2d'); cv.width = W; cv.height = H;
  const F = '"PingFang TC","Noto Sans TC","Microsoft JhengHei",sans-serif', FS = '"Noto Serif TC","PMingLiU","Songti TC",serif';
  const P = { cake: ['#FFF4E6', '#E0793B', '#5A3A22', '#F6C8A0'], flower: ['#FDF0F3', '#D45D7E', '#4E3640', '#F7C6D3'], simple: ['#FAF6EE', '#A8873C', '#3A352B', '#E9DFC8'], night: ['#1E2A4A', '#F3D27A', '#F4F1EA', '#33456F'] }[o.style] || ['#FFF4E6', '#E0793B', '#5A3A22', '#F6C8A0'];
  const [bg, acc, ink, soft] = P; x.fillStyle = bg; x.fillRect(0, 0, W, H);
  const dot = (cx, cy, r, c) => { x.beginPath(); x.arc(cx, cy, r, 0, Math.PI * 2); x.fillStyle = c; x.fill(); };
  if (o.style === 'night') { let sd = 7; const rnd = () => ((sd = (sd * 9301 + 49297) % 233280) / 233280); for (let i = 0; i < 140; i++) dot(rnd() * W, rnd() * H, rnd() * 2.6 + 0.6, `rgba(255,255,240,${0.3 + rnd() * 0.6})`); dot(W - 190, 190, 80, '#F3D27A'); dot(W - 160, 170, 72, bg); }
  if (o.style === 'flower') { const fl = (cx, cy, r, c) => { for (let i = 0; i < 5; i++) { const a = i * Math.PI * 2 / 5; dot(cx + Math.cos(a) * r, cy + Math.sin(a) * r, r * 0.8, c); } dot(cx, cy, r * 0.6, '#FFE38A'); };
    fl(130, 140, 46, soft); fl(250, 70, 30, '#F3A9BD'); fl(W - 140, 160, 52, '#F3A9BD'); fl(W - 260, 80, 28, soft); fl(110, H - 150, 50, '#F3A9BD'); fl(W - 120, H - 130, 44, soft); fl(W - 250, H - 60, 26, '#F3A9BD'); }
  if (o.style === 'cake') { const cx = W / 2, by = 500; x.fillStyle = soft; x.fillRect(cx - 190, by, 380, 150); x.fillStyle = '#FFFFFF'; x.fillRect(cx - 190, by, 380, 34); x.fillStyle = acc; x.fillRect(cx - 230, by + 150, 460, 20);
    for (let i = -2; i <= 2; i++) { x.fillStyle = ['#F2A65A', '#E0793B', '#7FB3A6', '#E0793B', '#F2A65A'][i + 2]; x.fillRect(cx + i * 66 - 8, by - 80, 16, 80); dot(cx + i * 66, by - 98, 14, '#FFC94A'); dot(cx + i * 66, by - 102, 7, '#FFF3C4'); }
    for (let i = 0; i < 22; i++) { const left = i % 2 === 0, cx = left ? 50 + (i * 37) % 150 : W - 50 - (i * 53) % 150; dot(cx, 60 + (i * 97) % 560, 9, [acc, '#7FB3A6', '#F2C14E', soft][i % 4]); } }
  if (o.style === 'simple') { x.strokeStyle = acc; x.lineWidth = 3; x.strokeRect(60, 60, W - 120, H - 120); x.lineWidth = 1; x.strokeRect(78, 78, W - 156, H - 156); }
  x.textAlign = 'center'; x.fillStyle = acc;
  const cake = o.style === 'cake', top = cake ? 290 : 470;
  x.font = `600 46px ${F}`; x.fillText('Happy Birthday', W / 2, top - 140);
  x.font = `700 120px ${o.style === 'simple' || o.style === 'night' ? FS : F}`; x.fillText('生日快樂', W / 2, top);
  if (!cake) { x.fillRect(W / 2 - 60, top + 60, 120, 4); }
  x.fillStyle = ink; x.font = `700 76px ${F}`; x.fillText(o.call || '', W / 2, cake ? 800 : 690);
  const wrap = (t, maxW) => { const out = []; String(t || '').split('\n').forEach((para) => { let line = ''; [...para].forEach((ch) => { if (x.measureText(line + ch).width > maxW) { out.push(line); line = ch; } else line += ch; }); out.push(line); }); return out; };
  x.font = `400 48px ${F}`; const lines = wrap(o.msg, W - 240).slice(0, 6); let y = cake ? 910 : 810;
  lines.forEach((l) => { x.fillText(l, W / 2, y); y += 72; });
  if (o.sign) { x.fillStyle = acc; x.font = `500 40px ${F}`; x.fillText(o.sign, W / 2, H - 140); }
}
function openBdCard(c) {
  const b = bdInfo(c) || { year: new Date().getFullYear() }; let sign = ''; try { sign = localStorage.getItem('crm-bdsign') || ''; } catch (e) { }
  const o = { style: S.bdStyle || 'cake', call: bdCall(c.name), msg: BD_MSGS[Math.floor(Math.random() * BD_MSGS.length)], sign };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>🎂 ${esc(c.name)} 的生日小卡</h2><button class="btn" id="bdX">關閉</button><button class="btn" id="bdCopy">複製文字</button><button class="btn pri" id="bdShare">分享圖片</button></div>
   <div class="ovbody bdwrap"><div class="bdprev"><canvas id="bdCv"></canvas></div><div class="bdform">
    <div class="f">樣式<div class="seg2">${BD_STYLES.map(([k, l]) => `<button class="btn sm${o.style === k ? ' pri' : ''}" data-bdst="${k}">${l}</button>`).join('')}</div></div>
    <label class="f">稱呼<input id="bdCall" value="${esc(o.call)}"></label>
    <div class="f">祝福語 <span class="sub">點一句換，也可以自己改</span><div class="bdmsgs">${BD_MSGS.map((m, i) => `<button class="btn sm ghost" data-bdmsg="${i}">${i + 1}</button>`).join('')}</div><textarea id="bdMsg" rows="5">${esc(o.msg)}</textarea></div>
    <label class="f">署名 <span class="sub">會記住，例如「國泰人壽 ○○ 敬上」</span><input id="bdSign" value="${esc(o.sign)}" placeholder="你的名字"></label>
    <label class="chk"><input type="checkbox" id="bdMark" checked> 分享後標記「今年已傳」</label></div></div></div>`;
  const cv = $('bdCv'), redraw = () => bdDraw(cv, o); redraw();
  ov.querySelectorAll('[data-bdst]').forEach((bt) => bt.onclick = () => { o.style = S.bdStyle = bt.dataset.bdst; ov.querySelectorAll('[data-bdst]').forEach((z) => z.classList.toggle('pri', z === bt)); redraw(); });
  ov.querySelectorAll('[data-bdmsg]').forEach((bt) => bt.onclick = () => { o.msg = $('bdMsg').value = BD_MSGS[+bt.dataset.bdmsg]; redraw(); });
  $('bdCall').oninput = (e) => { o.call = e.target.value; redraw(); };
  $('bdMsg').oninput = (e) => { o.msg = e.target.value; redraw(); };
  $('bdSign').oninput = (e) => { o.sign = e.target.value; try { localStorage.setItem('crm-bdsign', o.sign); } catch (er) { } redraw(); };
  const mark = () => { if (!$('bdMark')?.checked) return; const cc = Vault.get('clients', c.id); if (!cc) return; cc.bdSent = { ...(cc.bdSent || {}), [b.year]: localDay() }; Vault.put('clients', cc); };
  $('bdX').onclick = () => { ov.innerHTML = ''; App.render(); };
  $('bdCopy').onclick = async () => { const t = `${o.call}，生日快樂！${o.msg}${o.sign ? '\n' + o.sign : ''}`; try { await navigator.clipboard.writeText(t); toast('已複製祝福文字'); } catch (e) { toast('複製失敗，請手動選取'); } };
  $('bdShare').onclick = () => cv.toBlob(async (bl) => { if (!bl) return; await shareOrSave([new File([bl], `生日快樂_${c.name}.png`, { type: 'image/png' })]); mark(); }, 'image/png');
}
function giftsHTML() {
  if (S.gbday) return bdayHTML();
  if (S.gcycle) return gcycleHTML();
  const evs = gevents(); if (!evs.some((x) => x.id === S.gev)) S.gev = evs[0]?.id || null; const ev = Vault.get('gevents', S.gev);
  if (ev) calls().filter((k) => kgWants(k) && !giftsOf(ev.id).some((g) => g.who?.type === 'call' && g.who.id === k.id)).forEach((k) => kgRec(k.id)); // 之前勾了「要」但還沒進送禮表的，補進來
  const head = `<div class="colhead"><h1>送禮專區 <span style="display:flex;gap:6px"><button class="btn" data-act="bdon">🎂 生日小卡${(() => { const n = clients().filter((c) => { const b = bdInfo(c); return b && b.days <= 7 && !(c.bdSent || {})[b.year]; }).length; return n ? ` <span class="bdbadge">${n}</span>` : ''; })()}</button><button class="btn" data-act="gcyon">📅 年度週期</button><button class="btn" data-act="newgevent">＋ 新活動</button></span></h1>
   <div class="chips">${evs.map((x) => `<button class="chip${x.id === S.gev ? ' on' : ''}" data-gev="${x.id}">${esc(x.name || '未命名')}</button>`).join('')}</div></div>`;
  if (!ev) return head + `<div class="empty">還沒有活動。按「＋ 新活動」，例如「2027 年曆」。年曆、中秋、拜訪、出國伴手禮都可以用，下一次可以從舊活動複製品項。</div>`;
  const cnt = giftCounts(ev), all = giftsOf(ev.id);
  const list = all.filter((g) => (S.gtype === '全部' || g.who?.type === S.gtype) && (S.gst === '全部' || (g.status || '預備') === S.gst))
    .sort((a, b) => ((b.status === '已送') - (a.status === '已送')) || GIFT_TYPES.findIndex(([t]) => t === a.who?.type) - GIFT_TYPES.findIndex(([t]) => t === b.who?.type) || (a.group || '').localeCompare(b.group || '', 'zh-Hant') || giftWho(a).localeCompare(giftWho(b), 'zh-Hant'));
  const items = ev.items || [];
  const tq = items.reduce((a, it) => a + (it.qty || 0), 0), tu = items.reduce((a, it) => a + (cnt[it.id]?.plan || 0) + (cnt[it.id]?.done || 0), 0), invSum = `${items.length} 項・共 ${tq} 份・剩 ${tq - tu}`;
  const inv = `<details class="sec ginv"${S.ginvOpen || S.gedit ? ' open' : ''}><summary><h2 style="display:inline">品項與庫存 <span class="sub">${invSum}</span></div></summary><div class="ginvbar">${S.gedit ? `<input class="nctxt" data-gevf="name" value="${esc(ev.name)}" style="max-width:260px" aria-label="活動名稱">` : ''} <span style="display:flex;gap:6px"><label class="btn sm">一次放圖片<input type="file" id="gImgs" accept="image/*,.zip,application/zip" multiple hidden></label>${!S.gedit && items.some((it) => it.have != null && giftDiff(it, cnt) !== 0) ? '<button class="btn sm" data-act="ghavefix" title="數量改成「手上實際＋已送」，帳就對得上">數量照實際調整</button>' : ''}${!S.gedit && items.some((it) => it.have != null) ? '<button class="btn sm" data-act="ghaveclr">清掉實際數</button>' : ''}<button class="btn sm${S.gedit ? ' pri' : ''}" data-act="geditems">${S.gedit ? '✓ 改好了' : '✎ 編修品項'}</button></span></h2>
   ${S.gedit ? `<div class="note">改品項名稱、代號、數量。按住左邊 ⠿ 拖曳排順序：拖分類那一列可以整個分類一起移動，把品項拖到別的分類底下就會換分類。刪除要按兩次。</div>` : ''}
   ${items.length ? `<table class="gtable"><thead><tr><th></th>${S.gedit ? '<th>分類</th>' : ''}<th>品項</th><th>代號</th><th>數量</th><th>預備</th><th>已送</th><th>剩下</th>${S.gedit ? '<th></th>' : '<th title="自己點一點手上真的還有幾份，填在這裡">手上實際</th><th>跟帳對</th>'}</tr></thead>
    ${S.gedit ? giftCatsSorted(items).map(([cat, its]) => `<tbody class="ncgrp ncbody" data-gcat="${esc(cat)}"><tr class="gcat"><td colspan="9"><span class="ncdrag ncgdrag" title="按住拖曳整個分類">⠿</span> ${esc(cat || '未分類')} <span class="sub">${its.length} 項</span></td></tr>${its.map((it) => { const c = cnt[it.id] || { plan: 0, done: 0 }, left = (it.qty || 0) - c.plan - c.done; return `<tr class="ncrow" data-iid="${it.id}"><td><span class="ncdrag" title="按住拖曳">⠿</span>${giftThumb(it, true)}</td><td><input class="nctxt" data-gitem="${it.id}" data-gf="cat" value="${esc(it.cat)}" placeholder="例如：彩豐月曆" style="width:120px"></td><td><input class="nctxt" data-gitem="${it.id}" data-gf="name" value="${esc(it.name)}" placeholder="例如：小熊維尼"></td><td><input class="nctxt" data-gitem="${it.id}" data-gf="code" value="${esc(it.code)}" style="width:110px"></td><td><input class="nctxt" data-gitem="${it.id}" data-gf="qty" inputmode="numeric" value="${it.qty || 0}" style="width:64px"></td><td>${c.plan}</td><td>${c.done}</td><td>${left}</td><td><button class="btn sm" data-gidel="${it.id}">✕</button></td></tr>`; }).join('')}</tbody>`).join('') + '<tbody>' : '<tbody>' + giftItemsSorted(items).map((it, ix, arr) => { const c = cnt[it.id] || { plan: 0, done: 0 }, left = (it.qty || 0) - c.plan - c.done; const catRow = !S.gedit && (ix === 0 || (arr[ix - 1].cat || '') !== (it.cat || '')) ? giftCatRow(it.cat || '', arr, cnt) : ''; return S.gedit
      ? `<tr><td>${giftThumb(it, true)}</td><td><input class="nctxt" data-gitem="${it.id}" data-gf="cat" value="${esc(it.cat)}" placeholder="例如：彩豐月曆" style="width:120px"></td><td><input class="nctxt" data-gitem="${it.id}" data-gf="name" value="${esc(it.name)}" placeholder="例如：小熊維尼"></td><td><input class="nctxt" data-gitem="${it.id}" data-gf="code" value="${esc(it.code)}" style="width:110px"></td><td><input class="nctxt" data-gitem="${it.id}" data-gf="qty" inputmode="numeric" value="${it.qty || 0}" style="width:64px"></td><td>${c.plan}</td><td>${c.done}</td><td>${left}</td><td><button class="btn sm" data-gidel="${it.id}">✕</button></td></tr>`
      : catRow + `<tr><td>${giftThumb(it)}</td><td>${esc(it.name || it.code || '（未命名）')}</td><td class="sub">${esc(it.code)}</td><td>${it.qty || 0}</td><td>${c.plan}</td><td>${c.done}</td><td class="${left < 0 ? 'gneg' : ''}">${left}</td><td><input class="gcell gn ghave" inputmode="numeric" data-ghave="${it.id}" value="${it.have ?? ''}" placeholder="—" aria-label="手上實際"></td><td>${it.have != null ? giftDiffTxt(giftDiff(it, cnt)) : ''}</td></tr>`; }).join('')}</tbody></table>` : '<div class="sub">還沒有品項。按「編修品項」新增。</div>'}
   ${S.gedit ? `<div class="actions" style="margin:0"><button class="btn sm" data-act="gaddi">＋ 新增品項</button><button class="btn sm" data-act="gbulki">貼上一批品項</button><button class="btn sm danger" data-act="gevdel">刪除這個活動</button></div>` : ''}
   ${ev.note || S.gedit ? `<label class="f">備註${S.gedit ? `<input class="nctxt" data-gevf="note" value="${esc(ev.note)}">` : `<span>${esc(ev.note)}</span>`}</label>` : ''}</details>`;
  return head + `  <div class="sec"><h2>送禮名單 <span class="sub">${all.length} 位・已送 ${all.filter((g) => g.status === '已送').length}</span><span style="display:flex;gap:6px;flex-wrap:wrap"><span class="seg2"><button class="btn sm${S.gview === 'table' ? ' pri' : ''}" data-gview="table">表格</button><button class="btn sm${S.gview === 'list' ? ' pri' : ''}" data-gview="list">清單</button></span><button class="btn sm" data-act="gbulkw">貼上一批名單</button><button class="btn sm" data-act="gpickw">從客戶、服務件勾選</button><button class="btn sm pri" data-act="gaddwho">＋ 加一位</button></span></h2>
   <div class="chips">${[['全部', '全部'], ...GIFT_TYPES].map(([k, l]) => `<button class="chip${S.gtype === k ? ' on' : ''}" data-gtype="${k}">${l} <span class="cnt">${k === '全部' ? all.length : all.filter((g) => g.who?.type === k).length}</span></button>`).join('')}</div>
   <div class="chips">${['全部', '預備', '已送'].map((k) => `<button class="chip${S.gst === k ? ' on' : ''}" data-gst="${k}">${k} <span class="cnt">${k === '全部' ? all.length : all.filter((g) => (g.status || '預備') === k).length}</span></button>`).join('')}</div>
   ${list.length && S.gview === 'table' ? giftTableHTML(list, ev) : list.length ? `<div class="glist">${list.map((g) => `<div class="grow2${g.status === '已送' ? ' done' : ''}"><button class="gmain" data-gopen="${g.id}"><span class="t"><b>${esc(giftWho(g))}</b><span class="pill p-go">${GIFT_TYPES.find(([t]) => t === g.who?.type)?.[1] || '親友'}</span>${g.group ? `<span class="pill">${esc(g.group)}</span>` : ''}${g.method ? `<span class="sub">${esc(g.method)}</span>` : ''}</span><span class="s">${esc(giftItemsText(g, ev)) || '還沒選品項'}${g.note ? ' · ' + esc(g.note) : ''}</span></button>
     <button class="btn sm${g.status === '已送' ? ' pri' : ''}" data-gtog="${g.id}">${g.status === '已送' ? '✓ 已送' : '預備中'}</button></div>`).join('')}</div>` : '<div class="sub">這裡還沒有人。</div>'}</div>
  ${inv}`;
}
function giftSortWire() { // 編修品項時拖曳排順序
  const tb = app.querySelector('.ginv .gtable'); if (!tb) return; tb.setAttribute('data-sec', 'gi');
  makeSortable(tb, () => { const ev = Vault.get('gevents', S.gev); if (!ev) return; const m = Object.fromEntries(ev.items.map((it) => [it.id, it])), out = [];
    tb.querySelectorAll('tbody.ncgrp').forEach((bd) => bd.querySelectorAll('.ncrow').forEach((r) => { const it = m[r.dataset.iid]; if (it) { it.cat = bd.dataset.gcat; out.push(it); delete m[it.id]; } }));
    ev.items = [...out, ...Object.values(m)]; Vault.put('gevents', ev); App.render(); });
}
function giftSectionHTML(type, id) { // 服務件、客戶頁上的送禮紀錄，跟送禮專區是同一份資料
  const mine = Vault.all('gifts').filter((g) => g.who?.type === type && g.who?.id === id);
  return `<div class="sec"><h2>送禮 <span class="sub">跟送禮專區同步</span><button class="btn sm" data-gnew="${type}:${id}">＋ 預備贈送</button></h2>
   ${mine.length ? mine.map((g) => { const ev = Vault.get('gevents', g.eventId); return `<div class="grow2${g.status === '已送' ? ' done' : ''}"><button class="gmain" data-gopen="${g.id}"><span class="t"><b>${esc(ev?.name || '已刪活動')}</b>${g.method ? `<span class="sub">${esc(g.method)}</span>` : ''}</span><span class="s">${esc(giftItemsText(g, ev)) || '還沒選品項'}</span></button><button class="btn sm${g.status === '已送' ? ' pri' : ''}" data-gtog="${g.id}">${g.status === '已送' ? '✓ 已送' : '預備中'}</button></div>`; }).join('') : '<div class="sub">還沒有送禮紀錄。</div>'}</div>`;
}
function openGiftEditor(g, preset) { // 新增或修改一筆送禮
  const evs = gevents(); if (!evs.length) { toast('先到送禮專區建一個活動'); S.view = 'gifts'; App.render(); return; }
  const rec = g ? JSON.parse(JSON.stringify(g)) : { eventId: S.gev && Vault.get('gevents', S.gev) ? S.gev : evs[0].id, who: preset || { type: 'call', id: '', name: '' }, group: '', items: {}, method: '', status: '預備', note: '' };
  const fixedWho = !!(preset && preset.id) || !!g;
  const draw = () => {
    const ev = Vault.get('gevents', rec.eventId), cnt = ev ? giftCounts(ev) : {}, t = rec.who.type, q = ($('gwQ')?.value || '').trim();
    const pool = t === 'client' ? clients() : t === 'call' ? calls() : [];
    const found = q ? pool.filter((x) => (x.name || '').includes(q)).slice(0, 12) : [];
    ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${g ? '修改送禮' : '預備贈送'}</h2>${g ? '<button class="btn danger" id="gwDel">刪除</button>' : ''}<button class="btn" id="gwX">取消</button><button class="btn pri" id="gwOk">儲存</button></div>
    <div class="ovbody" style="flex-direction:column;max-width:680px;margin:0 auto;width:100%">
     <label class="f">活動<select id="gwEv">${evs.map((x) => `<option value="${x.id}"${x.id === rec.eventId ? ' selected' : ''}>${esc(x.name || '未命名')}</option>`).join('')}</select></label>
     ${fixedWho ? `<div class="f">對象<div><b>${esc(giftWho(rec))}</b> <span class="pill p-go">${GIFT_TYPES.find(([k]) => k === t)?.[1]}</span></div></div>` : `
     <div class="f">對象是<div class="tags">${GIFT_TYPES.map(([k, l]) => `<button class="tag${t === k ? ' on' : ''}" data-gwt="${k}">${l}</button>`).join('')}</div></div>
     ${t === 'other' ? `<label class="f">名字<input id="gwName" value="${esc(rec.who.name)}" placeholder="例如：叔叔、年底聚餐"></label>`
      : `<label class="f">搜尋${t === 'client' ? '客戶' : '服務件'}<input id="gwQ" value="${esc(q)}" placeholder="打名字" autocomplete="off"></label>
      ${rec.who.id ? `<div class="sub">已選：<b>${esc(giftWho(rec))}</b></div>` : ''}<div class="list" style="padding:0">${found.map((x) => `<button class="item" data-gwp="${x.id}"><span class="t">${esc(x.name || '未填姓名')}</span></button>`).join('')}</div>`}`}
     <label class="f">分類（可不填）<input id="gwGroup" list="gwGroups" value="${esc(rec.group)}" placeholder="例如：朋友、張家、石家"><datalist id="gwGroups">${giftGroups().map((x) => `<option value="${esc(x)}">`).join('')}</datalist></label>
     <div class="f">品項和數量<div class="gqty">${giftItemsSorted(ev?.items || []).map((it, ix, arr) => (ix === 0 || (arr[ix - 1].cat || '') !== (it.cat || '') ? `<div class="gqcat">${esc(it.cat || '未分類')}</div>` : '') + (() => { const c = cnt[it.id] || { plan: 0, done: 0 }; const left = (it.qty || 0) - c.plan - c.done + ((g && g.eventId === ev.id && g.items?.[it.id]) || 0); return `<div class="gqrow"><span class="gqname">${giftThumb(it)}<span>${esc(it.name || it.code || '品項')} <span class="sub">剩 ${left}</span></span></span><span class="gstep"><button class="btn sm" data-gq="${it.id}:-1">－</button><b>${rec.items[it.id] || 0}</b><button class="btn sm" data-gq="${it.id}:1">＋</button></span></div>`; })()).join('') || '<span class="sub">這個活動還沒有品項，先到送禮專區按「編修品項」。</span>'}</div></div>
     <div class="f">怎麼送<div class="tags">${['當面', '寄送', '放管理室'].map((m) => `<button class="tag${rec.method === m ? ' on' : ''}" data-gwm="${m}">${m}</button>`).join('')}</div></div>
     <div class="f">狀態<div class="tags">${['預備', '已送'].map((m) => `<button class="tag${(rec.status || '預備') === m ? ' on' : ''}" data-gws="${m}">${m}</button>`).join('')}</div></div>
     <label class="f">備註<input id="gwNote" value="${esc(rec.note)}"></label></div></div>`;
    ov.querySelectorAll('img[data-fid]').forEach(async (im) => { const u = await Files.url(im.dataset.fid).catch(() => null); if (u && im.isConnected) im.src = u; });
    const keep = () => { rec.group = $('gwGroup').value.trim(); rec.note = $('gwNote').value.trim(); if ($('gwName')) rec.who.name = $('gwName').value.trim(); };
    $('gwX').onclick = () => { ov.innerHTML = ''; };
    $('gwEv').onchange = (e) => { keep(); if (e.target.value !== rec.eventId) { rec.eventId = e.target.value; rec.items = {}; } draw(); };
    if ($('gwQ')) { const redo = () => { keep(); const v = $('gwQ').value; draw(); const el = $('gwQ'); el.focus(); el.setSelectionRange(v.length, v.length); }; $('gwQ').oninput = (e) => { if (e.isComposing) return; redo(); }; $('gwQ').addEventListener('compositionend', redo); } // 注音選字中不要重畫，不然會疊字
    ov.querySelectorAll('[data-gwt]').forEach((b) => (b.onclick = () => { keep(); rec.who = { type: b.dataset.gwt, id: '', name: '' }; draw(); }));
    ov.querySelectorAll('[data-gwp]').forEach((b) => (b.onclick = () => { keep(); const x = Vault.get(t === 'client' ? 'clients' : 'calls', b.dataset.gwp); rec.who = { type: t, id: x.id, name: x.name || '' }; $('gwQ').value = ''; draw(); }));
    ov.querySelectorAll('[data-gq]').forEach((b) => (b.onclick = () => { keep(); const [id, dlt] = b.dataset.gq.split(':'); rec.items[id] = Math.max(0, (rec.items[id] || 0) + +dlt); draw(); }));
    ov.querySelectorAll('[data-gwm]').forEach((b) => (b.onclick = () => { keep(); rec.method = rec.method === b.dataset.gwm ? '' : b.dataset.gwm; draw(); }));
    ov.querySelectorAll('[data-gws]').forEach((b) => (b.onclick = () => { keep(); rec.status = b.dataset.gws; draw(); }));
    if ($('gwDel')) $('gwDel').onclick = (e) => { if (!e.currentTarget.dataset.sure) { e.currentTarget.dataset.sure = 1; e.currentTarget.textContent = '再按一次刪除'; return; } Vault.del('gifts', g.id); ov.innerHTML = ''; App.render(); };
    $('gwOk').onclick = () => {
      keep(); if (rec.who.type === 'other' ? !rec.who.name : !rec.who.id) { toast(rec.who.type === 'other' ? '先填名字' : '先搜尋並選一位'); return; }
      Object.keys(rec.items).forEach((k) => { if (!rec.items[k]) delete rec.items[k]; });
      if (rec.status === '已送' && !rec.doneDate) rec.doneDate = localDay(); if (rec.status !== '已送') rec.doneDate = '';
      Vault.put('gifts', g ? Object.assign(g, rec) : rec); ov.innerHTML = ''; App.render(); toast('已儲存');
    };
  };
  draw();
}
function openGiftBulkItems() { // 一行一個品項：分類／名稱／代號／數量
  const ev = Vault.get('gevents', S.gev); if (!ev) return;
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>貼上一批品項</h2><button class="btn" id="biX">取消</button><button class="btn pri" id="biOk">加入</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:680px;margin:0 auto;width:100%">
   <div class="note">一行一個品項，用斜線隔開：<b>分類／名稱／代號／數量</b>。沒有名稱可以空著，例如「彩豐月曆／／A09／20」。</div>
   <textarea id="biT" rows="14" placeholder="達標桌曆／小熊維尼／CAWP-014／5"></textarea><div class="sub" id="biN"></div></div></div>`;
  const parse = () => $('biT').value.split('\n').map((l) => l.trim()).filter(Boolean).map((l) => { const c = l.split(/[／/|｜]/).map((x) => x.trim()); return { id: uid(), cat: c[0] || '', name: c[1] || '', code: c[2] || '', qty: parseInt(c[3], 10) || 0 }; }).filter((x) => x.name || x.code);
  $('biT').oninput = () => { const n = parse().length; $('biN').textContent = n ? `會加入 ${n} 個品項` : ''; };
  $('biX').onclick = () => (ov.innerHTML = '');
  $('biOk').onclick = () => { const its = parse(); if (!its.length) { toast('先貼上品項'); return; } ev.items = [...(ev.items || []), ...its]; Vault.put('gevents', ev); S.gedit = false; ov.innerHTML = ''; App.render(); toast(`已加入 ${its.length} 個品項`); };
}
function giftWhoMatch(name) { // 名字跟客戶或服務件一樣，就自動連過去
  const cl = clients().find((x) => x.name === name); if (cl) return { type: 'client', id: cl.id, name };
  const k = calls().find((x) => x.name === name); if (k) return { type: 'call', id: k.id, name };
  return { type: 'other', id: '', name };
}
const giftHas = (evId, who) => giftsOf(evId).some((g) => g.who?.type === who.type && (who.id ? g.who.id === who.id : g.who.name === who.name));
function openGiftBulkWho() { // 一行一位：名字／分類／備註／已送
  const ev = Vault.get('gevents', S.gev); if (!ev) return;
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>貼上一批名單</h2><button class="btn" id="bwX">取消</button><button class="btn pri" id="bwOk">加入</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:680px;margin:0 auto;width:100%">
   <div class="note">一行一位，用斜線隔開：<b>名字／分類／備註／已送</b>，後面三個可以不寫。名字跟客戶或服務件一模一樣的，會自動連過去；其他的放在「親友」。品項之後再點進去選。</div>
   <textarea id="bwT" rows="14" placeholder="叔叔／石家／去年 6 套"></textarea><div id="bwP"></div></div></div>`;
  const parse = () => $('bwT').value.split('\n').map((l) => l.trim()).filter(Boolean).map((l) => { const c = l.split(/[／/|｜]/).map((x) => x.trim()); const done = c.slice(1).some((x) => x === '已送'); const rest = c.slice(1).filter((x) => x !== '已送'); return { who: giftWhoMatch(c[0]), group: rest[0] || '', note: rest[1] || '', status: done ? '已送' : '預備' }; }).filter((x) => x.who.name);
  const lab = (t) => GIFT_TYPES.find(([k]) => k === t)?.[1];
  $('bwT').oninput = () => { const rs = parse(); $('bwP').innerHTML = rs.length ? `<div class="sub">會加入 ${rs.filter((r) => !giftHas(ev.id, r.who)).length} 位${rs.some((r) => giftHas(ev.id, r.who)) ? '（已經在名單裡的會略過）' : ''}：</div><div class="tags">${rs.map((r) => `<span class="tag" style="cursor:default">${esc(r.who.name)} <span class="sub">${lab(r.who.type)}${r.group ? '・' + esc(r.group) : ''}${r.status === '已送' ? '・已送' : ''}</span></span>`).join('')}</div>` : ''; };
  $('bwX').onclick = () => (ov.innerHTML = '');
  $('bwOk').onclick = () => { const rs = parse().filter((r) => !giftHas(ev.id, r.who)); if (!rs.length) { toast('沒有新的人可以加'); return; } rs.forEach((r) => Vault.put('gifts', { eventId: ev.id, who: r.who, group: r.group, items: {}, method: '', status: r.status, doneDate: r.status === '已送' ? localDay() : '', note: r.note })); ov.innerHTML = ''; App.render(); toast(`已加入 ${rs.length} 位`); };
}
function openGiftPickWho() { // 從客戶或服務件直接勾，一次加很多位
  const ev = Vault.get('gevents', S.gev); if (!ev) return; let type = 'call', lv = '全部', ar = '全部'; const pick = new Set();
  const draw = () => {
    const q = ($('pwQ')?.value || '').trim(); const pool = (type === 'client' ? clients() : calls()).filter((x) => !giftHas(ev.id, { type, id: x.id }));
    const areas = type === 'call' ? [...new Set(calls().map((k) => k.area).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'zh-Hant')) : [];
    const list = pool.filter((x) => (!q || [x.name, x.no].join(' ').includes(q)) && (type !== 'call' || ((lv === '全部' || x.level === lv) && (ar === '全部' || x.area === ar)))).sort(type === 'call' ? noCmp : (a, b) => (a.name || '').localeCompare(b.name || '', 'zh-Hant'));
    ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>勾選要送的人</h2><span class="sub">已勾 ${pick.size} 位</span><button class="btn" id="pwX">取消</button><button class="btn pri" id="pwOk">加入 ${pick.size} 位</button></div>
    <div class="ovbody" style="flex-direction:column;max-width:720px;margin:0 auto;width:100%">
     <div class="tags">${[['call', '服務件'], ['client', '現有客戶']].map(([k, l]) => `<button class="tag${type === k ? ' on' : ''}" data-pwt="${k}">${l}</button>`).join('')}</div>
     ${type === 'call' ? `<div class="chips">${['全部', ...LEVELS].map((x) => `<button class="chip${lv === x ? ' on' : ''}" data-pwl="${x}">${x}</button>`).join('')}</div>${areas.length ? `<div class="chips">${['全部', ...areas].map((x) => `<button class="chip${ar === x ? ' on' : ''}" data-pwa="${esc(x)}">${esc(x)}</button>`).join('')}</div>` : ''}` : ''}
     <input class="search" id="pwQ" value="${esc(q)}" placeholder="搜尋名字${type === 'call' ? '或序號' : ''}" autocomplete="off">
     <div class="actions" style="margin:0"><button class="btn sm" id="pwAll">這些全選</button><button class="btn sm" id="pwNone">全部不選</button></div>
     <div class="pwlist">${list.map((x) => `<label class="ncit"><input type="checkbox" data-pw="${x.id}"${pick.has(x.id) ? ' checked' : ''}><span>${x.no ? `<span class="kno">${esc(x.no)}</span>` : ''}${esc(x.name || '未填姓名')}${x.level ? ` <b class="lvl lv-${esc(x.level)}">${esc(x.level)}</b>` : ''}${x.area ? ` <span class="sub">${esc(x.area)}</span>` : ''}</span></label>`).join('') || '<div class="sub">沒有可以加的人（已經在名單裡的不會出現）。</div>'}</div></div></div>`;
    $('pwX').onclick = () => (ov.innerHTML = '');
    $('pwQ').oninput = () => { const v = $('pwQ').value; draw(); const el = $('pwQ'); el.focus(); el.setSelectionRange(v.length, v.length); };
    ov.querySelectorAll('[data-pwt]').forEach((b) => (b.onclick = () => { type = b.dataset.pwt; pick.clear(); draw(); }));
    ov.querySelectorAll('[data-pwl]').forEach((b) => (b.onclick = () => { lv = b.dataset.pwl; draw(); }));
    ov.querySelectorAll('[data-pwa]').forEach((b) => (b.onclick = () => { ar = b.dataset.pwa; draw(); }));
    ov.querySelectorAll('[data-pw]').forEach((c) => (c.onchange = () => { c.checked ? pick.add(c.dataset.pw) : pick.delete(c.dataset.pw); ov.querySelector('.ovhead .sub').textContent = `已勾 ${pick.size} 位`; $('pwOk').textContent = `加入 ${pick.size} 位`; }));
    $('pwAll').onclick = () => { list.forEach((x) => pick.add(x.id)); draw(); };
    $('pwNone').onclick = () => { pick.clear(); draw(); };
    $('pwOk').onclick = () => { if (!pick.size) { toast('先勾要送的人'); return; } [...pick].forEach((id) => { const x = Vault.get(type === 'client' ? 'clients' : 'calls', id); if (x) Vault.put('gifts', { eventId: ev.id, who: { type, id, name: x.name || '' }, group: '', items: {}, method: '', status: '預備', note: '' }); }); ov.innerHTML = ''; App.render(); toast(`已加入 ${pick.size} 位`); };
  };
  draw();
}
function openNewGiftEvent() { // 新活動：可以從舊活動複製品項（和名單）
  const evs = gevents();
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>新活動</h2><button class="btn" id="neX">取消</button><button class="btn pri" id="neOk">建立</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:600px;margin:0 auto;width:100%">
   <label class="f">活動名稱<input id="neName" placeholder="例如：2027 年曆、中秋、日本伴手禮"></label>
   ${evs.length ? `<label class="f">從舊活動複製（可不選）<select id="neFrom"><option value="">不用，從空白開始</option>${evs.map((x) => `<option value="${x.id}">${esc(x.name || '未命名')}</option>`).join('')}</select></label>
   <label class="ncit"><input type="checkbox" id="neItems" checked> 複製品項（數量歸零，再自己填）</label>
   <label class="ncit"><input type="checkbox" id="neWho"> 名單也一起複製（全部改成預備、不帶品項）</label>` : ''}</div></div>`;
  $('neX').onclick = () => (ov.innerHTML = '');
  $('neOk').onclick = () => {
    const name = $('neName').value.trim(); if (!name) { toast('先取個名字'); return; }
    const from = $('neFrom')?.value && Vault.get('gevents', $('neFrom').value);
    const ev = Vault.put('gevents', { name, note: '', items: from && $('neItems').checked ? from.items.map((it) => ({ id: uid(), cat: it.cat || '', name: it.name, code: it.code, qty: 0 })) : [] });
    if (from && $('neWho').checked) giftsOf(from.id).forEach((g) => Vault.put('gifts', { eventId: ev.id, who: { ...g.who }, group: g.group || '', items: {}, method: g.method || '', status: '預備', note: '' }));
    S.gev = ev.id; S.gedit = !ev.items.length; ov.innerHTML = ''; App.render(); toast('已建立「' + name + '」');
  };
  setTimeout(() => $('neName')?.focus(), 50);
}
/* 一個案件多位要保人／被保險人 */
const ROLES = ['要保人', '被保險人', '受益人', '授權人', '其他'];
function casePeople(c) { // 包含主要客戶
  const ppl = (c.people || []).filter((p) => Vault.get('clients', p.clientId));
  if (c.clientId && Vault.get('clients', c.clientId) && !ppl.some((p) => p.clientId === c.clientId)) ppl.unshift({ clientId: c.clientId, roles: [], primary: true });
  return ppl;
}
function peopleHTML(c) {
  if (!['新契約', '建議書', '保全', '產險'].includes(c.cat) && !(c.people || []).length) return '';
  const ppl = c.people || [];
  const main = c.clientId && !ppl.some((p) => p.clientId === c.clientId) ? Vault.get('clients', c.clientId) : null;
  return `<div class="sec"><h2>要保人／被保險人 <button class="btn" data-act="addperson" style="padding:4px 10px;font-size:13px">＋ 加人</button></h2>
   ${main ? `<div class="sub">主要關係人「${esc(main.name)}」也可以按「＋ 加人」加進來標角色。</div>` : ''}
   ${ppl.length ? ppl.map((p, i) => { const x = Vault.get('clients', p.clientId); if (!x) return ''; return `<div class="prow"><button class="linkbtn relname" data-goclient="${x.id}">${esc(x.name || '未填姓名')}</button><span class="tags">${ROLES.map((r) => `<button class="tag sm${p.roles.includes(r) ? ' on' : ''}" data-prole="${i}:${r}">${r}</button>`).join('')}</span><input class="pprod" data-pprod="${i}" value="${esc(p.product)}" placeholder="險種／商品"><button class="tldel" data-pdel="${i}" aria-label="移除">✕</button></div>`; }).join('')
    : '<div class="sub">一個家庭一起投保時，把每個人加進來，標出誰是要保人、誰是被保險人。案件會出現在每個人的客戶頁。</div>'}</div>`;
}
function openPersonPicker(c) {
  const fam = new Set(); const main = c.clientId;
  if (main) rels().forEach((r) => { if (FAMILY.includes(r.type)) { if (r.a === main) fam.add(r.b); if (r.b === main) fam.add(r.a); } });
  const inCase = new Set((c.people || []).map((p) => p.clientId));
  const draw = () => {
    const q = ($('ppQ')?.value || '').trim();
    const pool = clients().filter((x) => !inCase.has(x.id) && (!q || (x.name || '').includes(q))).sort((a, b) => (b.id === main) - (a.id === main) || fam.has(b.id) - fam.has(a.id) || (a.name || '').localeCompare(b.name || '', 'zh-Hant')).slice(0, 40);
    $('ppList').innerHTML = (q && !clients().some((x) => x.name === q) ? `<button class="item" data-newp="1"><span class="t">＋ 新增「${esc(q)}」</span></button>` : '') + pool.map((x) => `<button class="item" data-pp="${x.id}"><span class="t"><span>${esc(x.name || '未填姓名')}</span>${x.id === main ? '<span class="pill p-go">主要關係人</span>' : fam.has(x.id) ? '<span class="pill p-go">家人</span>' : ''}</span></button>`).join('');
  };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>加入要保人／被保險人</h2><button class="btn pri" id="ppX">完成</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:640px;margin:0 auto;width:100%">
   <div class="sub">先選角色，再點人（可以連續加好幾位）</div>
   <div class="tags" id="ppRoles">${ROLES.map((r, i) => `<button class="tag${i === 1 ? ' on' : ''}" data-r="${r}">${r}</button>`).join('')}</div>
   <input class="search" id="ppQ" placeholder="搜尋或輸入名字" autocomplete="off"><div class="list" id="ppList" style="padding:0"></div></div></div>`;
  let roles = ['被保險人'];
  $('ppRoles').onclick = (e) => { const b = e.target.closest('[data-r]'); if (!b) return; b.classList.toggle('on'); roles = [...$('ppRoles').querySelectorAll('.tag.on')].map((x) => x.dataset.r); };
  $('ppX').onclick = () => { ov.innerHTML = ''; App.render(); };
  $('ppQ').oninput = draw;
  $('ppList').onclick = (e) => {
    const b = e.target.closest('button'); if (!b) return;
    let x = b.dataset.pp ? Vault.get('clients', b.dataset.pp) : null;
    if (b.dataset.newp) x = Vault.put('clients', { name: $('ppQ').value.trim(), docs: [] });
    if (!x) return;
    c.people = [...(c.people || []), { clientId: x.id, roles: [...roles], product: '' }]; inCase.add(x.id); saveCase(c);
    $('ppQ').value = ''; draw(); toast(`已加入 ${x.name}（${roles.join('、') || '未標角色'}）`);
  };
  draw();
}
function openWhoPicker(c, ppl) {
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>存誰的告知資料？</h2><button class="btn" id="wpX">取消</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:520px;margin:0 auto;width:100%"><div class="list" style="padding:0">${ppl.map((p) => { const x = Vault.get('clients', p.clientId); return `<button class="item" data-who="${x.id}"><span class="t"><span>${esc(x.name || '未填姓名')}</span><span class="sub">${esc((p.roles || []).join('、'))}</span></span></button>`; }).join('')}</div></div></div>`;
  $('wpX').onclick = () => (ov.innerHTML = '');
  ov.querySelectorAll('[data-who]').forEach((b) => (b.onclick = () => openDisclosure(Vault.get('clients', b.dataset.who), null, c.id)));
}
// 客戶頁的案件列：列出這件案子裡的每個人和角色，看得出是誰的案件
function casePeopleLine(c, meId) {
  const ppl = (c.people || []).filter((p) => Vault.get('clients', p.clientId));
  const list = [];
  if (c.clientId && !ppl.some((p) => p.clientId === c.clientId)) list.push({ id: c.clientId, name: c.client, roles: ['主要關係人'] });
  ppl.forEach((p) => list.push({ id: p.clientId, name: Vault.get('clients', p.clientId).name || '未填姓名', roles: p.roles.length ? p.roles : (p.clientId === c.clientId ? ['主要關係人'] : []) }));
  if (!list.length || (list.length === 1 && list[0].id === meId)) return '';
  return `<span class="ppline">${list.map((p) => `<span class="${p.id === meId ? 'me' : ''}">${esc(p.name)}${p.roles.length ? `<small>${esc(p.roles.join('、'))}</small>` : ''}</span>`).join('')}</span>`;
}
function clientCases(cl) { return cases().filter((c) => c.clientId === cl.id || (c.people || []).some((p) => p.clientId === cl.id)).sort(byDate); }
/* ================= 從 CRM 帶入（截圖在這台裝置上辨識，不會傳出去） ================= */
function parseCRM(raw) {
  let t = String(raw || '').replace(/\r/g, '')
    .replace(/[！-～]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).replace(/　/g, ' ');
  const tight = (s) => s.replace(/\s+/g, '');
  const LABELS = '姓名|性別|手機|生日|出生|住家電話|公司電話|LINE ?ID|現居地址|公司地址|收費地址|通訊地址|戶籍地址|Email|E-mail|ID|身分證|年齡|編輯';
  const lbl = (s) => s.split('').join('\\s*');
  const LBL_RE = new RegExp('(' + ['姓名', '性別', '手機', '生日', '出生日期', '住家電話', '公司電話', '現居地址', '公司地址', '收費地址', '通訊地址', '戶籍地址', '年齡', '編輯資料'].map(lbl).join('|') + '|LINE\\s*ID|E-?mail)', 'gi');
  t = t.replace(LBL_RE, '\n$1'); // 每個欄位名稱前斷行，避免黏到上一個值
  const out = {};
  const nm = t.match(new RegExp(lbl('姓名') + '[\\s:：]*((?:[\\u4e00-\\u9fff][ \\t]?){2,4})'));
  if (nm) out.name = tight(nm[1]).replace(new RegExp('(' + LABELS + ').*$'), '').slice(0, 4);
  const g = t.match(new RegExp(lbl('性別') + '[\\s:：]*([男女])')); if (g) out.gender = g[1];
  const id = t.match(/\b([A-Z][12]\d{8})\b/); if (id) out.idNo = id[1];
  const bd = t.match(new RegExp('(?:' + lbl('生日') + '|' + lbl('出生日期') + ')[\\s:：]*(\\d{2,4})\\s*[\\/.\\-年]\\s*(\\d{1,2})\\s*[\\/.\\-月]\\s*(\\d{1,2})'));
  if (bd) { let y = +bd[1]; if (y < 1911) y += 1911; out.birthday = `${y}-${String(bd[2]).padStart(2, '0')}-${String(bd[3]).padStart(2, '0')}`; }
  const ph = t.match(/(09\d{2})[\s-]?(\d{3})[\s-]?(\d{3})/); if (ph) out.phone = ph[1] + ph[2] + ph[3];
  const tel = (label) => { const m = t.match(new RegExp(lbl(label) + '[\\s:：]*(\\(?0\\d{1,2}\\)?[\\s-]?\\d{3,4}[\\s-]?\\d{3,4}(?:\\s*#\\s*\\d+)?)')); return m ? m[1].replace(/\s/g, '') : ''; };
  out.homeTel = tel('住家電話'); out.workTel = tel('公司電話');
  const em = t.match(/([A-Za-z0-9._%+-]+)\s*@\s*([A-Za-z0-9.-]+)/);
  if (em) { let dom = em[2].replace(/(com)(tw)$/i, '$1.$2'); if (!/\./.test(dom)) dom = dom.replace(/[Ll1I]?(com|net|org)$/, '.$1'); out.email = em[1] + '@' + dom.replace(/\.$/, ''); }
  const line = t.match(/LINE\s*ID[\s:：]*([A-Za-z0-9._\-]{3,})/i); if (line) out.line = line[1];
  const addr = (label) => { const m = t.match(new RegExp(lbl(label) + '[\\s:：]*(\\d{3,6}\\s*[\\u4e00-\\u9fff][^\\n]*)')); if (!m) return ''; let a = tight(m[1]); const end = a.search(/(號|樓|室)(?!.*(號|樓|室))/); if (end >= 0) a = a.slice(0, end + 1).replace(/(之\d+)?$/, (x) => x); return a; };
  out.address = addr('現居地址') || addr('通訊地址') || addr('收費地址') || addr('戶籍地址');
  out.billAddress = addr('收費地址'); out.workAddress = addr('公司地址');
  Object.keys(out).forEach((k) => { if (!out[k]) delete out[k]; });
  return out;
}

const CRM_FIELDS = [['name', '姓名'], ['gender', '性別'], ['birthday', '生日'], ['idNo', '身分證字號'], ['phone', '手機'], ['homeTel', '住家電話'], ['workTel', '公司電話'], ['line', 'LINE ID'], ['email', 'Email'], ['address', '地址'], ['billAddress', '收費地址'], ['workAddress', '公司地址']];
let OCR = null, CRMI = null;
function loadScript(src) { return new Promise((ok, bad) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => bad(new Error('載入失敗')); document.head.appendChild(s); }); }
async function ocrWorker() {
  if (OCR) return OCR;
  const abs = (p) => new URL(p, location.href).href;
  if (!window.Tesseract) await loadScript('vendor/ocr/tesseract.min.js');
  OCR = await Tesseract.createWorker(['chi_tra', 'eng'], 1, { workerPath: abs('vendor/ocr/worker.min.js'), corePath: abs('vendor/ocr'), langPath: abs('vendor/ocr/lang'), gzip: true, workerBlobURL: false });
  return OCR;
}
async function ocrImage(file) {
  const bmp = await createImageBitmap(file);
  const k = Math.min(2, 3600 / Math.max(bmp.width, bmp.height));
  const c = document.createElement('canvas'); c.width = Math.round(bmp.width * k); c.height = Math.round(bmp.height * k);
  const x = c.getContext('2d'); x.imageSmoothingQuality = 'high'; x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.filter = 'grayscale(1)'; x.drawImage(bmp, 0, 0, c.width, c.height);
  const w = await ocrWorker(); const { data } = await w.recognize(c); return data.text;
}
function openCrmImport(target) {
  CRMI = { target, shot: null };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>從 CRM 帶入${target ? '「' + esc(target.name || '這位客戶') + '」' : ''}</h2><button class="btn" id="ciX">取消</button><button class="btn pri" id="ciRead">讀取</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:760px;margin:0 auto;width:100%">
   <div class="note">兩種都可以：<br>・在公司 CRM 截圖後，<b>在這裡按 Ctrl+V</b>（或「選擇截圖」「📋 貼上」）。會在這台裝置上辨識，不會傳到外面。<br>・或在 CRM 頁面把那一區的文字選起來複製，貼到下面，最準。</div>
   <div class="actions"><label class="btn">選擇截圖<input type="file" id="ciFile" accept="image/*"></label><button class="btn" id="ciPaste">📋 貼上</button><span class="sub" id="ciStatus"></span></div>
   <img id="ciShot" alt="" hidden style="max-width:100%;border:1px solid var(--line);border-radius:6px">
   <label class="f">文字（辨識結果會出現在這裡，可以直接修改）<textarea id="ciText" rows="7" placeholder="貼上文字或截圖"></textarea></label>
   <div id="ciForm"></div></div></div>`;
  $('ciX').onclick = closeCrmImport;
  $('ciRead').onclick = () => showCrmForm(parseCRM($('ciText').value));
  $('ciFile').onchange = (e) => { const f = e.target.files[0]; e.target.value = ''; if (f) crmFromImage(f); };
  $('ciPaste').onclick = async () => { try { const items = await navigator.clipboard.read(); for (const it of items) { const t = it.types.find((y) => y.startsWith('image/')); if (t) { crmFromImage(new File([await it.getType(t)], 'shot.png', { type: t })); return; } if (it.types.includes('text/plain')) { $('ciText').value = await (await it.getType('text/plain')).text(); showCrmForm(parseCRM($('ciText').value)); return; } } toast('剪貼簿是空的'); } catch (err) { toast('這裡不能讀剪貼簿，請直接按 Ctrl+V'); } };
  $('ciText').addEventListener('paste', () => setTimeout(() => showCrmForm(parseCRM($('ciText').value)), 30));
  setTimeout(() => $('ciText')?.focus(), 50);
}
let KPH = null; // 服務件拍照帶入
const nextCallNo = () => { const ns = calls().map((k) => parseInt(k.no, 10)).filter((n) => !isNaN(n)); return String(ns.length ? Math.max(...ns) + 1 : 1); };
const KPH_F = [['no', '序號'], ['name', '姓名'], ['phone', '手機'], ['home', '住家電話'], ['addr', '地址']];
function openCallPhoto(target) {
  KPH = { target };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${target ? '拍照帶入「' + esc(target.name || '這位') + '」' : '拍照新增服務件'}</h2><button class="btn" id="kpX">取消</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:760px;margin:0 auto;width:100%">
   <div class="note">拍公司系統的「客戶資訊」畫面，或截圖後按「選照片」、Ctrl+V 貼上。文字在這台裝置上辨識，照片不會傳出去，也不會存起來。只帶入姓名、手機、住家電話、地址，身分證字號不帶。</div>
   <div class="actions"><label class="btn pri">📷 拍照／選照片<input type="file" id="kpFile" accept="image/*" hidden></label><span class="sub" id="kpSt"></span></div>
   <div id="kpForm"></div></div></div>`;
  $('kpX').onclick = () => { KPH = null; ov.innerHTML = ''; };
  $('kpFile').onchange = (e) => { const f = e.target.files[0]; e.target.value = ''; if (f) callPhotoFrom(f); };
  if (target) callPhotoForm({});
}
async function callPhotoFrom(f) {
  if (!KPH) return; $('kpSt').textContent = OCR ? '辨識中…' : '第一次使用要先下載辨識元件（約 13MB），請稍等…';
  try { const d = parseCRM(await ocrImage(f)); if (!KPH) return; $('kpSt').textContent = d.name || d.phone ? '辨識完成，請檢查下面的欄位' : '沒讀到資料，可以重拍，或直接在下面打'; callPhotoForm({ name: d.name, phone: d.phone, home: d.homeTel, addr: d.address || d.billAddress }); }
  catch (e) { console.warn(e); $('kpSt').textContent = '辨識失敗：' + (e.message || e); }
}
function callPhotoForm(d) {
  if (!KPH) return; const t = KPH.target;
  const same = !t && calls().find((k) => (d.phone && k.phone && k.phone.replace(/\D/g, '') === d.phone) || (d.name && k.name === d.name));
  const v = { ...d, no: t ? t.no : same ? same.no : nextCallNo() };
  $('kpForm').innerHTML = `<div class="sec"><h2>確認資料 <span class="sub">${t ? '空的欄位才會填進去，有值的會顯示「目前」讓你選' : same ? `名單裡已經有「${esc(same.name || '')}」（序號 ${esc(same.no || '—')}） <button class="linkbtn" id="kpUse">改成更新這位</button>` : '會新增一位'}</span></h2>
   ${KPH_F.map(([k, l]) => `<div class="cirow"><label class="cichk" style="min-width:80px">${l}</label><input class="ciin" id="kp_${k}" value="${esc(v[k] || (t && !d[k] ? t[k] : '') || '')}"${k === 'no' && t ? ' disabled' : ''}>${k === 'no' && !t ? '<span class="sub">接在名單最後，可以改</span>' : t && d[k] && t[k] && t[k] !== d[k] ? `<span class="sub">目前：${esc(t[k])}</span>` : ''}</div>`).join('')}
   <div class="note">地址、姓名請看一下，辨識偶爾會錯一兩個字。</div>
   <div class="actions"><button class="btn pri" id="kpGo">${t ? '帶入' : '新增'}</button></div></div>`;
  if ($('kpUse')) $('kpUse').onclick = () => { KPH.target = same; callPhotoForm(d); };
  $('kpGo').onclick = () => { const r = {}; KPH_F.forEach(([k]) => (r[k] = $('kp_' + k).value.trim())); if (!r.name && !r.phone) { toast('至少要有姓名或手機'); return; }
    let k = KPH.target; if (k) { k = Vault.get('calls', k.id); KPH_F.forEach(([f]) => { if (f !== 'no' && r[f]) k[f] = r[f]; }); } else k = { ...r, source: '拍照新增', status: '待撥', nextDate: '', logs: [] };
    if (r.addr) k.area = areaOf(r.addr) || k.area; k = Vault.put('calls', k); KPH = null; ov.innerHTML = ''; S.view = 'calls'; S.ktable = false; S.ksel = k.id; S.showDetail = true; App.render(); toast('已存好'); };
}
function closeCrmImport() { CRMI = null; ov.innerHTML = ''; }
async function crmFromImage(f) {
  if (!CRMI) return; CRMI.shot = f;
  const im = $('ciShot'); im.src = URL.createObjectURL(f); im.hidden = false;
  $('ciStatus').textContent = OCR ? '辨識中…' : '第一次使用要先下載辨識元件（約 13MB），請稍等…';
  try { const txt = await ocrImage(f); if (!CRMI) return; $('ciText').value = txt; $('ciStatus').textContent = '辨識完成，請檢查下面的欄位'; showCrmForm(parseCRM(txt)); }
  catch (e) { console.warn(e); $('ciStatus').textContent = '辨識失敗：' + (e.message || e); }
}
function showCrmForm(data) {
  if (!CRMI) return;
  // 同一個身分證字號＝同一人；只有名字一樣時，身分證不能互相矛盾。也可以手動改成建立新客戶
  let tgt = CRMI.target; if (!tgt && !CRMI.forceNew) tgt = clients().find((c) => (data.idNo && c.idNo === data.idNo) || (data.name && c.name === data.name && !(data.idNo && c.idNo && c.idNo !== data.idNo))) || null;
  CRMI.data = data;
  CRMI.resolved = tgt;
  const keys = CRM_FIELDS.filter(([k]) => data[k] || (k === 'name' && !tgt)); // 沒讀到姓名也留一格讓你填
  if (!keys.some(([k]) => data[k])) { $('ciForm').innerHTML = '<div class="note" style="color:var(--warn);background:var(--warn-soft)">沒有讀到資料。截圖請包含「姓名」「ID」「手機」那一區，或改用複製文字。</div>'; return; }
  $('ciForm').innerHTML = `<div class="sec"><h2>確認要帶入的資料 <span class="sub">${tgt ? `會更新現有客戶「${esc(tgt.name)}」${CRMI.target ? '' : ' <button class="linkbtn" id="ciNew">不是同一人，改成建立新客戶</button>'}` : '會建立新客戶'}</span></h2>
   ${keys.map(([k, l]) => { const old = tgt?.[k]; return `<div class="cirow"><label class="cichk"><input type="checkbox" data-cik="${k}" ${!old || old !== data[k] ? 'checked' : ''}> ${l}</label><input class="ciin" id="ci_${k}" value="${esc(data[k])}">${old && old !== data[k] ? `<span class="sub">目前：${esc(k === 'idNo' ? old.slice(0, 3) + '…' : old)}</span>` : old ? '<span class="sub">相同</span>' : ''}</div>`; }).join('')}
   ${CRMI.shot ? '<label class="cichk" style="margin-top:6px"><input type="checkbox" id="ciKeep"> 把這張截圖也存進「證件與文件」</label>' : ''}
   <div class="note">地址、姓名請特別看一下，辨識偶爾會錯一兩個字。</div>
   <div class="actions"><button class="btn pri" id="ciApply">${tgt ? '更新資料' : '建立客戶'}</button></div></div>`;
  if ($('ciNew')) $('ciNew').onclick = () => { CRMI.forceNew = true; showCrmForm(CRMI.data); };
  $('ciApply').onclick = async () => {
    const isNew = !CRMI.resolved, rec = CRMI.resolved || { name: '', docs: [] };
    ov.querySelectorAll('[data-cik]').forEach((cb) => { if (cb.checked) rec[cb.dataset.cik] = $('ci_' + cb.dataset.cik).value.trim(); });
    if (isNew && !rec.name) { toast('沒有姓名，請在「姓名」欄填上並勾選'); return; }
    const saved = Vault.put('clients', rec); const keep = $('ciKeep')?.checked, shot = CRMI.shot;
    closeCrmImport(); S.view = 'clients'; S.csel = saved.id; S.q = ''; S.ccat = '全部'; S.showDetail = true; S.showIds = false; App.render(); // 清掉搜尋，新客戶才不會被篩掉
    document.querySelector(`[data-csel="${saved.id}"]`)?.scrollIntoView({ block: 'nearest' });
    if (keep && shot) addImagesDirect(saved, 'clients', [shot], '');
    toast(`已${isNew ? '建立' : '更新'}「${saved.name || '客戶'}」`);
  };
}
/* ================= 告知資料（財務、體況） ================= */
const ASSETS = [['job', '職業／職稱', ''], ['company', '公司', ''], ['deposit', '存款', '萬'], ['securities', '股票・基金', '萬'], ['realEstate', '不動產', '萬'], ['policyValue', '保單價值', '萬'], ['otherAssets', '其他資產', '萬'], ['mortgage', '房貸', '萬'], ['otherDebt', '信貸・其他負債', '萬']];
/* 財產明細：照國泰「財務狀況告知書」的順序。舊資料（職業、公司、存款、股票、不動產、房貸、信貸）自動搬到新格子 */
const A_PURPOSE = ['保障', '子女教育經費', '退休規劃', '房屋貸款', '其他'];
const A_PREMSRC = ['薪資', '退休金', '閒置資金', '投資收益', '租金收入', '貸款（含保單借款）', '保險單解約金、部分提領、縮小保額', '其他'];
const A_REL = ['配偶', '父母', '子女', '祖孫', '其他'];
const A_RETYPE = ['無', '土地', '大樓', '公寓', '透天', '其他'];
const A_READDR = ['同要保人住所', '同被保人住所', '其他'];
const A_LOANS = ['房屋貸款', '保險單借款', '其他貸款'];
function assetsMigrate(a0) {
  const a = { ...(a0 || {}) };
  if (a.job && !a.title) a.title = a.job; delete a.job;
  if (a.securities && !a.stock) { a.stock = '是'; a.stockAmt = a.securities; } delete a.securities;
  if (a.realEstate && !a.re1value) a.re1value = a.realEstate; delete a.realEstate;
  const loans = new Set(a.loans || []); if (a.mortgage) loans.add('房屋貸款'); if (a.otherDebt) loans.add('其他貸款'); if (loans.size) a.loans = [...loans];
  Object.keys(a).forEach((k) => { if (a[k] === '' || (Array.isArray(a[k]) && !a[k].length)) delete a[k]; });
  return a;
}
function assetsFormHTML(a, inp) {
  const checks = (key, opts) => `<div class="tags achk" data-achk="${key}">${opts.map((o) => `<button type="button" class="tag${(a[key] || []).includes(o) ? ' on' : ''}" data-t="${esc(o)}">${esc(o)}</button>`).join('')}</div>`;
  const radio = (key, opts) => `<div class="tags arad" data-arad="${key}">${opts.map((o) => `<button type="button" class="tag${a[key] === o ? ' on' : ''}" data-t="${esc(o)}">${esc(o)}</button>`).join('')}</div>`;
  const re = (n) => `<div class="are"><div class="f">不動產 ${n}${radio('re' + n + 'type', A_RETYPE)}</div>
    <div class="f">地址${radio('re' + n + 'addrType', A_READDR)}</div>${inp('a_re' + n + 'addr', a['re' + n + 'addr'], '地址（選其他時填）', '')}
    <div class="dgrid">${inp('a_re' + n + 'value', a['re' + n + 'value'], '市值', '萬', 'inputmode="decimal"')}${inp('a_re' + n + 'size', a['re' + n + 'size'], '坪數', '坪', 'inputmode="decimal"')}${inp('a_re' + n + 'age', a['re' + n + 'age'], '屋齡', '年', 'inputmode="decimal"')}</div></div>`;
  return `<div class="f">投保目的（可複選）${checks('purpose', A_PURPOSE)}</div>${inp('a_purposeOther', a.purposeOther, '投保目的：其他', '')}
   <div class="f">保費來源（可複選）<span class="sub" style="color:var(--warn)">生調表要跟這裡一致才能上傳</span>${checks('premSrc', A_PREMSRC)}</div>${inp('a_premSrcOther', a.premSrcOther, '保費來源：其他', '')}
   <h3 class="ah">身份角色別</h3>
   <div class="f">身份${radio('role', ['要保人', '主要經濟來源者'])}<span class="sub">要保人未成年或沒有經濟能力時，填主要經濟來源者的工作和財務</span></div>
   <div class="f">主要經濟者與被保人關係${radio('earnerRel', A_REL)}</div>
   <div class="dgrid">${inp('a_earnerRelOther', a.earnerRelOther, '關係：其他', '')}${inp('a_earnerName', a.earnerName, '主要經濟者姓名', '')}${inp('a_earnerId', a.earnerId, '主要經濟者身分證字號', '')}</div>
   <h3 class="ah">工作狀況</h3>
   <div class="dgrid">${inp('a_company', a.company, '公司名稱', '')}${inp('a_business', a.business, '營業項目', '')}${inp('a_title', a.title, '職稱', '')}${inp('a_years', a.years, '年資', '年', 'inputmode="decimal"')}</div>
   ${inp('a_jobDesc', a.jobDesc, '工作內容', '')}<div class="f">公司股東${radio('shareholder', ['否', '是'])}</div>
   <h3 class="ah">財務狀況</h3>
   <div class="sub">工作年收入、其他年收入、家庭收入用上面「基本告知」的數字，不用再填一次。家庭收入選要保人時，生調表要一致。</div>
   <div class="dgrid">${inp('a_bank1', a.bank1, '往來銀行一', '')}${inp('a_bank2', a.bank2, '往來銀行二', '')}${inp('a_deposit', a.deposit, '存款總額', '萬', 'inputmode="decimal"')}</div>
   <div class="f">股票、基金、債券${radio('stock', ['否', '是'])}</div>${inp('a_stockAmt', a.stockAmt, '股票、基金、債券金額（自己參考，可不填）', '萬', 'inputmode="decimal"')}
   ${re(1)}${re(2)}
   <div class="f">借款（可複選）${checks('loans', A_LOANS)}</div>
   <div class="dgrid">${inp('a_mortgage', a.mortgage, '房貸金額（自己參考）', '萬', 'inputmode="decimal"')}${inp('a_otherDebt', a.otherDebt, '其他借款金額（自己參考）', '萬', 'inputmode="decimal"')}</div>
   <h3 class="ah">自己參考（公司表單沒有）</h3>
   <div class="dgrid">${inp('a_policyValue', a.policyValue, '保單價值', '萬', 'inputmode="decimal"')}${inp('a_otherAssets', a.otherAssets, '其他資產', '萬', 'inputmode="decimal"')}</div>
   ${inp('a_explain', a.explain, '資金來源／說明', '')}`;
}
const A_TEXT = ['purposeOther', 'premSrcOther', 'earnerRelOther', 'earnerName', 'earnerId', 'company', 'business', 'title', 'years', 'jobDesc', 'bank1', 'bank2', 'deposit', 'stockAmt', 're1addr', 're1value', 're1size', 're1age', 're2addr', 're2value', 're2size', 're2age', 'mortgage', 'otherDebt', 'policyValue', 'otherAssets', 'explain'];
function assetsRead(g) {
  const a = {}; A_TEXT.forEach((k) => { const v = g('a_' + k); if (v !== '') a[k] = v; });
  ov.querySelectorAll('[data-achk]').forEach((box) => { const v = [...box.querySelectorAll('.tag.on')].map((x) => x.dataset.t); if (v.length) a[box.dataset.achk] = v; });
  ov.querySelectorAll('[data-arad]').forEach((box) => { const v = box.querySelector('.tag.on')?.dataset.t; if (v) a[box.dataset.arad] = v; });
  return a;
}
function assetsSummaryHTML(a0) {
  const a = assetsMigrate(a0); if (!Object.keys(a).length) return '';
  const kv = (l, v, u = '') => (v ? `<div class="kv"><span>${l}</span><b>${esc(Array.isArray(v) ? v.join('、') : v)}${u ? ' ' + u : ''}</b></div>` : '');
  const re = (n) => a['re' + n + 'type'] && a['re' + n + 'type'] !== '無' ? kv('不動產 ' + n, [a['re' + n + 'type'], a['re' + n + 'addr'] || (a['re' + n + 'addrType'] !== '其他' ? a['re' + n + 'addrType'] : ''), a['re' + n + 'value'] ? '市值 ' + a['re' + n + 'value'] + ' 萬' : '', a['re' + n + 'size'] ? a['re' + n + 'size'] + ' 坪' : '', a['re' + n + 'age'] ? '屋齡 ' + a['re' + n + 'age'] + ' 年' : ''].filter(Boolean).join('・')) : kv('不動產 ' + n, a['re' + n + 'value'] ? '市值 ' + a['re' + n + 'value'] + ' 萬' : '');
  return `<div class="sub">財產明細</div><div class="kvs">${kv('投保目的', [...(a.purpose || []).filter((x) => x !== '其他'), a.purposeOther].filter(Boolean))}${kv('保費來源', [...(a.premSrc || []).filter((x) => x !== '其他'), a.premSrcOther].filter(Boolean))}
   ${kv('身份', a.role)}${kv('主要經濟者', [a.earnerName, a.earnerRel === '其他' ? a.earnerRelOther : a.earnerRel].filter(Boolean).join('・'))}
   ${kv('公司', a.company)}${kv('營業項目', a.business)}${kv('職稱', a.title)}${kv('年資', a.years, '年')}${kv('工作內容', a.jobDesc)}${kv('公司股東', a.shareholder)}
   ${kv('往來銀行', [a.bank1, a.bank2].filter(Boolean).join('、'))}${kv('存款總額', a.deposit, '萬')}${kv('股票基金債券', a.stock ? a.stock + (a.stockAmt ? '（' + a.stockAmt + ' 萬）' : '') : a.stockAmt ? a.stockAmt + ' 萬' : '')}
   ${re(1)}${re(2)}${kv('借款', a.loans)}${kv('房貸', a.mortgage, '萬')}${kv('其他借款', a.otherDebt, '萬')}${kv('保單價值', a.policyValue, '萬')}${kv('其他資產', a.otherAssets, '萬')}</div>${a.explain ? `<div class="sub">說明：${esc(a.explain)}</div>` : ''}`;
}
const FIN = [['workIncome', '工作年收入', '萬'], ['otherIncome', '其他年收入', '萬'], ['personalAssets', '個人資產', '萬'], ['familyIncome', '家庭年收入', '萬'], ['familyAssets', '家庭資產', '萬']];
function parseFin(raw) {
  const t = String(raw || '').replace(/[\uFF01-\uFF5E]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));
  const lbl = (s) => s.split('').join('\\s*'); const out = {};
  FIN.forEach(([k, l]) => { const m = t.match(new RegExp(lbl(l) + '[^0-9\\n]{0,8}([0-9][0-9,.]*)')); if (m) out[k] = m[1].replace(/,/g, ''); });
  const rel = t.match(/關\s*係\s*為[\s:：]*\d?\s*[:：]?\s*([\u4e00-\u9fff]{1,4})/); if (rel) { out.mainEarner = '否'; out.relation = rel[1]; }
  return out;
}
const bmi = (h, w) => { h = +h; w = +w; return h > 50 && w > 10 ? (w / (h / 100) ** 2).toFixed(1) : ''; };
function discSummary(r) {
  const f = r.fin || {}, h = r.health || {};
  const shown = discSlotsShown(r), have = shown.filter(([k]) => (r.files || []).some((x) => x.slot === k)), miss = shown.filter((x) => !have.includes(x));
  const shotLine = `<div class="sub" style="${miss.length ? 'color:#A32D2D' : ''}">截圖 ${have.length}/${shown.length}${miss.length ? '・還沒拍：' + miss.map(([, t]) => t).join('、') : '・齊全'}</div>`;
  const fin = FIN.filter(([k]) => f[k] !== undefined && f[k] !== '').map(([k, l, u]) => `<div class="kv"><span>${l}</span><b>${esc(f[k])} ${u}</b></div>`).join('');
  const b = bmi(h.height, h.weight);
  return shotLine + `${fin || f.mainEarner || f.incomeSrc ? `<div class="sub">財務</div><div class="kvs">${fin}${f.incomeSrc ? `<div class="kv"><span>收入來源</span><b>${esc(f.incomeSrc)}</b></div>` : ''}${f.mainEarner ? `<div class="kv"><span>主要經濟來源</span><b>${esc(f.mainEarner)}${f.mainEarner === '否' && f.relation ? '（主要經濟者是' + esc(f.relation) + '）' : ''}</b></div>` : ''}</div>${f.reason ? `<div class="sub">收入不一致原因：${esc(f.reason)}</div>` : ''}` : ''}
   ${h.height || h.weight || h.smoke || h.drink || h.items ? `<div class="sub">體況</div><div class="kvs">${h.height ? `<div class="kv"><span>身高</span><b>${esc(h.height)} cm</b></div>` : ''}${h.weight ? `<div class="kv"><span>體重</span><b>${esc(h.weight)} kg${b ? '（BMI ' + b + '）' : ''}</b></div>` : ''}${h.smoke ? `<div class="kv"><span>吸菸</span><b>${esc(h.smoke)}</b></div>` : ''}${h.drink ? `<div class="kv"><span>飲酒</span><b>${esc(h.drink)}</b></div>` : ''}</div>${h.items ? `<pre class="discpre">${esc(h.items)}</pre>` : ''}` : ''}
   ${assetsSummaryHTML(r.assets)}
   ${r.note ? `<pre class="discpre">${esc(r.note)}</pre>` : ''}
   ${(r.files || []).length ? `<div class="nimgs">${r.files.map((f, i) => f.type === 'pdf' ? `<button class="nimg pdfmini" data-discfile="${r.id}:${i}">PDF</button>` : `<button class="nimg" data-discfile="${r.id}:${i}"><img data-fid="${f.fileId}" alt=""></button>`).join('')}</div>` : ''}`;
}
function disclosureHTML(x) {
  const list = (x.disclosures || []).slice().sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  const head = `<h2>告知資料 <span style="display:flex;gap:6px">${list.length ? `<button class="btn" data-act="togglehealth" style="padding:4px 10px;font-size:13px">${S.showHealth ? '隱藏' : '顯示'}</button>` : ''}<button class="btn" data-act="adddisc" style="padding:4px 10px;font-size:13px">＋ 新增告知</button></span></h2>`;
  if (!list.length) return `<div class="sec">${head}<div class="sub">送件後把財務告知、體況告知存在這裡，下次不用再問一次。</div></div>`;
  if (!S.showHealth) return `<div class="sec">${head}<div class="veilbox">已存 ${list.length} 筆告知，最新是 ${fmtDay(list[0].date)}。按「顯示」查看。</div></div>`;
  return `<div class="sec">${head}${list.map((r, i) => { const cs = r.caseId && Vault.get('cases', r.caseId); const top = `<span class="discdate">${fmtDay(r.date)}</span>${cs ? `<button class="linkbtn" data-gocase="${cs.id}">${esc(cs.cat)}・${esc(cs.title || '未命名')}</button>` : ''}${i === 0 ? '<span class="pill p-go">最新</span>' : ''}<span style="flex:1"></span><button class="linkbtn" data-editdisc="${r.id}">編輯</button><button class="tldel" data-deldisc="${r.id}">刪除</button>`;
    return i === 0 ? `<div class="disc"><div class="dischead">${top}</div>${discSummary(r)}</div>` : `<details class="disc"><summary class="dischead">${top}</summary>${discSummary(r)}</details>`; }).join('')}</div>`;
}
let DSC = null;
function openDisclosure(cl, id, caseId) {
  const old = id ? (cl.disclosures || []).find((x) => x.id === id) : null;
  let base = old ? JSON.parse(JSON.stringify(old)) : null;
  if (!base) { const prev = (cl.disclosures || []).slice().sort((a, b) => (b.date || '').localeCompare(a.date || ''))[0]; base = { id: uid(), date: localDay(), caseId: caseId || '', fin: { ...(prev?.fin || {}) }, health: { ...(prev?.health || {}) }, assets: { ...(prev?.assets || {}) }, note: '', files: [] }; }
  DSC = { cl, r: base, isNew: !old };
  const f = base.fin, h = base.health, a = base.assets || {};
  const hasAssets = Object.keys(assetsMigrate(a)).length > 0, hasMore = h.smoke || h.drink || h.items || f.reason || base.note;
  const inp = (k, v, l, u, extra = '') => `<label class="f">${l}<span class="unit"><input id="d_${k}" value="${esc(v ?? '')}" ${extra}>${u ? `<i>${u}</i>` : ''}</span></label>`;
  const cases2 = clientCases(cl);
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${old ? '編輯' : '新增'}告知資料 · ${esc(cl.name || '')}</h2><button class="btn" id="dX">取消</button><button class="btn pri" id="dSave">儲存</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:780px;margin:0 auto;width:100%">
   ${!old && (cl.disclosures || []).length ? '<div class="note">已先帶入上一次的內容，只要改有變動的地方。</div>' : ''}
   <div class="grid2"><label class="f">日期<input type="date" id="d_date" value="${esc(base.date)}"></label><label class="f">來自案件<select id="d_case"><option value="">（不指定）</option>${cases2.map((c) => `<option value="${c.id}"${c.id === base.caseId ? ' selected' : ''}>${esc(fmtDay(caseDate(c)) + ' ' + c.cat + '・' + (c.title || '未命名'))}</option>`).join('')}</select></label></div>
   <div class="sec"><h2>基本告知 <span class="sub">熟人填這些就夠了 · 金額單位：萬</span></h2>
    <div class="actions"><label class="btn">截圖帶入<input type="file" id="dShot" accept="image/*"></label><button class="btn" id="dPasteShot">📋 貼上截圖</button><span class="sub" id="dOcr">也可以在這個畫面按 Ctrl+V</span></div>
    <div class="dgrid">${inp('height', h.height, '身高', 'cm', 'inputmode="decimal"')}${inp('weight', h.weight, '體重', 'kg', 'inputmode="decimal"')}
     ${FIN.map(([k, l, u]) => inp(k, f[k], l, u, 'inputmode="decimal"')).join('')}
     <label class="f">主要經濟來源<select id="d_mainEarner">${['', '是', '否'].map((o) => `<option${o === (f.mainEarner || '') ? ' selected' : ''}>${o}</option>`).join('')}</select></label>
     ${inp('relation', f.relation, '主要經濟者是', '', 'placeholder="例：配偶"')}
     <label class="f">收入來源<select id="d_incomeSrc">${['', '無', '薪津', '營業收入', '投資', '其他'].map((o) => `<option${o === (f.incomeSrc || '') ? ' selected' : ''}>${o}</option>`).join('')}</select></label></div>
    ${inp('reason', f.reason, '收入不一致原因', '')}</div>
   <div class="sec"><h2>截圖 <span class="sub">照公司畫面一格一格放，紅色的就是還沒拍</span></h2>
    <div class="tags"><button type="button" class="tag${DSC.r.needAssets !== false ? ' on' : ''}" id="dNeedA">這次有填財務狀況告知書（財產版）</button></div>
    <div class="dslots" id="dSlots"></div><input type="file" id="dSlotIn" accept="image/*,application/pdf,.pdf" hidden></div>
   <details class="sec fold"${hasAssets ? ' open' : ''}><summary><h2>財產明細手打 <span class="sub">可以不填，有截圖就夠了</span></h2></summary>
    ${assetsFormHTML(assetsMigrate(a), inp)}</details>
   <details class="sec fold"${hasMore ? ' open' : ''}><summary><h2>體況詳細・其他 <span class="sub">不熟的客戶再填</span></h2></summary>
    <div class="dgrid"><label class="f">吸菸<select id="d_smoke">${['', '無', '有', '已戒'].map((o) => `<option${o === (h.smoke || '') ? ' selected' : ''}>${o}</option>`).join('')}</select></label>
     <label class="f">飲酒<select id="d_drink">${['', '無', '偶爾', '經常'].map((o) => `<option${o === (h.drink || '') ? ' selected' : ''}>${o}</option>`).join('')}</select></label></div>
    <label class="f">告知事項（病史、住院、手術、用藥、體檢異常…）<textarea id="d_items" class="grow" rows="3">${esc(h.items)}</textarea></label>
    <label class="f">其他備註<textarea id="d_note" class="grow" rows="2">${esc(base.note)}</textarea></label></details>
   <div class="sec"><h2>其他附件 <span class="sub">要保書、告知書等等</span></h2>
    <div class="nimgs edit" id="dFiles"></div>
    <div class="actions"><label class="btn">＋ 加照片或 PDF<input type="file" id="dAdd" accept="image/*,application/pdf,.pdf" multiple></label><button class="btn" id="dPaste">📋 貼上</button></div></div>
  </div></div>`;
  drawDiscFiles(); fitNotes();
  ov.querySelectorAll('[data-achk]').forEach((box) => (box.onclick = (e) => { const t = e.target.closest('[data-t]'); if (t) t.classList.toggle('on'); }));
  ov.querySelectorAll('[data-arad]').forEach((box) => (box.onclick = (e) => { const t = e.target.closest('[data-t]'); if (!t) return; const on = t.classList.contains('on'); box.querySelectorAll('.tag').forEach((x) => x.classList.remove('on')); if (!on) t.classList.add('on'); }));
  $('dX').onclick = () => { if (DSC.isNew) (DSC.r.files || []).forEach((x) => Files.remove(x.fileId)); DSC = null; ov.innerHTML = ''; };
  $('dSave').onclick = () => {
    const r = DSC.r, g = (k) => $('d_' + k)?.value.trim() ?? '';
    r.date = g('date') || localDay(); r.caseId = $('d_case').value; r.note = g('note');
    r.fin = Object.fromEntries([...FIN.map(([k]) => [k, g(k)]), ['mainEarner', g('mainEarner')], ['relation', g('relation')], ['incomeSrc', g('incomeSrc')], ['reason', g('reason')]].filter(([, v]) => v !== ''));
    r.health = Object.fromEntries([['height', g('height')], ['weight', g('weight')], ['smoke', g('smoke')], ['drink', g('drink')], ['items', $('d_items').value.trim()]].filter(([, v]) => v !== ''));
    r.assets = assetsRead(g);
    const c2 = DSC.cl; c2.disclosures = [...(c2.disclosures || []).filter((x) => x.id !== r.id), r]; Vault.put('clients', c2);
    DSC = null; ov.innerHTML = ''; S.view = 'clients'; S.csel = c2.id; S.showDetail = true; S.showHealth = true; App.render(); toast('告知資料已儲存');
  };
  $('dAdd').onchange = (e) => { const fs = [...e.target.files]; e.target.value = ''; discAddFiles(fs, false, null); };
  $('dPaste').onclick = async () => { const fs = await clipFiles(); if (fs.length) discAddFiles(fs, false, null); };
  $('dShot').onchange = (e) => { const fl = e.target.files[0]; e.target.value = ''; if (fl) discAddFiles([fl], true, 'gen'); };
  $('dPasteShot').onclick = async () => { const fs = await clipFiles(); if (fs.length) discAddFiles(fs, true, 'gen'); };
  $('dNeedA').onclick = (e) => { DSC.r.needAssets = DSC.r.needAssets === false; e.currentTarget.classList.toggle('on', DSC.r.needAssets !== false); drawDiscFiles(); };
  $('dSlotIn').onchange = (e) => { const fs = [...e.target.files]; e.target.value = ''; if (fs.length && DSC.slotPick) discAddFiles(fs, ['gen', 'p3'].includes(DSC.slotPick), DSC.slotPick); };
}
async function clipFiles() {
  try { const out = []; for (const it of await navigator.clipboard.read()) { const t = it.types.find((y) => y.startsWith('image/')); if (t) out.push(new File([await it.getType(t)], 'shot.png', { type: t })); } if (!out.length) toast('剪貼簿裡沒有圖片'); return out; }
  catch (e) { toast('這裡不能讀剪貼簿，請直接按 Ctrl+V'); return []; }
}
function drawDiscFiles() {
  const box = $('dFiles'); if (!box || !DSC) return;
  const sbox = $('dSlots');
  if (sbox) {
    const slot = (k, t, d) => { const i = (DSC.r.files || []).findIndex((f) => f.slot === k), f = DSC.r.files?.[i];
      return `<div class="dslot${f ? ' ok' : ''}"><div class="dslh"><b>${t}</b><span>${d}</span></div>
       ${f ? `<div class="nimgwrap">${f.type === 'pdf' ? `<button class="nimg pdfmini" data-dv="${i}">PDF</button>` : `<button class="nimg" data-dv="${i}"><img data-fid="${f.fileId}" alt=""></button>`}<button class="nimgdel" data-dd="${i}" aria-label="移除">✕</button></div>` : '<div class="dsmiss">還沒拍</div>'}
       <div class="dsbtn"><button type="button" class="btn sm" data-dsp="${k}">選照片</button><button type="button" class="btn sm" data-dsc="${k}">📋 貼上</button></div></div>`; };
    const ps = DISC_SLOTS.filter(([k]) => k !== 'gen'), pDone = ps.filter(([k]) => (DSC.r.files || []).some((f) => f.slot === k)).length;
    const wasOpen = sbox.querySelector('details')?.open;
    sbox.innerHTML = slot(...DISC_SLOTS[0]) + (DSC.r.needAssets !== false ? `<details class="dsgroup"${(wasOpen ?? pDone < ps.length) ? ' open' : ''}><summary><b>財產版</b> <span class="${pDone < ps.length ? 'dsbad' : 'dsgood'}">${pDone}/${ps.length}${pDone < ps.length ? ' 還沒拍齊' : ' 齊全'}</span></summary><div class="dscol">${ps.map((x) => slot(...x)).join('')}</div></details>` : '');
    sbox.querySelectorAll('[data-dsp]').forEach((b) => (b.onclick = () => { DSC.slotPick = b.dataset.dsp; $('dSlotIn').click(); }));
    sbox.querySelectorAll('[data-dsc]').forEach((b) => (b.onclick = async () => { const fs = await clipFiles(); if (fs.length) discAddFiles(fs.slice(0, 1), ['gen', 'p3'].includes(b.dataset.dsc), b.dataset.dsc); }));
  }
  box.innerHTML = (DSC.r.files || []).map((f, i) => (f.slot ? '' : `<div class="nimgwrap">${f.type === 'pdf' ? `<button class="nimg pdfmini" data-dv="${i}">PDF</button>` : `<button class="nimg" data-dv="${i}"><img data-fid="${f.fileId}" alt=""></button>`}<button class="nimgdel" data-dd="${i}" aria-label="移除">✕</button></div>`)).join('') || '<span class="sub">還沒有附件</span>';
  const both = [box, sbox].filter(Boolean), all = (sel) => both.flatMap((bx) => [...bx.querySelectorAll(sel)]);
  all('img[data-fid]').forEach(async (im) => { const u = await Files.url(im.dataset.fid).catch(() => null); if (u && im.isConnected) im.src = u; });
  all('[data-dv]').forEach((b) => (b.onclick = () => { const f = DSC.r.files[+b.dataset.dv]; Files.url(f.fileId).then((u) => { if (!u) return; const v = document.createElement('div'); v.innerHTML = `<div class="ov" style="z-index:30"><div class="ovhead"><h2>${esc(f.name)}</h2><button class="btn pri">關閉</button></div>${f.type === 'pdf' ? `<iframe src="${u}" style="flex:1;width:100%;border:0;background:#fff"></iframe>` : `<div class="ovbody" style="justify-content:center"><img src="${u}" alt="" style="max-width:100%;height:auto;align-self:flex-start"></div>`}</div>`; v.querySelector('button').onclick = () => v.remove(); document.body.appendChild(v); }); }));
  all('[data-dd]').forEach((b) => (b.onclick = () => { const [f] = DSC.r.files.splice(+b.dataset.dd, 1); if (f) Files.remove(f.fileId); drawDiscFiles(); }));
}
const DISC_SLOTS = [['gen', '一般版', '生調表的收入狀況'], ['p1', '財產版 1', '投保目的、保費來源、身份角色別、主要經濟者'], ['p2', '財產版 2', '工作狀況：公司名稱、營業項目、職稱、年資、工作內容、公司股東'], ['p3', '財產版 3', '收入、往來銀行、存款、股票'], ['p4', '財產版 4', '不動產、借款']];
const discSlotsShown = (r) => DISC_SLOTS.filter(([k]) => k === 'gen' || r.needAssets !== false);
async function discAddFiles(files, readFin, slot) {
  if (!DSC) return; const r = DSC.r; r.files = r.files || [];
  const nextEmpty = () => discSlotsShown(r).map(([k]) => k).find((k) => !r.files.some((f) => f.slot === k)) || null;
  for (const f of files) {
    const sl = slot === undefined ? nextEmpty() : slot; // 直接貼上（Ctrl+V）或拖進來：放進第一個還沒拍的格子
    const pdf = f.type === 'application/pdf' || /\.pdf$/i.test(f.name || '');
    if (!pdf && !/^image\//.test(f.type)) continue;
    const blob = pdf ? new Blob([await f.arrayBuffer()], { type: 'application/pdf' }) : await shrink(f); if (!blob) continue;
    const fileId = await Files.add(blob, f.name || '告知');
    if (sl) r.files = r.files.filter((x) => { if (x.slot === sl) { Files.remove(x.fileId); return false; } return true; }); // 同一格放新的就換掉舊的
    r.files.push({ fileId, name: sl ? DISC_SLOTS.find(([k]) => k === sl)[1] : pdf ? (f.name || '').replace(/\.pdf$/i, '') || 'PDF' : '告知截圖', type: pdf ? 'pdf' : 'img', date: localDay(), ...(sl ? { slot: sl } : {}) });
    readFin = readFin && ['gen', 'p3'].includes(sl);
    if (readFin && !pdf) {
      $('dOcr').textContent = OCR ? '辨識中…' : '第一次使用要先下載辨識元件，請稍等…';
      try { const fin = parseFin(await ocrImage(f)); const ks = Object.keys(fin); ks.forEach((k) => { const el = $('d_' + k); if (el) el.value = fin[k]; }); if ($('dOcr')) $('dOcr').textContent = ks.length ? `已帶入 ${ks.length} 個欄位，請核對數字` : '沒有讀到數字，請手動填'; }
      catch (e) { if ($('dOcr')) $('dOcr').textContent = '辨識失敗，請手動填'; }
    }
  }
  drawDiscFiles();
}
/* ================= 關係圖 ================= */
const rels = () => Vault.all('rels').filter((r) => Vault.get('clients', r.a) && Vault.get('clients', r.b));
const FAMILY = ['parent', 'spouse', 'sibling', 'relative'];
const REL_PICK = [ // 從「這位客戶」的角度選：對方是他的…
  ['父母', 'parent', 'in'], ['子女', 'parent', 'out'], ['配偶', 'spouse'], ['兄弟姊妹', 'sibling'], ['其他親戚', 'relative'],
  ['朋友', 'friend'], ['同事', 'colleague'], ['介紹人', 'referral', 'in'], ['他介紹的人', 'referral', 'out'],
];
function relLabel(r, me) { // 對方對「me」來說是什麼
  const other = Vault.get('clients', r.a === me ? r.b : r.a), g = other?.gender, out = r.a === me;
  switch (r.type) {
    case 'parent': return out ? (g === '男' ? '兒子' : g === '女' ? '女兒' : '子女') : (g === '男' ? '爸爸' : g === '女' ? '媽媽' : '父母');
    case 'spouse': return g === '男' ? '先生' : g === '女' ? '太太' : '配偶';
    case 'sibling': return g === '男' ? '兄弟' : g === '女' ? '姊妹' : '兄弟姊妹';
    case 'relative': return r.note || '親戚';
    case 'friend': return '朋友';
    case 'colleague': return '同事';
    case 'referral': return out ? '他介紹的人' : '介紹人';
  }
  return '';
}
function relsHTML(x) {
  const mine = rels().filter((r) => r.a === x.id || r.b === x.id);
  const fam = mine.filter((r) => FAMILY.includes(r.type)), soc = mine.filter((r) => !FAMILY.includes(r.type));
  const row = (r) => { const o = Vault.get('clients', r.a === x.id ? r.b : r.a); return `<div class="relrow"><span class="reltag ${FAMILY.includes(r.type) ? 'fam' : 'soc'}">${esc(relLabel(r, x.id))}</span><button class="linkbtn relname" data-goclient="${o.id}">${esc(o.name || '未填姓名')}</button><button class="tldel" data-delrel="${r.id}" aria-label="移除關係">✕</button></div>`; };
  return `<div class="sec"><h2>關係 <span style="display:flex;gap:6px"><button class="btn" data-act="relgraph" style="padding:4px 10px;font-size:13px">全部關係圖</button><button class="btn" data-act="addrel" style="padding:4px 10px;font-size:13px">＋ 新增關係</button></span></h2>
   ${mine.length ? `<div class="egograph" id="egoGraph"></div><div class="grid2">${fam.length ? `<div><div class="sub" style="margin-bottom:4px">家人</div>${fam.map(row).join('')}</div>` : ''}${soc.length ? `<div><div class="sub" style="margin-bottom:4px">朋友・其他</div>${soc.map(row).join('')}</div>` : ''}</div>`
    : '<div class="sub">還沒有關係。可以加家人（不受國泰戶長的限制）、朋友、同事、介紹人。</div>'}</div>`;
}
function openRelPicker(x) {
  let pick = null;
  const draw = () => {
    const q = ($('rpQ')?.value || '').trim();
    const linked = new Set(rels().filter((r) => r.a === x.id || r.b === x.id).map((r) => (r.a === x.id ? r.b : r.a)));
    const pool = clients().filter((c) => c.id !== x.id && (!q || (c.name || '').includes(q))).sort((a, b) => linked.has(a.id) - linked.has(b.id) || (a.name || '').localeCompare(b.name || '', 'zh-Hant')).slice(0, 40);
    $('rpList').innerHTML = (q && !clients().some((c) => c.name === q) ? `<button class="item" data-newperson="1"><span class="t">＋ 新增「${esc(q)}」</span><span class="s">會建立一位只有名字的客戶，之後可以補資料</span></button>` : '') + pool.map((c) => `<button class="item" data-person="${c.id}"><span class="t"><span>${esc(c.name || '未填姓名')}</span>${linked.has(c.id) ? '<span class="pill p-off">已有關係</span>' : ''}</span></button>`).join('');
  };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>新增「${esc(x.name || '這位客戶')}」的關係</h2><button class="btn" id="rpClose">取消</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:640px;margin:0 auto;width:100%">
   <div class="sub">對方是${esc(x.name || '他')}的…</div>
   <div class="tags" id="rpTypes">${REL_PICK.map(([l], i) => `<button class="tag" data-ti="${i}">${l}</button>`).join('')}</div>
   <label class="f" id="rpNoteWrap" hidden>怎麼稱呼（可不填）<input id="rpNote" placeholder="例如：阿姨、表哥、外婆"></label>
   <input class="search" id="rpQ" placeholder="搜尋或輸入名字" autocomplete="off">
   <div class="list" id="rpList" style="padding:0"></div></div></div>`;
  $('rpClose').onclick = () => (ov.innerHTML = '');
  $('rpTypes').onclick = (e) => { const b = e.target.closest('[data-ti]'); if (!b) return; pick = REL_PICK[+b.dataset.ti]; $('rpTypes').querySelectorAll('.tag').forEach((t) => t.classList.toggle('on', t === b)); $('rpNoteWrap').hidden = pick[1] !== 'relative'; $('rpQ').focus(); };
  $('rpQ').oninput = draw;
  $('rpList').onclick = (e) => {
    const b = e.target.closest('button'); if (!b) return;
    if (!pick) { toast('先選關係，例如「媽媽」選「父母」'); return; }
    let other = b.dataset.person ? Vault.get('clients', b.dataset.person) : null;
    if (b.dataset.newperson) other = Vault.put('clients', { name: $('rpQ').value.trim(), docs: [] });
    if (!other) return;
    const [, type, dir] = pick; const [a, bb] = dir === 'in' ? [other.id, x.id] : [x.id, other.id];
    Vault.put('rels', { a, b: bb, type, note: type === 'relative' ? $('rpNote').value.trim() : '' });
    ov.innerHTML = ''; App.render(); toast(`已加上：${other.name} 是 ${x.name || '他'} 的${pick[0]}`);
  };
  draw();
}
function layoutGraph(nodes, edges, W, H) { // 簡單的力導向排版
  const P = new Map(nodes.map((n, i) => [n.id, { x: W / 2 + Math.cos(i * 2.4) * (40 + i * 6), y: H / 2 + Math.sin(i * 2.4) * (40 + i * 6), vx: 0, vy: 0, fixed: n.fixed }]));
  for (let it = 0; it < 320; it++) {
    const arr = [...P.values()], ids = [...P.keys()];
    for (let i = 0; i < arr.length; i++) for (let j = i + 1; j < arr.length; j++) {
      const p = arr[i], q = arr[j]; let dx = p.x - q.x, dy = p.y - q.y, d2 = dx * dx + dy * dy || 0.01; const f = 7000 / d2, d = Math.sqrt(d2);
      p.vx += dx / d * f; p.vy += dy / d * f; q.vx -= dx / d * f; q.vy -= dy / d * f;
    }
    edges.forEach((e) => { const p = P.get(e.a), q = P.get(e.b); if (!p || !q) return; const L = FAMILY.includes(e.type) ? 115 : 175; const dx = q.x - p.x, dy = q.y - p.y, d = Math.hypot(dx, dy) || 1, f = (d - L) * 0.04; p.vx += dx / d * f; p.vy += dy / d * f; q.vx -= dx / d * f; q.vy -= dy / d * f; });
    arr.forEach((p) => { p.vx += (W / 2 - p.x) * 0.004; p.vy += (H / 2 - p.y) * 0.004; if (p.fixed) { p.x = W / 2; p.y = H / 2; p.vx = p.vy = 0; return; } p.x += Math.max(-20, Math.min(20, p.vx)) ; p.y += Math.max(-20, Math.min(20, p.vy)); p.vx *= 0.55; p.vy *= 0.55; });
    void ids;
  }
  return P;
}
function graphSVG(nodes, edges, H, focusId) {
  const W = 760, P = layoutGraph(nodes, edges, W, H);
  const xs = [...P.values()].map((p) => p.x), ys = [...P.values()].map((p) => p.y), pad = 50;
  let minX = Math.min(...xs) - pad, minY = Math.min(...ys) - pad, vw = Math.max(...xs) - minX + pad, vh = Math.max(...ys) - minY + pad;
  if (vw < 520) { minX -= (520 - vw) / 2; vw = 520; } if (vh < H * 0.6) { minY -= (H * 0.6 - vh) / 2; vh = H * 0.6; } // 人少時不要放太大
  const name = (id) => Vault.get('clients', id)?.name || '未填姓名';
  const merged = new Map(); // 同兩個人之間的多種關係合成一條線
  edges.forEach((e) => { const k = [e.a, e.b].sort().join('|'); if (!merged.has(k)) merged.set(k, { ...e, extra: [] }); else merged.get(k).extra.push(e); });
  edges = [...merged.values()];
  const lines = edges.map((e) => { const p = P.get(e.a), q = P.get(e.b); if (!p || !q) return ''; const fam = FAMILY.includes(e.type); const lbl = e.type === 'parent' ? '親子' : e.type === 'spouse' ? '夫妻' : e.type === 'sibling' ? '手足' : e.type === 'relative' ? (e.note || '親戚') : e.type === 'friend' ? '朋友' : e.type === 'colleague' ? '同事' : '介紹';
    const lab = [lbl, ...e.extra.map((x) => ({ parent: '親子', spouse: '夫妻', sibling: '手足', relative: x.note || '親戚', friend: '朋友', colleague: '同事', referral: '介紹' }[x.type]))].join('・');
    return `<line x1="${p.x}" y1="${p.y}" x2="${q.x}" y2="${q.y}" class="ge ${fam ? 'fam' : e.type}"/><text x="${(p.x + q.x) / 2}" y="${(p.y + q.y) / 2 - 4}" class="gel">${esc(lab)}</text>`; }).join('');
  const dots = nodes.map((n) => { const p = P.get(n.id); const nm = name(n.id); return `<g class="gn${n.id === focusId ? ' focus' : ''}" data-gonode="${n.id}" tabindex="0" role="button" aria-label="${esc(nm)}"><circle cx="${p.x}" cy="${p.y}" r="${n.id === focusId ? 24 : 19}"/><text x="${p.x}" y="${p.y + 4}" class="gnt">${esc(nm.slice(-2))}</text><text x="${p.x}" y="${p.y + (n.id === focusId ? 40 : 35)}" class="gnl">${esc(nm)}</text></g>`; }).join('');
  return `<svg viewBox="${minX} ${minY} ${vw} ${vh}" class="graph" style="max-height:${H}px">${lines}${dots}</svg>`;
}
function drawEgo(x) {
  const box = $('egoGraph'); if (!box) return;
  const all = rels(), ids = new Set([x.id]);
  all.forEach((r) => { if (r.a === x.id) ids.add(r.b); if (r.b === x.id) ids.add(r.a); });
  const first = new Set(ids); all.forEach((r) => { if (first.has(r.a) && FAMILY.includes(r.type)) ids.add(r.b); if (first.has(r.b) && FAMILY.includes(r.type)) ids.add(r.a); }); // 家人的家人也帶進來
  const edges = all.filter((r) => ids.has(r.a) && ids.has(r.b));
  box.innerHTML = graphSVG([...ids].map((id) => ({ id, fixed: id === x.id })), edges, 300, x.id);
}
function openRelGraph() {
  const all = rels(), ids = new Set(); all.forEach((r) => { ids.add(r.a); ids.add(r.b); });
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>關係圖</h2><span class="sub"><span class="lg fam"></span>家人　<span class="lg friend"></span>朋友　<span class="lg colleague"></span>同事　<span class="lg referral"></span>介紹</span><button class="btn pri" id="rgClose">關閉</button></div>
   <div class="ovbody" style="justify-content:center">${ids.size ? `<div style="width:100%">${graphSVG([...ids].map((id) => ({ id })), all, Math.max(520, window.innerHeight - 140), S.csel)}</div>` : '<div class="empty">還沒有任何關係。到客戶頁按「＋ 新增關係」。</div>'}</div></div>`;
  $('rgClose').onclick = () => (ov.innerHTML = '');
  ov.querySelectorAll('[data-gonode]').forEach((g) => (g.onclick = () => { ov.innerHTML = ''; S.view = 'clients'; S.csel = g.dataset.gonode; S.ccat = '全部'; S.showDetail = true; S.showIds = false; App.render(); }));
}
function clientListHTML() {
  const q = S.q.trim();
  const list = clients().filter((x) => !q || [x.name, x.phone, x.line, x.note].join(' ').includes(q)).sort((a, b) => (a.name || '').localeCompare(b.name || '', 'zh-Hant'));
  return `<section class="col"><div class="colhead"><h1>客戶 <span style="display:flex;gap:6px;flex-wrap:wrap;justify-content:flex-end"><button class="btn" data-act="relgraph">關係圖</button><button class="btn" data-act="crmimportnew">從 CRM 帶入</button><button class="btn" data-act="newclient">＋ 新增</button></span></h1>
  <div class="mobsync">${syncHTML()}</div>
  <input class="search" id="q" placeholder="搜尋姓名、電話、備註" value="${esc(S.q)}" autocomplete="off"></div>
  <div class="list">${list.length ? list.map((x) => { const n = clientCases(x).length, open = clientCases(x).filter((c) => c.status !== '已結案').length; return `<button class="item${x.id === S.csel ? ' on' : ''}" data-csel="${x.id}"><span class="t"><span>${esc(x.name || '未填姓名')}</span>${open ? `<span class="pill p-wait">${open} 件進行中</span>` : ''}</span><span class="s">${n} 個案件 · 證件 ${(x.docs || []).length} 張</span></button>`; }).join('') : `<div class="empty">${clients().length ? '沒有符合的客戶。' : '還沒有客戶。按「＋ 新增」，或在案件裡填客戶名字就會自動建立。'}</div>`}</div></section>`;
}
function clientDetailHTML() {
  const x = curClient();
  if (!x) return '<div class="empty">從左邊選一位客戶，或按「＋ 新增」。</div>';
  const f = (k, label, extra = '') => `<label class="f">${label}<input id="cf_${k}" data-cf="${k}" value="${esc(x[k])}" autocomplete="off" ${extra}></label>`;
  const docs = x.docs || [], cs = clientCases(x);
  if (S.ccat !== '全部' && !cs.some((c) => c.cat === S.ccat)) S.ccat = '全部';
  return `<button class="back" data-act="back">‹ 客戶列表</button>
  <div class="dhead"><input class="title" id="cf_name" data-cf="name" value="${esc(x.name)}" placeholder="客戶姓名" aria-label="客戶姓名"></div>
  <div class="sec"><h2>基本資料 <button class="btn" data-act="crmimport" style="padding:4px 10px;font-size:13px">從 CRM 帶入</button></h2><div class="grid2">
   <label class="f">性別<select id="cf_gender" data-cf="gender">${['', '女', '男'].map((g) => `<option${g === (x.gender || '') ? ' selected' : ''}>${g}</option>`).join('')}</select></label>
   ${f('birthday', '生日', 'type="date"')}
   <label class="f"><span style="display:flex;justify-content:space-between">身分證字號<button class="linkbtn" data-reveal="cf_idNo">顯示</button></span><input id="cf_idNo" data-cf="idNo" class="secret" value="${esc(x.idNo)}" autocomplete="off" autocapitalize="characters" spellcheck="false"></label>
   ${f('phone', '手機', 'inputmode="tel"')}
   ${f('homeTel', '住家電話', 'inputmode="tel"')}
   ${f('workTel', '公司電話', 'inputmode="tel"')}
   ${f('line', 'LINE ID')}
   ${f('email', 'Email', 'inputmode="email"')}
   ${f('job', '職業')}
   ${f('source', '來源／介紹人')}</div>
   ${f('address', '地址')}
   ${x.billAddress || x.workAddress ? `<div class="grid2">${f('billAddress', '收費地址')}${f('workAddress', '公司地址')}</div>` : ''}
   <label class="f">備註<textarea id="cf_note" class="grow" data-cf="note" rows="3" placeholder="家庭狀況、保單重點、喜好…">${esc(x.note)}</textarea></label></div>
  ${disclosureHTML(x)}
  ${relsHTML(x)}
  <div class="sec"><h2>證件與文件 <button class="btn" data-act="toggleids" style="padding:4px 10px;font-size:13px">${S.showIds ? '隱藏證件' : '顯示證件'}</button>${x.docManual ? '<button class="linkbtn" data-docbydate="c">改回依日期排序</button>' : ''}</h2>
   <div class="docs${S.showIds ? '' : ' veiled'}">${docIdx(x).map((i) => docTile(docs[i], i, 'c', null)).join('')}
   <button class="adddoc" data-act="cscan">${ICON.scan}拍身分證、存摺<span style="font-size:11px">也可以拖曳圖片、PDF 進來</span></button><button class="adddoc" data-act="pasteimg">📋 貼上圖片</button><label class="adddoc">＋ 上傳 PDF 或圖片<input type="file" id="docUpC" accept="image/*,application/pdf,.pdf" multiple></label></div>
   ${docs.some((d) => !isPdf(d)) ? '<div class="actions"><button class="btn" data-act="cpdf">選頁做成 PDF／列印</button><button class="btn" data-act="cshare">匯出遮罩版</button></div>' : ''}</div>
  ${giftSectionHTML('client', x.id)}
  <div class="sec"><h2>案件 <button class="btn" data-act="ccase" style="padding:4px 10px;font-size:13px">＋ 新增${S.ccat !== '全部' ? esc(S.ccat) : '案件'}</button></h2>
   ${cs.length ? `<div class="chips">${['全部', ...CATS.filter((k) => cs.some((c) => c.cat === k))].map((k) => `<button class="chip${S.ccat === k ? ' on' : ''}" data-ccat="${k}">${k} <span class="cnt">${k === '全部' ? cs.length : cs.filter((c) => c.cat === k).length}</span></button>`).join('')}</div>` : ''}
   ${cs.length ? cs.filter((c) => S.ccat === '全部' || c.cat === S.ccat).map((c) => `<button class="item${itemCls(c.status)}" data-gocase="${c.id}"><span class="t"><span>${esc(c.title || '未命名')}</span><span class="pill ${pillCls(c.status)}">${c.status}</span></span>${casePeopleLine(c, x.id)}<span class="s">${fmtDay(caseDate(c))} · ${esc(caseSummary(c))}${c.next ? ' · 下一步：' + esc(c.next) : ''}</span></button>`).join('') : '<div class="sub">還沒有案件。</div>'}</div>
  ${(() => { const L = logs().filter((r) => (r.clientIds || []).includes(x.id)).sort(logSort); return `<div class="sec"><h2>紀錄 <button class="btn" data-lgnew="work" style="padding:4px 10px;font-size:13px">＋ 工作紀錄</button></h2>${L.length ? `<div class="lglist">${L.slice(0, 10).map(logCard).join('')}</div>` : '<div class="sub">還沒有連到這位客戶的紀錄</div>'}</div>`; })()}
  <div class="actions"><button class="btn pri savebtn" data-act="savenow">儲存</button><button class="btn danger" data-act="delclient">刪除客戶</button></div>`;
}
const isPdf = (d) => d.type === 'pdf';
function fillTpl(body, c) { return String(body || '').replace(/\{日期\}/g, fmtDay(localDay())).replace(/\{客戶\}/g, (c?.client || '').trim() || '{客戶}'); }
function caseTplHTML(c) {
  const sops = notes().filter((n) => n.kind === 'sop' && catsOf(n).includes(c.cat) && lineOk(n, lineOf(c)));
  const ts = notes().filter((n) => n.kind === 'tpl' && catsOf(n).includes(c.cat) && lineOk(n, lineOf(c)) && !sopsOf(n).some((id) => sops.some((x) => x.id === id))).sort((a, b) => TPLGROUPS.indexOf(a.group) - TPLGROUPS.indexOf(b.group));
  return `${sops.length ? `<div class="sec"><h2>「${esc(c.cat)}」SOP <button class="linkbtn" data-act="sopfor">管理 SOP</button></h2>${sops.map((n) => `<details class="tplrow sopcase"><summary><span class="tpltitle">${esc(n.title)}</span>${tagPills(n)}</summary><pre>${linkify(esc(n.body))}</pre>${nimgsHTML(n)}${sopTplsHTML(n, c)}</details>`).join('')}</div>` : ''}
  <div class="sec"><h2>「${esc(c.cat)}」範本 <button class="linkbtn" data-act="tplfor">${ts.length ? '管理範本' : '＋ 新增範本'}</button></h2>
   ${ts.length ? ts.map((n) => `<details class="tplrow"><summary>${chPills(n)}<span class="tpltitle">${esc(n.title)}</span><button class="btn" data-copy="${n.id}" data-forcase="1" style="padding:4px 10px;font-size:13px">複製</button></summary><pre>${esc(fillTpl(n.body, c))}</pre></details>`).join('') : `<div class="sub">還沒有和「${esc(c.cat)}」相關的 LINE、簡訊範本。</div>`}</div>`;
}
function docTile(d, i, p, folders) { // p：'' 案件、'c' 客戶
  const media = isPdf(d) ? `<div class="pdftile">PDF<small>${esc(d.name)}</small></div>` : `<canvas data-${p}thumb="${i}" width="240" height="320"></canvas>`;
  const mv = folders ? `<select class="mv" data-movedoc="${i}" aria-label="移到資料夾"><option value="">未分類</option>${folders.map((f) => `<option${f === d.folder ? ' selected' : ''}>${esc(f)}</option>`).join('')}</select>` : '';
  const dt = `<input type="date" class="ddate" data-${p}docdate="${i}" value="${esc(d.date || '')}" aria-label="文件日期">`;
  return `<div class="doc" data-di="${i}" data-dp="${p}">${media}${dt}${d.note ? `<div class="docnote" title="${esc(d.note)}">📝 ${esc(d.note)}</div>` : ''}<div class="bar"><button class="docname" data-${p}rename="${i}" title="改名">${esc(d.name)}${d.masks?.length ? ' · 已遮 ' + d.masks.length : ''}</button><span><button data-${p}view="${i}" hidden>看</button>${isPdf(d) ? `<button data-${p}pdfimg="${i}" title="轉成圖片頁之後就能標註、蓋章">轉成圖片頁</button>` : `<button data-${p}mask="${i}" title="標註、遮罩、裁切、調色">編輯</button>`}<button data-${p}deldoc="${i}" aria-label="刪除文件">刪</button></span></div>${mv}</div>`;
}
const STEPS = {
  新契約: ['建議書', 'keyman 再解說', '簽約', '送件', '文件補全', '核保通過', '簽收回條', '紙本保單'],
  建議書: ['建議書', 'keyman 再解說', '簽約'],
  理賠: ['收件', '送件', '補件通知', '補件完成', '給付'],
  保全: ['收件', '送件', '補件', '完成'],
  產險: ['報價', '投保', '送件', '保單'],
};
const DEFAULT_STEPS = ['聯絡', '送件', '補件', '完成'];
function getSteps(cat) { const m = Vault.get('settings', 'steps')?.map || {}; return m[cat] || STEPS[cat] || DEFAULT_STEPS; }
function setSteps(cat, arr) { const st = Vault.get('settings', 'steps') || { id: 'steps', map: {} }; st.map = { ...(st.map || {}), [cat]: arr }; Vault.put('settings', st); }
function openStepEditor(cat) {
  const arr = getSteps(cat);
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>「${esc(cat)}」的常用步驟</h2><button class="btn" id="stCancel">取消</button><button class="btn pri" id="stSave">儲存</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:560px;margin:0 auto;width:100%">
   <div class="note">一行一個步驟，照你想要的順序排。不常用的不用放，記錄時按「＋ 其他」打字就好。</div>
   <label class="f">常用步驟<textarea id="stText" rows="12">${esc(arr.join('\n'))}</textarea></label>
   <div class="actions"><button class="btn" id="stReset">恢復預設</button></div></div></div>`;
  $('stCancel').onclick = () => (ov.innerHTML = '');
  $('stReset').onclick = () => { $('stText').value = (STEPS[cat] || DEFAULT_STEPS).join('\n'); };
  $('stSave').onclick = () => { const list = [...new Set($('stText').value.split('\n').map((x) => x.trim()).filter(Boolean))]; setSteps(cat, list); ov.innerHTML = ''; App.render(); toast('常用步驟已更新'); };
  setTimeout(() => $('stText')?.focus(), 50);
}
function fitNote(el) { if (el.dataset.manual) return; const sc = el.closest('.ovbody, .detail, main') || document.scrollingElement, top = sc.scrollTop, wy = scrollY; el.style.height = 'auto'; el.style.height = el.scrollHeight + 2 + 'px'; if (sc.scrollTop !== top) sc.scrollTop = top; if (scrollY !== wy) scrollTo(scrollX, wy); } // 量高度時畫面會暫時變短、捲動位置被歸零，量完把位置還原，才不會跳回最上面
function fitNotes() { document.querySelectorAll('textarea.tlnote, textarea.grow').forEach(fitNote); }
const tlSorted = (c) => (c.timeline || []).slice().sort((a, b) => (b.date || '').localeCompare(a.date || '') || (b.at || '').localeCompare(a.at || ''));
const latestStep = (c) => tlSorted(c)[0];
function timelineHTML(c) {
  const tl = tlSorted(c), done = new Set(tl.map((e) => e.title)), steps = getSteps(c.cat);
  return `<div class="sec"><h2>進度 <span class="sub">${tl.length ? tl.length + ' 筆，新的在上面' : '每個時間點記一筆'}</span></h2>
   <div class="tags">${steps.map((x) => `<button class="tag${done.has(x) ? ' did' : ''}" data-addstep="${esc(x)}">${done.has(x) ? '✓' : '＋'} ${esc(x)}</button>`).join('')}<button class="tag" data-addstep="">＋ 其他</button><button class="tag tagedit" data-act="editsteps">⚙ 編輯常用步驟</button></div>
   ${tl.length ? `<div class="tl">${tl.map((e) => `<div class="tli"><span class="tldot"></span><div class="tlrow"><input type="date" class="tldate" data-tldate="${e.id}" value="${esc(e.date)}" aria-label="日期"><input class="tltitle" data-tltitle="${e.id}" id="tlt_${e.id}" value="${esc(e.title)}" placeholder="做了什麼" aria-label="項目">${e.title && !steps.includes(e.title) ? `<button class="linkbtn" data-favstep="${esc(e.title)}" style="flex:none">＋ 常用</button>` : ''}<button class="tldel" data-tldel="${e.id}" aria-label="刪除這筆">✕</button></div><textarea class="tlnote" data-tlnote="${e.id}" id="tln_${e.id}" rows="1" placeholder="備註（可不填，Enter 換行）" aria-label="備註">${esc(e.note)}</textarea></div>`).join('')}</div>` : ''}</div>`;
}
function linksHTML(c) {
  const linked = (c.links || []).map((id) => Vault.get('cases', id)).filter(Boolean).sort(byDate);
  return `<div class="sec"><h2>相關案件 <button class="btn" data-act="linkcase" style="padding:4px 10px;font-size:13px">＋ 連結案件</button></h2>
   ${linked.length ? linked.map((x) => `<div class="linkrow"><button class="item" data-gocase="${x.id}"><span class="t"><span>${esc(x.client || '未填客戶')} · ${esc(x.title || '未命名')}</span><span class="pill ${pillCls(x.status)}">${x.status}</span></span><span class="s">${fmtDay(caseDate(x))} · ${esc(caseSummary(x))}</span></button><button class="linkbtn" data-unlink="${x.id}">取消連結</button></div>`).join('') : '<div class="sub">隔很久的同一件事，可以拆成新案件再連起來，例如去年的建議書和今年的新契約。</div>'}</div>`;
}
function openLinkPicker(c) {
  const draw = (q = '') => {
    const pool = cases().filter((x) => x.id !== c.id && !(c.links || []).includes(x.id) && (!q || [x.client, x.title, x.notes].join(' ').includes(q)))
      .sort((a, b) => ((b.clientId && b.clientId === c.clientId) - (a.clientId && a.clientId === c.clientId)) || byDate(a, b));
    $('lkList').innerHTML = pool.length ? pool.slice(0, 60).map((x) => `<button class="item" data-pick="${x.id}"><span class="t"><span>${esc(x.client || '未填客戶')} · ${esc(x.title || '未命名')}</span>${x.clientId && x.clientId === c.clientId ? '<span class="pill p-go">同一位客戶</span>' : ''}</span><span class="s">${fmtDay(caseDate(x))} · ${esc(caseSummary(x))}</span></button>`).join('') : '<div class="empty">沒有其他案件可以連結。</div>';
    $('lkList').querySelectorAll('[data-pick]').forEach((b) => (b.onclick = () => {
      const o = Vault.get('cases', b.dataset.pick);
      c.links = [...new Set([...(c.links || []), o.id])]; o.links = [...new Set([...(o.links || []), c.id])];
      saveCase(o); saveCase(c); ov.innerHTML = ''; App.render(); toast('已連結');
    }));
  };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>連結案件</h2><button class="btn pri" id="lkClose">關閉</button></div><div class="ovbody" style="flex-direction:column;max-width:640px;margin:0 auto;width:100%"><input class="search" id="lkQ" placeholder="搜尋客戶、案件名稱" autocomplete="off"><div class="list" id="lkList" style="padding:0"></div></div></div>`;
  $('lkClose').onclick = () => (ov.innerHTML = '');
  $('lkQ').oninput = (e) => draw(e.target.value.trim());
  draw();
}
// 文件顯示順序：手動排過就照陣列順序，否則新到舊
function docIdx(rec) { const docs = rec?.docs || []; const ix = docs.map((_, i) => i); return rec?.docManual ? ix : ix.sort((a, b) => (docs[b].date || '').localeCompare(docs[a].date || '')); }
function curFolder(c) { return (c?.folders || []).includes(S.folder) ? S.folder : ''; }
function caseDocsHTML(c) {
  const folders = c.folders || [];
  if (!['全部', '未分類', ...folders].includes(S.folder)) S.folder = '全部';
  const cnt = (f) => c.docs.filter((d) => (f === '全部' ? true : f === '未分類' ? !d.folder : d.folder === f)).length;
  const shown = docIdx(c).map((i) => [c.docs[i], i]).filter(([d]) => S.folder === '全部' || (S.folder === '未分類' ? !d.folder : d.folder === S.folder));
  const hasImg = c.docs.some((d) => !isPdf(d));
  return `<div class="sec"><h2>文件 <span class="sub">原圖永遠保留，遮罩可以隨時改${c.docs.length > 1 ? '・按住文件拖曳可排順序' + (folders.length ? '、拖到上面資料夾' : '') : ''}</span>${c.docManual ? '<button class="linkbtn" data-docbydate="">改回依日期排序</button>' : ''}</h2>
   <div class="chips">${['全部', ...(folders.length ? ['未分類'] : []), ...folders].map((f) => `<button class="chip${S.folder === f ? ' on' : ''}" data-folder="${esc(f)}">${esc(f)} <span class="cnt">${cnt(f)}</span></button>`).join('')}<button class="chip" data-act="newfolder">＋ 資料夾</button></div>
   ${folders.includes(S.folder) ? `<div class="actions"><button class="linkbtn" data-act="renfolder">重新命名資料夾</button><button class="linkbtn" data-act="delfolder">刪除資料夾</button><span class="sub">新加的文件會放進「${esc(S.folder)}」</span></div>` : ''}
   <div class="docs">${shown.map(([d, i]) => docTile(d, i, '', folders.length ? folders : null)).join('')}
   <button class="adddoc" data-act="scan">${ICON.scan}拍照／掃描<span style="font-size:11px">也可以拖曳圖片、PDF 進來</span></button>
   <button class="adddoc" data-act="pasteimg">📋 貼上圖片<span style="font-size:11px">電腦可直接按 Ctrl+V</span></button>
   <label class="adddoc">＋ 上傳 PDF 或圖片<input type="file" id="docUp" accept="image/*,application/pdf,.pdf" multiple></label></div>
   ${hasImg ? `<div class="actions"><button class="btn" data-act="pdf">選頁做成 PDF／列印</button><button class="btn" data-act="share">匯出分享版</button>${c.isRef ? `<button class="btn" data-act="pickref">選理賠參考要放的文件（已選 ${refDocs(c).length} 張）</button>` : ''}</div>` : ''}</div>`;
}
async function addPdfs(rec, coll, files, folder) {
  let n = 0;
  for (const f of files) {
    if (f.size > 60 * 1024 * 1024) { toast(`「${f.name}」超過 60MB，太大了`); continue; }
    const fileId = await Files.add(new Blob([await f.arrayBuffer()], { type: 'application/pdf' }), f.name);
    rec.docs = rec.docs || []; rec.docs.push({ id: uid(), name: f.name.replace(/\.pdf$/i, ''), fileId, masks: [], type: 'pdf', folder: folder || '', date: localDay() }); n++;
  }
  if (n) { Vault.put(coll, rec); App.render(); toast(`已加入 ${n} 個 PDF`); }
}
function refCases() { return cases().filter((c) => c.isRef && (!S.refLine || lineOf(c) === S.refLine) && (S.refItem === '全部' || c.items.includes(S.refItem)) && (S.refCause === '全部' || c.causeType === S.refCause) && (!S.refDet || c.causeDetail === S.refDet)).sort(byDate); }
const refTitle = (c) => c.diag || c.causeDetail || c.causeType || '未分類';
function refListHTML() {
  const list = refCases(); const used = [...new Set(cases().filter((c) => c.isRef && (!S.refLine || lineOf(c) === S.refLine)).flatMap((c) => c.items))];
  return `<section class="col"><div class="colhead"><h1>理賠參考</h1>
  <div class="chips">${['全部', ...LINES].map((x) => `<button class="chip${(S.refLine || '全部') === x ? ' on' : ''}" data-rline="${x}">${x}</button>`).join('')}</div>
  <div class="sub">險種</div><div class="chips">${['全部', ...used].map((x) => `<button class="chip${S.refItem === x ? ' on' : ''}" data-ritem="${x}">${x}</button>`).join('')}</div>
  <div class="sub">原因</div><div class="chips">${['全部', ...Object.keys(CAUSE)].map((x) => `<button class="chip${S.refCause === x ? ' on' : ''}" data-rcause="${x}">${x}</button>`).join('')}</div>
  ${S.refCause !== '全部' ? (() => { const used = [...new Set(cases().filter((c) => c.isRef && c.causeType === S.refCause && c.causeDetail).map((c) => c.causeDetail))]; return used.length ? `<div class="chips subchips">${used.map((x) => `<button class="chip${S.refDet === x ? ' on' : ''}" data-rdet="${esc(x)}">${esc(x)}</button>`).join('')}</div>` : ''; })() : ''}</div>
  <div class="list">${list.length ? list.map((c) => `<button class="item${c.id === S.refSel ? ' on' : ''}" data-rsel="${c.id}"><span class="t"><span>${esc(refTitle(c))}</span></span><span class="s">${esc(c.items.join('、') || '未選險種')} · ${esc(c.causeType)}${c.causeDetail ? '›' + esc(c.causeDetail) : ''}</span></button>`).join('') : '<div class="empty">還沒有理賠參考。在理賠案件裡按「做成理賠參考」就會出現在這裡。</div>'}</div></section>`;
}
// 理賠參考要放哪些文件：可以選資料夾；沒選過的話，有「理賠」字樣的資料夾就只放那些，否則全部
function refFolderSel(c) { if (c.refFolders === 'all') return null; if (c.refFolders) return c.refFolders; const fs = (c.folders || []).filter((f) => f.includes('理賠') && c.docs.some((d) => d.folder === f)); return fs.length ? fs : null; }
const dkey = (d) => d.id || d.fileId;
const refDocs = (c) => { const sel = refFolderSel(c), pick = c.refDocIds; return c.docs.map((d, i) => [d, i]).filter(([d]) => !isPdf(d) && (pick ? pick.includes(dkey(d)) : !sel || sel.includes(d.folder || ''))); };
function refDetailHTML() {
  const c = cases().find((x) => x.id === S.refSel && x.isRef);
  if (!c) return '<div class="empty">選一則理賠參考。這裡不會顯示客戶姓名。</div>';
  const cost = +c.cost || 0, ratio = +c.ratio || 0, auto = cost && ratio ? Math.round(cost * ratio / 100) : 0;
  return `<button class="back" data-act="back">‹ 理賠參考</button>
  <div class="dhead"><h1 style="margin:0;font-size:20px">${esc(refTitle(c))}</h1></div>
  <div class="sec"><h2>分類</h2><div class="reftop">${c.items.map((x) => `<span class="pill p-go">${esc(x)}</span>`).join('')}${c.causeType ? `<span class="pill p-wait">${esc(c.causeType)}${c.causeDetail ? ' › ' + esc(c.causeDetail) : ''}</span>` : ''}</div></div>
  ${cost ? `<div class="sec"><h2>理賠金額</h2><div class="calcline">花費 ${cost.toLocaleString()} × ${ratio || '—'}% = ${auto ? auto.toLocaleString() : '—'}${c.payout ? `　實際理賠 ${(+c.payout).toLocaleString()}` : ''}</div></div>` : ''}
  ${c.docs.some((d) => !isPdf(d)) ? (() => { const rd = refDocs(c), on = new Set(rd.map(([d]) => dkey(d))), all = c.docs.map((d, i) => [d, i]).filter(([d]) => !isPdf(d));
   if (!S.refPick) return `<div class="sec"><h2>文件（遮罩版）<span class="sub">${rd.length} 張・點圖片可以放大、左右滑</span><button class="linkbtn" data-act="refpickmode">選擇要放的文件</button></h2>
     <div class="docs">${rd.map(([d, i], k) => `<div class="doc refview" data-refview="${k}"><canvas data-rthumb="${i}" width="240" height="320"></canvas>${d.note ? `<div class="docnote">${esc(d.note)}</div>` : ''}</div>`).join('') || '<div class="sub">還沒有選文件，按右上「選擇要放的文件」。</div>'}</div>${rd.length ? '<div class="actions"><button class="btn pri" data-act="rshare">匯出分享版</button></div>' : ''}</div>`;
   return `<div class="sec"><h2>選擇要放的文件<span class="sub">選了 ${on.size} / ${all.length} 張</span><button class="btn pri" data-act="refpickmode" style="padding:4px 12px;font-size:13px">完成</button></h2>
   <div class="actions" style="margin:0 0 8px"><span class="sub">點文件選或取消</span><button class="linkbtn" data-refpick="all">全選</button><button class="linkbtn" data-refpick="none">全不選</button>${(c.folders || []).some((f) => f.includes('理賠')) ? '<button class="linkbtn" data-refpick="claim">只選理賠資料夾</button>' : ''}</div>
   <div class="docs">${all.map(([d, i]) => `<div class="doc refpick${on.has(dkey(d)) ? ' on' : ''}" data-refdoc="${esc(dkey(d))}"><canvas data-rthumb="${i}" width="240" height="320"></canvas><span class="sdcheck">✓</span>${d.note ? `<div class="docnote">${esc(d.note)}</div>` : ''}</div>`).join('')}</div></div>`; })() : ''}
  <div class="note">這頁只顯示分類、計算和遮罩後的文件，不顯示客戶姓名。要修改內容請回到「案件」。</div>
  <div class="actions"><button class="btn" data-act="gocase">打開原案件</button></div>`;
}
function sopMatch(n) {
  const ks = catsOf(n); if (!lineOk(n, S.nline)) return false;
  if (S.sg === '通用') { if (ks.length) return false; } else if (S.sg !== '全部') { const g = GROUPS.find((x) => x.name === S.sg); if (!g || !ks.some((k) => g.cats.includes(k))) return false; if (S.sc !== '全部' && !ks.includes(S.sc)) return false; }
  if (S.sk && !kindsOf(n).includes(S.sk)) return false;
  if (S.spk && !(n.pkinds || []).includes(S.spk)) return false;
  if (S.smk && !(n.mkinds || []).includes(S.smk)) return false;
  if (S.st && !toolsOf(n).includes(S.st)) return false;
  return true;
}
const tagPills = (n) => [...kindsOf(n), ...(n.pkinds || []), ...(n.mkinds || []), ...toolsOf(n)].map((t) => `<span class="tagpill">${esc(t)}</span>`).join('');
function sopTplsHTML(sop, c) { // 掛在這個 SOP 底下、要傳給客戶的範本
  const ts = notes().filter((t) => t.kind === 'tpl' && sopsOf(t).includes(sop.id));
  return `<div class="soptpls">${ts.map((t) => `<details class="tplrow"><summary>${chPills(t)}<span class="tpltitle">${esc(t.title)}</span><button class="btn" data-copy="${t.id}"${c ? ' data-forcase="1"' : ''} style="padding:4px 10px;font-size:13px">複製</button></summary><pre>${esc(fillTpl(t.body, c))}</pre></details>`).join('')}<button class="linkbtn" data-newtplfor="${sop.id}">＋ 給客戶的範本</button></div>`;
}
// 核保重點（草稿）：只在工作手冊，不放公開網站。來源：115 年下半年營業單位早會核保交流簡報
const UW_DEPT_NOTE = '點人體圖的部位，下面只留那個系統';
const UW_DEPT = [ // 科別｜簡報列為承保機率低的病｜病的性質｜常聽到的治療、用藥｜身體系統
  ['腫瘤科・血液科', '癌症、白血病（血癌）、淋巴瘤、多發性骨髓瘤', '腫瘤', '化療、放療、標靶、定期追蹤', '各器官；血液、淋巴'],
  ['風濕免疫科', '類風濕性關節炎、紅斑性狼瘡、風濕病（含風濕熱）、僵直性脊椎炎、膠原症', '自體免疫', '類固醇、免疫抑制劑、生物製劑、定期抽血', '免疫；骨骼肌肉'],
  ['腎臟科', '腎功能異常、慢性腎臟病第 3～4 期、末期腎衰竭（尿毒症）、慢性腎絲球腎炎、腎病症候群、蛋白尿', '器官慢性受損', '洗腎、驗尿驗血追蹤、控制血壓', '泌尿'],
  ['腸胃科・肝膽科', '發炎性腸疾病（克隆氏症、潰瘍性結腸炎）、大腸腺瘤性瘜肉、胰臟炎、幽門螺旋桿菌／慢性萎縮性胃炎、原發性硬化性膽管炎', '長期發炎；瘜肉屬癌前病變', '大腸鏡、胃鏡、長期吃藥', '消化'],
  ['血液科（非腫瘤）', '地中海型貧血（血紅蛋白 H 病、庫利氏貧血）、再生不良性貧血', '先天遺傳；造血異常', '輸血、定期抽血', '循環（血液）'],
  ['皮膚科', '乾癬、壞疽性膿皮症', '自體免疫', '生物製劑、類固醇', '皮膚；免疫'],
  ['神經科', '多發性硬化症', '自體免疫', '免疫調節藥物、核磁共振追蹤', '神經'],
  ['胸腔科', '慢性阻塞性肺病', '器官慢性受損', '吸入劑、氧氣', '呼吸']];
const UW_BODY = [ // 人體圖：系統｜科別｜位置(x,y)｜說明
  ['神經', '神經科', 100, 28, '腦、脊髓'], ['呼吸', '胸腔科', 72, 108, '肺'], ['循環', '血液科', 118, 112, '心臟、血液'], ['消化', '腸胃科', 100, 160, '胃、腸、肝、膽、胰'],
  ['泌尿', '腎臟科', 132, 170, '腎'], ['免疫', '風濕免疫科', 62, 150, '淋巴、免疫'], ['骨骼', '風濕免疫科', 70, 245, '關節、脊椎'], ['皮膚', '皮膚科', 150, 235, '皮膚'], ['各器官', '腫瘤科', 100, 205, '癌症哪裡都可能']];
function uwFilter(q) { document.querySelectorAll('.uwtab tr').forEach((tr, i) => { if (i) tr.style.display = !q || tr.textContent.includes(q) ? '' : 'none'; }); document.querySelectorAll('[data-uwsys]').forEach((g) => g.classList.toggle('on', !!q && g.dataset.uwsys === q)); }
function uwBodySVG() { // 人體圖：器官本身可以點，右邊有標籤線
  const M = (x) => 240 - x, arm = (f) => `M${f(66)} 100 Q${f(50)} 104 ${f(48)} 126 L${f(38)} 232 Q${f(36)} 256 ${f(42)} 292 Q${f(47)} 302 ${f(55)} 297 Q${f(57)} 272 ${f(59)} 238 L${f(74)} 142 Z`;
  const leg = (f) => `M${f(80)} 262 L${f(119)} 262 L${f(114)} 420 Q${f(112)} 434 ${f(100)} 434 L${f(92)} 434 Q${f(84)} 432 ${f(86)} 420 L${f(78)} 300 Z`;
  const id = (x) => x;
  const org = (sys, inner) => `<g class="uwo" data-uwsys="${sys}" tabindex="0">${inner}</g>`;
  const LAB = [['神經', 120, 34, 34], ['免疫', 131, 82, 76], ['呼吸', 143, 126, 118], ['循環', 127, 146, 152], ['消化', 141, 188, 186], ['泌尿', 147, 216, 220], ['皮膚', 194, 236, 254], ['骨骼', 140, 346, 346]];
  return `<svg class="uwbody" viewBox="0 0 300 445" role="img" aria-label="人體圖">
   <defs><linearGradient id="uwSkin" x1="0" x2="1"><stop offset="0" stop-color="#f4ece0"/><stop offset=".5" stop-color="#faf5ee"/><stop offset="1" stop-color="#f0e6d6"/></linearGradient></defs>
   <g class="uwfig" fill="url(#uwSkin)"><ellipse cx="120" cy="46" rx="25" ry="30"/><rect x="108" y="68" width="24" height="24" rx="8"/>
    <path d="M70 96 Q120 82 170 96 Q183 101 180 122 L172 222 Q170 250 163 272 L77 272 Q70 250 68 222 L60 122 Q57 101 70 96 Z"/><path d="${arm(id)}"/><path d="${arm(M)}"/><path d="${leg(id)}"/><path d="${leg(M)}"/></g>
   ${org('神經', '<path d="M100 38 Q102 18 120 17 Q138 18 140 38 Q140 52 120 54 Q100 52 100 38Z" class="o-brain"/><path d="M120 54 L120 250" class="o-spine"/>')}
   ${org('呼吸', '<path d="M116 106 Q100 104 94 124 Q90 150 96 170 Q108 176 116 166 Z" class="o-lung"/><path d="M124 106 Q140 104 146 124 Q150 150 144 170 Q132 176 124 166 Z" class="o-lung"/>')}
   ${org('循環', '<path d="M127 158 Q112 148 113 138 Q114 130 121 131 Q125 132 127 136 Q129 132 133 131 Q140 130 141 138 Q141 148 127 158Z" class="o-heart"/>')}
   ${org('消化', '<path d="M88 176 Q110 168 128 176 Q126 194 104 196 Q90 194 88 176Z" class="o-liver"/><path d="M132 176 Q150 172 152 186 Q150 202 134 200 Q128 192 132 176Z" class="o-stomach"/><rect x="98" y="202" width="44" height="42" rx="14" class="o-gut"/><path d="M106 212 q6 -6 12 0 t12 0 M106 224 q6 -6 12 0 t12 0 M106 236 q6 -6 12 0 t12 0" class="o-gutl"/>')}
   ${org('泌尿', '<path d="M90 206 q-8 8 0 20 q6 4 8 -4 q-2 -6 2 -10 q-2 -8 -10 -6z" class="o-kidney"/><path d="M150 206 q8 8 0 20 q-6 4 -8 -4 q2 -6 -2 -10 q2 -8 10 -6z" class="o-kidney"/><ellipse cx="120" cy="256" rx="10" ry="8" class="o-bladder"/>')}
   ${org('免疫', [[110, 82], [131, 82], [78, 112], [162, 112], [100, 266], [140, 266]].map(([x, y]) => `<circle cx="${x}" cy="${y}" r="4" class="o-lymph"/>`).join(''))}
   ${org('皮膚', '<rect x="184" y="214" width="16" height="44" rx="7" class="o-skin" transform="rotate(-6 192 236)"/>')}
   ${org('骨骼', '<circle cx="100" cy="346" r="8" class="o-joint"/><circle cx="140" cy="346" r="8" class="o-joint"/><circle cx="72" cy="100" r="6" class="o-joint"/><circle cx="168" cy="100" r="6" class="o-joint"/>')}
   ${LAB.map(([sys, x, y, ly]) => `<g class="uwlab" data-uwsys="${sys}"><path d="M${x} ${y} L206 ${ly} L214 ${ly}"/><circle cx="${x}" cy="${y}" r="2"/><text x="218" y="${ly + 4}">${sys}</text></g>`).join('')}
  </svg>
  <div class="uwlegend">${UW_BODY.map(([sys, dept, , , note]) => `<button class="uwlg" data-uwsys="${sys}"><b>${sys}</b> ${esc(note)}<span class="sub">　${esc(dept)}</span></button>`).join('')}<button class="uwlg" data-uwsys="">全部</button></div>`;
}
/* ================= 練習：題庫測驗（照 Vocal 的版面，米白） =================
   題目不寫在程式裡（程式在公開的 GitHub）：題庫由「匯入題庫」選檔案進來，跟客戶資料一樣加密存在工作手冊。
   商品清單（左邊險種分類、上面排序）→ 點商品 → 題型一列一列（多的每 5 題一小組）；最上面的卷是「練習目的」 */
const QZ_TYPES = ['規格', '核保', '賣點', '疾病介紹', '投保文件', '客戶會問', '契約規定', '保費折減', '給付', '分級定義', '算錢', '理賠手續', '未分類'];
const QZ_COLS = [['投保前', '見客戶前練'], ['保單有效期間', '服務件前練'], ['出險理賠', '客戶要理賠時練']]; // 像 Vocal 一首歌分三欄：照客戶的時間線往右走
const QZ_TCOL = { 規格: 0, 核保: 0, 賣點: 0, 疾病介紹: 0, 投保文件: 0, 客戶會問: 0, 契約規定: 1, 保費折減: 1, 給付: 2, 分級定義: 2, 算錢: 2, 理賠手續: 2, 未分類: 0 };
const QZ_BANDS = [['top', '頂層', '長照・失能', '#7A5BA6'], ['mid', '中層', '重疾・癌症', '#C0662B'], ['low', '底層', '醫療・意外', '#3E7CB1'], ['life', '壽險', '身故・傳承', '#2F7D5B'], ['save', '儲蓄壽險', '還本・傳承', '#8A6A3A'], ['inv', '投資型', '變額壽險・年金', '#9A4F7A'], ['pc', '產險・團險', '車・家・旅遊・寵物・開店・員工團保', '#3F7F8C'], ['none', '未分類', '按 ✎ 選金三角層', '#8A8A8A']]; // 國泰保障金三角，由上往下：頂層、中層、底層；旁邊壽險、儲蓄壽險、投資型
const QZ_SUB = [['長照', 'top', '長照'], ['特定疾病', 'top', '特定疾病'], ['重疾', 'mid', '重大傷病'], ['癌症', 'mid', '癌症'], ['日額手術', 'low', '日額・手術'], ['意外', 'low', '意外'], ['實支', 'low', '實支實付'], ['壽險', 'life', '壽險'], ['儲蓄', 'save', '儲蓄壽險'], ['鑫超樂享', 'inv', '鑫超樂享人生'], ['月月享溢', 'inv', '月月享溢'], ['月月泰富', 'inv', '月月泰富'], ['新溢起愛', 'inv', '新溢起愛'], ['變額壽險', 'inv', '變額壽險'], ['變額萬能', 'inv', '變額萬能壽險'], ['變額年金', 'inv', '變額年金'], ['投資型', 'inv', '投資型'], ['車險', 'pc', '車險'], ['住宅', 'pc', '住宅'], ['旅遊', 'pc', '旅遊'], ['寵物', 'pc', '寵物'], ['商業', 'pc', '開店・商業'], ['團險', 'pc', '團險'], ['產險', 'pc', '其他產險']]; // 底層由左到右：日額、意外、實支;
const QZ_ALIAS = { 防癌: '癌症', 醫療: '實支', 重大傷病: '重疾', 失能: '長照', 儲蓄壽險: '儲蓄', 投資: '投資型', 汽車: '車險', 機車: '車險', 住火: '住宅', 火險: '住宅', 旅綜: '旅遊', 旅平: '旅遊', 寵物險: '寵物', 開店: '商業' };
const QZ_SERIES = ['鑫超樂享', '月月享溢', '月月泰富', '新溢起愛']; // 投資型照商品名稱開頭分系列，系列裡再分變額壽險／變額年金
const qzShort = (n) => String(n || '').replace(/^(鑫超樂享人生|月月享溢|月月泰富)(外幣)?變額/, '$2') || n; // 系列裡只寫「壽險」「年金」 // 系列裡的小卡只寫後半（變額壽險、外幣變額年金…）
const qzKinds = (L2, tile, pair) => { // 系列裡分變額壽險／年金；台幣、外幣同名的兩張併成一張卡兩顆按鈕（省空間）
  const k = (x) => (/年金/.test(x[1].name) ? '年金' : '壽險'), ser = L2.some(([, x]) => QZ_SERIES.includes(x.cat));
  const row = (a) => { const out = [], used = new Set(); a.forEach((x) => { if (used.has(x[0])) return; const y = pair && a.find((z) => z !== x && !used.has(z[0]) && (z[1].name === x[1].name.replace('外幣', '') || x[1].name === z[1].name.replace('外幣', ''))); if (y) { const [tw, fx] = /外幣/.test(x[1].name) ? [y, x] : [x, y]; used.add(x[0]); used.add(y[0]); out.push(pair(tw, fx)); } else { used.add(x[0]); out.push(tile(x)); } }); return `<div class="qztiles">${out.join('')}</div>`; };
  const g = ['壽險', '年金'].map((n) => [n, L2.filter((x) => k(x) === n)]).filter(([, a]) => a.length);
  return ser ? row(g.flatMap(([, a]) => a)) : `<div class="qztiles">${L2.map(tile).join('')}</div>`; }; // 卡片名稱本身就寫變額壽險／變額年金，不另外分列
const QZ_CATALOG = [ // 商品目錄（公開的商品名稱和代號；題目另外匯入）：[代號, 名稱, 金三角分類, 期間]
  ['B94', '新真大心PLUS', '日額手術', '一年期'], ['DCC', '樂心安', '日額手術', '定期'],
  ['XB7', '超全方位傷害', '意外', '一年期'], ['XJ2', '新金骨力', '意外', '一年期'], ['GI2', '樂享平安', '意外', '定期'],
  ['CV4', '新實全心意PLUS', '實支', '一年期'], ['WV4', '超實在', '實支', '一年期'], ['FG3', '倍愛醫靠 A 型', '實支', '定期'], ['FG4', '倍愛醫靠 B 型', '實支', '定期'], ['FPAFPC', '點實成金', '實支', '終身'],
  ['ZCO', '新鍾心滿福', '重疾', '定期'], ['SC2', '樂鍾心', '重疾', '定期'], ['DQ1', 'IN康愛', '癌症', '定期'], ['FMC', '好康愛', '癌症', '定期'], ['MFB', '豪康愛', '癌症', '定期'], ['DPC', '醫護康愛', '癌症', '定期'], ['DQB', '樂康愛', '癌症', '定期'],
  ['VSC', '安心守護 A 型', '長照', '終身'], ['VSD', '安心守護 B 型', '長照', '終身'], ['LCC', '樂齡守護', '長照', '定期'], ['LDALDB', '睛智守護', '特定疾病', '定期'],
  ['CCA', '繽利101', '儲蓄', '終身'], ['WZC', '豪美利101', '儲蓄', '終身'], ['WWBWWC', '美愛康泰', '儲蓄', '終身'], ['WCJ', '美智守護', '儲蓄', '終身'], ['WCG', '美利甘心', '儲蓄', '終身'], ['WD1', '美滿雙寶', '儲蓄', '終身'], ['WE1', '滿福寶', '儲蓄', '終身'],
  ['ID6', '鑫超樂享人生變額壽險', '鑫超樂享', '終身'], ['LX4', '鑫超樂享人生外幣變額壽險', '鑫超樂享', '終身'], ['GU6', '鑫超樂享人生變額年金', '鑫超樂享', ''], ['ICA', '鑫超樂享人生外幣變額年金', '鑫超樂享', ''], ['EQA', '月月享溢變額壽險', '月月享溢', '終身'], ['EQB', '月月享溢變額年金', '月月享溢', ''], ['FQA', '月月泰富變額壽險', '月月泰富', '終身'], ['FQB', '月月泰富變額年金', '月月泰富', ''], ['FBC', '新溢起愛變額萬能壽險', '新溢起愛', '終身'],
  ['強制險', '汽機車強制險', '車險', '一年期'], ['任意險', '汽車任意險', '車險', '一年期'], ['泰安心', '住家綜合保險', '住宅', '一年期'], ['住火', '住宅火災地震險', '住宅', '一年期'], ['旅綜', '旅遊綜合保險', '旅遊', ''], ['寵物險', '寵物保險', '寵物', '一年期'], ['頭家壓箱保', '開店火災＋公共意外', '商業', '一年期'], ['團險', '員工團體保險', '團險', '一年期']];
// 產險：國泰產險，代號用常用簡稱（產險沒有壽險那種商品代號）
// 樂順心（DTF／DTG）已停售、IN享愛（DX4）2026-10-26 停售，不放；銀行保代專屬、網路投保專屬的投資型不能賣，不放
function qzSets() { // 目錄商品＋匯入的題庫合在一起；題庫裡有填的名稱、分類會蓋過目錄
  const B = qzBank(), out = [], seen = new Set();
  QZ_CATALOG.forEach(([code, name, cat, term]) => { const b = B.sets[code] || {}; seen.add(code); out.push([code, { ...b, name: b.name || name, cat: b.cat && !(QZ_SERIES.includes(cat) && /^(變額|投資型)/.test(b.cat)) ? b.cat : cat, term: b.term || term, qs: b.qs || [] }]); });
  Object.entries(B.sets).forEach(([code, b]) => { if (!seen.has(code)) out.push([code, { ...b, qs: b.qs || [] }]); });
  return out;
}
function qzLayer(s) { const k = QZ_ALIAS[s?.cat] || s?.cat, x = QZ_SUB.find((y) => y[0] === k), b = x ? x[1] : 'none', B2 = QZ_BANDS.find((y) => y[0] === b); return { k: x ? k : '', b, n: x ? (B2[1] + '・' + x[2]) : '未分類', sub: x ? x[2] : '', c: B2[3] }; }
const QZ_PURP = [['全部', '全部混合'], ['背數字', '背數字'], ['懂定義', '懂定義'], ['會應用', '會應用'], ['能回答', '能回答']];
const QZ_PHINT = { 全部: '', 背數字: '年齡、年期、%、天數：早會前快速複習', 懂定義: '分級、名詞、條款怎麼定義', 會應用: '算錢、核保、情境題', 能回答: '客戶會問的問題' };
function qzBank() { const b = Vault.get('settings', 'quizbank'); return b && b.sets ? b : { id: 'quizbank', sets: {} }; }
function qzRec() { const r = Vault.get('settings', 'quizrec'); const o = r && r.q ? r : { id: 'quizrec', q: {} }; return o; }
function qzId(q) { let h = 0; for (const ch of q.q) h = (h * 31 + ch.charCodeAt(0)) | 0; return 'q' + (h >>> 0).toString(36); }
function qzShuffle(a) { a = a.slice(); for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; } return a; }
function qzImport(obj) { // 接受 {sets:{代碼:{name,cat,term,qs}}} 或 {代碼:[題目…]}；同一題（題目文字一樣）不重複，但會更新題型、解析
  const b = qzBank(), src = obj && obj.sets ? obj.sets : obj; let add = 0;
  Object.entries(src || {}).forEach(([code, v]) => {
    const qs = Array.isArray(v) ? v : v?.qs; if (!Array.isArray(qs)) return;
    const s = b.sets[code] || (b.sets[code] = { name: '', qs: [] }); if (!Array.isArray(v)) { ['name', 'cat', 'term', 'fee'].forEach((k) => { if (v[k] != null && !s[k]) s[k] = v[k]; }); if (Array.isArray(v.ill)) s.ill = v.ill; } // ill＝疾病介紹卡，每次匯入用新的
    const have = new Map(s.qs.map((x) => [qzId(x), x]));
    qs.forEach((q) => { if (!q || !q.q || !Array.isArray(q.o) || q.a == null) return; const x = { q: String(q.q), o: q.o.map(String), a: +q.a, exp: String(q.exp || ''), t: q.t || '', p: q.p || '', c: q.c ?? '' }; const id = qzId(x), old = have.get(id); if (old) { old.t = x.t || old.t; old.p = x.p || old.p; old.exp = x.exp || old.exp; if (x.c !== '') old.c = x.c; return; } have.set(id, x); s.qs.push(x); add++; });
  });
  qzImport.rates = 0; if (obj && obj.rates && typeof obj.rates === 'object') { b.rates = { ...(b.rates || {}), ...obj.rates }; qzImport.rates = Object.keys(obj.rates).length; } // 費率表（內部資料，跟題庫一樣加密存在這裡）
  Vault.put('settings', b); return add;
}
const QZ_MQ = matchMedia('(min-width:1000px) and (orientation:landscape)'), qzWide = () => QZ_MQ.matches; // 平板橫式：清單和商品並排、作答題目左說明右
QZ_MQ.addEventListener?.('change', () => { if (S.view === 'quiz' || S.view === 'dm') App.render(); });
const qzT = (q) => (QZ_TYPES.includes(q.t) ? q.t : '未分類'), qzC = (q) => ([0, 1, 2].includes(+q.c) && q.c !== '' && q.c != null ? +q.c : QZ_TCOL[qzT(q)]);
function qzAll() { const B = qzBank(), out = []; Object.entries(B.sets).forEach(([code, s]) => s.qs.forEach((q, i) => out.push({ code, i, id: qzId(q), q }))); return out; }
function qzFit() { // 練習總覽：金三角＋右欄一頁放得下，放不下就整塊等比例縮小（最小 70%）
  const el = document.querySelector('.qztri'); if (!el) return; el.style.zoom = ''; if (innerWidth < 900) return;
  const top = el.getBoundingClientRect().top + (document.scrollingElement.scrollTop || 0) - (app.scrollTop || 0), avail = innerHeight - el.getBoundingClientRect().top - 12, h = el.offsetHeight;
  if (h > avail && avail > 200) el.style.zoom = Math.max(0.7, avail / h).toFixed(3);
}
addEventListener('resize', () => { if (S.view === 'quiz' || S.view === 'dm') qzFit(); });
const QZ_CUR = { WWBWWC: '美元', WZC: '美元', WCJ: '美元', WCG: '美元', WD1: '美元', LX4: '外幣', ICA: '外幣' }; // 幣別小標籤：美元是主推，練習時一眼分得出來
const QZ_TOPIC = { 年齡: /承保年齡|投保年齡/, 癌症: /癌/, 重疾: /重大傷病|特定傷病|重大疾病|心肌梗塞|腦中風|冠狀動脈/ }; // 主題混合抓題的關鍵字
const qzSenior = (code, s) => /^樂/.test((s && s.name) || '') || code === 'DCD'; // 樂系列（高齡專區）：商品名「樂」開頭，原本的分類也照樣在
function qzScope(key) { // all｜cat:防癌｜set:DQB｜col:DQB:0（欄）｜ct:DQB:0:規格（欄裡的題型）｜cg:DQB:0:規格:1（每 5 題一組）
  const A = qzAll(), [k, a, b, c, d] = key.split(':');
  if (k === 'all') return A; if (k === 't') return A.filter((x) => qzT(x.q) === a); /* 跨商品同一題型（核保・體況混合） */ if (k === 'topic') { const M = Object.fromEntries(qzSets()), re = QZ_TOPIC[a]; return A.filter((x) => qzLayer(M[x.code]).k === a || (re && re.test(x.q.q + ' ' + x.q.exp))); } /* 主題混合：該類商品＋其他商品裡相關的題目（例：儲蓄險的癌症給付） */ if (k === 'senior') { const M = Object.fromEntries(qzSets()); return A.filter((x) => qzSenior(x.code, M[x.code])); } if (k === 'band') { const M = Object.fromEntries(qzSets()); return A.filter((x) => qzLayer(M[x.code]).b === a); } if (k === 'set') return A.filter((x) => x.code === a);
  const C = A.filter((x) => x.code === a && qzC(x.q) === +b); if (k === 'col') return C;
  const T = C.filter((x) => qzT(x.q) === c); return k === 'cg' ? T.slice(+d * 5, +d * 5 + 5) : T;
}
function qzFilt(list) { const R = qzRec(); return list.filter((x) => (S.qzP === '全部' || !S.qzP || x.q.p === S.qzP) && (!S.qzW || (R.q[x.id]?.w > 0))); }
function qzStat(list) { const R = qzRec(), n = list.length, done = list.filter((x) => R.q[x.id]).length, ok = list.filter((x) => R.q[x.id]?.last === 1).length; return { n, done, star: n ? Math.round(ok / n * 100) : 0, wrong: list.filter((x) => R.q[x.id]?.w > 0).length }; }
function qzRun(key, rand, title) {
  const list = qzFilt(qzScope(key)); if (!list.length) { toast(S.qzW ? '這裡沒有錯題，很棒' : '這裡沒有符合的題目'); return; }
  const ids = (rand ? qzShuffle(list) : list).map((x) => x.code + '|' + x.id);
  const P = S.qzP && S.qzP !== '全部' ? '・' + S.qzP : '';
  S.qz = { ids, i: 0, pick: {}, title: title + P + (S.qzW ? '・錯題' : '') + (rand ? '・隨機' : ''), back: S.qzCode || null };
  const R = qzRec(); R.cur = S.qz; Vault.put('settings', R); App.render(); window.scrollTo(0, 0);
}
function qzGetQ(key) { const [code, id] = key.split('|'), s = qzBank().sets[code]; return s && s.qs.find((x) => qzId(x) === id); }
function qzAnswer(k) {
  const z = S.qz; if (!z) return; const key = z.ids[z.i]; if (z.pick[key] != null) return; const q = qzGetQ(key); if (!q) return;
  z.pick[key] = k; const ok = k === q.a, id = key.split('|')[1], R = qzRec(), r = R.q[id] || (R.q[id] = { n: 0, c: 0, w: 0 });
  r.n++; if (ok) r.c++; r.last = ok ? 1 : 0; r.w = ok ? Math.max(0, (r.w || 0) - 1) : (r.w || 0) + 1; r.d = localDay(); // 錯幾次要對幾次才移出錯題
  R.cur = z; Vault.put('settings', R); App.render(); setTimeout(() => app.querySelector('.qzpage .qznav')?.scrollIntoView({ block: 'nearest', behavior: 'smooth' }), 60);
}
function qzMove(d) { const z = S.qz; if (!z) return; if (d > 0 && z.i >= z.ids.length - 1) z.done = true; else z.i = Math.max(0, Math.min(z.ids.length - 1, z.i + d)); const R = qzRec(); R.cur = z.done ? null : z; Vault.put('settings', R); App.render(); window.scrollTo(0, 0); }
const qzPct = (st) => `<span class="qzstar${st.done ? '' : ' none'}">⭐ ${st.star}%</span>`;
function qzRowBtns(key, title) { return `<button class="qzplay" data-qzrun="${esc(key)}|0|${esc(title)}" title="照順序" aria-label="照順序">▶</button><button class="qzplay" data-qzrun="${esc(key)}|1|${esc(title)}" title="隨機" aria-label="隨機">🔀</button>`; }
function qzTopHTML() { // 卷（練習目的）＋ 全部題目／只考錯題
  const wn = qzStat(qzAll()).wrong;
  return `<div class="qzpurp">${QZ_PURP.map(([k, l]) => `<button class="qzpb${(S.qzP || '全部') === k ? ' on' : ''}" data-qzp="${k}">${l}</button>`).join('')}</div>
   ${QZ_PHINT[S.qzP || '全部'] ? `<div class="sub qzph">${QZ_PHINT[S.qzP]}</div>` : ''}
   <div class="seg2 qzwseg"><button class="btn sm${S.qzW ? '' : ' pri'}" data-qzw="0">全部題目</button><button class="btn sm${S.qzW ? ' pri' : ''}" data-qzw="1">只考錯題（${wn}）</button></div>`;
}
function quizHTML() {
  const B = qzBank(), R = qzRec(), z = S.qz, L = 'ABCD', W = qzWide(), PG = `<div class="qzpage${W ? ' wide' : ''}">`;
  if (z && z.done) { // 這一回的成績單
    const items = z.ids.map((k) => [k, qzGetQ(k)]).filter(([, q]) => q), ok = items.filter(([k, q]) => z.pick[k] === q.a).length, bad = items.filter(([k, q]) => z.pick[k] !== q.a);
    const byT = {}; items.forEach(([k, q]) => { const t = qzT(q), o = byT[t] || (byT[t] = [0, 0]); o[1]++; if (z.pick[k] === q.a) o[0]++; });
    return `${PG}<div class="qzbar"><button class="btn" data-act="qzhome">← ${z.back ? '回商品' : '回題庫'}</button><b>${esc(z.title)}</b></div>
     <div class="qzresw"><div class="qzcard qzres"><div class="qzscore"><b>${ok}</b> / ${items.length}</div><div class="sub">${ok === items.length ? '全對！' : '錯的題目記下來了，「只考錯題」會先考它們'}</div>
      <div class="qzbyt">${QZ_TYPES.filter((t) => byT[t]).map((t) => `<span><b>${t}</b> ${byT[t][0]}/${byT[t][1]}</span>`).join('')}</div>${bad.length ? '<div class="qznav qzc2"><button class="btn pri" data-act="qzredo">再練這幾題</button></div>' : ''}</div>
     <div class="qzbadl">${bad.length ? `<h3 class="qzh">要再看的 ${bad.length} 題</h3>${bad.map(([k, q]) => { const p = z.pick[k]; return `<div class="qzcard qzrev"><div class="qzq">${esc(q.q)}</div><div class="qzline bad">你選：${p == null ? '沒作答' : L[p] + '. ' + esc(q.o[p])}</div><div class="qzline good">答案：${L[q.a]}. ${esc(q.o[q.a])}</div>${q.exp ? `<div class="qzexp">${esc(q.exp)}</div>` : ''}</div>`; }).join('')}` : '<div class="qzcard qzres"><b>這一回全對 🎉</b></div>'}</div></div></div>`;
  }
  if (z) {
    const key = z.ids[z.i], q = qzGetQ(key), p = z.pick[key], ans = p != null;
    if (!q) { S.qz = null; return quizHTML(); }
    return `${PG}<div class="qzbar"><button class="btn" data-act="qzhome">← 結束</button><b>${esc(z.title)}</b><span class="qzcnt">${z.i + 1} / ${z.ids.length}</span></div>
     <div class="qzprog">${z.ids.map((k, i) => { const pp = z.pick[k], qq = pp != null && qzGetQ(k); return `<button class="${pp == null ? (i === z.i ? 'cur' : '') : pp === qq.a ? 'ok' : 'ng'}${i === z.i ? ' at' : ''}" data-qzgo="${i}" title="第 ${i + 1} 題" aria-label="跳到第 ${i + 1} 題"></button>`; }).join('')}</div>${(() => { const u = z.ids.findIndex((k) => z.pick[k] == null); return u >= 0 && u !== z.i && z.ids.some((k) => z.pick[k] != null) ? `<div class="qzjump"><button class="btn" data-qzgo="${u}">跳到沒做的（第 ${u + 1} 題）▶</button></div>` : ''; })()}
     <div class="qzsplit"><div class="qzcard"><div class="qztag">${qzT(q)}${q.p ? '・' + esc(q.p) : ''}</div><div class="qzq">${esc(q.q)}</div>
      <div class="qzopts">${q.o.map((o, k) => `<button class="qzo${ans ? (k === q.a ? ' ok' : k === p ? ' ng' : ' dim') : ''}" data-qzpick="${k}" ${ans ? 'disabled' : ''}><span class="qzk">${L[k]}</span><span>${esc(o)}</span></button>`).join('')}</div>
</div>
     <div class="qzside">${ans ? `<div class="qzfb ${p === q.a ? 'ok' : 'ng'}"><b>${p === q.a ? '✓ 答對了' : '✗ 答案是 ' + L[q.a]}</b>${q.exp ? `<div>${esc(q.exp)}</div>` : ''}</div>` : W ? '<div class="qzwait">選一個答案，這裡會顯示對錯和說明</div>' : ''}
     <div class="qznav"><button class="btn" data-qzmv="-1" ${z.i ? '' : 'disabled'}>← 上一題</button><button class="btn${ans ? ' pri' : ''}" data-qzmv="1">${z.i < z.ids.length - 1 ? '下一題 →' : '看成績'}</button></div></div></div></div>`;
  }
  const sets = qzSets();
  if (!sets.length) return `${PG}<div class="colhead"><h1>練習 <span><button class="btn" data-act="qzimp">匯入題庫</button></span></h1></div><div class="empty">還沒有題庫。按右上「匯入題庫」，選題庫檔案（.json）。</div><input type="file" id="qzFile" accept=".json,application/json" hidden></div>`;
  const cont = R.cur && R.cur.ids?.length && !R.cur.done ? R.cur : null;
  const contHTML = cont ? `<button class="qzcont" data-act="qzcont"><span class="sub">繼續測驗</span><b>${esc(cont.title)}</b><span>第 ${cont.i + 1} / ${cont.ids.length} 題 ▶</span></button>` : '';
  if (S.qzRep) { // 總成績單：每張商品 × 三欄（點格子直接練）
    const cell = (key, title) => { const L2 = qzScope(key); if (!L2.length) return '<td></td>'; const st = qzStat(L2); return `<td><button class="qzcell" style="--a:${st.done ? st.star : 0}" data-qzrun="${esc(key)}|0|${esc(title)}">${st.done ? st.star + '%' : '—'}</button></td>`; };
    return `${PG}<div class="qzbar"><button class="btn" data-act="qzrepoff">← 題庫</button><b>成績單</b></div><div class="sub qzph">⭐ ＝ 最近一次答對的比例；顏色越淡越弱，點格子直接練</div>
     <div class="scroll"><table class="qzrep"><tr><th>商品</th><th>全部</th>${QZ_COLS.map(([c]) => `<th>${c}</th>`).join('')}</tr>
     ${sets.filter(([, s]) => s.qs.length).map(([code, s]) => `<tr><td><b>${esc(code)}</b> ${esc(s.name || '')}</td>${cell('set:' + code, code + ' ' + (s.name || ''))}${QZ_COLS.map(([c], ci) => cell(`col:${code}:${ci}`, `${code} ${c}`)).join('')}</tr>`).join('')}</table></div></div>`;
  }
  if (S.qzCode && sets.some(([c]) => c === S.qzCode)) return qzProdHTML(S.qzCode, PG, contHTML);
  return qzListHTML(sets, PG, contHTML);
}
function qzProdHTML(code, PG, contHTML) { // 商品測驗頁：像 Vocal 一首歌分三欄（投保前／保單有效期間／出險理賠），欄裡一列一列是題型，題型下面是每 5 題一小組
  const s = Object.fromEntries(qzSets())[code], nm = code + (s.name ? ' ' + s.name : ''), whole = qzStat(qzFilt(qzScope('set:' + code))), lay = qzLayer(s);
  const col = (ci) => {
    const [cn, hint] = QZ_COLS[ci], CL = qzScope(`col:${code}:${ci}`), cs = qzStat(qzFilt(CL));
    const rows = QZ_TYPES.map((t) => [t, qzScope(`ct:${code}:${ci}:${t}`)]).filter(([, L2]) => L2.length);
    return `<section class="qzcol c${ci}"><header><div><b>${cn}</b><small>${hint}</small></div><span class="qzm">${cs.n} 題 ${qzPct(cs)}</span>${CL.length ? qzRowBtns(`col:${code}:${ci}`, nm + ' ' + cn) : ''}</header>
     ${rows.length ? rows.map(([t, L2]) => { const st = qzStat(qzFilt(L2)), g = Math.ceil(L2.length / 5);
       return `<div class="qzr"><span class="qzn">${t}</span><span class="qzm">${st.n}${st.n !== L2.length ? '/' + L2.length : ''} 題 ${qzPct(st)}</span>${qzRowBtns(`ct:${code}:${ci}:${t}`, nm + ' ' + t)}
        ${g > 1 ? `<div class="qzgs">${[...Array(g)].map((_, k) => { const gs = qzStat(qzFilt(qzScope(`cg:${code}:${ci}:${t}:${k}`))); return `<button class="qzgc${gs.done ? '' : ' new'}" data-qzrun="cg:${esc(code)}:${ci}:${t}:${k}|0|${esc(`${nm} ${t} 第 ${k + 1} 組`)}" title="第 ${k + 1} 組，照順序">${k * 5 + 1}–${Math.min(L2.length, k * 5 + 5)}<i>${gs.done ? gs.star + '%' : '▶'}</i></button>`; }).join('')}</div>` : ''}</div>`; }).join('') : '<div class="qzr none">還沒有題目</div>'}</section>`;
  };
  return `${PG}<div class="qzph2"><button class="btn" data-act="qzback">← 總覽</button><div class="qzt"><b>${esc(nm)}</b><span class="qzlp" style="--lc:${lay.c}">${esc(lay.n)}${s.term ? '・' + esc(s.term) : ''}</span></div><span class="qzm">${whole.n} 題 ${qzPct(whole)}</span><span class="qzbtns"><button class="btn sm pri" data-qzrun="set:${esc(code)}|0|${esc(nm)}">▶ 個別測驗</button><button class="btn sm" data-qzrun="set:${esc(code)}|1|${esc(nm)}">🔀 個別隨機</button><button class="btn sm" data-act="qzmetatog" title="商品資料">✎</button></span></div>
   ${S.qzMeta ? `<div class="qzmeta"><label>名稱<input data-qzmeta="name" value="${esc(s.name || '')}"></label><label>金三角<select data-qzmeta="cat"><option value="">未分類</option>${QZ_SUB.map(([k, , n]) => `<option value="${k}"${lay.k === k ? ' selected' : ''}>${QZ_BANDS.find((y) => y[0] === QZ_SUB.find((z) => z[0] === k)[1])[1]}・${n}</option>`).join('')}</select></label><label>期間<select data-qzmeta="term"><option value="">—</option><option${s.term === '一年期' ? ' selected' : ''}>一年期</option><option${s.term === '定期' ? ' selected' : ''}>定期</option><option${s.term === '終身' ? ' selected' : ''}>終身</option></select></label><label>保費參考（年繳）<input data-qzmeta="fee" inputmode="numeric" value="${esc(s.fee || '')}" placeholder="排序用"></label></div>` : ''}
   ${contHTML}<div class="qztools">${qzTopHTML()}</div>
   ${Array.isArray(s.ill) && s.ill.length ? `<details class="qzill"${S.qzIll ? ' open' : ''}><summary data-act="qzilltog">📖 疾病介紹 <small>${s.ill.length} 種・這張保單保的病，先看懂再練題</small></summary><div class="qzillg">${s.ill.map((d) => `<article><h4>${esc(d.n || '')}</h4>${d.one ? `<p class="one">${esc(d.one)}</p>` : ''}${[['who', '常見在誰身上'], ['sx', '會怎樣'], ['tx', '怎麼治療'], ['rule', '這張保單怎樣才算']].filter(([k]) => d[k]).map(([k, l]) => `<div class="${k}"><b>${l}</b>${esc(d[k])}</div>`).join('')}</article>`).join('')}</div></details>` : ''}
   <div class="qzcols">${[0, 1, 2].map(col).join('')}</div></div>`;
}
function qzListHTML(sets, PG, contHTML) { // 商品總覽：照國泰保障金三角排，一頁看完；點商品進測驗頁
  const st = (code) => qzStat(qzFilt(qzScope('set:' + code)));
  const sorter = (a, b) => S.qzSort === 'fee' ? (+a[1].fee || 1e12) - (+b[1].fee || 1e12) : S.qzSort === 'weak' ? st(a[0]).star - st(b[0]).star : ((a[1].term === '終身') - (b[1].term === '終身')) || a[0].localeCompare(b[0]);
  const tile = ([code, s]) => { const all = s.qs.length, t = st(code), done = all ? qzStat(qzScope('set:' + code)).done : 0;
    return `<div class="qztile${all ? '' : ' nq'}" role="button" tabindex="0" data-qzopenset="${esc(code)}" title="${esc(code + ' ' + (s.name || ''))}${all ? `：${all} 題，做過 ${done}` : '：還沒有題目'}"><span class="qzk2">${esc(code)}</span><span class="qztn">${esc(qzLayer(s).b === 'inv' ? qzShort(s.name) : s.name || '')}</span>${QZ_CUR[code] ? `<span class="qzcur${QZ_CUR[code] === '美元' ? ' usd' : ''}">${QZ_CUR[code]}</span>` : ''}${all ? `<span class="qzts">${t.wrong ? `<b class="qzbad">錯${t.wrong}</b>` : done ? t.star + '%' : all + '題'}</span><i class="qzbarx"><i style="width:${Math.round(done / all * 100)}%"></i></i>` : ''}</div>`; };
  const pairT = (a, b) => `<div class="qztile qzpair"><span class="qztn">${esc(qzShort(a[1].name))}</span>${[a, b].map(([code, s], n) => { const all = s.qs.length, t = st(code); return `<button class="qzpbt${n ? ' fx' : ''}${all ? '' : ' nq'}" data-qzopenset="${esc(code)}" title="${esc(code + ' ' + s.name)}${all ? `：${all} 題` : '：還沒有題目'}">${esc(code)} ${n ? '外幣' : '台幣'}${all ? `<i>${t.wrong ? '錯' + t.wrong : t.done ? t.star + '%' : all + '題'}</i>` : ''}</button>`; }).join('')}</div>`;
  const band = (bk, cls) => { const [, n, sub, c] = QZ_BANDS.find((x) => x[0] === bk), list = sets.filter(([, s]) => qzLayer(s).b === bk).sort(sorter), BL = qzFilt(qzScope('band:' + bk)), bs = qzStat(BL);
    const subs = QZ_SUB.filter((x) => x[1] === bk).map((x) => [x[2], list.filter(([, s]) => qzLayer(s).sub === x[2])]).filter(([, L2]) => L2.length), multi = subs.length > 1;
    const body = !list.length ? '<span class="qzemp">還沒有商品</span>' : multi ? `<div class="qzsubs" style="--n:${subs.length}">${subs.map(([sn, L2]) => `<div class="qzsub" style="--k:${L2.length + 1}"><small>${sn}</small>${qzKinds(L2, tile, pairT)}</div>`).join('')}</div>` : `<div class="qztiles">${list.map(tile).join('')}</div>`;
    return `<section class="qzband ${cls}" style="--lc:${c}"><header><div><b>${n}</b><small>${sub}</small></div>${bs.n ? `<span class="qzm">${bs.n} 題 ${qzPct(bs)}</span>${qzRowBtns('band:' + bk, n + '全部')}` : ''}</header>${body}</section>`; };
  const tot = qzStat(qzFilt(qzAll())), none = sets.filter(([, s]) => qzLayer(s).b === 'none');
  return `${PG}<div class="qzhd"><h1>練習</h1><span class="qzm">${sets.length} 張商品（${sets.filter(([, s]) => s.qs.length).length} 張有題目）・${tot.n} 題 ${qzPct(tot)}</span><span class="qzbtns"><button class="btn sm pri" data-qzrun="all|0|總測驗">▶ 總測驗</button><button class="btn sm" data-qzrun="all|1|總隨機">🔀 總隨機</button><button class="btn sm" data-act="qzrep">📊 成績單</button><button class="btn sm" data-act="qzimp">匯入題庫</button></span></div>
  ${(() => { const sn = sets.filter(([c, s]) => qzSenior(c, s)), st = qzStat(qzFilt(qzScope('senior'))); return sn.length ? `<div class="qzsenior"><b>樂系列・高齡專區</b><span class="sub">${sn.map(([c, s]) => esc(s.name)).join('、')}　${st.n} 題 ${st.n ? qzPct(st) : '（還沒有題目）'}</span><span style="flex:1"></span>${st.n ? `<button class="btn sm pri" data-qzrun="senior|0|樂系列高齡專區">▶ 混合測驗</button><button class="btn sm" data-qzrun="senior|1|樂系列高齡專區・隨機">🔀 隨機</button>` : ''}</div>` : ''; })()}
  ${(() => { const mix = [['t:核保', '核保・體況'], ['topic:年齡', '承保年齡'], ['topic:癌症', '癌症主題'], ['topic:重疾', '重疾主題']].map(([k, l]) => [k, l, qzStat(qzFilt(qzScope(k)))]).filter(([, , st]) => st.n); return mix.length ? `<div class="qzsenior qzuwmix"><b>跨商品混合</b><span class="sub">核保題、同主題的題目（含其他商品裡相關的，例如儲蓄險的癌症給付）混在一起隨機考</span><span style="flex:1"></span>${mix.map(([k, l, st]) => `<button class="btn sm pri" data-qzrun="${k}|1|${l}混合">🔀 ${l} <small>${st.n} 題</small></button>`).join('')}</div>` : ''; })()}
   ${contHTML}<div class="qztools">${qzTopHTML()}<span class="seg2 qzsort">${[['term', '定期／終身'], ['fee', '保費'], ['weak', '最弱優先']].map(([k, l]) => `<button class="btn sm${(S.qzSort || 'term') === k ? ' pri' : ''}" data-qzsort="${k}">${l}</button>`).join('')}</span></div>
   <div class="qztri"><div class="qzleft"><div class="qzpyr">${band('top', 'w1')}${band('mid', 'w2')}${band('low', 'w3')}</div><div class="qzpc">${band('pc', '')}</div></div><div class="qzsb">${band('life', '')}${band('save', '')}${band('inv', '')}${none.length ? band('none', '') : ''}</div></div>
   <input type="file" id="qzFile" accept=".json,application/json" hidden></div>`;
}
// DM：照金三角排全部商品，點了開 DM 列印。PDF 是她給的最新版（放在 docs/<代號>/）；其他用官網版圖片（dm.html 排版列印）或官網 PDF 連結
const DM_OFF = 'https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/';
const DM_SRC = {
  XB7: [['DM', '../docs/XB7/dm.pdf', '2025-10']], XJ2: [['DM', '../docs/XJ2/dm.pdf', '2026-03']], GI2: [['DM', '../docs/GI2/dm.pdf', '2026-01']],
  DCC: [['字體適中', '../docs/DCC/dm.pdf', '2026-10'], ['字體放大', '../docs/DCC/dm-big.pdf', '2026-10']], SC2: [['DM', '../docs/SC2/dm.pdf', '2026-10']],
  LCC: [['6 頁版', '../docs/LCC/dm.pdf', '2026-10'], ['2 頁版', '../docs/LCC/dm-2p.pdf', '2026-10']], DQB: [['DM', '../docs/DQB/dm.pdf', '2026-10'], ['摯愛防癌專案', '../docs/DQB/plan.pdf', '2026-10']],
  WWBWWC: [['DM', '../docs/WWBWWC/dm.pdf', '']],
  DQ1: [['DM', '../docs/DQ1/dm.pdf', '']], FMC: [['DM', '../docs/FMC/dm.pdf', ''], ['豪好康愛專案', '../docs/FMC/plan.pdf', '2026-10']], MFB: [['DM', '../docs/MFB/dm.pdf', ''], ['豪好康愛專案', '../docs/MFB/plan.pdf', '2026-10']], DPC: [['DM', '../docs/DPC/dm.pdf', '']], ZCO: [['DM', '../docs/ZCO/dm.pdf', '']],
  CV4: [['DM', '../docs/CV4/dm.pdf', '']], WV4: [['DM', '../docs/WV4/dm.pdf', ''], ['買足夠更好', '../docs/WV4/plan.pdf', '2026-10']], FG3: [['DM', '../docs/FG3/dm.pdf', '']], FG4: [['DM', '../docs/FG4/dm.pdf', '']], FPAFPC: [['DM', '../docs/FPAFPC/dm.pdf', ''], ['20 萬專案', '../docs/FPAFPC/plan.pdf', ''], ['雙實拜訪函', '../docs/FPAFPC/visit.pdf', '']],
  ID6: [['官網 DM', DM_OFF + 'investment-vl/ID6_DM.pdf', '']], LX4: [['官網 DM', DM_OFF + 'investment-vl/LX4_DM.pdf', '']], FBC: [['官網 DM', DM_OFF + 'investment-vul/FBC_DM.pdf', '']], GU6: [['官網 DM', DM_OFF + 'investment-va/GU6_DM.pdf', '']], ICA: [['官網 DM', DM_OFF + 'investment-va/ICA_DM.pdf', '']]
};
const DM_IMG = { B94: 4, CV4: 4, DQ1: 2, FG3: 6, FG4: 6, FMC: 4, LDALDB: 2, MFB: 4, VSC: 6, VSD: 6, WV4: 4, ZCO: 4, DX4: 2, CCA: 2, WZC: 2, DPC: 4 }; // 官網版圖片頁數（docs/manifest.json）
const dmList = (code, name) => DM_SRC[code] || (DM_IMG[code] ? [['官網版', `dm.html?c=${encodeURIComponent(code)}&n=${DM_IMG[code]}&t=${encodeURIComponent(name)}`, '']] : []);
function dmHTML() {
  const sets = QZ_CATALOG.map(([code, name, cat, term]) => [code, { name, cat, term }]);
  const tile = ([code, s]) => { const L = dmList(code, code + ' ' + s.name);
    if (!L.length) return `<div class="qztile nq dmtile" title="還沒有 DM，放進資料夾跟 Claude 說"><span class="qzk2">${esc(code)}</span><span class="qztn">${esc(qzLayer(s).b === 'inv' ? qzShort(s.name) : s.name)}</span></div>`;
    if (L.length === 1) return `<a class="qztile dmtile" href="${esc(L[0][1])}" target="_blank" rel="noopener" title="${esc(L[0][0] + (L[0][2] ? '・' + L[0][2] + ' 版' : ''))}"><span class="qzk2">${esc(code)}</span><span class="qztn">${esc(qzLayer(s).b === 'inv' ? qzShort(s.name) : s.name)}</span>${QZ_CUR[code] ? `<span class="qzcur${QZ_CUR[code] === '美元' ? ' usd' : ''}">${QZ_CUR[code]}</span>` : ''}${L[0][0] !== 'DM' ? `<span class="dmv0">${esc(L[0][0])}</span>` : ''}</a>`;
    return `<div class="qztile dmtile multi"><span class="qzk2">${esc(code)}</span><span class="qztn">${esc(qzLayer(s).b === 'inv' ? qzShort(s.name) : s.name)}</span>${L.map(([l, u, d]) => `<a class="dmv" href="${esc(u)}" target="_blank" rel="noopener" title="${esc(d ? d + ' 版' : '')}">${esc(l)}</a>`).join('')}</div>`; };
  const pairT = (a, b) => `<div class="qztile dmtile qzpair"><span class="qztn">${esc(qzShort(a[1].name))}</span>${[a, b].map(([code, s], n) => { const L = dmList(code, code + ' ' + s.name); return L.length ? `<a class="qzpbt${n ? ' fx' : ''}" href="${esc(L[0][1])}" target="_blank" rel="noopener" title="${esc(s.name + '・' + L[0][0])}">${esc(code)} ${n ? '外幣' : '台幣'}</a>` : `<span class="qzpbt nq${n ? ' fx' : ''}">${esc(code)} ${n ? '外幣' : '台幣'}</span>`; }).join('')}</div>`;
  const band = (bk, cls) => { const [, n, sub, c] = QZ_BANDS.find((x) => x[0] === bk), list = sets.filter(([, s]) => qzLayer(s).b === bk);
    const subs = QZ_SUB.filter((x) => x[1] === bk).map((x) => [x[2], list.filter(([, s]) => qzLayer(s).sub === x[2])]).filter(([, L2]) => L2.length);
    const body = subs.length > 1 ? `<div class="qzsubs" style="--n:${subs.length}">${subs.map(([sn, L2]) => `<div class="qzsub" style="--k:${L2.length + 1}"><small>${sn}</small>${qzKinds(L2, tile, pairT)}</div>`).join('')}</div>` : `<div class="qztiles">${list.map(tile).join('')}</div>`;
    return `<section class="qzband ${cls}" style="--lc:${c}"><header><div><b>${n}</b><small>${sub}</small></div></header>${body}</section>`; };
  const have = sets.filter(([c, s]) => dmList(c, s.name).length).length;
  return `<div class="qzpage${qzWide() ? ' wide' : ''} dmpage"><div class="qzhd"><h1>DM</h1><span class="qzm">${have} / ${sets.length} 張有 DM・點商品開 DM，用瀏覽器列印</span></div>
   <a class="dmle5" href="le5.html" target="_blank" rel="noopener"><b>樂系列・高齡專區</b><span>樂齡醫療險 5 大商品・一頁總表</span><i>開啟列印</i></a>
   <a class="dmle5" href="../index.html#p31" target="_blank" rel="noopener"><b>存錢＋保一種病</b><span>美愛康泰・美智守護・美利甘心・美滿雙寶・滿福寶（保險手冊 4-2，要密碼）</span><i>開啟</i></a>
   <div class="sub dmnote">虛線框＝還沒有 DM。「官網版」是官網抓的，可能不是最新版；最新版放進電腦的商品資料夾，再請 Claude 換上來。分享給客戶時要傳完整 DM。</div>
   <div class="qztri"><div class="qzleft"><div class="qzpyr">${band('top', 'w1')}${band('mid', 'w2')}${band('low', 'w3')}</div><div class="qzpc">${band('pc', '')}</div></div><div class="qzsb">${band('life', '')}${band('save', '')}${band('inv', '')}</div></div></div>`;
}
// 紀錄：一般（碎碎念）、早會（CSN、心得分享、專題、其他）、工作（訪客、客戶案件…）；時間軸／月曆兩種看法
const LOG_T = { note: { l: '一般', c: '#9a7b4f', subs: [] }, meet: { l: '早會', c: '#2f7a3e', subs: ['CSN', '心得分享', '專題', '其他'] }, work: { l: '工作', c: '#b5532e', subs: ['訪客', '客戶案件', '行政', '其他'] } };
const logs = () => Vault.all('logs');
const logSort = (a, b) => (b.date || '').localeCompare(a.date || '') || (b.time || '').localeCompare(a.time || '') || (b.createdAt || '').localeCompare(a.createdAt || '');
const logWho = (r) => (r.clientIds || []).map((id) => Vault.get('clients', id)?.name).filter(Boolean);
const logDay = (s) => { const d = new Date(s + 'T00:00'); return `${d.getMonth() + 1}/${d.getDate()}（${'日一二三四五六'[d.getDay()]}）`; };
function logCard(r) {
  const T = LOG_T[r.type] || LOG_T.note, who = logWho(r), cs = r.caseId && Vault.get('cases', r.caseId), nf = (r.files || []).length;
  return `<button class="lgcard" data-lgopen="${r.id}" style="--lc:${T.c}"><div class="lgh"><b><span class="lgtag">${T.l}${r.sub ? '・' + esc(r.sub) : ''}</span>${esc(r.title || (r.text || '').split('\n')[0].slice(0, 30) || '（沒有標題）')}</b><small>${logDay(r.date)}${r.time ? ' ' + esc(r.time) : ''}</small></div>
   ${r.text && r.title ? `<div class="lgt">${esc(r.text)}</div>` : ''}${who.length || cs || nf ? `<div class="lgm">${who.map((n) => `<span>👤 ${esc(n)}</span>`).join('')}${cs ? `<span>📁 ${esc(cs.title || cs.client || '案件')}</span>` : ''}${nf ? `<span>📎 ${nf}</span>` : ''}</div>` : ''}</button>`;
}
function logHTML() {
  const f = S.lgF || 'all', mode = S.lgMode || 'tl', all = logs(), L = all.filter((r) => f === 'all' || r.type === f).sort(logSort);
  const head = `<div class="colhead"><h1>紀錄 <span style="display:flex;gap:6px;flex-wrap:wrap">${Object.entries(LOG_T).map(([k, t]) => `<button class="btn" data-lgnew="${k}" style="--lc:${t.c}">＋ ${t.l}</button>`).join('')}</span></h1>
   <div class="lgbar"><div class="chips">${[['all', '全部'], ...Object.entries(LOG_T).map(([k, t]) => [k, t.l])].map(([k, l]) => `<button class="chip${f === k ? ' on' : ''}" data-lgf="${k}">${l} <span class="cnt">${k === 'all' ? all.length : all.filter((r) => r.type === k).length}</span></button>`).join('')}</div>
   <span class="seg2">${[['tl', '時間軸'], ['cal', '月曆']].map(([k, l]) => `<button class="btn sm${mode === k ? ' pri' : ''}" data-lgmode="${k}">${l}</button>`).join('')}</span></div></div>`;
  if (mode === 'cal') return `<div class="lgpage">${head}${logCalHTML(L)}</div>`;
  if (!L.length) return `<div class="lgpage">${head}<div class="empty">還沒有紀錄。按上面的「＋ 一般／早會／工作」寫第一筆。</div></div>`;
  let mo = '', h = '';
  L.forEach((r) => { const m = (r.date || '').slice(0, 7); if (m !== mo) { mo = m; h += `<div class="lgmo">${+m.slice(0, 4)} 年 ${+m.slice(5)} 月</div>`; } h += logCard(r); });
  return `<div class="lgpage">${head}<div class="lglist">${h}</div></div>`;
}
function logCalHTML(L) {
  const t = localDay(), ym = S.lgYM || t.slice(0, 7), [y, m] = ym.split('-').map(Number), first = new Date(y, m - 1, 1), days = new Date(y, m, 0).getDate(), pad = first.getDay();
  const by = {}; L.forEach((r) => { if ((r.date || '').startsWith(ym)) (by[r.date] = by[r.date] || []).push(r); });
  const sel = S.lgDay && S.lgDay.startsWith(ym) ? S.lgDay : (t.startsWith(ym) ? t : '');
  const cells = Array.from({ length: pad }, () => '<div class="lgc0"></div>').concat(Array.from({ length: days }, (_, i) => { const ds = `${ym}-${String(i + 1).padStart(2, '0')}`, R = (by[ds] || []).sort(logSort).reverse();
    return `<button class="lgc${ds === t ? ' today' : ''}${ds === sel ? ' on' : ''}" data-lgday="${ds}"><i>${i + 1}</i>${R.slice(0, 3).map((r) => `<span style="--lc:${(LOG_T[r.type] || LOG_T.note).c}">${esc(r.title || (r.text || '').split('\n')[0] || r.sub || LOG_T[r.type]?.l || '')}</span>`).join('')}${R.length > 3 ? `<em>+${R.length - 3}</em>` : ''}</button>`; }));
  const shift = (n) => { const d = new Date(y, m - 1 + n, 1); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`; };
  const D = sel ? (by[sel] || []).sort(logSort) : [];
  return `<div class="lgcal"><div class="lgcalh"><button class="btn sm" data-lgym="${shift(-1)}">‹</button><b>${y} 年 ${m} 月</b><button class="btn sm" data-lgym="${shift(1)}">›</button><button class="btn sm" data-lgym="${t.slice(0, 7)}">今天</button></div>
   <div class="lggrid">${[...'日一二三四五六'].map((w) => `<div class="lgw">${w}</div>`).join('')}${cells.join('')}</div></div>
   ${sel ? `<div class="lgdayh"><b>${logDay(sel)}</b>${Object.entries(LOG_T).map(([k, tt]) => `<button class="btn sm" data-lgnew="${k}" data-lgd="${sel}">＋ ${tt.l}</button>`).join('')}</div><div class="lglist">${D.map(logCard).join('') || '<div class="sub" style="padding:8px">這天沒有紀錄</div>'}</div>` : ''}`;
}
function openLog(id, type, date, cid) {
  const old = id && Vault.get('logs', id), r = old ? JSON.parse(JSON.stringify(old)) : { type: type || 'note', sub: type === 'work' && cid ? '客戶案件' : '', date: date || localDay(), time: nowHM(), title: '', text: '', clientIds: cid ? [cid] : [], caseId: '', files: [] }, added = [];
  const cl = clients().filter((c) => c.name).sort((a, b) => a.name.localeCompare(b.name, 'zh-Hant'));
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${old ? '編輯' : '新增'}紀錄</h2>${old ? '<button class="btn danger" id="lgDel">刪除</button>' : ''}<button class="btn" id="lgX">取消</button><button class="btn pri" id="lgOk">儲存</button></div>
   <div class="ovbody" style="flex-direction:column;max-width:760px;margin:0 auto;width:100%">
    <div class="lgtypes" id="lgType"></div><div class="chips" id="lgSub"></div>
    <div class="grid2"><label class="f">日期<input type="date" id="lgDate" value="${esc(r.date)}"></label><label class="f">時間<input type="time" id="lgTime" value="${esc(r.time || '')}"></label></div>
    <label class="f">標題<input id="lgTitle" value="${esc(r.title)}" placeholder="可以不寫，會用內容第一行"></label>
    <label class="f">內容<textarea id="lgText" class="grow" rows="8" placeholder="想到什麼就寫">${esc(r.text)}</textarea></label>
    <div id="lgHint" class="sub"></div>
    <div class="sec" id="lgLink"><h2>連結 <span class="sub">客戶、案件</span></h2><div class="chips" id="lgWho"></div>
     <div class="grid2"><label class="f">加客戶<input id="lgAddC" list="lgCl" placeholder="打名字選"><datalist id="lgCl">${cl.map((c) => `<option value="${esc(c.name)}">`).join('')}</datalist></label>
     <label class="f">案件<select id="lgCase"><option value="">（不連結）</option>${cases().sort((a, b) => (b.updatedAt || '').localeCompare(a.updatedAt || '')).slice(0, 200).map((c) => `<option value="${c.id}"${c.id === r.caseId ? ' selected' : ''}>${esc([c.client, c.title || c.cat].filter(Boolean).join('・'))}</option>`).join('')}</select></label></div></div>
    <div class="sec"><h2>附件 <span class="sub">照片、PDF、簡報檔，加密存在你的雲端硬碟</span></h2><div class="nimgs edit" id="lgFiles"></div>
     <div class="actions"><label class="btn">＋ 加檔案<input type="file" id="lgAdd" multiple hidden></label></div></div>
   </div></div>`;
  const drawType = () => { $('lgType').innerHTML = Object.entries(LOG_T).map(([k, t]) => `<button type="button" class="btn${r.type === k ? ' pri' : ''}" data-t="${k}">${t.l}</button>`).join('');
    const subs = LOG_T[r.type].subs; if (!subs.includes(r.sub)) r.sub = '';
    $('lgSub').innerHTML = subs.map((s) => `<button type="button" class="chip${r.sub === s ? ' on' : ''}" data-s="${esc(s)}">${esc(s)}</button>`).join('');
    $('lgHint').textContent = r.type === 'meet' ? '簡報可以直接附在下面。想要重點整理：把檔案傳給 Claude，整理好的重點貼回「內容」。' : '';
    $('lgLink').hidden = r.type === 'meet';
    $('lgType').querySelectorAll('[data-t]').forEach((b) => (b.onclick = () => { r.type = b.dataset.t; drawType(); }));
    $('lgSub').querySelectorAll('[data-s]').forEach((b) => (b.onclick = () => { r.sub = r.sub === b.dataset.s ? '' : b.dataset.s; drawType(); })); };
  const drawWho = () => { $('lgWho').innerHTML = (r.clientIds || []).map((cid) => `<button type="button" class="chip on" data-w="${cid}">👤 ${esc(Vault.get('clients', cid)?.name || '?')} ✕</button>`).join('') || '<span class="sub">還沒連結客戶</span>';
    $('lgWho').querySelectorAll('[data-w]').forEach((b) => (b.onclick = () => { r.clientIds = r.clientIds.filter((x) => x !== b.dataset.w); drawWho(); })); };
  const drawFiles = () => { const box = $('lgFiles'); box.innerHTML = r.files.map((f, i) => `<div class="nimgwrap"><button class="nimg${f.type === 'img' ? '' : ' pdfmini'}" data-v="${i}">${f.type === 'img' ? `<img data-fid="${f.fileId}" alt="">` : esc((f.name.split('.').pop() || '檔').toUpperCase().slice(0, 4))}</button><button class="nimgdel" data-d="${i}" aria-label="移除">✕</button></div>`).join('') || '<span class="sub">還沒有附件</span>';
    box.querySelectorAll('img[data-fid]').forEach(async (im) => { const u = await Files.url(im.dataset.fid).catch(() => null); if (u && im.isConnected) im.src = u; });
    box.querySelectorAll('[data-v]').forEach((b) => (b.onclick = () => logFileOpen(r.files[+b.dataset.v])));
    box.querySelectorAll('[data-d]').forEach((b) => (b.onclick = () => { const [f] = r.files.splice(+b.dataset.d, 1); if (f) Files.remove(f.fileId); drawFiles(); })); };
  drawType(); drawWho(); drawFiles();
  $('lgAddC').onchange = (e) => { const c = cl.find((x) => x.name === e.target.value.trim()); if (c && !r.clientIds.includes(c.id)) { r.clientIds.push(c.id); drawWho(); } e.target.value = ''; };
  $('lgAdd').onchange = async (e) => { const fs = [...e.target.files]; e.target.value = ''; for (const f of fs) { const img = /^image\//.test(f.type), blob = img ? await shrink(f) : new Blob([await f.arrayBuffer()], { type: f.type || 'application/octet-stream' }); if (!blob) continue;
    const fileId = await Files.add(blob, f.name || '附件'); added.push(fileId); r.files.push({ fileId, name: f.name || '附件', type: img ? 'img' : /pdf$/i.test(f.type) || /\.pdf$/i.test(f.name) ? 'pdf' : 'file' }); drawFiles(); } };
  const close = () => { ov.innerHTML = ''; };
  $('lgX').onclick = () => { added.forEach((x) => Files.remove(x)); close(); };
  if (old) $('lgDel').onclick = (e) => { const b = e.currentTarget; if (!b.dataset.confirm) { b.dataset.confirm = 1; b.textContent = '再按一次確定刪除'; return; } (old.files || []).forEach((f) => Files.remove(f.fileId)); Vault.del('logs', old.id); close(); App.render(); toast('已刪除'); };
  $('lgOk').onclick = () => { r.date = $('lgDate').value || localDay(); r.time = $('lgTime').value; r.title = $('lgTitle').value.trim(); r.text = $('lgText').value.trim(); r.caseId = r.type === 'meet' ? '' : $('lgCase').value; if (r.type === 'meet') r.clientIds = [];
    if (!r.title && !r.text && !r.files.length) { toast('還沒寫內容'); return; }
    if (old) (old.files || []).filter((f) => !r.files.some((x) => x.fileId === f.fileId)).forEach((f) => Files.remove(f.fileId));
    Vault.put('logs', r); S.lgDay = r.date; close(); App.render(); toast('紀錄已儲存'); };
}
function logFileOpen(f) { Files.url(f.fileId).then((u) => { if (!u) { toast('檔案還沒下載下來，等一下再試'); return; }
  if (f.type === 'img' || f.type === 'pdf') { kSvcView(f); return; }
  const a = document.createElement('a'); a.href = u; a.download = f.name || '附件'; document.body.appendChild(a); a.click(); a.remove(); }); }
app.addEventListener('click', (e) => {
  const b = e.target.closest('[data-lgopen],[data-lgnew],[data-lgf],[data-lgmode],[data-lgym],[data-lgday]'); if (!b) return; const d = b.dataset;
  if (d.lgopen) openLog(d.lgopen);
  else if (d.lgnew) openLog(null, d.lgnew, d.lgd || (S.view === 'log' && S.lgMode === 'cal' && S.lgDay) || localDay(), S.view === 'clients' ? S.csel : '');
  else if (d.lgf) { S.lgF = d.lgf; App.render(); }
  else if (d.lgmode) { S.lgMode = d.lgmode; App.render(); }
  else if (d.lgym) { S.lgYM = d.lgym; S.lgDay = d.lgym === localDay().slice(0, 7) ? localDay() : d.lgym + '-01'; App.render(); }
  else if (d.lgday) { S.lgDay = d.lgday; App.render(); }
});
// 試算：給年齡、性別，一次算好幾個方案（目前：美愛康泰）。費率表從業務員須知整理，匯入後加密存放，不寫在程式裡
const CALC_DISC = { 2: [[60000, 1], [40000, 0.5]], 6: [[100000, 3], [60000, 2], [20000, 1]], 8: [[75000, 3], [45000, 2], [15000, 1]] }, CALC_CAP = { 2: 2, 6: 4, 8: 4 }; // 高保費折減（看年繳化保費，美元）＋自動轉帳 1%
function calcWW(rate, budget, yrs) { // 預算（美元／年）內最大保額：每千美元一級，1 萬～330 萬
  const net = (S2) => { const g = Math.round(S2 / 10000 * rate), t = (CALC_DISC[yrs] || []).find(([m]) => g >= m), d = Math.min(CALC_CAP[yrs] || 4, 1 + (t ? t[1] : 0)); return { g, d, n: Math.round(g * (1 - d / 100)) }; };
  let S2 = Math.min(3300000, Math.floor(budget * 10000 / (rate * 0.95) / 1000) * 1000);
  while (S2 >= 10000 && net(S2).n > budget) S2 -= 1000;
  return S2 < 10000 ? null : { S: S2, ...net(S2) };
}
function calcHTML() {
  const R = (qzBank().rates || {}).WWBWWC, C = S.calc || (S.calc = { age: 30, sex: 'M', plans: [{ m: 'y', v: 6 }, { m: 'y', v: 12 }, { m: 'y', v: 50 }, { m: 'y', v: 100 }] }), tab = S.calcTab || '8';
  let fx = 32; try { fx = +localStorage.getItem('crm-fx') || 32; } catch (e) { }
  if (!R) return `<div class="qzpage calcpage"><div class="qzhd"><h1>試算</h1></div><div class="empty">還沒有費率表。按「匯入費率檔」選費率檔（.json），跟匯入題庫一樣。<br><br><button class="btn pri" data-act="qzimp">匯入費率檔</button></div><input type="file" id="qzFile" accept=".json,application/json" hidden></div>`;
  const w = (n) => n >= 10000 ? (Math.round(n / 1000) / 10).toLocaleString() + ' 萬' : Math.round(n).toLocaleString();
  const usd = (n) => n.toLocaleString() + ' 美元';
  const res = (p, yrs) => { const rate = R.years[yrs]?.[C.sex]?.[C.age]; if (!rate) return { na: `${C.age} 歲不能投保 ${yrs} 年期` };
    const r = calcWW(rate, (p.m === 'y' ? p.v * 10000 : p.v * 10000 / yrs) / fx, yrs); return r || { na: '預算不到最低保額 1 萬美元' }; };
  const lines = (r, yrs) => r.na ? `<div class="na">${r.na}</div>` : `<div class="cbig">保障 <b>${w(r.S * fx)}</b><small>${usd(r.S)}</small></div>
      <div>年繳 <b>${w(r.n * fx)}</b> <small>${usd(r.n)}・折 ${r.d}%</small></div><div>總繳 <b>${w(r.n * yrs * fx)}</b>　特傷另給 <b>${w(r.S * fx / 10)}</b></div>`;
  const card = (p, yrs) => { const r = res(p, yrs);
    const head = p.m === 'y' ? `<b>年存 ${p.v} 萬</b>${p.v <= 12 ? `<small>月存 ${w(p.v * 10000 / 12)}</small>` : ''}` : `<b>總存 ${p.v} 萬</b><small>年存 ${w(p.v * 10000 / yrs)}</small>`;
    return `<div class="ccard"><header>${head}</header>${lines(r, yrs)}</div>`; };
  const tabs = `<div class="calctabs">${[['8', '8 年期'], ['6', '6 年期'], ['custom', '自己調']].map(([k, l]) => `<button class="btn${tab === k ? ' pri' : ''}" data-calctab="${k}">${l}</button>`).join('')}</div>`;
  const inputs = `<div class="calcin"><label>年齡<input id="calcAge" data-calc="age" type="number" inputmode="numeric" min="0" max="75" value="${C.age}"></label>
    <span class="seg2">${[['M', '男'], ['F', '女']].map(([k, l]) => `<button class="btn sm${C.sex === k ? ' pri' : ''}" data-calcsex="${k}">${l}</button>`).join('')}</span>
    <label>匯率<input id="calcFx" data-calc="fx" type="number" inputmode="decimal" step="0.01" value="${fx}"></label></div>`;
  let body;
  if (tab === 'custom') body = `<table class="calct"><thead><tr><th>方案（台幣）</th><th>6 年期</th><th>8 年期</th></tr></thead><tbody>
   ${C.plans.map((p, i) => `<tr><th><span class="seg2">${[['y', '年存'], ['t', '總繳']].map(([k, l]) => `<button class="btn sm${p.m === k ? ' pri' : ''}" data-calcmode="${i}|${k}">${l}</button>`).join('')}</span><label class="camt"><input id="calcV${i}" data-calcv="${i}" type="number" inputmode="decimal" value="${p.v}"> 萬</label>${C.plans.length > 1 ? `<button class="btn sm ghost" data-calcdel="${i}" title="刪掉這個方案">✕</button>` : ''}</th>${[6, 8].map((y) => `<td>${lines(res(p, y), y)}</td>`).join('')}</tr>`).join('')}
   </tbody></table>${C.plans.length < 6 ? '<div class="calcadd"><button class="btn" data-calcadd="1">＋ 加一個方案</button></div>' : ''}`;
  else { const y = +tab; body = `<h3 class="calch">以年存為主</h3><div class="cgrid">${[6, 12, 50, 100].map((v) => card({ m: 'y', v }, y)).join('')}</div>
   <h3 class="calch">以總存為主</h3><div class="cgrid">${[50, 100, 400, 800].map((v) => card({ m: 't', v }, y)).join('')}</div>`; }
  return `<div class="qzpage${qzWide() ? ' wide' : ''} calcpage"><div class="qzhd"><h1>試算</h1><span class="qzm">美愛康泰</span><span class="qzbtns"><button class="btn sm" data-act="qzimp">匯入費率檔</button></span></div>
   <div class="calctop">${inputs}${tabs}</div>${body}
   <div class="sub calcnote">台幣＝美元 × 匯率，僅供參考。限年繳，月存只是換算。已含自動轉帳 1%、高保費折減。特傷另給＝保額 10%（第 1 年 5%）。解約金、增值回饋分享金看建議書系統。</div>
   <input type="file" id="qzFile" accept=".json,application/json" hidden></div>`;
}
const UW_DM_K = { 實支: '#2f6fb0', 日額: '#4f8fc0', 重疾: '#b5402e', 癌症: '#d9822b', 長照: '#7a4ea8', 失能: '#6b6b6b', 自費: '#a08a63' };
const UW_DM = [
  ['👁', '眼睛', '視網膜病變・白內障・青光眼・黃斑部病變', [['實支', '雷射、手術'], ['重疾', '睛智守護（眼睛退化，依條款）'], ['失能', '失明']]],
  ['🦷', '口', '牙周病', [['自費', '多半不在保障內']]],
  ['🫁', '呼吸', '肺炎・肺結核', [['日額', '住院'], ['實支', '住院雜費']]],
  ['🫘', '腎臟', '腎病變・慢性腎臟病・尿毒症', [['重疾', '長期洗腎＝重大傷病'], ['實支', '住院'], ['長照', '體力差到失能時']]],
  ['🧠', '腦', '腦梗塞・失智症', [['重疾', '腦中風後障礙（美智守護、樂鍾心等）'], ['長照', '失智、失能（美滿雙寶、樂齡守護）']]],
  ['❤️', '心臟', '心肌梗塞・狹心症', [['重疾', '急性心肌梗塞（美利甘心、樂鍾心等）'], ['實支', '心導管、支架']]],
  ['🎗', '癌症', '肝癌・胰臟癌・大腸癌', [['癌症', '癌症險（樂康愛、好康愛…）'], ['重疾', '美愛康泰特傷含癌症（重度）']]],
  ['⚡', '神經', '神經病變・麻痺', [['實支', '治療'], ['失能', '嚴重時']]],
  ['🦶', '腳', '壞疽・足部潰瘍', [['實支', '清創、住院'], ['失能', '截肢'], ['自費', '意外險不賠：這是生病，不是意外']]],
  ['🩹', '皮膚', '皮膚感染', [['實支', '住院']]],
  ['🚻', '泌尿', '泌尿道感染・排尿障礙・勃起障礙', [['實支', '住院'], ['自費', '勃起障礙多半自費']]],
  ['🩸', '血管', '高血壓・周邊動脈疾病', [['實支', '血管手術'], ['重疾', '嚴重時看特定傷病條款']]],
];
function uwDmHTML() {
  return `<div class="uwdm">${UW_DM.map(([ic, part, dz, cov]) => `<div class="uwdmc"><div class="uwdmh"><i>${ic}</i><b>${part}</b></div><div class="uwdmz">${dz}</div><div class="uwdmk">${cov.map(([k, t]) => `<span style="--k:${UW_DM_K[k]}"><b>${k}</b>${t}</span>`).join('')}</div></div>`).join('')}</div>
   <div class="uwdmleg">${Object.entries(UW_DM_K).map(([k, c]) => `<span style="--k:${c}">${k}</span>`).join('')}</div>
   <div class="uwbox"><b>已經有糖尿病，還能保嗎？</b>看控制得好不好、有沒有併發症。控制良好、沒有併發症，部分商品承保機率高（例如樂齡守護、美愛康泰）；已經併發腎病變、洗腎，大多很難（例如樂康愛案例：承保機率極低）。<b>結果一律以公司核保為準。</b></div>
   <div class="sub">保障能不能賠，以各商品條款定義為準；這張只是幫你想到「這個病會走到哪裡、哪種保障接得住」。</div>`;
}
function uwHTML() {
  const sec = (t, body, sub = '') => `<div class="sec uwsec"><h2>${t}${sub ? ` <span class="sub">${sub}</span>` : ''}</h2>${body}</div>`;
  return `<div class="uwpage"><div class="uwhead"><h1>核保重點 <span class="pill">草稿</span></h1><div class="note">只在工作手冊，不放公開網站。核保結果<b>一律以公司審核為準</b>；對客戶不說「放寬承保」、「可以除外」，只說「送公司評估」。</div></div>
   ${sec('科別對照表', `<div class="uwbodywrap">${uwBodySVG()}</div><input id="uwQ" class="uwq" placeholder="打關鍵字找，例如：洗腎、類固醇、腎臟" autocomplete="off"><div class="scroll"><table class="cftab uwtab"><tr><th>科別</th><th>簡報列為承保機率低的病</th><th>病的性質</th><th>常聽到的治療、用藥</th><th>身體系統</th></tr>${UW_DEPT.map((r) => `<tr>${r.map((c, i) => `<td>${i === 0 ? `<b>${esc(c)}</b>` : esc(c)}</td>`).join('')}</tr>`).join('')}</table></div>
    <div class="sub">見面時問：「平常有固定看哪一科嗎？」聽到上面任何一格，就先記下來，送件前跟核保確認。這張表只舉例，不是全部。</div>`, '問「固定看哪一科」最好開口')}
  ${sec('糖尿病併發症地圖', uwDmHTML(), '跟客戶聊時指著講：一種病，會用到好幾種保障')}
  <div class="uwgrid">
  ${sec('簡報案例', `<table class="cftab"><tr><th>情況</th><th>結果</th></tr>
    <tr><td>高血壓，有吃藥控制良好，沒有併發症</td><td class="uwok">承保機率高</td></tr>
    <tr><td>高血壓有吃藥，但兩年前心肌梗塞住院</td><td class="uwng">承保機率低</td></tr>
    <tr><td>良性腫瘤已手術切除，有病理報告，追蹤正常</td><td class="uwok">承保機率高</td></tr>
    <tr><td>抽吸是良性，但還沒切除，追蹤中沒變化</td><td class="uwok">可能除外承保</td></tr></table><div class="sub">重點：控制得好、沒有併發症、有報告佐證。實際仍看個案。</div>`, '美愛康泰')}
  ${sec('高齡客戶財務核保', `<div class="uwbox">高齡 ＋ 沒有固定職業收入（退休、家管、無業） ＋ 保費達新台幣 500 萬以上 → <b>要徵提動產財力證明</b></div>
    <div><b>招攬時確認三件事</b></div><div>① 投保目的：清楚嗎？保額、保費符合實際需求嗎？</div><div>② 資金來源：有沒有貸款、保單借款？</div><div>③ 繳費能力：收入、資產跟保費相當嗎？付得起續期嗎？</div>
    <div class="sub">爭議怎麼來：退休收入減少 → 生活改變 → 續期保費有壓力 → 質疑當初規劃 → 申訴。</div>`, '九工起')}
  ${sec('電訪三重點', `<div class="uwbox"><b>保費來源</b>・<b>近三個月有沒有貸款或解約</b>（含部分提領、縮小保額）・<b>投保目的</b></div>
    <table class="cftab"><tr><th>文件</th><th>保費來源</th><th>近3月貸款解約</th><th>投保目的</th></tr><tr><td>要保書</td><td>✓</td><td></td><td></td></tr><tr><td>生調表</td><td>✓</td><td>✓</td><td></td></tr><tr><td><b>財務狀況告知書</b></td><td>✓</td><td>✓</td><td>✓</td></tr><tr><td>商品應遵循事項檢核表</td><td></td><td></td><td>✓</td></tr></table>
    <div class="sub">投保文件要跟電訪結果一致。知道客戶最近有貸款或解約，事先提醒會電訪、要據實回答。</div>`)}
  ${sec('常見補全', `<div>☐ 生調表的貸款、解約勾選，跟實際一樣嗎？不一致要寫原因（誤勾、忘記告知）</div>
    <div>☐ 生調表勾了「三個月內有貸款或保單借款」→ 財告書要填<b>借款種類＋原因</b></div>
    <div>☐ 要保人未成年或沒有經濟能力（家管、退休、無業、學生）→ 財告書填<b>主要經濟來源者</b>、關係、工作、財力</div>
    <div>☐ 保費來源要改：傳統型在要保書「繳費方式」改；投資型在「生調表」改</div>`)}
  ${sec('文宣規定', `<div>① 只要提到商品的文宣、圖卡、招攬內容，<b>要先送審</b>才能用</div><div>② 疾病、體況由公司評估，結果以公司為準</div><div>③ 不說「放寬承保」、「可除外承保」</div>
    <div class="sub">保險手冊、LINE 範本只要提到具體商品，就要注意這條。</div>`)}
  ${sec('還要補的資料', `<div>☐ 健康告知書題目（最新版）→ 做「告知書對照」</div><div>☐ 商品專區完整的核保案例說明</div><div>☐ 確認這份簡報能不能公開（目前當內部資料）</div><div>☐ 你客戶最常出現的科別</div>`)}
  </div></div>`;
}
function sopHTML() {
  const q = S.q.trim(), list = notes().filter((n) => n.kind === 'sop' && sopMatch(n) && (!q || (n.title + n.body).includes(q)));
  const g = GROUPS.find((x) => x.name === S.sg);
  const tagRow = (key, cur, attr) => `<div class="chips"><span class="sub" style="align-self:center">${TAGS[key].label}</span>${tagList(key).map((t) => `<button class="chip${cur === t ? ' on' : ''}" data-${attr}="${esc(t)}">${esc(t)}</button>`).join('')}<button class="chip chipedit" data-act="edittags-${key}">⚙</button></div>`;
  return `<h1 style="display:flex;justify-content:space-between;align-items:center;gap:8px">SOP 作業流程<span class="actions" style="margin:0"><button class="btn" data-act="import">批次匯入</button><button class="btn pri" data-act="newsop">＋ 新增 SOP</button></span></h1>
  <input class="search" id="q" placeholder="搜尋" value="${esc(S.q)}" style="max-width:420px" autocomplete="off">
  ${lineFilter('nline')}<div class="chips">${['全部', ...GROUPS.map((x) => x.name), '通用'].map((x) => `<button class="chip${S.sg === x ? ' on' : ''}" data-sg="${esc(x)}">${esc(x)}</button>`).join('')}<button class="chip chipedit" data-act="editcats">⚙ 編輯分類</button></div>
  ${g ? `<div class="chips subchips">${['全部', ...g.cats].map((x) => `<button class="chip${S.sc === x ? ' on' : ''}" data-sc="${esc(x)}">${esc(x)}</button>`).join('')}</div>` : ''}
  ${tagShown('kinds', S.nline) ? tagRow('kinds', S.sk, 'sk') : ''}${tagShown('tools', S.nline) ? tagRow('tools', S.st, 'st') : ''}${tagShown('pkinds', S.nline) ? tagRow('pkinds', S.spk, 'spk') : ''}${tagShown('mkinds', S.nline) ? tagRow('mkinds', S.smk, 'smk') : ''}
  <div class="cards">${list.map((n) => { const open = S.sopOpen === n.id, long = (n.body || '').split('\n').length > 8 || (n.body || '').length > 260 || (n.images || []).length > 4; if (S.ninl === n.id) return `<div class="card sopcard open inlcard">${inlEdit(n)}${sopTplsHTML(n, null)}</div>`; return `<div class="card sopcard${open ? ' open' : ''}"><h3><span>${esc(n.title)}</span><span class="sub">${linePill(lineN(n))} ${esc(catsLabel(n))}</span></h3>${tagPills(n) ? `<div class="tagpills">${tagPills(n)}</div>` : ''}<pre>${linkify(esc(n.body))}</pre>${nimgsHTML(n, open ? 0 : 4)}${long ? `<button class="linkbtn" data-sopopen="${n.id}">${open ? '收起' : '展開全部'}</button>` : ''}${sopTplsHTML(n, null)}<div class="mini">${/https?:\/\//.test(n.body) ? `<button data-copy="${n.id}">複製</button>` : ''}<button data-share="${n.id}">分享</button><button data-editnote="${n.id}">編輯</button><button data-delnote="${n.id}">刪除</button></div></div>`; }).join('') || `<div class="empty">${notes().some((n) => n.kind === 'sop') ? '這個篩選沒有符合的 SOP。' : '還沒有流程。按右上角「＋ 新增 SOP」。'}</div>`}</div>
  `;
}
const inlEdit = (n) => `<input class="inlt" data-inl="${n.id}" data-inlk="title" value="${esc(n.title)}" placeholder="標題"><textarea class="inlb grow" data-inl="${n.id}" data-inlk="body" placeholder="內容">${esc(n.body)}</textarea>${nimgsHTML(n)}<div class="mini"><button class="pri" data-inldone="1">✓ 完成</button><button data-editfull="${n.id}">分類、圖片…</button></div>`; // 範本、SOP 在原本的格子裡直接改
function notesHTML(kind) {
  if (kind === 'sop') return sopHTML();
  const tg = GROUPS.find((x) => x.name === S.tg);
  const shown = notes().filter((n) => {
    if (n.kind !== 'tpl' || !lineOk(n, S.nline)) return false;
    const ks = catsOf(n);
    if (S.tg === '通用') { if (ks.length) return false; } else if (tg) { if (!ks.some((k) => tg.cats.includes(k))) return false; if (S.tplCat !== '全部' && !ks.includes(S.tplCat)) return false; }
    if (S.tplGroup !== '全部' && !chOf(n).includes(S.tplGroup)) return false;
    const q = S.q.trim(); return !q || (n.title + n.body).includes(q);
  });
  return `<h1 style="display:flex;justify-content:space-between;align-items:center;gap:8px">話術範本<span class="actions" style="margin:0"><button class="btn" data-act="import">批次匯入</button><button class="btn pri" data-act="newtpl">＋ 新增範本</button></span></h1>
  <input class="search" id="q" placeholder="搜尋" value="${esc(S.q)}" style="max-width:420px" autocomplete="off">
  ${lineFilter('nline')}<div class="chips">${['全部', ...GROUPS.map((x) => x.name), '通用'].map((x) => `<button class="chip${S.tg === x ? ' on' : ''}" data-tgg="${esc(x)}">${esc(x)}</button>`).join('')}<button class="chip chipedit" data-act="editcats">⚙ 編輯分類</button></div>
  ${tg ? `<div class="chips subchips">${['全部', ...tg.cats].map((x) => `<button class="chip${S.tplCat === x ? ' on' : ''}" data-tc="${esc(x)}">${esc(x)}</button>`).join('')}</div>` : ''}
  <div class="chips"><span class="sub" style="align-self:center">傳送方式</span>${TPLGROUPS.map((g) => `<button class="chip${S.tplGroup === g ? ' on' : ''}" data-tg="${esc(g)}">${esc(g)}</button>`).join('')}</div>
  <div class="cards">${shown.map((n) => S.ninl === n.id ? `<div class="card inlcard">${inlEdit(n)}</div>` : `<div class="card"><h3><span>${esc(n.title)}</span><span class="sub">${linePill(lineN(n))} ${esc(catsLabel(n))}</span></h3><div class="tagpills">${chPills(n)}</div>${sopsOf(n).map((id) => Vault.get('notes', id)).filter(Boolean).map((x) => `<div class="sub">↳ SOP：${esc(x.title)}</div>`).join('')}<pre>${linkify(esc(n.body))}</pre>${nimgsHTML(n)}<div class="mini">${kind === 'tpl' || /https?:\/\//.test(n.body) ? `<button data-copy="${n.id}">複製</button>` : ''}<button data-editnote="${n.id}">編輯</button><button data-delnote="${n.id}">刪除</button></div></div>`).join('') || `<div class="empty">${kind === 'sop' ? '還沒有流程。用下面的表單把 Notion、LINE 記事本裡的步驟加進來。' : '還沒有範本。'}</div>`}</div>
  `;
}
function quickHTML() {
  const phones = notes().filter((n) => n.kind === 'quick');
  const waiting = cases().filter((c) => c.status !== '已結案').sort((a, b) => (b.updatedAt || '').localeCompare(a.updatedAt || ''));
  return `<h1>快查</h1>
  <div class="actions qnavm"><button class="btn" data-nav="refs">${ICON.book} 理賠參考</button><button class="btn" data-nav="gifts">${ICON.gift} 送禮</button></div>
  <input class="search" id="qq" placeholder="搜尋全部 SOP、案件、範本" style="max-width:520px" autocomplete="off">
  <div id="qres"></div>
  <div class="cards">
  <div class="card"><h3>常用電話</h3>${phones.map((p) => `<div style="display:flex;justify-content:space-between;gap:8px;align-items:center"><span>${esc(p.title)}</span><span style="font-family:var(--f-num)">${esc(p.body)} <button class="btn" style="padding:2px 8px;font-size:12px" data-editnote="${p.id}">改</button></span></div>`).join('') || '<div class="sub">還沒有電話。</div>'}
   <div class="mini"><button data-act="addphone">＋ 新增電話</button></div></div>
  ${(() => { const t = localDay(), due = calls().filter((k) => k.nextDate && k.nextDate <= t && k.status !== '結案').sort((a, b) => a.nextDate.localeCompare(b.nextDate)); return due.length ? `<div class="card"><h3>今天要回撥 <span class="sub">${due.length} 位</span></h3>${due.slice(0, 6).map((k) => `<button class="item" data-gocall="${k.id}"><span class="t"><span>${esc(k.name)}</span><span class="pill ${stCls(k.status)}">${esc(k.status)}</span></span><span class="s">${k.nextDate < t ? '<span class="due">已過 ' + fmtDay(k.nextDate).slice(5) + '</span>' : '今天' + (k.nextTime ? ' ' + esc(k.nextTime) : '')}${k.source ? ' · ' + esc(k.source) : ''}</span></button>`).join('')}</div>` : ''; })()}
  <div class="card"><h3>常用</h3><button class="item" data-nav="binder"><span class="t"><span>📒 活頁簿目錄</span><span class="sub">${(() => { const d = binderData(), m = d.rows.filter((r) => r.book === d.books[0]); return `已放 ${m.filter((r) => (d.done || []).includes(r.id)).length}/${m.length}`; })()} ›</span></span><span class="s">保障本、儲蓄投資本要放的 DM，放好就打勾</span></button></div>
  <div class="card"><h3>待辦案件 <span class="sub">${waiting.length} 件</span></h3>${waiting.slice(0, 6).map((c) => `<button class="item${itemCls(c.status)}" data-gocase="${c.id}"><span class="t"><span>${esc(c.client)} · ${esc(c.title)}</span><span class="pill ${pillCls(c.status)}">${c.status}</span></span><span class="s">${esc(c.next || '未填下一步')}</span></button>`).join('') || '<div class="sub">沒有待辦。</div>'}</div>
  <div class="card"><h3>同步</h3>${syncHTML()}<div class="sub">資料加密後存在 OneDrive › 應用程式 › Work › ${esc(FOLDER)}。iPad 和手機登入同一個帳號就會自動同步。每天第一次打開會自動備份一份，保留 30 天。</div>
   <div class="actions"><button class="btn" data-act="backups">備份與還原</button><button class="btn" data-act="trash">最近刪除${Files.trashed().filter((f) => f.trashCtx).length ? ' ' + Files.trashed().filter((f) => f.trashCtx).length : ''}</button></div>
   <div class="actions"><button class="btn" data-act="import">批次匯入</button><button class="btn" data-act="exportnotes">複製新契約備註（去掉姓名）</button><button class="btn" data-act="lock">鎖定</button><button class="btn" data-act="signout">登出</button></div></div>
  </div>
  <div class="rgentry"><button class="rgdoor" data-nav="rings" aria-label="${RING_NAME}">🌳</button></div>`;
}

/* ================= 年輪：自己的成長紀錄（項目 × 時間的格子表，存在 settings 'rings'），入口藏在快查最下面 ================= */
const RING_NAME = '年輪';
const RING_ST = { done: ['完成', 'rs-done'], doing: ['進行中', 'rs-doing'], stuck: ['卡住', 'rs-stuck'], todo: ['還沒開始', 'rs-todo'] };
const RING_SEED = {
  cols: [{ k: '2026-10', l: '10 月', from: '2026-10-01', to: '2026-10-31' }, { k: '2026-11', l: '11 月', from: '2026-11-01', to: '2026-11-30' }, { k: '2026-12', l: '12 月', from: '2026-12-01', to: '2026-12-31' }, { k: '2027H1', l: '2027 上半年', from: '2027-01-01', to: '2027-06-30' }, { k: '2027H2', l: '2027 下半年', from: '2027-07-01', to: '2027-12-31' }],
  groups: [
    { id: 'g1', icon: '🛠', name: '工具', rows: [{ id: 'r1', name: '工作手冊' }, { id: 'r2', name: '保險手冊' }, { id: 'r3', name: '萬用小抄' }, { id: 'r4', name: '步驟圖' }] },
    { id: 'g2', icon: '🤝', name: '經營', rows: [{ id: 'r5', name: '服務件、未訪件' }, { id: 'r6', name: '親友' }, { id: 'r7', name: '年曆 50 份' }, { id: 'r8', name: '哥哥的人脈' }] },
    { id: 'g3', icon: '📚', name: '學習', rows: [{ id: 'r9', name: '商品研究' }, { id: 'r10', name: '早會學習' }, { id: 'r11', name: '工具書' }, { id: 'r12', name: '核保重點' }] },
  ],
  cells: {
    'r1|2026-10': { s: 'done', t: '上線', d: '掃描文件、理賠參考、客戶資料、SOP' },
    'r1|2026-11': { s: 'done', t: '掃描升級', d: '連續拍、去陰影、原圖重裁；送禮表；新契約準備清單' },
    'r1|2026-12': { s: 'done', t: '電訪問卷', d: '服務件總表、聊天地圖、下次聯絡提醒、⑥活動邀約、⑦未訪件確認；辦理紀錄加拜訪、新契約步驟；問卷加集團轉介小符號；範本可附 PDF' },
    'r1|2027H1': { s: 'doing', t: '加早會筆記', d: '早會筆記、商品測驗' },
    'r2|2026-10': { s: 'done', t: '專題頁', d: '三章專題頁上線' },
    'r2|2027H1': { s: 'doing', t: '加商品頁', d: '收進早會學到的、樂康癌等商品頁' },
    'r3|2026-12': { s: 'doing', t: '再微調', d: 'A4、A7 雙面小抄' },
    'r4|2026-12': { s: 'done', t: '做了三張', d: 'App 拜訪確認、官網變更扣款帳戶、官網保單恢復效力' },
    'r5|2026-10': { s: 'doing', t: '拿到名單', d: '200 多位服務件名單' },
    'r5|2026-11': { s: 'doing', t: '開始打', d: '電訪流程、問卷、聊天地圖邊打邊改' },
    'r5|2026-12': { s: 'done', t: '第一次約到', d: '12/1：名單 282，打過 36、接通 16、加 LINE 53、見面 2。12/6 第一次約到未訪件。' },
    'r5|2027H1': { s: 'doing', t: '健檢→建議書', d: '保單校正 → 保單健檢 → 建議書' },
    'r6|2026-12': { s: 'done', t: '第一次開口', d: '搭單位的受益人問卷親訪，第一次主動跟親友談保險' },
    'r6|2027H1': { s: 'doing', t: '帶到建議書', d: '' },
    'r7|2026-12': { s: 'doing', t: '盡力送', d: '親友、哥哥附近的小吃店、鄰居商家；這週發完已約好的' },
    'r8|2026-12': { s: 'doing', t: '送年曆', d: '請哥哥幫忙送給附近的小吃店，送得很順利' },
    'r8|2027H1': { s: 'todo', t: '老闆需求', d: '產險、團險、頭家壓箱保' },
    'r9|2026-10': { s: 'doing', t: '起草題庫', d: 'QA 和考題' },
    'r9|2026-12': { s: 'stuck', t: '答不出來', d: '客戶問很簡單的定期癌症險樂康癌，回答得支支吾吾' },
    'r9|2027H1': { s: 'doing', t: '測驗開始', d: '像 Vocal App 的測驗，樂康癌第一張' },
    'r9|2027H2': { s: 'todo', t: '開口有底氣', d: '' },
    'r10|2026-11': { s: 'doing', t: '核保簡報', d: '115H2 核保簡報筆記，放在核保重點草稿' },
    'r10|2026-12': { s: 'doing', t: '想格式', d: '12/7 國泰新聞當範例：一句重點 → 怎麼跟客戶說 → 適合誰 → 一題測驗 → 收進哪裡' },
    'r10|2027H1': { s: 'todo', t: '每天記', d: '官方 CSN 每日新聞、主管專題、同事舉績分享' },
    'r11|2026-11': { s: 'doing', t: '開始', d: '儲蓄・投資：活頁簿＋手冊第四章' },
    'r11|2026-12': { s: 'stuck', t: '等主管', d: '等主管決定放哪幾張商品' },
    'r12|2026-11': { s: 'doing', t: '草稿', d: '' },
    'r12|2026-12': { s: 'stuck', t: '等資料', d: '健康告知書題目、核保案例、常見科別' },
  },
  mood: {
    '2026-11': { t: '有聊天地圖了', d: '從一剛開始不知道聊甚麼，到現在有聊天地圖。雖然還沒實踐，至少我開始了，也有想法了。' },
    '2026-12': { t: '延伸信心了', d: '雖然今天沒有成功見到客戶……但是我已經延伸信心了。\n終於第一次主動跟親友談保險相關的東西。\n他們把年曆掛在家裡，我會很開心的。\n樂康癌回答得支支吾吾，有夠丟臉。\n所以我多了電訪、約訪 App、流程小抄和經驗！開心。' },
  },
};
const RING_ADD2 = { // 往前補：10 月以前跟國泰有關的事（只補沒有的欄、列、格子，不蓋掉自己改過的）
  cols: [{ k: 'pre6', l: '6 月前', from: '2026-01-01', to: '2026-05-31' }, { k: '2026-06', l: '6 月', from: '2026-06-01', to: '2026-06-30' }, { k: '2026-0708', l: '7–8 月', from: '2026-07-01', to: '2026-08-31' }, { k: '2026-09', l: '9 月', from: '2026-09-01', to: '2026-09-30' }],
  rows: [['g1', { id: 'p1', name: '自己的 DM' }]],
  groups: [{ id: 'gp', icon: '🎤', name: '活動・曝光', rows: [{ id: 'p2', name: 'Podcast' }, { id: 'p3', name: '年度活動' }] }],
  cells: {
    'p1|pre6': { s: 'done', t: '自己做 DM', d: '自己做給客戶看的 DM（月份可以再改）' },
    'p2|pre6': { s: 'done', t: '找同事錄', d: '很多集是找同事一起錄的（月份可以再改）' },
    'r5|2026-06': { s: 'done', t: '開始寄信函', d: '6 月開始寄服務件信函' },
    'r5|2026-0708': { s: 'doing', t: '持續寄信', d: '' },
    'r5|2026-09': { s: 'doing', t: '持續寄信', d: '' },
    'p3|2026-0708': { s: 'done', t: '趣味競賽', d: '7、8 月公司年度活動' },
    'p3|2026-10': { s: 'done', t: '綜藝大賞', d: '10、11 月公司年度活動' },
    'p3|2026-11': { s: 'done', t: '綜藝大賞', d: '' },
  },
};
function ringMigrate(r) { // 回傳 true＝有補東西
  if ((r.v || 1) >= 2) return false;
  RING_ADD2.cols.forEach((c) => { if (!r.cols.some((x) => x.k === c.k)) r.cols.push({ ...c }); });
  r.cols.sort((a, b) => (a.from || '9').localeCompare(b.from || '9'));
  const has = (id) => r.groups.some((g) => g.rows.some((x) => x.id === id));
  RING_ADD2.rows.forEach(([gid, row]) => { const g = r.groups.find((x) => x.id === gid) || r.groups[0]; if (g && !has(row.id)) g.rows.unshift({ ...row }); });
  RING_ADD2.groups.forEach((g) => { if (!r.groups.some((x) => x.id === g.id)) r.groups.push(JSON.parse(JSON.stringify(g))); });
  r.cells = r.cells || {}; Object.entries(RING_ADD2.cells).forEach(([k, v]) => { if (!r.cells[k]) r.cells[k] = { ...v }; });
  r.v = 2; return true;
}
function ringData() { const r = Vault.get('settings', 'rings'); if (r && r.cols) { if (ringMigrate(r)) Vault.put('settings', r); return r; } const d = { id: 'rings', ...JSON.parse(JSON.stringify(RING_SEED)) }; ringMigrate(d); return d; }
function ringSave(d) { Vault.put('settings', { ...d, id: 'rings' }); }
function ringNow(d) { const t = localDay(); return (d.cols.find((c) => c.from <= t && t <= c.to) || {}).k; }
function ringsHTML() {
  const d = ringData(), now = ringNow(d), cols = d.cols;
  const cell = (rid, c) => { const x = d.cells[rid + '|' + c.k]; const cls = x ? (RING_ST[x.s] || RING_ST.todo)[1] : 'rs-empty';
    return `<button type="button" class="rgc ${cls}${c.k === now ? ' now' : ''}" data-rgc="${rid}|${c.k}" title="${esc(x?.d || '')}">${x ? esc(x.t || (RING_ST[x.s] || [''])[0]) : ''}${x?.d ? '<i class="rgdot"></i>' : ''}</button>`; };
  const moodCell = (c) => { const m = d.mood?.[c.k]; return `<button type="button" class="rgc rgmood${c.k === now ? ' now' : ''}" data-rgm="${c.k}" title="${esc(m?.d || '')}">${m ? `💬 ${esc(m.t)}` : ''}</button>`; };
  return `<div class="rghead"><h1>${RING_NAME}</h1><div class="rglegend">${Object.values(RING_ST).map(([l, c]) => `<span class="rgc ${c}">${l}</span>`).join('')}</div><span class="sub rghint">點格子改；有小點＝有細節</span><span class="rgbtns"><button class="btn" data-nav="quick">‹ 快查</button><button class="btn" data-act="rgaddcol">＋ 加一欄</button></span></div>
  <div class="rgwrap"><div class="rggrid" style="--n:${cols.length}">
   <div class="rgh rgcorner"></div>${cols.map((c) => `<button type="button" class="rgh${c.k === now ? ' now' : ''}" data-rgcol="${c.k}"><b>${esc(c.l)}</b>${c.k === now ? '<small>現在</small>' : ''}</button>`).join('')}
   ${d.groups.map((g) => `<div class="rgg">${esc(g.icon || '')} ${esc(g.name)}<button type="button" class="rgadd" data-rgaddrow="${g.id}" aria-label="在${esc(g.name)}加一列">＋</button></div>${g.rows.map((r) => `<button type="button" class="rgn" data-rgrow="${g.id}|${r.id}">${esc(r.name)}</button>${cols.map((c) => cell(r.id, c)).join('')}`).join('')}`).join('')}
   <div class="rgg">💬 我</div><div class="rgn rgmn">這個時候的我</div>${cols.map(moodCell).join('')}
  </div></div>`;
}
function ringEdit(key, isMood) { // 點格子：狀態＋格子裡的短字＋細節
  const d = ringData(), x = isMood ? (d.mood?.[key] || {}) : (d.cells[key] || {}), [rid, ck] = isMood ? ['', key] : key.split('|');
  const row = d.groups.flatMap((g) => g.rows).find((r) => r.id === rid), col = d.cols.find((c) => c.k === ck);
  let st = x.s || (isMood ? '' : 'doing');
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${isMood ? '💬 這個時候的我' : esc(row?.name || '')} · ${esc(col?.l || '')}</h2>${(isMood ? d.mood?.[key] : d.cells[key]) ? '<button class="btn danger" id="rgDel">清空</button>' : ''}<button class="btn" id="rgX">取消</button><button class="btn pri" id="rgOk">儲存</button></div>
   <div class="ovbody" style="flex-direction:column;max-width:640px;margin:0 auto;width:100%">
    ${isMood ? '' : `<div class="f">狀態</div><div class="rgpick" id="rgSt">${Object.entries(RING_ST).map(([k, [l, c]]) => `<button type="button" class="rgc ${c}${st === k ? ' rgsel' : ''}" data-s="${k}">${l}</button>`).join('')}</div>`}
    <label class="f">${isMood ? '一句話（格子裡顯示）' : '格子裡的字（兩三個字就好）'}<input type="text" id="rgT" value="${esc(x.t || '')}" maxlength="12" placeholder="${isMood ? '例：延伸信心了' : '例：第一次約到'}"></label>
    <label class="f">${isMood ? '那時候說的話' : '細節'}<textarea id="rgD" class="grow" rows="5" placeholder="${isMood ? '當下的心情，原本怎麼說就怎麼寫' : '做了什麼、卡在哪、下一步'}">${esc(x.d || '')}</textarea></label></div></div>`;
  ov.querySelectorAll('#rgSt [data-s]').forEach((b) => (b.onclick = () => { st = b.dataset.s; ov.querySelectorAll('#rgSt [data-s]').forEach((y) => y.classList.toggle('rgsel', y === b)); }));
  $('rgX').onclick = () => { ov.innerHTML = ''; };
  if ($('rgDel')) $('rgDel').onclick = () => { if (isMood) delete d.mood[key]; else delete d.cells[key]; ringSave(d); ov.innerHTML = ''; App.render(); };
  $('rgOk').onclick = () => { const t = $('rgT').value.trim(), dd = $('rgD').value.trim();
    if (isMood) { d.mood = d.mood || {}; if (t || dd) d.mood[key] = { t: t || dd.slice(0, 8), d: dd }; else delete d.mood[key]; }
    else d.cells[key] = { s: st, t, d: dd };
    ringSave(d); ov.innerHTML = ''; App.render(); };
  setTimeout(() => $('rgT')?.focus(), 50);
}
function ringRow(gid, rid) { // 改名、刪除，或在這組加一列
  const d = ringData(), g = d.groups.find((x) => x.id === gid); if (!g) return; const r = rid ? g.rows.find((x) => x.id === rid) : null;
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${r ? '這一列' : '在「' + esc(g.name) + '」加一列'}</h2>${r ? '<button class="btn danger" id="rgDel">刪除這一列</button>' : ''}<button class="btn" id="rgX">取消</button><button class="btn pri" id="rgOk">儲存</button></div>
   <div class="ovbody" style="flex-direction:column;max-width:520px;margin:0 auto;width:100%"><label class="f">名稱<input type="text" id="rgN" value="${esc(r?.name || '')}" placeholder="例：轉介紹"></label></div></div>`;
  $('rgX').onclick = () => { ov.innerHTML = ''; };
  if ($('rgDel')) $('rgDel').onclick = (e) => { if (!armConfirm(e.currentTarget, '再按一次刪除（格子內容也會刪）')) return; g.rows = g.rows.filter((x) => x !== r); Object.keys(d.cells).forEach((k) => { if (k.startsWith(r.id + '|')) delete d.cells[k]; }); ringSave(d); ov.innerHTML = ''; App.render(); };
  $('rgOk').onclick = () => { const n = $('rgN').value.trim(); if (!n) { ov.innerHTML = ''; return; } if (r) r.name = n; else g.rows.push({ id: uid(), name: n }); ringSave(d); ov.innerHTML = ''; App.render(); };
  setTimeout(() => $('rgN')?.focus(), 50);
}
function ringCol(ck) { // 加一欄或改欄名、日期
  const d = ringData(), c = ck ? d.cols.find((x) => x.k === ck) : null, last = d.cols.at(-1);
  const nx = (() => { if (c || !last) return { l: '', from: '', to: '' }; const s = new Date(last.to + 'T00:00:00'); s.setDate(s.getDate() + 1); const f = s.toISOString().slice(0, 10), e = new Date(s.getFullYear(), s.getMonth() + 1, 0); return { l: `${s.getMonth() + 1} 月`, from: f, to: `${e.getFullYear()}-${String(e.getMonth() + 1).padStart(2, '0')}-${String(e.getDate()).padStart(2, '0')}` }; })();
  const v = c || nx;
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${c ? '這一欄' : '加一欄'}</h2>${c ? '<button class="btn danger" id="rgDel">刪除這一欄</button>' : ''}<button class="btn" id="rgX">取消</button><button class="btn pri" id="rgOk">儲存</button></div>
   <div class="ovbody" style="flex-direction:column;max-width:520px;margin:0 auto;width:100%"><label class="f">欄名<input type="text" id="rgL" value="${esc(v.l)}" placeholder="例：1 月、2027 上半年"></label>
    <div class="grid2"><label class="f">從<input type="date" id="rgF" value="${esc(v.from)}"></label><label class="f">到<input type="date" id="rgE" value="${esc(v.to)}"></label></div><div class="sub">今天落在哪一欄，那一欄就會加框標「現在」。</div></div></div>`;
  $('rgX').onclick = () => { ov.innerHTML = ''; };
  if ($('rgDel')) $('rgDel').onclick = (e) => { if (!armConfirm(e.currentTarget, '再按一次刪除（這欄格子也會刪）')) return; d.cols = d.cols.filter((x) => x !== c); Object.keys(d.cells).forEach((k) => { if (k.endsWith('|' + c.k)) delete d.cells[k]; }); if (d.mood) delete d.mood[c.k]; ringSave(d); ov.innerHTML = ''; App.render(); };
  $('rgOk').onclick = () => { const l = $('rgL').value.trim(), f = $('rgF').value, e = $('rgE').value; if (!l) { ov.innerHTML = ''; return; }
    if (c) Object.assign(c, { l, from: f, to: e }); else d.cols.push({ k: uid(), l, from: f, to: e });
    d.cols.sort((a, b) => (a.from || '9').localeCompare(b.from || '9')); ringSave(d); ov.innerHTML = ''; App.render(); };
  setTimeout(() => $('rgL')?.focus(), 50);
}

/* ================= 活頁簿目錄：DM 活頁簿要放什麼、放好打勾（存在 settings 'binder'） ================= */
const BINDER_SEED = {"cats": {"idea": ["觀念", "--c-idea", 1], "low1": ["底層・實支", "--c-low", 2], "low2": ["底層・日額、手術", "--c-low", 2], "low3": ["底層・意外", "--c-low", 2], "mid1": ["中層・重疾", "--c-mid", 3], "mid2": ["中層・癌症", "--c-mid", 3], "top": ["頂層・長照", "--c-top", 4], "life": ["壽險", "--c-life", 4], "old": ["55 歲起・樂系列", "--c-old", 5], "back": ["封底", "--c-back", 5], "save": ["儲蓄", "--c-save"], "inv": ["投資型", "--c-save"]}, "books": ["保障本", "儲蓄投資本"], "rows": [{"id": "r30", "book": "儲蓄投資本", "cat": "idea", "name": "先保障、後理財", "sub": "用公司 DM", "q": null}, {"id": "r31", "book": "儲蓄投資本", "cat": "idea", "name": "儲蓄型和投資型差在哪", "sub": "用公司 DM", "q": null}, {"id": "r32", "book": "儲蓄投資本", "cat": "idea", "name": "投資型保單重點", "sub": "用公司 DM", "q": null}, {"id": "r33", "book": "儲蓄投資本", "cat": "save", "name": "繽利101", "sub": "台幣利變終身壽險", "q": 1}, {"id": "r34", "book": "儲蓄投資本", "cat": "save", "name": "豪美利101", "sub": "美元利變終身壽險", "q": 1}, {"id": "r35", "book": "儲蓄投資本", "cat": "inv", "name": "你常賣的投資型 DM", "sub": "", "q": null}, {"id": "r5", "book": "保障本", "cat": "idea", "name": "🌳保障金三角", "sub": "用公司金三角 DM", "q": null}, {"id": "r0", "book": "保障本", "cat": "idea", "name": "人生城堡：想守什麼", "sub": "用公司 DM", "q": null}, {"id": "r1", "book": "保障本", "cat": "idea", "name": "守不住會怎樣", "sub": "用公司 DM", "q": null}, {"id": "r2", "book": "保障本", "cat": "idea", "name": "保險是什麼", "sub": "用公司 DM", "q": null}, {"id": "r3", "book": "保障本", "cat": "idea", "name": "四大投保金律", "sub": "用公司 DM", "q": null}, {"id": "r4", "book": "保障本", "cat": "idea", "name": "需要買多少", "sub": "用公司 DM", "q": null}, {"id": "r36", "book": "保障本", "cat": "idea", "name": "🌳健保協同商保", "sub": "", "q": null}, {"id": "r37", "book": "保障本", "cat": "idea", "name": "🌳退休", "sub": "", "q": null}, {"id": "r38", "book": "保障本", "cat": "idea", "name": "🌳醫療補給站", "sub": "", "q": null}, {"id": "r39", "book": "保障本", "cat": "idea", "name": "🌳長照觀念", "sub": "", "q": null}, {"id": "r6", "book": "保障本", "cat": "low1", "name": "新實全心意PLUS", "sub": "實支、日額擇優", "q": 2}, {"id": "r7", "book": "保障本", "cat": "low1", "name": "超實在", "sub": "自負額實支", "q": 2}, {"id": "r8", "book": "保障本", "cat": "low1", "name": "倍愛醫靠 A 型", "sub": "繳費期內日額、期滿轉實支", "q": 3}, {"id": "r9", "book": "保障本", "cat": "low1", "name": "倍愛醫靠 B 型", "sub": "70 歲起轉實支", "q": 3}, {"id": "r11", "book": "保障本", "cat": "low3", "name": "超全方位傷害", "sub": "", "q": 1}, {"id": "r12", "book": "保障本", "cat": "low3", "name": "新金骨力", "sub": "骨折、脫臼", "q": 1}, {"id": "r10", "book": "保障本", "cat": "low2", "name": "新真大心PLUS", "sub": "日額 × 手術倍數", "q": 2}, {"id": "r13", "book": "保障本", "cat": "mid1", "name": "新鍾心滿福", "sub": "見卡理賠", "q": 2}, {"id": "r16", "book": "保障本", "cat": "mid2", "name": "IN康愛", "sub": "胸腔癌加倍", "q": 1}, {"id": "r17", "book": "保障本", "cat": "mid2", "name": "好豪康愛", "sub": "", "q": 2}, {"id": "r14", "book": "保障本", "cat": "mid2", "name": "醫護康愛", "sub": "一次金＋療程", "q": 2}, {"id": "r22", "book": "保障本", "cat": "top", "name": "睛智守護", "sub": "療程＋分期", "q": 1}, {"id": "r19", "book": "保障本", "cat": "top", "name": "安心守護 A 型", "sub": "", "q": 3}, {"id": "r20", "book": "保障本", "cat": "top", "name": "安心守護 B 型", "sub": "", "q": 3}, {"id": "r23", "book": "保障本", "cat": "life", "name": "IN享愛", "sub": "定期壽險", "q": 1}, {"id": "r26", "book": "保障本", "cat": "old", "name": "樂享平安", "sub": "意外", "q": 2}, {"id": "r25", "book": "保障本", "cat": "old", "name": "樂順心", "sub": "手術", "q": 2}, {"id": "r24", "book": "保障本", "cat": "old", "name": "樂心安", "sub": "住院", "q": 3}, {"id": "r15", "book": "保障本", "cat": "old", "name": "樂康愛", "sub": "", "q": 2}, {"id": "r21", "book": "保障本", "cat": "old", "name": "樂齡守護", "sub": "", "q": 3}, {"id": "r27", "book": "保障本", "cat": "old", "name": "樂鍾心", "sub": "特定傷病", "q": 1}, {"id": "r28", "book": "保障本", "cat": "back", "name": "理賠文件清單", "sub": "", "q": 1}, {"id": "r29", "book": "保障本", "cat": "back", "name": "T 字帳空白頁", "sub": "", "q": 1}], "done": ["r6", "r10", "r26", "r15", "r13", "r16", "r17"]};
const BD_COLORS = { '--c-idea': '#B07A1E', '--c-low': '#3E7CB1', '--c-mid': '#C0662B', '--c-top': '#7A5BA6', '--c-life': '#2F7D5B', '--c-old': '#8A6A3A', '--c-back': '#6B6B6B', '--c-save': '#1E6F8E', '--c-other': '#7D7D7D' };
const BD_PDF = [["倍愛醫靠A型", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-reimbursement-benefits/FG3_DM.pdf"]], ["倍愛醫靠B型", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-reimbursement-benefits/FG4_DM.pdf"]], ["安心守護A型", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-long-term-care/VSC_DM.pdf"]], ["安心守護B型", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-long-term-care/VSD_DM.pdf"]], ["豪美利101", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/life-caring/WZC_DM.pdf"]], ["保險是什麼", ["../docs/CNHI/dm.pdf"]], ["需要買多少", ["../docs/C321/dm.pdf"]], ["醫療補給站", ["../docs/CMED/dm.pdf"]], ["28000", ["../docs/CK28/dm.pdf"]], ["新實全心意", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-reimbursement-benefits/CV4_DM.pdf"]], ["新鍾心滿福", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-illness/ZCO_DM.pdf"]], ["繽利101", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/life-caring/CCA_DM.pdf"]], ["人生城堡", ["../docs/CK28/dm.pdf"]], ["健保協同", ["../docs/CNHI/dm.pdf"]], ["四大投保", ["../docs/A14/dm.pdf"]], ["長照觀念", ["../docs/CLTC/dm.pdf"]], ["好豪康愛", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-illness/FMC_DM.pdf", "https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-illness/MFB_DM.pdf"]], ["新真大心", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-surgery/B94_DM.pdf"]], ["IN康愛", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-illness/DQ1_DM.pdf"]], ["樂齡守護", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-long-term-care/LCCLCD_DM.pdf"]], ["睛智守護", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-illness/LDALDB_DM.pdf"]], ["超全方位", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/accident/XB7XB8XB9_DM.pdf"]], ["新金骨力", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/accident/XJ2_DM.pdf"]], ["IN享愛", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/life-caring/DX4_DM.pdf"]], ["醫護康愛", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-illness/DPC_DM.pdf"]], ["樂享平安", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/accident/GI2_DM.pdf"]], ["守不住", ["../docs/A12/dm.pdf"]], ["321", ["../docs/C321/dm.pdf"]], ["樂康愛", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-illness/DQB_DM.pdf"]], ["好康愛", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-illness/FMC_DM.pdf"]], ["豪康愛", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-illness/MFB_DM.pdf"]], ["超實在", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-reimbursement-benefits/WV4_DM.pdf"]], ["樂順心", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-surgery/DTFDTG_DM.pdf"]], ["樂心安", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-surgery/DCCDCD_DM.pdf"]], ["樂鍾心", ["https://www.cathaylife.com.tw/official/content/dam/cathaylife-official/files/products/health-illness/SC2_DM.pdf"]], ["退休", ["../docs/CRET/dm.pdf"]]]; // 活頁簿：名稱含關鍵字 → 可列印的 PDF（觀念 DM 放在公開網站 docs/，商品 DM 連官網）
function bdPdf(r) { const n = (r.name || '').replace(/[\s🌳]/g, '').replace(/PLUS/i, ''); const hit = BD_PDF.find(([k]) => n.includes(k)); return hit ? hit[1] : []; }
const BD_DEFCOL = { idea: 1, low1: 2, low2: 2, low3: 2, mid1: 3, mid2: 3, top: 4, life: 4, old: 5, back: 5, save: 2, inv: 3 };
let BD = { book: null, hide: false, edit: false, draft: null };
function binderMigrate(b) { // 第 1 步：觀念欄照手冊第一章排，每節配一份紙本（2026/11/4）
  if (b.mig >= 1) return b;
  const IDEA = [['r0', '人生城堡：想守什麼', '🌳 公司 DM：28000'], ['r1', '守不住會怎樣', '手冊印一頁'], ['r2', '保險是什麼', '🌳 公司 DM：健保協同商保'], ['r3', '四大投保金律', '手冊印一頁'], ['r4', '需要買多少', '🌳 公司 DM：321+1'], ['r5', '🌳保障金三角', '🌳 公司 DM']];
  const done = new Set(b.done || []); if (done.has('r36')) done.add('r2');
  const keep = b.rows.filter((r) => !(r.book === '保障本' && (IDEA.some(([id]) => id === r.id) || r.id === 'r36')));
  const firstIdx = keep.findIndex((r) => r.book === '保障本'); const head = IDEA.map(([id, name, sub]) => ({ id, book: '保障本', cat: 'idea', name, sub, q: null }));
  const rest = keep.filter((r) => r.book === '保障本'), others = keep.filter((r) => r.book !== '保障本');
  b.rows = [...others, ...head, ...rest]; b.done = [...done].filter((x) => x !== 'r36'); b.mig = 1; Vault.put('settings', b); return b;
}
function binderMigrate2(b) { // 第 2 步：公司觀念 DM 放到它那一層最前面（2026/11/4）
  if (b.mig >= 2) return b;
  b.cats.lowi = b.cats.lowi || ['底層・觀念', '--c-low', 2]; b.cats.topi = b.cats.topi || ['頂層・觀念', '--c-top', 4];
  const take = (id) => { const i = b.rows.findIndex((r) => r.id === id); return i < 0 ? null : b.rows.splice(i, 1)[0]; };
  const put = (row, before) => { const i = b.rows.findIndex(before); i < 0 ? b.rows.push(row) : b.rows.splice(i, 0, row); };
  const med = take('r38'), ltc = take('r39'), ret = take('r37');
  if (med) put({ ...med, cat: 'lowi', sub: med.sub || '🌳 公司 DM' }, (r) => r.book === '保障本' && /^low/.test(r.cat));
  if (ltc) put({ ...ltc, cat: 'topi', sub: ltc.sub || '🌳 公司 DM' }, (r) => r.book === '保障本' && (r.cat === 'top' || r.cat === 'life'));
  if (ret) put({ ...ret, book: '儲蓄投資本', cat: 'idea', sub: ret.sub || '🌳 公司 DM' }, (r) => r.book === '儲蓄投資本');
  b.mig = 2; Vault.put('settings', b); return b;
}
function binderData() { const b = Vault.get('settings', 'binder'); if (b && b.rows) return binderMigrate2(binderMigrate(b)); return binderMigrate2(binderMigrate({ id: 'binder', ...JSON.parse(JSON.stringify(BINDER_SEED)) })); }
const bdCat = (k, d) => d.cats[k] || ['未分類', '--c-other'];
const bdCol = (k, d) => bdCat(k, d)[2] || BD_DEFCOL[k] || 5;
const bdSheets = (a) => a.reduce((t, r) => t + (r.q || 0), 0);
function binderHTML() {
  const base = binderData(), d = BD.edit ? BD.draft : base, done = new Set(d.done || []);
  if (!BD.book || !d.books.includes(BD.book)) BD.book = d.books[0];
  const mine = d.rows.filter((r) => r.book === BD.book), cats = []; mine.forEach((r) => { if (!cats.includes(r.cat)) cats.push(r.cat); });
  const card = (c) => { const all = mine.filter((r) => r.cat === c), rs = BD.edit ? all : all.filter((r) => !BD.hide || !done.has(r.id)); if (!BD.edit && !rs.length) return ''; const [cl, cv] = bdCat(c, d);
    return `<div class="bdcard" data-bcat="${c}"><div class="bdch">${BD.edit ? '<span class="bdcg" aria-label="按住拖曳整張卡">⠿</span>' : ''}<i style="background:${BD_COLORS[cv] || '#7D7D7D'}"></i>${BD.edit ? `<input type="text" id="bdcat-${c}" data-bdcat="${c}" value="${esc(cl)}" aria-label="分類名稱">` : esc(cl)}<small>${all.filter((r) => done.has(r.id)).length}/${all.length}・${bdSheets(all)} 張</small></div><div class="bdits">
     ${rs.map((r) => BD.edit
      ? `<div class="bdit ed" data-bid="${r.id}"><span class="bdg" aria-label="按住拖曳">⠿</span><span class="bdtwo"><input type="text" id="bdn-${r.id}" data-bf="name" value="${esc(r.name)}" placeholder="名稱" aria-label="名稱"><input class="sb" type="text" id="bds-${r.id}" data-bf="sub" value="${esc(r.sub)}" placeholder="小字（可空白）" aria-label="說明"></span><input class="qq" type="text" inputmode="numeric" id="bdq-${r.id}" data-bf="q" value="${r.q ?? ''}" placeholder="—" aria-label="張數"><button type="button" class="bdx" data-bdel="${r.id}" aria-label="刪除">✕</button></div>`
      : `<label class="bdit${done.has(r.id) ? ' got' : ''}" for="bdc-${r.id}"><input type="checkbox" id="bdc-${r.id}" data-bdone="${r.id}"${done.has(r.id) ? ' checked' : ''}><span class="bdnm" title="${esc(r.name + (r.sub ? '・' + r.sub : ''))}">${esc(r.name)}${r.sub ? `<small>${esc(r.sub)}</small>` : ''}</span>${bdPdf(r).map((u, i, a) => `<a class="bdpr" href="${esc(u)}" target="_blank" rel="noopener" aria-label="打開 ${esc(r.name)} 的 DM 列印">🖨${a.length > 1 ? i + 1 : ''}</a>`).join('')}<span class="bdq">${r.q ?? '—'}</span></label>`).join('')}</div>
     ${BD.edit ? `<button type="button" class="bdadd" data-badd="${c}">＋ 加一項</button>` : ''}</div>`; };
  const n = Math.max(1, ...cats.map((c) => bdCol(c, d))); let cols = '';
  for (let i = 1; i <= n; i++) cols += `<div class="bdcol" data-bcol="${i}">${cats.filter((c) => bdCol(c, d) === i).map(card).join('')}${BD.edit && i === n ? '<button type="button" class="bdcard bdnew bdadd" data-badd="__new">＋ 新增一個分類</button>' : ''}</div>`;
  return `<div class="colhead"><h1>活頁簿目錄 <span style="display:flex;gap:6px;flex-wrap:wrap"><button class="btn" data-nav="quick">‹ 快查</button>${BD.edit ? '' : `<button class="btn${BD.hide ? ' pri' : ''}" data-act="bdhide">只看還沒放的</button>`}<button class="btn${BD.edit ? ' pri' : ''}" data-act="bdedit">${BD.edit ? '✓ 改好了' : '✎ 增減項目'}</button></span></h1>
   <div class="chips">${d.books.map((b) => `<button class="chip${BD.book === b ? ' on' : ''}" data-bbook="${esc(b)}">${esc(b)}</button>`).join('')}<span class="sub" style="align-self:center">${mine.length} 項・約 <b>${bdSheets(mine)}</b> 張・已放 <b>${mine.filter((r) => done.has(r.id)).length}/${mine.length}</b>・還要放約 <b>${bdSheets(mine.filter((r) => !done.has(r.id)))}</b> 張</span></div>
   ${BD.edit ? '<div class="note">點字直接改；按住項目左邊 ⠿ 拖曳換順序，拖到別張卡就換分類；按住卡片標題的 ⠿ 整張卡換位置、也可以拖到別欄；✕ 按兩次刪除；改完按「✓ 改好了」。</div>' : ''}</div>
  <div class="bdgrid${BD.edit ? ' editing' : ''}" style="--n:${n}">${cols || '<div class="empty">這一本都放好了。</div>'}</div>
  <div class="sub" style="margin-top:6px">由左到右：觀念 → 底層 → 中層 → 頂層・壽險 → 其他，欄內由上往下，就是活頁簿翻頁的順序。張數是官網 PDF 雙面印刷估算。</div>`;
}
function binderSave(d) { Vault.put('settings', { ...d, id: 'binder' }); }
function binderAddCat(name) { const d = BD.draft, k = 'c' + Date.now().toString(36), n = Math.max(1, ...Object.keys(d.cats).map((c) => bdCol(c, d))); d.cats[k] = [name, '--c-other', n]; return k; }
function binderWire() { // 拖曳：項目、整張卡
  const g = app.querySelector('.bdgrid'); if (!g || !BD.edit) return;
  g.onpointerdown = (e) => {
    const ih = e.target.closest('.bdg'), ch = e.target.closest('.bdcg'); if (!ih && !ch) return; e.preventDefault();
    const el = ih ? ih.closest('.bdit') : ch.closest('.bdcard'); el.classList.add('dragging');
    const mv = (ev) => { const u = document.elementFromPoint(ev.clientX, ev.clientY); if (!u) return;
      if (ih) { const t = u.closest('.bdit'); if (t && t !== el && g.contains(t)) { const r = t.getBoundingClientRect(); ev.clientY > r.top + r.height / 2 ? t.after(el) : t.before(el); return; }
        const cd = u.closest('.bdcard[data-bcat]'); if (cd && !t) { const box = cd.querySelector('.bdits'); u.closest('.bdch') ? box.prepend(el) : (!box.contains(el) && box.append(el)); } return; }
      const t = u.closest('.bdcard[data-bcat]'); if (t && t !== el && g.contains(t)) { const r = t.getBoundingClientRect(); ev.clientY > r.top + r.height / 2 ? t.after(el) : t.before(el); return; }
      const col = u.closest('.bdcol'); if (col && !t && !col.contains(el)) { const nb = col.querySelector('.bdnew'); nb ? col.insertBefore(el, nb) : col.appendChild(el); } };
    const up = () => { window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up); el.classList.remove('dragging');
      const d = BD.draft, order = [];
      g.querySelectorAll('.bdcol').forEach((col) => { const i = +col.dataset.bcol; col.querySelectorAll('.bdcard[data-bcat]').forEach((cd) => { const k = cd.dataset.bcat, c = bdCat(k, d); d.cats[k] = [c[0], c[1], i];
        if (ih) cd.querySelectorAll('.bdit[data-bid]').forEach((it) => { const r = d.rows.find((x) => x.id === it.dataset.bid); if (r) { r.cat = k; order.push(r); } });
        else d.rows.filter((r) => r.book === BD.book && r.cat === k).forEach((r) => order.push(r)); }); });
      d.rows = [...d.rows.filter((r) => r.book !== BD.book), ...order]; App.render(); };
    window.addEventListener('pointermove', mv); window.addEventListener('pointerup', up); window.addEventListener('pointercancel', up);
  };
}

/* ---------- 縮圖 ---------- */
// 文件上用筆畫的記號（畫筆、圈選），座標都是 0~1 的比例，跟原圖分開存
const MARK_COLORS = ['#E53935', '#1E6FD9', '#2E9E4F', '#F2A900', '#111111'];
/* ---------- 印章：文字章、標籤長條、圓章、色塊、大括號、底線（座標 0~1，跟原圖分開存） ---------- */
const STAMP_FONT = '"PingFang TC","Noto Sans TC","Microsoft JhengHei",sans-serif';
const STAMP_COLORS = ['#E24B4A', '#185FA5', '#0F6E56', '#D85A30', '#BA7517', '#993556', '#2B2724', '#FAC775', '#9FE1CB', '#F4C0D1', '#C0DD97', '#B5D4F4'];
const STAMP_KINDS = [['text', '文字'], ['uline', '文字＋底線'], ['tag', '標籤長條'], ['dot', '圓章'], ['hl', '色塊'], ['brace', '大括號'], ['line', '底線']];
const STAMP_DEFAULT = [
  ['險種', [['text', '壽險', '#0F6E56'], ['text', '意外', '#E24B4A'], ['text', '疾病', '#185FA5'], ['text', '實支', '#185FA5'], ['text', '住院', '#185FA5'], ['text', '手術', '#185FA5'], ['text', '骨折', '#E24B4A'], ['text', '無呼吸', '#185FA5'], ['text', '癌／重大', '#D85A30'], ['text', '長照', '#0F6E56']]],
  ['保障', [['uline', '意外', '#E24B4A'], ['uline', '疾病', '#185FA5']]],
  ['期間', [['text', '定期', '#185FA5'], ['text', '終身', '#185FA5'], ['dot', '定', '#185FA5'], ['dot', '終', '#1D9E75'], ['text', '繳費期間', '#D85A30']]],
  ['標籤', [['tag', '主約', '#FAC775'], ['tag', '附約', '#C0DD97'], ['text', '見卡即賠', '#E24B4A']]],
  ['色塊、括號', [['hl', '', '#FAC775'], ['hl', '', '#9FE1CB'], ['hl', '', '#F4C0D1'], ['brace', '', '#E24B4A'], ['line', '', '#E24B4A']]],
];
const stampAlpha = (k) => (k === 'hl' ? 0.45 : k === 'tag' ? 0.9 : 1);
function stampLib() { const st = Vault.get('settings', 'stamps'); return st?.groups ? st : stampDefaultLib(); }
function stampDefaultLib() {
  let i = 0; return { id: 'stamps', groups: STAMP_DEFAULT.map(([g, l]) => ({ g, items: l.map(([k, t, c]) => ({ id: 'st' + (++i), k, s: t, c, a: stampAlpha(k) })) })), recent: [] };
}
const tagInk = (c) => { const n = parseInt(c.slice(1), 16), r = n >> 16, g = (n >> 8) & 255, b = n & 255; return 0.3 * r + 0.59 * g + 0.11 * b > 150 ? '#3b2a08' : '#ffffff'; };
function drawStamp(x, m, ox, oy, w, h) {
  const X = ox + m.x * w, Y = oy + m.y * h, BW = m.w * w, BH = m.h * h; if (BH <= 0) return;
  x.save(); x.globalAlpha = m.a ?? 1; x.fillStyle = m.c; x.strokeStyle = m.c; x.textBaseline = 'middle';
  const font = (px) => `bold ${px}px ${STAMP_FONT}`;
  if (m.k === 'hl') { x.fillRect(X, Y, BW, BH); }
  else if (m.k === 'line') { x.lineWidth = Math.max(1.5, BH); x.lineCap = 'round'; x.beginPath(); x.moveTo(X, Y + BH / 2); x.lineTo(X + BW, Y + BH / 2); x.stroke(); }
  else if (m.k === 'brace') {
    x.lineWidth = Math.max(1.5, BW * 0.22); x.lineCap = 'round'; x.lineJoin = 'round'; const r = BW, my = Y + BH / 2, L = X + BW * 0.15, Rr = X + BW;
    x.beginPath(); x.moveTo(Rr, Y); x.quadraticCurveTo(L + r * 0.35, Y, L + r * 0.35, Y + Math.min(r, BH * 0.15)); x.lineTo(L + r * 0.35, my - Math.min(r, BH * 0.12)); x.quadraticCurveTo(L + r * 0.35, my, L - r * 0.05, my);
    x.quadraticCurveTo(L + r * 0.35, my, L + r * 0.35, my + Math.min(r, BH * 0.12)); x.lineTo(L + r * 0.35, Y + BH - Math.min(r, BH * 0.15)); x.quadraticCurveTo(L + r * 0.35, Y + BH, Rr, Y + BH); x.stroke();
  }
  else if (m.k === 'dot') { const d = Math.min(BW, BH); x.beginPath(); x.arc(X + d / 2, Y + d / 2, d / 2, 0, Math.PI * 2); x.fill(); x.globalAlpha = 1; x.fillStyle = '#fff'; x.font = font(d * 0.6); x.textAlign = 'center'; x.fillText(m.s || '', X + d / 2, Y + d / 2 + d * 0.03); }
  else if (m.k === 'tag') { const r = BH * 0.22; x.beginPath(); x.roundRect ? x.roundRect(X, Y, BW, BH, r) : x.rect(X, Y, BW, BH); x.fill(); x.globalAlpha = 1; x.fillStyle = tagInk(m.c); x.font = font(BH * 0.68); x.fillText(m.s || '', X + BH * 0.3, Y + BH / 2 + BH * 0.03); }
  else { x.font = font(BH * 0.86); x.fillText(m.s || '', X, Y + BH / 2 + BH * 0.03); if (m.k === 'uline') { x.lineWidth = Math.max(1.5, BH * 0.07); x.beginPath(); x.moveTo(X, Y + BH * 0.98); x.lineTo(X + BW, Y + BH * 0.98); x.stroke(); } }
  x.restore();
}
function stampFit(m, W, H) { // 文字章依文字長度決定寬度
  if (!['text', 'uline', 'tag', 'dot'].includes(m.k)) return m;
  const c = document.createElement('canvas').getContext('2d'); const px = m.h * H;
  if (m.k === 'dot') { m.w = px / W; return m; }
  c.font = `bold ${m.k === 'tag' ? px * 0.68 : px * 0.86}px ${STAMP_FONT}`; const tw = c.measureText(m.s || '').width;
  const need = (m.k === 'tag' ? tw + px * 0.6 : tw) / W; if (m.k !== 'tag' || m.w < need) m.w = need; return m;
}
function stampChip(it) { // 側欄上的小樣
  const t = esc(it.s || ''), c = it.c;
  if (it.k === 'hl') return `<span class="stc" style="width:44px;height:14px;background:${c};opacity:.75;border-radius:3px"></span>`;
  if (it.k === 'brace') return `<span class="stc" style="color:${c};font-size:22px;line-height:18px;font-weight:300">{</span>`;
  if (it.k === 'line') return `<span class="stc" style="width:40px;height:0;border-top:3px solid ${c}"></span>`;
  if (it.k === 'dot') return `<span class="stc stdot" style="background:${c}">${t}</span>`;
  if (it.k === 'tag') return `<span class="stc sttag" style="background:${c};color:${tagInk(c)}">${t}</span>`;
  return `<span class="stc sttx" style="color:${c}${it.k === 'uline' ? ';text-decoration:underline' : ''}">${t}</span>`;
}
function drawMarks(x, marks, ox, oy, w, h) {
  (marks || []).forEach((m) => {
    x.save(); x.strokeStyle = m.c; x.lineWidth = Math.max(2, Math.max(w, h) * 0.004); x.lineCap = 'round'; x.lineJoin = 'round';
    if (m.t === 'pen' && m.pts.length) { x.beginPath(); m.pts.forEach(([px, py], i) => (i ? x.lineTo(ox + px * w, oy + py * h) : x.moveTo(ox + px * w, oy + py * h))); if (m.pts.length === 1) x.lineTo(ox + m.pts[0][0] * w + 0.5, oy + m.pts[0][1] * h); x.stroke(); }
    if (m.t === 'stamp') drawStamp(x, m, ox, oy, w, h);
    if (m.t === 'circle') { x.beginPath(); x.ellipse(ox + (m.x + m.w / 2) * w, oy + (m.y + m.h / 2) * h, Math.max(1, m.w * w / 2), Math.max(1, m.h * h / 2), 0, 0, Math.PI * 2); x.stroke(); }
    x.restore();
  });
}
/* SOP／範本附圖的標註（畫筆、圈選、遮罩、筆記），存在 n.imgMarks[圖片編號]，原圖不動 */
function noteMark(fid) { for (const n of notes()) { const m = n.imgMarks?.[fid]; if (m) return m; } return null; }
const hasMark = (m) => m && ((m.masks || []).length || (m.marks || []).length);
async function noteImgURL(fid) { // 有標註就回傳畫好標註的版本
  const m = noteMark(fid); if (!hasMark(m)) return await Files.url(fid);
  const cv = await renderDoc({ fileId: fid, masks: m.masks || [], marks: m.marks || [] }, true); return cv.toDataURL('image/jpeg', 0.85);
}
function rotateMarks(m) { // 跟著圖片向右轉 90 度
  if (!m) return m; const box = (r) => ({ ...r, x: 1 - (r.y + r.h), y: r.x, w: r.h, h: r.w });
  return { ...m, masks: (m.masks || []).map(box), marks: (m.marks || []).map((k) => (k.t === 'pen' ? { ...k, pts: k.pts.map(([a, b]) => [1 - b, a]) } : k.t === 'stamp' ? { ...k, x: 1 - (k.y + k.h / 2) - k.w / 2, y: k.x + k.w / 2 - k.h / 2 } : box(k))) };
}
async function drawThumbTo(cv, d, solid) {
  if (isPdf(d)) return;
  const im = await getImg(d.fileId); if (!im || !cv.isConnected) return;
  const x = cv.getContext('2d'); const s = Math.max(cv.width / im.width, cv.height / im.height); const w = im.width * s, h = im.height * s;
  x.drawImage(im, (cv.width - w) / 2, (cv.height - h) / 2, w, h);
  x.fillStyle = solid ? '#111' : 'rgba(17,17,17,.82)';
  d.masks.forEach((m) => x.fillRect((cv.width - w) / 2 + m.x * w, (cv.height - h) / 2 + m.y * h, m.w * w, m.h * h));
  drawMarks(x, d.marks, (cv.width - w) / 2, (cv.height - h) / 2, w, h);
}
function openContactWays() { // ⑦ 旁邊的按鈕：客戶不見面時能做的實質接觸＋步驟圖（內容存在自己的資料裡，可以改）
  let n = notes().find((x) => x.cwKey === 'unv'); if (!n) n = Vault.put('notes', { kind: 'tpl', line: '通用', group: 'LINE', channels: ['LINE'], cat: '', title: '不用見面的實質接觸', body: '', images: [], cwKey: 'unv' });
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${esc(n.title || '不用見面的實質接觸')}</h2><button class="btn" id="cwE">編輯</button>${n.body || (n.images || []).length ? '<button class="btn" id="cwS">傳給客戶</button>' : ''}<button class="btn pri" id="cwX">關閉</button></div><div class="ovbody" style="flex-direction:column;max-width:760px;margin:0 auto;width:100%">${n.body ? `<pre class="cwbody">${linkify(esc(n.body))}</pre>` : '<div class="empty">還沒有內容。按右上「編輯」，把方法貼進來、加上步驟圖。<br>這份也會出現在「範本」頁，可以直接傳給客戶。</div>'}${(n.images || []).map((f) => `<button class="cwimg" data-v="${f}"><img data-fid="${f}" alt=""></button>`).join('')}</div></div>`;
  ov.querySelectorAll('img[data-fid]').forEach(async (im) => { const u = await Files.url(im.dataset.fid).catch(() => null); if (u && im.isConnected) im.src = u; });
  const close = () => { ov.innerHTML = ''; };
  $('cwX').onclick = close; $('cwE').onclick = () => { close(); editNote(n.id); };
  if ($('cwS')) $('cwS').onclick = () => { close(); openSend(Vault.get('notes', n.id), null); };
  ov.querySelectorAll('.cwimg').forEach((b) => (b.onclick = () => openViewer({ fileId: b.dataset.v, name: n.title })));
}
const npdfsHTML = (n) => (n.pdfs || []).length ? `<div class="npdfs">${n.pdfs.map((p) => `<button type="button" class="npdfo" data-npdf="${p.id}" data-ntitle="${esc(p.name)}">📄 ${esc(p.name)}</button>`).join('')}</div>` : '';
function nimgsHTML(n, max) { return nimgsOnly(n, max) + npdfsHTML(n); }
function nimgsOnly(n, max) { const all = n.images || [], cut = max && all.length > max ? max - 1 : all.length; return all.length ? `<div class="nimgs">${all.slice(0, cut).map((f) => `<button class="nimg" data-nimg="${f}" data-ntitle="${esc(n.title)}" aria-label="放大看圖"><img data-fid="${f}" alt=""></button>`).join('')}${cut < all.length ? `<button class="nimg more" data-sopopen="${n.id}">＋${all.length - cut}</button>` : ''}</div>` : ''; }
function drawThumbs() {
  const ccl = curClient(); document.querySelectorAll('[data-cthumb]').forEach((cv) => { const d = ccl?.docs[+cv.dataset.cthumb]; if (d) drawThumbTo(cv, d, false); });
  document.querySelectorAll('img[data-fid]').forEach(async (im) => { const u = await noteImgURL(im.dataset.fid).catch(() => null); if (u && im.isConnected) im.src = u; });
  const c = cur(); document.querySelectorAll('[data-thumb]').forEach((cv) => { const d = c?.docs[+cv.dataset.thumb]; if (d) drawThumbTo(cv, d, false); });
  const r = Vault.get('cases', S.refSel); document.querySelectorAll('[data-rthumb]').forEach((cv) => { const d = r?.docs[+cv.dataset.rthumb]; if (d) drawThumbTo(cv, d, true); });
}

/* ---------- 事件 ---------- */
function newCase(cat) { const c = saveCase({ date: localDay(), client: '', title: '', cat, status: '進行中', items: [], causeType: '', causeDetail: '', diag: '', next: '', cost: '', ratio: '', payout: '', notes: '', docs: [], isRef: false }); S.sel = c.id; S.showDetail = true; return c; }
function armConfirm(b, label) { if (b.dataset.confirm) return true; b.dataset.confirm = 1; b.textContent = label; setTimeout(() => { if (b.isConnected) { delete b.dataset.confirm; App.render(); } }, 4000); return false; }
app.addEventListener('click', async (e) => {
  { const qp = e.target.closest('[data-qzopenset]'); if (qp && (!e.target.closest('button') || e.target.closest('button') === qp)) { S.qzCode = qp.dataset.qzopenset; App.render(); window.scrollTo(0, 0); return; } }
  { const km = e.target.closest('.kmenu button'); if (km) km.closest('details')?.removeAttribute('open'); } // 選單按完就收起來，不擋畫面
  { const gp = e.target.closest('[data-gcyev]'); if (gp) { gcyToEvent(gp.dataset.gcyev); return; } const gc = e.target.closest('[data-gcyc]'); if (gc) { gcyEdit(gc.dataset.gcyc); return; } }
  const rview = e.target.closest('[data-refview]'); // 理賠參考：點圖片看遮罩版，可以左右翻
  if (rview) { const rc = Vault.get('cases', S.refSel); if (!rc) return; const list = refDocs(rc).map(([x]) => x); showGallery({ list, i: +rview.dataset.refview, masked: true }); return; }
  const rdoc = e.target.closest('[data-refdoc]'); // 理賠參考：點文件選／取消
  if (rdoc) { const rc = Vault.get('cases', S.refSel); if (!rc) return; const cur = rc.refDocIds || refDocs(rc).map(([x]) => dkey(x)), k = rdoc.dataset.refdoc; rc.refDocIds = cur.includes(k) ? cur.filter((x) => x !== k) : [...cur, k]; saveCase(rc); App.render(); return; }
  const gn = e.target.closest('[data-gonode]'); if (gn) { S.view = 'clients'; S.csel = gn.dataset.gonode; S.ccat = '全部'; S.showDetail = true; S.showIds = false; App.render(); return; }
  const tileImg = e.target.closest('.doc[data-di] canvas, .doc[data-di] .pdftile'); // 點圖片＝看
  if (tileImg) { tileImg.closest('.doc').querySelector('[data-view],[data-cview]')?.click(); return; }
  const kl = e.target.closest('[data-klink]'); if (kl) { const a = Vault.get('calls', kl.dataset.kprev), b = Vault.get('calls', kl.dataset.klink); if (a && b) { if (a.hh && a.hh === b.hh) { b.hh = ''; b.hhOk = false; Vault.put('calls', b); if (!calls().some((x) => x.id !== a.id && x.hh === a.hh)) { a.hh = ''; a.hhOk = false; Vault.put('calls', a); } toast('拆開了'); } else toast('同一戶：' + linkHH(a, b)); App.render(); } return; }
  const k5 = e.target.closest('[data-k5off]'); if (k5) { const k = Vault.get('calls', k5.dataset.k5off); if (k) { k.line = false; k.lineMsg = ''; Vault.put('calls', k); App.render(); toast('已取消「已加 LINE」'); } return; }
  const klm = e.target.closest('[data-klm]'); if (klm) { const k = Vault.get('calls', klm.dataset.klm); if (k) { if (!k.line) k.line = true; else k.lineMsg = LMSG[(LMSG.indexOf(lmsg(k)) + 1) % LMSG.length]; Vault.put('calls', k); App.render(); } return; }
  const kr = e.target.closest('tr[data-ksel]'); if (kr) { S.ktable = false; S.kfromTable = true; S.ksel = kr.dataset.ksel; S.kres = ''; S.showDetail = true; App.render(); window.scrollTo(0, 0); return; }
  const uwp = e.target.closest('[data-uwsys]'); if (uwp) { const inp = document.getElementById('uwQ'); if (inp) inp.value = ''; uwFilter(uwp.dataset.uwsys); return; }
  const b = e.target.closest('button'); if (!b) return; const d = b.dataset; const c = cur();
  if (d.tabmore) { S.tabMore = !S.tabMore; App.render(); return; }
  if (d.rgc) { ringEdit(d.rgc, false); return; }
  if (d.rgm) { ringEdit(d.rgm, true); return; }
  if (d.rgrow) { const [g, r] = d.rgrow.split('|'); ringRow(g, r); return; }
  if (d.rgaddrow) { ringRow(d.rgaddrow, ''); return; }
  if (d.rgcol) { ringCol(d.rgcol); return; }
  if (d.nav) { S.tabMore = false; if (d.nav === 'calls' && !S.kcalling) { S.ktable = true; S.kfromTable = false; } S.view = d.nav; S.showDetail = false; S.q = ''; App.render(); return; }
  if (d.cat) { S.cat = d.cat; App.render(); return; }
  if (d.cg) { S.cg = d.cg; S.cat = '全部'; const g = GROUPS.find((x) => x.name === d.cg); if (g) { const has = g.cats.filter((k) => cases().some((c) => c.cat === k)); if (has.length === 1) S.cat = has[0]; } App.render(); return; }
  if (d.sel) { S.folder = '全部'; S.sel = d.sel; S.showDetail = true; App.render(); return; }
  if (d.rsel) { S.refPick = false; }
  if (d.rsel) { S.refSel = d.rsel; S.showDetail = true; App.render(); return; }
  if (d.rline) { S.refLine = d.rline === '全部' ? '' : d.rline; S.refItem = '全部'; App.render(); return; }
  if (d.ritem) { S.refItem = d.ritem; App.render(); return; }
  if (d.rcause) { S.refCause = d.rcause; S.refDet = ''; App.render(); return; }
  if (d.rdet) { S.refDet = S.refDet === d.rdet ? '' : d.rdet; App.render(); return; }
  if (d.sg) { S.sg = d.sg; S.sc = '全部'; if (d.sg === '全部') { S.sk = ''; S.spk = ''; S.smk = ''; S.st = ''; } App.render(); return; } // 點「全部」＝清掉所有篩選
  if (d.sc) { S.sc = d.sc; App.render(); return; }
  if (d.refpick) { const rc = Vault.get('cases', S.refSel); if (!rc) return; if (d.refpick === 'all') rc.refDocIds = rc.docs.filter((x) => !isPdf(x)).map(dkey); else if (d.refpick === 'none') rc.refDocIds = []; else { delete rc.refDocIds; delete rc.refFolders; } saveCase(rc); App.render(); return; }
  if (d.sopopen) { S.sopOpen = S.sopOpen === d.sopopen ? null : d.sopopen; App.render(); return; }
  if (d.sk != null && S.view === 'sop') { S.sk = S.sk === d.sk ? '' : d.sk; App.render(); return; }
  if (d.smk != null && S.view === 'sop') { S.smk = S.smk === d.smk ? '' : d.smk; App.render(); return; }
  if (d.spk != null && S.view === 'sop') { S.spk = S.spk === d.spk ? '' : d.spk; App.render(); return; }
  if (d.st != null && S.view === 'sop') { S.st = S.st === d.st ? '' : d.st; App.render(); return; }
  if (d.newtplfor) { const sop = Vault.get('notes', d.newtplfor); if (!sop) return; const t = Vault.put('notes', { kind: 'tpl', line: lineN(sop), group: 'LINE', channels: ['LINE'], cat: catOf(sop), sopIds: [sop.id], title: sop.title, body: '', images: [] }); editNote(t.id, true); return; }
  if (d.editdisc) { const cl0 = curClient(); if (cl0) openDisclosure(cl0, d.editdisc, ''); return; }
  if (d.deldisc) { const ccl = curClient(); if (!ccl) return; if (armConfirm(b, '再按一次刪除')) { const r = (ccl.disclosures || []).find((x) => x.id === d.deldisc); (r?.files || []).forEach((f) => Files.remove(f.fileId)); ccl.disclosures = (ccl.disclosures || []).filter((x) => x.id !== d.deldisc); Vault.put('clients', ccl); App.render(); } return; }
  if (d.discfile) { const [rid, i] = d.discfile.split(':'); const r = (curClient()?.disclosures || []).find((x) => x.id === rid); const f = r?.files?.[+i]; if (f) openViewer({ ...f, masks: [] }); return; }
  if (d.prole && c) { const [i, r] = d.prole.split(':'); const p = c.people[+i]; p.roles = p.roles.includes(r) ? p.roles.filter((x) => x !== r) : [...p.roles, r]; saveCase(c); App.render(); return; }
  if (d.pdel && c) { if (armConfirm(b, '移除？')) { c.people.splice(+d.pdel, 1); saveCase(c); App.render(); } return; }
  if (d.delrel) { if (armConfirm(b, '移除？')) { Vault.del('rels', d.delrel); App.render(); } return; }
  if (d.rename != null || d.crename != null) {
    const isC = d.crename != null, rec = isC ? curClient() : c, doc = rec?.docs[+(isC ? d.crename : d.rename)]; if (!doc) return;
    const inp = document.createElement('input'); inp.className = 'docnamein'; inp.value = doc.name; inp.setAttribute('aria-label', '文件名稱');
    b.replaceWith(inp); inp.focus(); inp.select();
    let done = false; const finish = (save) => { if (done) return; done = true; const v = inp.value.trim(); if (save && v && v !== doc.name) { doc.name = v; Vault.put(isC ? 'clients' : 'cases', rec); } App.render(); };
    inp.addEventListener('keydown', (ev) => { if (ev.key === 'Enter') { ev.preventDefault(); finish(true); } if (ev.key === 'Escape') finish(false); });
    inp.addEventListener('blur', () => finish(true)); return;
  }
  if (d.docbydate != null) { const rec = d.docbydate === 'c' ? curClient() : cur(); if (rec) { delete rec.docManual; Vault.put(d.docbydate === 'c' ? 'clients' : 'cases', rec); App.render(); toast('已改回依日期排序'); } return; }
  if (d.folder != null) { S.folder = d.folder; App.render(); return; }
  if (d.goclient) { S.ccat = '全部'; S.view = 'clients'; S.csel = d.goclient; S.showDetail = true; S.showIds = false; App.render(); return; }
  if (d.ncflag) { const c2 = cur(); if (!c2) return; c2.nc = c2.nc || {}; c2.nc[d.ncflag] = !c2.nc[d.ncflag]; saveCase(c2); App.render(); return; }
  if (d.klvf) { S.klv = d.klvf; App.render(); return; }
  if (d.kprog) { S.kprog = d.kprog; App.render(); return; }
  if (d.kmark) { S.kmark = d.kmark; App.render(); return; }
  if (d.kfun) { S.kfun = d.kfun === '名單' || S.kfun === d.kfun ? null : d.kfun; App.render(); return; }
  if (d.ksort) { S.ksort = d.ksort; App.render(); return; }
  if (d.bbook) { BD.book = d.bbook; App.render(); return; }
  if (d.bdel && BD.edit) { if (!b.classList.contains('sure')) { b.classList.add('sure'); b.textContent = '刪除'; setTimeout(() => { if (b.isConnected) { b.classList.remove('sure'); b.textContent = '✕'; } }, 3000); return; } BD.draft.rows = BD.draft.rows.filter((x) => x.id !== d.bdel); BD.draft.done = (BD.draft.done || []).filter((x) => x !== d.bdel); App.render(); return; }
  if (d.badd && BD.edit) { let c = d.badd, fc = false; if (c === '__new') { c = binderAddCat('新分類'); fc = true; } const rows = BD.draft.rows, nr = { id: 'r' + Date.now().toString(36), book: BD.book, cat: c, name: '', sub: '', q: null }; let last = -1; rows.forEach((x, j) => { if (x.book === BD.book && x.cat === c) last = j; }); if (last < 0) rows.push(nr); else rows.splice(last + 1, 0, nr); App.render(); setTimeout(() => { const el = $(fc ? 'bdcat-' + c : 'bdn-' + nr.id); if (el) { el.focus(); if (fc) el.select(); } }, 30); return; }
  if (d.ktagdel) { const k = curCall(); if (k) { k.tags = (k.tags || []).filter((x) => x !== d.ktagdel); Vault.put('calls', k); App.render(); } return; }
  if (d.kview) { S.kview = d.kview; App.render(); return; }
  if (d.kgev) { S.gev = d.kgev; App.render(); return; }
  if (d.khadd) { const k = curCall(), o = Vault.get('calls', d.khadd); if (k && o) { toast('同一戶：' + linkHH(k, o)); S.hhq = ''; App.render(); } return; }
  if (d.khout) { const o = Vault.get('calls', d.khout); if (o) { const old = o.hh; o.hh = ''; o.hhOk = false; Vault.put('calls', o); const left = calls().filter((x) => x.hh === old); if (left.length === 1) { left[0].hh = ''; left[0].hhOk = false; Vault.put('calls', left[0]); } App.render(); } return; }
  if (d.khhok) { const g = callHouseholds(calls()).get(d.khhok) || []; const nm = g.find((x) => x.hh)?.hh || ((g[0]?.name || '').slice(0, 1) + '家'); g.forEach((k) => { k.hh = nm; k.hhOk = true; Vault.put('calls', k); }); toast(`已確認：${nm}`); App.render(); return; }
  if (d.kar) { S.kar = d.kar; App.render(); return; }
  if (d.klv) { const k = curCall(); if (!k) return; k.level = k.level === d.klv ? '' : d.klv; Vault.put('calls', k); App.render(); return; }
  if (d.kage) { const k = curCall(); if (!k) return; const on = (k.tags || []).includes(d.kage); k.tags = (k.tags || []).filter((t) => !isAgeTag(t)); if (!on) k.tags.push(d.kage); Vault.put('calls', k); App.render(); return; }
  if (d.kpt) { const k = curCall(); if (!k) return; const a = k.ptypes || []; k.ptypes = a.includes(d.kpt) ? a.filter((x) => x !== d.kpt) : [...a, d.kpt]; Vault.put('calls', k); App.render(); return; }
  if (d.kchk) { const k = curCall(); if (!k) return; k[d.kchk] = !k[d.kchk]; Vault.put('calls', k); App.render(); return; }
  if (d.gev) { S.gev = d.gev; S.gedit = false; App.render(); return; }
  if (d.gtype) { S.gtype = d.gtype; App.render(); return; }
  if (d.gpic) { openViewer({ fileId: d.gpic, name: '品項' }, true); return; }
  if (d.gview) { S.gview = d.gview; App.render(); return; }
  if (d.gimg) { giftItemImage(d.gimg); return; }
  if (d.gst) { S.gst = d.gst; App.render(); return; }
  if (d.gtog) { const g = Vault.get('gifts', d.gtog); if (!g) return; g.status = g.status === '已送' ? '預備' : '已送'; g.doneDate = g.status === '已送' ? localDay() : ''; Vault.put('gifts', g); App.render(); toast(g.status === '已送' ? '已標成已送' : '改回預備'); return; }
  if (d.bdwin) { S.bdWin = d.bdwin === 'all' ? 'all' : +d.bdwin; App.render(); return; } // 生日小卡
  if (d.bdcard) { const c = Vault.get('clients', d.bdcard); if (c) openBdCard(c); return; }
  if (d.bdsent) { const c = Vault.get('clients', d.bdsent), bi = c && bdInfo(c); if (!bi) return; const m = { ...(c.bdSent || {}) }; if (m[bi.year]) delete m[bi.year]; else m[bi.year] = localDay(); c.bdSent = m; Vault.put('clients', c); App.render(); return; }
  if (d.bdopen) { S.view = 'clients'; S.csel = d.bdopen; S.showDetail = true; S.gbday = false; App.render(); window.scrollTo(0, 0); return; }
  if (d.gopen) { const g = Vault.get('gifts', d.gopen); // 服務件、客戶：直接跳到他的資料頁；親友才打開送禮編輯
    if (g?.who?.type === 'call' && Vault.get('calls', g.who.id)) { S.view = 'calls'; S.ktable = false; S.kfromTable = false; S.ksel = g.who.id; S.showDetail = true; App.render(); window.scrollTo(0, 0); return; }
    if (g?.who?.type === 'client' && Vault.get('clients', g.who.id)) { S.view = 'clients'; S.csel = g.who.id; S.showDetail = true; App.render(); window.scrollTo(0, 0); return; }
    openGiftEditor(g); return; }
  if (d.gcl) { const g = Vault.get('gifts', d.gcl); if (!g) return; const name = giftWho(g) === '未填' ? '' : giftWho(g); // 親友：連到客戶資料（類型還是親友）
    const k = g.who?.type === 'call' ? Vault.get('calls', g.who.id) : null; // 服務件：跟「轉成客戶」同一筆，名字、電話、地址一起帶過去
    let cl = giftCid(g) && Vault.get('clients', giftCid(g)), made = false;
    if (!cl) cl = name && clients().find((x) => x.name === name);
    if (!cl) { if (!name) { toast('先打名字'); return; } if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = '建？'; toast(`客戶資料裡沒有「${name}」，再按一次建一筆`); return; } cl = Vault.put('clients', k ? { name, phone: k.phone || '', homeTel: k.home || '', address: k.addr || '', note: [k.source, k.note].filter(Boolean).join('\n'), docs: [] } : { name, docs: [] }); made = true; }
    if (k) { k.clientId = cl.id; Vault.put('calls', k); } else { g.who = { ...(g.who || { type: 'other' }), cid: cl.id }; Vault.put('gifts', g); }
    S.view = 'clients'; S.csel = cl.id; S.showDetail = true; App.render(); window.scrollTo(0, 0); if (made) toast(`已建立「${name}」的客戶資料`); return; }
  if (d.gnew) { const [type, id] = d.gnew.split(':'); const nm = type === 'call' ? Vault.get('calls', id)?.name : Vault.get('clients', id)?.name; openGiftEditor(null, { type, id, name: nm || '' }); return; }
  if (d.gidel) { const ev = Vault.get('gevents', S.gev); if (!ev) return; if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = '刪？'; return; } ev.items = ev.items.filter((x) => x.id !== d.gidel); Vault.put('gevents', ev); App.render(); return; }
  if (d.ksel) { if (S.ktable) { S.ktable = false; S.kfromTable = true; } S.ksel = d.ksel; S.kres = ''; S.showDetail = true; App.render(); return; }
  if (d.gocall) { S.view = 'calls'; S.ksel = d.gocall; S.kres = ''; S.showDetail = true; App.render(); return; }
  if (d.kst) { S.kst = d.kst; App.render(); return; }
  if (d.ksvc != null) { const k = curCall(); if (k) openKSvc(k, d.ksvc); return; }
  if (d.ksvcv) { const k = curCall(); const [rid, i] = d.ksvcv.split(':'); const f = (k?.services || []).find((x) => x.id === rid)?.files?.[+i]; if (f) kSvcView(f); return; }
  if (d.knext != null) { const k = curCall(); if (k) { if (/^m\d+$|^eve$/.test(d.knext)) { const t = d.knext === 'eve' ? (() => { const x = new Date(); x.setHours(19, 0, 0, 0); return x; })() : new Date(Date.now() + +d.knext.slice(1) * 6e4); k.nextDate = localDay(t); k.nextTime = String(t.getHours()).padStart(2, '0') + ':' + String(t.getMinutes()).padStart(2, '0'); Vault.put('calls', k); App.render(); toast(`${fmtDay(k.nextDate).slice(5)} ${k.nextTime} 回撥，時間到會跳提醒`); return; }
    const n = +d.knext; k.nextDate = n ? localDay(new Date(Date.now() + n * 864e5)) : ''; k.nextTime = ''; Vault.put('calls', k); App.render(); toast(n ? `下次聯絡：${fmtDay(k.nextDate)}，之前撥打會先跳過` : '已清除下次聯絡'); } return; }
  if (d.kvedit) { const k = curCall(), v = k && (k.visits || []).find((x) => x.id === d.kvedit); if (v) openVisitForm(k, v); return; }
  if (d.kvdel) { const k = curCall(); if (k && armConfirm(b, '再按一次刪除')) { k.visits = (k.visits || []).filter((x) => x.id !== d.kvdel); Vault.put('calls', k); App.render(); } return; }
  if (d.kvs) { const k = curCall(); if (k) { const a = new Set(k.visitSlots || []); a.has(d.kvs) ? a.delete(d.kvs) : a.add(d.kvs); k.visitSlots = VSLOTS.filter((v) => a.has(v)); Vault.put('calls', k); App.render(); } return; }
  if (d.kgw != null) { const k = curCall(); if (k) { k.giftWith = d.kgw || ''; if (k.giftWith) { k.giftTbd = false; k.giftQty = ''; k.giftSkip = false; } Vault.put('calls', k); kgSync(k); App.render(); } return; }
  if (d.kq) { const k = curCall(); if (!k) return; const q = clueQ().qs.find((x) => x.id === d.kq), C = k.clues = k.clues || {}, a = C[d.kq] = C[d.kq] || { t: q?.title || '', sel: [], note: '' };
    const i = a.sel.findIndex((x) => x[0] === d.ko); if (i >= 0) a.sel.splice(i, 1); else a.sel.push([d.ko, (q?.opts.find((o) => o[0] === d.ko) || [])[1] || '']); a.t = q?.title || a.t; a.at = new Date().toISOString(); Vault.put('calls', k); App.render(); return; }
  if (d.kdtab) { S.kdtab = d.kdtab; App.render(); return; }
  if (d.kres) { const k = curCall(); if (!k) return; const o = kSetResult(k, d.kres); App.render(); if (d.kres === '其他' && !o.removed) setTimeout(() => document.querySelector('[data-klognote]')?.focus(), 60); toast(o.removed ? '已取消這筆結果' : d.kres === '其他' ? '已記錄：其他，在「這通」寫一下發生什麼事' : `已記錄：${d.kres}` + (o.hn ? `；同戶 ${o.hn} 位也標成已聯絡` : '')); return; }
  if (d.kdel) { const k = curCall(); if (k && armConfirm(b, '刪？')) { k.logs = (k.logs || []).filter((x) => x.id !== d.kdel); Vault.put('calls', k); App.render(); } return; }
  if (d.ccat) { S.ccat = d.ccat; App.render(); return; }
  if (d.csel) { S.ccat = '全部'; S.csel = d.csel; S.showDetail = true; S.showIds = false; App.render(); return; }
  if (d.reveal) { const el = $(d.reveal); if (el) { const on = el.classList.toggle('shown'); b.textContent = on ? '隱藏' : '顯示'; } return; }
  const ccl = curClient();
  if (d.cview && ccl) { openGallery(b, ccl.docs, 'cview', ccl, 'clients'); return; }
  if (d.cpdfimg != null && ccl) { pdfToImages(ccl, 'clients', +d.cpdfimg, b); return; }
  if (d.crot != null && ccl) { rotateDoc(ccl, 'clients', +d.crot, b); return; }
  if (d.ccrop != null && ccl) { recropDoc(ccl, 'clients', +d.ccrop); return; }
  if (d.cmask && ccl) { openMask(ccl, +d.cmask, 'clients'); return; }
  if (d.cdeldoc && ccl) { if (armConfirm(b, '確定？')) { const [doc] = ccl.docs.splice(+d.cdeldoc, 1); Vault.put('clients', ccl); if (doc) { Files.remove(doc.fileId, { coll: 'clients', recId: ccl.id, doc }); toast('已移到「最近刪除」，30 天內可以救回'); } App.render(); } return; }
  if (d.addstep != null && c) {
    const e = { id: uid(), date: localDay(), title: d.addstep, note: '', at: new Date().toISOString() };
    c.timeline = [...(c.timeline || []), e]; saveCase(c); App.render();
    setTimeout(() => (d.addstep ? $('tln_' + e.id) : $('tlt_' + e.id))?.focus(), 30); return;
  }
  if (d.favstep && c) { setSteps(c.cat, [...getSteps(c.cat), d.favstep]); App.render(); toast(`「${d.favstep}」已加到常用`); return; }
  if (d.setst && c) { if (c.status !== d.setst) { c.status = d.setst; saveCase(c); App.render(); } return; }
  if (d.tldel && c) { if (armConfirm(b, '刪？')) { c.timeline = (c.timeline || []).filter((x) => x.id !== d.tldel); saveCase(c); App.render(); } return; }
  if (d.unlink && c) { const o = Vault.get('cases', d.unlink); c.links = (c.links || []).filter((x) => x !== d.unlink); saveCase(c); if (o) { o.links = (o.links || []).filter((x) => x !== c.id); saveCase(o); } App.render(); toast('已取消連結'); return; }
  if (d.gocase) { S.folder = '全部'; S.view = 'cases'; S.sel = d.gocase; S.showDetail = true; App.render(); return; }
  if (d.edititems) { editItems(d.edititems); return; }
  if (d.lf) { const [k, v] = d.lf.split(':'); S[k] = v === '全部' ? '' : v; if (k === 'nline') { [['kinds', 'sk'], ['tools', 'st'], ['pkinds', 'spk'], ['mkinds', 'smk']].forEach(([t, f]) => { if (!tagShown(t, S.nline)) S[f] = ''; }); } App.render(); return; }
  if (d.line && c) { c.line = d.line; saveCase(c); App.render(); return; }
  if (d.item && c) { const i = c.items.indexOf(d.item); i < 0 ? c.items.push(d.item) : c.items.splice(i, 1); saveCase(c); App.render(); return; }
  if (d.ctype && c) { c.causeType = c.causeType === d.ctype ? '' : d.ctype; c.causeDetail = ''; saveCase(c); App.render(); return; }
  if (d.editcause) { editCause(d.editcause); return; }
  if (d.cdet && c) { c.causeDetail = c.causeDetail === d.cdet ? '' : d.cdet; saveCase(c); App.render(); return; }
  if (d.pdfimg != null && c) { pdfToImages(c, 'cases', +d.pdfimg, b); return; }
  if (d.rot != null && c) { rotateDoc(c, 'cases', +d.rot, b); return; }
  if (d.crop != null && c) { recropDoc(c, 'cases', +d.crop); return; }
  if (d.mask && c) { openMask(c, +d.mask); return; }
  if (d.view && c) { openGallery(b, c.docs, 'view', c, 'cases'); return; }
  if (d.deldoc && c) { if (armConfirm(b, '確定？')) { const [doc] = c.docs.splice(+d.deldoc, 1); saveCase(c); if (doc) { Files.remove(doc.fileId, { coll: 'cases', recId: c.id, doc }); toast('已移到「最近刪除」，30 天內可以救回'); } App.render(); } return; }
  if (d.share && Vault.get('notes', d.share)) { openSend(Vault.get('notes', d.share), null); return; }
  if (d.copy && Vault.get('notes', d.copy)) { e.preventDefault(); openSend(Vault.get('notes', d.copy), d.forcase ? c : null); return; }
  if (d.copy) { e.preventDefault(); const n = Vault.get('notes', d.copy); const txt = fillTpl(n.body, d.forcase ? c : null); try { await navigator.clipboard.writeText(txt); toast('已複製' + (d.forcase && c?.client ? `（已帶入 ${c.client}）` : '')); } catch (err) { toast('無法自動複製，請長按文字選取'); } return; }
  if (d.tg) { S.tplGroup = S.tplGroup === d.tg ? '全部' : d.tg; App.render(); return; }
  if (d.tgg) { S.tg = d.tgg; S.tplCat = '全部'; if (d.tgg === '全部') S.tplGroup = '全部'; App.render(); return; }
  if (d.tc) { S.tplCat = d.tc; App.render(); return; }
  if (d.cways) { openContactWays(); return; }
  if (d.nimg) { openViewer({ fileId: d.nimg, name: d.ntitle || '附圖' }); return; }
  if (d.npdf) { openViewer({ fileId: d.npdf, name: d.ntitle || '附件', type: 'pdf' }); return; }
  if (d.delnote) { if (armConfirm(b, '確定刪除？')) { (Vault.get('notes', d.delnote)?.images || []).forEach((f) => Files.remove(f)); (Vault.get('notes', d.delnote)?.pdfs || []).forEach((p) => Files.remove(p.id)); Vault.del('notes', d.delnote); App.render(); } return; }
  if (d.editnote) { const n = Vault.get('notes', d.editnote); if (n && (n.kind === 'tpl' || n.kind === 'sop') && (S.view === 'tpl' || S.view === 'sop') && !ov.innerHTML) { S.ninl = n.id; App.render(); const ta = app.querySelector('.inlb'); if (ta) { fitNote(ta); ta.focus(); } return; } editNote(d.editnote); return; }
  if (d.editfull) { const id = d.editfull; clearTimeout(S.inlT); app.querySelectorAll('[data-inl]').forEach((el) => { const n = Vault.get('notes', el.dataset.inl); if (n) { n[el.dataset.inlk] = el.value; Vault.put('notes', n); } }); S.ninl = null; App.render(); editNote(id); return; }
  if (d.inldone) { clearTimeout(S.inlT); app.querySelectorAll('[data-inl]').forEach((el) => { const n = Vault.get('notes', el.dataset.inl); if (n) { n[el.dataset.inlk] = el.value; Vault.put('notes', n); } }); S.ninl = null; App.render(); toast('已儲存'); return; }
  if (d.addnote) {
    const t = $('nTitle').value.trim(), bd = $('nBody').value.trim(), imgs = [...($('nImgs')?.files || [])];
    if (!t && !bd && !imgs.length) { toast('先填標題、內容或附圖'); return; }
    const n = Vault.put('notes', d.addnote === 'sop' ? { kind: 'sop', v2: true, cat: $('nCat').value, kinds: S.sk ? [S.sk] : [], tools: S.st ? [S.st] : [], title: t || '未命名', body: bd, images: [] } : { kind: d.addnote, group: $('nGroup').value, cat: $('nCat')?.value || '', title: t || '未命名', body: bd, images: [] });
    if (imgs.length) { b.disabled = true; await addNoteImages(n, imgs); }
    App.render(); toast('已新增'); return;
  }
  if (d.qzrun) { const [k, r, ...t] = d.qzrun.split('|'); qzRun(k, r === '1', t.join('|')); return; }
  if (d.qzpick != null) { qzAnswer(+d.qzpick); return; }
  if (d.qzmv) { qzMove(+d.qzmv); return; }
  if (d.qzgo != null) { const z = S.qz; if (z) { z.i = Math.max(0, Math.min(z.ids.length - 1, +d.qzgo)); const R = qzRec(); R.cur = z; Vault.put('settings', R); App.render(); } return; }
  if (d.qzp) { S.qzP = d.qzp; App.render(); return; }
  if (d.qzw) { S.qzW = d.qzw === '1'; App.render(); return; }
  if (d.qzcat) { S.qzCat = d.qzcat; App.render(); return; }
  if (d.qzsort) { S.qzSort = d.qzsort; App.render(); return; }
  if (d.calctab) { S.calcTab = d.calctab; App.render(); return; }
  if (d.calcsex) { S.calc.sex = d.calcsex; App.render(); return; } // 試算
  if (d.calcmode) { const [i, m] = d.calcmode.split('|'); S.calc.plans[+i].m = m; App.render(); return; }
  if (d.calcdel != null) { S.calc.plans.splice(+d.calcdel, 1); App.render(); return; }
  if (d.calcadd) { S.calc.plans.push({ m: 'y', v: 10 }); App.render(); return; }
  switch (d.act) {
    case 'qzhome': { const z = S.qz; S.qz = null; S.qzCode = z?.back || S.qzCode; App.render(); window.scrollTo(0, 0); break; }
    case 'qzback': S.qzCode = null; S.qzMeta = false; App.render(); break;
    case 'qzcont': { const R = qzRec(); if (R.cur) { S.qz = R.cur; App.render(); window.scrollTo(0, 0); } break; }
    case 'qzredo': { const z = S.qz; if (!z) break; const ids = z.ids.filter((k) => z.pick[k] !== qzGetQ(k)?.a); S.qz = { ids, i: 0, pick: {}, title: z.title.replace(/・再練$/, '') + '・再練', back: z.back }; const R = qzRec(); R.cur = S.qz; Vault.put('settings', R); App.render(); window.scrollTo(0, 0); break; }
    case 'qzrep': S.qzRep = true; App.render(); break;
    case 'qzrepoff': S.qzRep = false; App.render(); break;
    case 'qzmetatog': S.qzMeta = !S.qzMeta; App.render(); break;
    case 'qzilltog': e.preventDefault(); S.qzIll = !S.qzIll; App.render(); break;
    case 'qzimp': { const f = $('qzFile'); if (f) { f.value = ''; f.click(); } break; }
    case 'newclient': { const n = Vault.put('clients', { name: '', docs: [] }); S.csel = n.id; S.q = ''; S.showDetail = true; S.showIds = false; S.view = 'clients'; App.render(); setTimeout(() => $('cf_name')?.focus(), 50); break; }
    case 'cscan': scanForClient(ccl); break;
    case 'toggleids': S.showIds = !S.showIds; App.render(); break;
    case 'cpdf': openPrintPick(ccl.docs, (ccl.name || '客戶') + '-證件'); break;
    case 'cshare': openShare(ccl, (ccl.name || '客戶') + '-證件'); break;
    case 'ccase': { const c = newCase(S.ccat !== '全部' ? S.ccat : '理賠'); c.client = ccl.name; c.clientId = ccl.id; saveCase(c); S.view = 'cases'; App.render(); break; }
    case 'delclient': if (armConfirm(b, '再按一次確定刪除（證件照片也會刪掉）')) { (ccl.docs || []).forEach((doc) => Files.remove(doc.fileId)); cases().filter((c) => c.clientId === ccl.id).forEach((c) => { c.clientId = ''; saveCase(c); }); Vault.all('rels').filter((r) => r.a === ccl.id || r.b === ccl.id).forEach((r) => Vault.del('rels', r.id)); Vault.del('clients', ccl.id); S.csel = null; S.showDetail = false; App.render(); } break;
    case 'newcall': { const k = Vault.put('calls', { name: '', phone: '', source: '', status: '待撥', nextDate: '', logs: [] }); S.ksel = k.id; S.kres = ''; S.showDetail = true; S.view = 'calls'; App.render(); setTimeout(() => $('kf_name')?.focus(), 50); break; }
    case 'importcalls': openCallImport(); break;
    case 'newgevent': openNewGiftEvent(); break;
    case 'nctpl': openNcTplEditor(); break;
    case 'kedit': S.kedit = !S.kedit; App.render(); break;
    case 'rgaddcol': ringCol(''); break;
    case 'gcyon': S.gcycle = true; App.render(); break;
    case 'bdon': S.gbday = true; S.gcycle = false; App.render(); window.scrollTo(0, 0); break;
    case 'bdoff': S.gbday = false; App.render(); break;
    case 'gcypadd': { const d = gcyData(); d.pocket.push(['', '', '', '']); gcySave(d); App.render(); setTimeout(() => app.querySelector(`[data-gcyt="pocket|${d.pocket.length - 1}|0"]`)?.focus(), 30); break; }
    case 'gcyoff': S.gcycle = false; App.render(); break;
    case 'railtog': S.railMini = !S.railMini; try { localStorage.setItem('crm-railmini', S.railMini ? '1' : '0'); } catch (e) { } App.render(); break;
    case 'korder': openCallOrderImport(); break;
    case 'kstart': kStartCalling(null); break;
    case 'knext': kStartCalling(S.ksel); break;
    case 'kprev': { const id = (S.khist || []).pop(); if (id && Vault.get('calls', id)) { S.ksel = id; S.kres = ''; S.showDetail = true; App.render(); window.scrollTo(0, 0); } break; }
    case 'kstop': S.kcalling = false; App.render(); break;
    case 'bdhide': BD.hide = !BD.hide; App.render(); break;
    case 'bdedit': { if (!BD.edit) { BD.draft = JSON.parse(JSON.stringify(binderData())); BD.edit = true; App.render(); break; }
      const dd = BD.draft; dd.rows = dd.rows.filter((r) => (r.name || '').trim()); const used = new Set(dd.rows.map((r) => r.cat)); Object.keys(dd.cats).forEach((k) => { if (!used.has(k) && !BINDER_SEED.cats[k]) delete dd.cats[k]; }); dd.done = (dd.done || []).filter((x) => dd.rows.some((r) => r.id === x));
      binderSave(dd); BD.edit = false; BD.draft = null; App.render(); toast('已儲存'); break; }
    case 'ktagimp': openCallTagImport(); break;
    case 'hhopen': S.kdtab = 'rec'; S.hhOpen = true; S.hhq = ''; App.render(); { const el = document.getElementById('khhsec'); if (el) { el.open = true; const pd = el.parentElement?.closest('details'); if (pd) pd.open = true; el.scrollIntoView({ behavior: 'smooth', block: 'start' }); setTimeout(() => $('kHhQ')?.focus(), 300); } } break;
    case 'ksmsmark': { const k = curCall(); if (!k) break; const cl = S.kcur?.k === k.id ? (k.logs || []).find((l) => l.id === S.kcur.l) : null; if (cl?.sms) { delete cl.sms; Vault.put('calls', k); } else kMarkSms(k, '手機傳的'); App.render(); break; }
    case 'ktagpick': { const k = curCall(); if (k) openTagPicker(k); break; }
    case 'kpretip': S.kpretip = !S.kpretip; App.render(); break;
    case 'ksms': { const k = curCall(); if (k) openSmsPicker(k); break; }
    case 'gsvctog': S.gsvcOpen = !S.gsvcOpen; App.render(); break;
    case 'kundoround': { const r = kRound(); if (r.n < 2) break; if (!armConfirm(b, `再按一次回到第 ${r.n - 1} 輪`)) break; const p = r.prev || { n: r.n - 1, start: '2026-11-01' }; Vault.put('settings', { id: 'kround', n: p.n, start: p.start, prev: p.prev || null }); S.kqSnap = null; App.render(); toast(`回到第 ${p.n} 輪了`); break; }
    case 'knewround': { const r = kRound(), left = kQueue().filter((k) => !kInRound(k)).length; if (!armConfirm(b, left ? `這輪還剩 ${left} 位，再按一次開始第 ${r.n + 1} 輪` : `再按一次開始第 ${r.n + 1} 輪`)) break; Vault.put('settings', { id: 'kround', n: r.n + 1, start: new Date().toISOString(), prev: { n: r.n, start: r.start, prev: r.prev || null } }); S.kqSnap = null; App.render(); toast(`第 ${r.n + 1} 輪開始，上一輪沒接的人會再帶到`); break; }
    case 'ccol': S.ccolHide = !S.ccolHide; try { localStorage.setItem('crm-ccolhide', S.ccolHide ? '1' : '0'); } catch (e) {} App.render(); break;
    case 'kcol': S.kcolHide = !S.kcolHide; try { localStorage.setItem('crm-kcolhide', S.kcolHide ? '1' : '0'); } catch (e) {} App.render(); break;
    case 'kfold': S.kfold = !S.kfold; try { localStorage.setItem('crm-kfold', S.kfold ? '1' : '0'); } catch (e) {} App.render(); break;
    case 'kphoto': openCallPhoto(null); break;
    case 'kgiftgo': S.view = 'calls'; S.ktable = true; S.kview = 'gift'; S.showDetail = false; S.q = ''; App.render(); break;
    case 'kphotoin': openCallPhoto(curCall()); break;
    case 'ktable': S.ktable = true; S.kfromTable = false; S.showDetail = false; App.render(); break;
    case 'klist': S.ktable = false; App.render(); break;
    case 'cflow': openCallFlow(); break;
    case 'gaddwho': { if (S.gview !== 'table') { openGiftEditor(null, null); break; } const evs = gevents(); if (!evs.length) { openGiftEditor(null, null); break; } // 表格：直接多一列空白，游標在名字
      const ev = S.gev && Vault.get('gevents', S.gev) ? S.gev : evs[0].id; const g = Vault.put('gifts', { eventId: ev, who: { type: 'other', id: '', name: '' }, group: '', items: {}, method: '', status: '預備', note: '', created: Date.now() });
      S.gtype = '全部'; S.gst = '全部'; App.render(); setTimeout(() => { const el = document.querySelector(`[data-gname="${g.id}"]`); if (el) { el.scrollIntoView({ block: 'center' }); el.focus(); } }, 60); break; }
    case 'gbulki': openGiftBulkItems(); break;
    case 'gbulkw': openGiftBulkWho(); break;
    case 'gpickw': openGiftPickWho(); break;
    case 'geditems': S.gedit = !S.gedit; App.render(); break;
    case 'ghavefix': { const ev = Vault.get('gevents', S.gev); if (!ev) break; if (!armConfirm(b, '再按一次：數量改成手上實際＋已送')) break; const cnt = giftCounts(ev); let n = 0; ev.items.forEach((it) => { if (it.have != null && giftDiff(it, cnt) !== 0) { it.qty = it.have + (cnt[it.id]?.done || 0); n++; } }); S.ginvOpen = true; Vault.put('gevents', ev); App.render(); toast(`已調整 ${n} 項的數量`); break; }
    case 'ghaveclr': { const ev = Vault.get('gevents', S.gev); if (!ev) break; ev.items.forEach((it) => delete it.have); S.ginvOpen = true; Vault.put('gevents', ev); App.render(); break; }
    case 'gaddi': { const ev = Vault.get('gevents', S.gev); if (!ev) break; ev.items = [...(ev.items || []), { id: uid(), name: '', code: '', qty: 0 }]; Vault.put('gevents', ev); App.render(); break; }
    case 'gevdel': { const ev = Vault.get('gevents', S.gev); if (!ev) break; if (!armConfirm(b, '連名單一起刪除，再按一次')) break; Vault.all('gifts').filter((g) => g.eventId === ev.id).forEach((g) => Vault.del('gifts', g.id)); Vault.del('gevents', ev.id); S.gev = null; App.render(); break; }
    case 'samplescript': { const n = Vault.put('notes', { kind: 'script', group: '電訪', title: scripts().length ? '服務件電訪（四步）' : '服務件電訪', body: SAMPLE_SCRIPT, images: [] }); S.script = n.id; editNote(n.id); break; }
    case 'newscript': { const n = Vault.put('notes', { kind: 'script', group: '電訪', title: '', body: '', images: [] }); S.script = n.id; editNote(n.id, true); break; }
    case 'editscript': if (S.script) editNote(S.script); break;
    case 'logcall': {
      const k = curCall(); if (!k) break; const note = ($('kNote')?.value || '').trim(), next = $('kNext')?.value || '';
      if (!S.kres && !note) { toast('先點「結果」'); break; }
      const res = RESULTS.find(([r]) => r === S.kres);
      k.logs = [...(k.logs || []), { id: uid(), date: localDay(), at: new Date().toISOString(), result: S.kres || '通話', note }];
      if (res) k.status = res[1]; if (next) k.nextDate = next; else if (res && res[1] === '結案') k.nextDate = '';
      Vault.put('calls', k); let hn = 0;
      if (['已接・聊過', '約訪成功'].includes(S.kres)) { const all = calls(), g = callHouseholds(all).get(hhKey(k)) || []; g.filter((o) => o.id !== k.id && !o.other && ['未打', '未接'].includes(callProg(o))).forEach((o) => { o.logs = [...(o.logs || []), { id: uid(), date: localDay(), at: new Date().toISOString(), result: '同戶已聯絡', note: `跟 ${k.name || '同戶'} 講過`, via: k.id }]; Vault.put('calls', o); hn++; }); }
      S.kres = ''; const goNext = b?.dataset.next && S.kcalling; App.render(); toast((goNext ? '已記錄' : S.kcalling ? '已記錄，按上面「下一位 ›」繼續' : '已記錄') + (hn ? `；同戶 ${hn} 位也標成已聯絡` : '')); if (goNext) kStartCalling(k.id); break;
    }
    case 'kvadd': { const k = curCall(); if (k) openVisitForm(k, null); break; }
    case 'tocliient': { const k = curCall(); if (!k) break; let cl = clients().find((x) => x.name === k.name && k.name); if (!cl) cl = Vault.put('clients', { name: k.name, phone: k.phone, note: [k.source, k.note].filter(Boolean).join('\n'), docs: [] }); k.clientId = cl.id; Vault.put('calls', k); App.render(); toast(`已轉成客戶「${cl.name || '未填姓名'}」`); break; }
    case 'delcall': if (armConfirm(b, '再按一次確定刪除')) { Vault.del('calls', S.ksel); S.ksel = null; S.showDetail = false; App.render(); } break;
    case 'newtpl': { const ch = S.tplGroup !== '全部' ? S.tplGroup : 'LINE', tg = GROUPS.find((x) => x.name === S.tg); const n = Vault.put('notes', { kind: 'tpl', line: S.nline || '通用', group: ch, channels: [ch], cat: S.tplCat !== '全部' ? S.tplCat : tg?.cats[0] || '', title: '', body: '', images: [] }); editNote(n.id, true); break; }
    case 'refpickmode': S.refPick = !S.refPick; App.render(); break;
    case 'pickref': S.refPick = true; S.view = 'refs'; S.refSel = c.id; S.refItem = '全部'; S.refCause = '全部'; S.refDet = ''; S.showDetail = true; App.render(); break;
    case 'newsop': { const g = GROUPS.find((x) => x.name === S.sg); const n = Vault.put('notes', { kind: 'sop', v2: true, line: S.nline || '通用', cat: S.sc !== '全部' ? S.sc : g?.cats[0] || '', kinds: S.sk ? [S.sk] : [], pkinds: S.spk ? [S.spk] : [], mkinds: S.smk ? [S.smk] : [], tools: S.st ? [S.st] : [], title: '', body: '', images: [] }); editNote(n.id, true); break; }
    case 'sopfor': S.view = 'sop'; S.sg = groupOf(c.cat) || '全部'; S.sc = groupOf(c.cat) ? c.cat : '全部'; S.sk = ''; S.spk = ''; S.smk = ''; S.st = ''; S.q = ''; S.showDetail = false; App.render(); break;
    case 'tplfor': S.view = 'tpl'; S.tg = groupOf(c.cat) || '全部'; S.tplCat = groupOf(c.cat) ? c.cat : '全部'; S.tplGroup = '全部'; S.q = ''; S.showDetail = false; App.render(); break;
    case 'adddisc': if (ccl) openDisclosure(ccl, null, ''); break;
    case 'togglehealth': S.showHealth = !S.showHealth; App.render(); break;
    case 'casedisc': { const ppl = casePeople(c); if (ppl.length > 1) openWhoPicker(c, ppl); else { const cl2 = Vault.get('clients', c.clientId); if (cl2) openDisclosure(cl2, null, c.id); } break; }
    case 'addperson': openPersonPicker(c); break;
    case 'crmimport': if (ccl) openCrmImport(ccl); break;
    case 'crmimportnew': openCrmImport(null); break;
    case 'addrel': if (ccl) openRelPicker(ccl); break;
    case 'relgraph': openRelGraph(); break;
    case 'backups': openBackups(); break;
    case 'trash': openTrash(); break;
    case 'nctest': openNcTest(); break;
    case 'exportnotes': {
      const names = clients().map((x) => x.name).filter((n) => n && n.length >= 2).sort((a2, b2) => b2.length - a2.length);
      const clean = (t) => { let o = String(t || ''); names.forEach((n) => { o = o.split(n).join('○○'); }); return o.replace(/[A-Z][12]\d{8}/g, '［身分證］').replace(/09\d{2}[-\s]?\d{3}[-\s]?\d{3}/g, '［電話］').replace(/[\w.+-]+@[\w.-]+/g, '［Email］'); };
      const list = cases().filter((x) => ['新契約', '建議書'].includes(x.cat) && ((x.notes || '').trim() || ncLogText(x) || (x.timeline || []).some((e) => e.note))).sort(byDate);
      const txt = list.map((x, i) => `#${i + 1}【${x.cat}】${clean(x.title)}\n${ncLogText(x) ? clean(ncLogText(x)) + '\n' : ''}${clean(x.notes)}${(x.timeline || []).filter((e) => e.note).map((e) => `\n・${e.title}：${clean(e.note)}`).join('')}`).join('\n\n---\n\n');
      if (!txt) { toast('還沒有新契約或建議書的備註'); break; }
      try { await navigator.clipboard.writeText(txt); toast(`已複製 ${list.length} 件的備註，客戶姓名已換成 ○○`); } catch (err) { toast('無法複製，請在電腦上試試'); }
      break;
    }
    case 'savenow': {
      const a = document.activeElement; if (a && a !== document.body && a.blur) a.blur(); // 先讓正在打的欄位存進去
      b.textContent = '儲存中…'; b.disabled = true;
      setTimeout(async () => { try { await Vault.save(true); } catch (err) { } const ok = Vault.state === 'synced'; toast(ok ? '✓ 已儲存' : '已存在這台裝置，連上網路會自動上傳'); App.render(); }, 60);
      break;
    }
    case 'editcats': openCatEditor(); break;
    case 'edittags-kinds': openTagEditor('kinds'); break;
    case 'edittags-tools': openTagEditor('tools'); break;
    case 'edittags-pkinds': openTagEditor('pkinds'); break;
    case 'edittags-mkinds': openTagEditor('mkinds'); break;
    case 'pasteimg': pasteFromClipboard(); break;
    case 'editsteps': openStepEditor(c.cat); break;
    case 'linkcase': openLinkPicker(c); break;
    case 'convert': {
      const nc = saveCase({ date: localDay(), client: c.client, clientId: c.clientId || '', title: c.title, cat: '新契約', status: '進行中', items: [], causeType: '', causeDetail: '', diag: '', next: '送件', cost: '', ratio: '', payout: '', notes: '', docs: [], isRef: false,
        people: JSON.parse(JSON.stringify(c.people || [])), links: [c.id], fromProposal: c.id, nc: c.nc ? JSON.parse(JSON.stringify(c.nc)) : undefined,
        timeline: [{ id: uid(), date: localDay(), title: '簽約', note: '', at: new Date().toISOString() }] });
      c.links = [...new Set([...(c.links || []), nc.id])]; c.outcome = '成交'; c.status = '已結案'; saveCase(c);
      S.sel = nc.id; S.folder = '全部'; if (S.cat === '建議書') { S.cat = '新契約'; S.cg = groupOf('新契約') || '全部'; } App.render(); toast('已建立新契約，記得記錄告知資料'); break;
    }
    case 'newfolder': { const name = (prompt('資料夾名稱（例如：體檢報告、基本資料、收據）') || '').trim(); if (!name) break; c.folders = c.folders || []; if (!c.folders.includes(name)) c.folders.push(name); saveCase(c); S.folder = name; App.render(); break; }
    case 'renfolder': { const old = S.folder; const name = (prompt('新的資料夾名稱', old) || '').trim(); if (!name || name === old) break; c.folders = c.folders.map((f) => (f === old ? name : f)); c.docs.forEach((doc) => { if (doc.folder === old) doc.folder = name; }); saveCase(c); S.folder = name; App.render(); break; }
    case 'delfolder': if (armConfirm(b, '確定刪除？裡面的文件會移到未分類')) { const old = S.folder; c.folders = c.folders.filter((f) => f !== old); c.docs.forEach((doc) => { if (doc.folder === old) doc.folder = ''; }); saveCase(c); S.folder = '全部'; App.render(); } break;
    case 'scan': { if (S.view === 'clients' && ccl) { scanForClient(ccl); break; } let t = c; if (!t || S.view !== 'cases') { t = newCase('理賠'); S.view = 'cases'; } openScanner(t, { folder: curFolder(t) }); break; }
    case 'newcase': newCase(S.cat !== '全部' ? S.cat : GROUPS.find((x) => x.name === S.cg)?.cats[0] || '理賠'); App.render(); break;
    case 'back': S.showDetail = false; App.render(); break;
    case 'ref': c.isRef = !c.isRef; saveCase(c); App.render(); toast(c.isRef ? '已加入理賠參考（不顯示客戶姓名）' : '已從理賠參考移除'); break;
    case 'delcase': if (armConfirm(b, '再按一次確定刪除')) { c.docs.forEach((doc) => Files.remove(doc.fileId)); (c.links || []).forEach((id) => { const o = Vault.get('cases', id); if (o) { o.links = (o.links || []).filter((x) => x !== c.id); saveCase(o); } }); Vault.del('cases', c.id); S.sel = null; S.showDetail = false; App.render(); } break;
    case 'pdf': openPrintPick(c.docs, (c.client || '案件') + '-' + (c.title || '文件')); break;
    case 'share': openShare(c); break;
    case 'rshare': { const rc = Vault.get('cases', S.refSel); if (rc) openShare(rc, null, refDocs(rc).map(([d]) => d)); break; }
    case 'gocase': S.view = 'cases'; S.sel = S.refSel; S.showDetail = true; App.render(); break;
    case 'addphone': { const n = Vault.put('notes', { kind: 'quick', group: '電話', title: '', body: '' }); editNote(n.id, true); break; }
    case 'import': openImport(); break;
    case 'lock': lock(); break;
    case 'signout': await Vault.save(); Drive.signOut(); break;
  }
});
function linkClient(c) { // 案件填了客戶名字：找到同名客戶就連起來，沒有就自動建立
  const name = (c.client || '').trim(); c.client = name;
  if (!name) { c.clientId = ''; return null; }
  let cl = clients().find((x) => x.name === name), made = false;
  if (!cl) { cl = Vault.put('clients', { name, docs: [] }); made = true; }
  c.clientId = cl.id; return made ? cl : null;
}
app.addEventListener('change', () => { App._defer = true; setTimeout(() => (App._defer = false), 0); }, true);
app.addEventListener('change', (e) => {
  if (e.target.id === 'kScript') { S.script = e.target.value; App.render(); return; }
  const bdn = e.target.dataset?.bdone; if (bdn) { const dd = binderData(), set = new Set(dd.done || []); e.target.checked ? set.add(bdn) : set.delete(bdn); dd.done = [...set]; binderSave(dd); App.render(); return; }
  if (BD.edit && e.target.dataset?.bdcat) { const v = e.target.value.trim(), k = e.target.dataset.bdcat, c = bdCat(k, BD.draft); if (v) BD.draft.cats[k] = [v, c[1], bdCol(k, BD.draft)]; return; }
  const bf = e.target.dataset?.bf; if (bf && BD.edit) { const it = e.target.closest('[data-bid]'), r = it && BD.draft.rows.find((x) => x.id === it.dataset.bid); if (!r) return; if (bf === 'q') { const n = parseInt(e.target.value, 10); r.q = isNaN(n) ? null : Math.max(0, n); } else r[bf] = e.target.value.trim(); return; }
  const kgq = e.target.dataset?.kgq; if (kgq) { const [cid, iid] = kgq.split(':'), n = Math.max(0, parseInt(e.target.value, 10) || 0), g = kgRec(cid); if (!g) return; g.items = { ...(g.items || {}) }; if (n) g.items[iid] = n; else delete g.items[iid]; kgTidy(g); if (n) { const k = Vault.get('calls', cid); if (k?.giftSkip) { k.giftSkip = false; Vault.put('calls', k); } } App.render(); return; }
  const kgm = e.target.dataset?.kgm; if (kgm) { const g = kgRec(kgm); if (!g) return; g.method = e.target.value; kgTidy(g); App.render(); return; }
  const kgd = e.target.dataset?.kgd; if (kgd) { const g = kgRec(kgd); if (!g) return; g.status = e.target.checked ? '已送' : '預備'; g.doneDate = e.target.checked ? localDay() : ''; kgTidy(g); App.render(); return; }
  const kln = e.target.dataset?.klognote; if (kln) { const k = curCall(); const l = k && (k.logs || []).find((x) => x.id === kln); if (l) { l.note = e.target.value.trim(); Vault.put('calls', k); App.render(); } return; }
  const kte = e.target.dataset?.kte; if (kte) { const k = Vault.get('calls', kte); if (!k) return; const f = e.target.dataset.kfield; k[f] = e.target.type === 'checkbox' ? e.target.checked : f === 'name' || f === 'hh' ? e.target.value.trim() : e.target.value; if (f === 'hh') k.hhOk = !!k.hh; if (f === 'giftQty') { k.giftQty = String(k.giftQty).replace(/\D/g, ''); if (+k.giftQty > 0) { k.giftTbd = true; k.giftSkip = false; } } if (f === 'giftTbd' && !k.giftTbd) k.giftQty = ''; if (f === 'giftTbd' && k.giftTbd) k.giftSkip = false; if (f === 'giftSkip' && k.giftSkip) { k.giftTbd = false; k.giftQty = ''; } Vault.put('calls', k); if (['giftTbd', 'giftQty', 'giftSkip'].includes(f)) kgSync(k); if (e.target.type === 'checkbox' || e.target.tagName === 'SELECT' || f === 'visitDate' || f === 'giftQty') App.render(); return; }
  const kqn = e.target.dataset?.kqn; if (kqn) { const k = curCall(); if (!k) return; const q = clueQ().qs.find((x) => x.id === kqn), C = k.clues = k.clues || {}, a = C[kqn] = C[kqn] || { t: q?.title || '', sel: [] }; a.note = e.target.value.trim(); a.at = new Date().toISOString(); Vault.put('calls', k); return; }
  const kf = e.target.dataset?.kf; if (kf) { const k = curCall(); if (!k) return; k[kf] = kf === 'name' ? e.target.value.trim() : e.target.value; Vault.put('calls', k); if (['status', 'nextDate', 'nextTime', 'visitDate', 'otherWhy'].includes(kf)) App.render(); return; } // 打字的欄位不重畫，鍵盤才不會收起來
  const cf = e.target.dataset?.cf; const cl = curClient();
  if (cf && cl) {
    cl[cf] = e.target.value; if (cf === 'name') cl.name = cl.name.trim();
    Vault.put('clients', cl);
    if (cf === 'name') { cases().filter((c) => c.clientId === cl.id).forEach((c) => { c.client = cl.name; saveCase(c); }); App.render(); }
    return;
  }
});
app.addEventListener('change', (e) => {
  const tk = ['tldate', 'tltitle', 'tlnote'].find((k) => e.target.dataset?.[k] != null);
  if (tk) { const c = cur(); const it = c?.timeline?.find((x) => x.id === e.target.dataset[tk]); if (!it) return; it[{ tldate: 'date', tltitle: 'title', tlnote: 'note' }[tk]] = e.target.value; saveCase(c); if (tk !== 'tlnote') App.render(); return; }
  if (e.target.dataset?.pprod != null) { const c = cur(); if (!c) return; c.people[+e.target.dataset.pprod].product = e.target.value; saveCase(c); return; }
  if (e.target.dataset?.docdate != null) { const c = cur(); if (!c) return; c.docs[+e.target.dataset.docdate].date = e.target.value; saveCase(c); App.render(); return; }
  if (e.target.dataset?.cdocdate != null) { const cl = curClient(); if (!cl) return; cl.docs[+e.target.dataset.cdocdate].date = e.target.value; Vault.put('clients', cl); App.render(); return; }
  if (e.target.dataset?.movedoc != null) { const c = cur(); if (!c) return; c.docs[+e.target.dataset.movedoc].folder = e.target.value; saveCase(c); App.render(); return; }
  if (e.target.id === 'docUp' || e.target.id === 'docUpC') { const fs = [...e.target.files]; e.target.value = ''; takeImages(fs); }
});
app.addEventListener('change', (e) => { if (e.target.dataset?.catgroup != null) { const c = cur(); const g = GROUPS.find((x) => x.name === e.target.value); if (c && g?.cats.length) { c.cat = g.cats[0]; saveCase(c); App.render(); setTimeout(() => $('f_cat')?.focus(), 30); } return; } if (e.target.dataset?.f === 'client') { const c = cur(); if (!c) return; c.client = e.target.value; const made = linkClient(c); saveCase(c); App.render(); if (made) toast(`已建立客戶「${made.name}」`); return; } if (e.target.id === 'nImgs') { const k = e.target.files.length; $('nImgsN').textContent = k ? `已選 ${k} 張` : ''; return; } const f = e.target.dataset?.f; const c = cur(); if (!f || !c) return; c[f] = e.target.value; saveCase(c); if (['cat', 'status', 'cost', 'ratio', 'client', 'title', 'date'].includes(f)) App.render(); });
app.addEventListener('input', (e) => {
  if (e.target.id === 'uwQ') { S.uwSys = ''; uwFilter(e.target.value.trim()); return; }
  const ds = e.target.dataset || {}; if (ds.f || ds.cf || ds.kf || ds.tltitle || ds.tlnote || ds.pprod) savePill('editing');
  if (e.target.classList?.contains('grow')) fitNote(e.target);
  if (ds.inl) { const n = Vault.get('notes', ds.inl); if (n) { n[ds.inlk] = e.target.value; clearTimeout(S.inlT); S.inlT = setTimeout(() => Vault.put('notes', n), 300); } return; }
  if (e.target.classList?.contains('tlnote')) { fitNote(e.target); return; }
  if (e.target.id === 'q') { S.q = e.target.value; if (!e.isComposing) App.render(); }
  if (e.target.id === 'kHhQ') { S.hhq = e.target.value; if (!e.isComposing) App.render(); } // 注音選字中不要重畫，否則會打斷輸入法
  if (e.target.id === 'qq') {
    const q = e.target.value.trim(); const box = $('qres'); if (!q) { box.innerHTML = ''; return; }
    const cls = clients().filter((x) => [x.name, x.phone, x.line, x.note].join(' ').includes(q)).slice(0, 6);
    const ks = calls().filter((x) => [x.name, x.phone, x.source].join(' ').includes(q)).slice(0, 6);
    const ns = notes().filter((n) => (n.title + n.body).includes(q)).slice(0, 6), cs = cases().filter((c) => [c.client, c.title, c.notes, c.next].join(' ').includes(q)).slice(0, 6);
    box.innerHTML = `<div class="cards" style="margin-bottom:6px">${ks.map((x) => `<button class="item" data-gocall="${x.id}"><span class="t">${esc(x.name || '未填姓名')}</span><span class="s">電訪 · ${esc(x.status)}</span></button>`).join('')}${cls.map((x) => `<button class="item" data-goclient="${x.id}"><span class="t">${esc(x.name || '未填姓名')}</span><span class="s">客戶</span></button>`).join('')}${ns.map((n) => `<div class="card"><h3><span>${esc(n.title)}</span><span class="sub">${esc(n.group)}</span></h3><pre>${esc(n.body)}</pre></div>`).join('')}${cs.map((c) => `<button class="item${itemCls(c.status)}" data-gocase="${c.id}"><span class="t">${esc(c.client)} · ${esc(c.title)}</span><span class="s">${esc(caseSummary(c))}</span></button>`).join('')}</div>${!ks.length && !cls.length && !ns.length && !cs.length ? '<div class="sub">找不到。</div>' : ''}`;
  }
});
app.addEventListener('change', (e) => { // 新契約清單：打勾、過程紀錄
  const ds = e.target.dataset || {}; if (!ds.ncc && !ds.ncv) return; const c = cur(); if (!c) return; c.nc = c.nc || {};
  if (ds.ncc) { c.nc.chk = { ...(c.nc.chk || {}), [ds.ncc]: e.target.checked }; saveCase(c); App.render(); }
  else { c.nc.val = { ...(c.nc.val || {}), [ds.ncv]: e.target.value }; saveCase(c); }
});
app.addEventListener('toggle', (e) => { if (e.target.classList?.contains('ginv')) S.ginvOpen = e.target.open; }, true);
app.addEventListener('change', (e) => { // 送禮表格：直接改數量、分類、送法、已送、備註
  if (e.target.id === 'gImgs') { const fs = [...e.target.files]; e.target.value = ''; if (fs.length) giftBulkImages(fs); return; }
  const ds = e.target.dataset || {};
  if (ds.gq2) { const [gid, iid] = ds.gq2.split(':'); const g = Vault.get('gifts', gid); if (!g) return; const n = Math.max(0, parseInt(e.target.value, 10) || 0); g.items = { ...(g.items || {}) }; if (n) g.items[iid] = n; else delete g.items[iid]; Vault.put('gifts', g); App.render(); return; }
  if (ds.gname) { const g = Vault.get('gifts', ds.gname), v = e.target.value.trim(); if (!g || !v) return; // 改名字：連到客戶或服務件的，連那邊的名字一起改
    const src = g.who?.type === 'client' ? Vault.get('clients', g.who.id) : g.who?.type === 'call' ? Vault.get('calls', g.who.id) : null;
    if (src) { src.name = v; Vault.put(g.who.type === 'client' ? 'clients' : 'calls', src); } g.who = { ...(g.who || {}), name: v }; Vault.put('gifts', g); return; }
  if (ds.gg && e.target.value === '__edit') { App.render(); openGiftGroupEditor(); return; }
  if (ds.gg) { const [gid, f] = ds.gg.split(':'); const g = Vault.get('gifts', gid); if (!g) return; g[f] = e.target.value.trim(); Vault.put('gifts', g); if (f === 'group') App.render(); return; }
  if (ds.gwho) { // 改類型：名字跟客戶或服務件一樣就自動連過去，不一樣就只標類型
    const g = Vault.get('gifts', ds.gwho); if (!g) return; const t = e.target.value, name = giftWho(g);
    const hit = t === 'client' ? clients().find((x) => x.name === name) : t === 'call' ? calls().find((x) => x.name === name) : null;
    g.who = { type: t, id: hit?.id || '', name }; Vault.put('gifts', g); App.render();
    toast(hit ? `已連到${t === 'client' ? '客戶' : '服務件'}「${name}」` : t === 'other' ? '已改成親友' : `已標成${t === 'client' ? '客戶' : '服務件'}（找不到同名的，先只標類型）`); return;
  }
  if (ds.gdone) { const g = Vault.get('gifts', ds.gdone); if (!g) return; g.status = e.target.checked ? '已送' : '預備'; g.doneDate = e.target.checked ? localDay() : ''; Vault.put('gifts', g); App.render(); }
});
app.addEventListener('toggle', (e) => { if (e.target.classList?.contains('gcymid')) { S.gcyMid = e.target.open; const t = e.target.querySelector('summary .sub'); if (t) t.textContent = S.gcyMid ? '點這裡收起' : '點這裡展開'; } }, true);
app.addEventListener('change', async (e) => { if (e.target.id !== 'qzFile') return; const file = e.target.files[0]; if (!file) return; try { const n = qzImport(JSON.parse(await file.text())), r = qzImport.rates; toast([n ? `匯入 ${n} 題` : '', r ? `費率表 ${r} 張` : ''].filter(Boolean).join('、') || '沒有新題目（都已經有了）'); App.render(); } catch (err) { toast('讀不懂這個檔案，要是題庫的 .json'); } }); // 練習：匯入題庫
app.addEventListener('change', (e) => { const t = e.target, k = t.dataset?.calc, i = t.dataset?.calcv; if (k == null && i == null) return; const v = +t.value; // 試算：年齡、匯率、方案金額
  if (k === 'age') S.calc.age = Math.max(0, Math.min(75, Math.round(v) || 0)); else if (k === 'fx') { if (v > 0) try { localStorage.setItem('crm-fx', String(v)); } catch (er) { } } else if (v > 0) S.calc.plans[+i].v = v; App.render(); });
app.addEventListener('change', (e) => { const f = e.target.dataset?.qzmeta; if (!f) return; const b = qzBank(), s2 = b.sets[S.qzCode] || (b.sets[S.qzCode] = { name: '', qs: [] }); s2[f] = e.target.value.trim(); Vault.put('settings', b); App.render(); }); // 練習：商品資料（名稱、險種、期間、保費）
app.addEventListener('toggle', (e) => { const k = e.target.dataset?.qzopen; if (k == null) return; S.qzOpen = { ...(S.qzOpen || {}), [k]: e.target.open }; }, true);
app.addEventListener('change', (e) => { // 送禮：年度週期的表格
  const k = e.target.dataset?.gcyt; if (!k) return; const d = gcyData(), [a, i, j] = k.split('|');
  if (i == null) d[a] = e.target.value.trim(); else d[a][+i][+j] = e.target.value.trim();
  if (a === 'pocket' && d.pocket[+i].every((v) => !v)) { d.pocket.splice(+i, 1); gcySave(d); App.render(); return; } // 整列清空＝刪掉這列
  gcySave(d);
});
app.addEventListener('change', (e) => { // 送禮：品項和活動名稱
  const gh = e.target.dataset?.ghave; if (gh) { const ev = Vault.get('gevents', S.gev); const it = ev?.items.find((x) => x.id === gh); if (!it) return; const v = e.target.value.trim(); if (v === '') delete it.have; else it.have = Math.max(0, parseInt(v, 10) || 0); S.ginvOpen = true; Vault.put('gevents', ev); App.render(); return; }
  const gi = e.target.dataset?.gitem; if (gi) { const ev = Vault.get('gevents', S.gev); const it = ev?.items.find((x) => x.id === gi); if (!it) return; const f = e.target.dataset.gf; it[f] = f === 'qty' ? Math.max(0, parseInt(e.target.value, 10) || 0) : e.target.value.trim(); Vault.put('gevents', ev); App.render(); return; }
  const gef = e.target.dataset?.gevf; if (gef) { const ev = Vault.get('gevents', S.gev); if (!ev) return; ev[gef] = e.target.value.trim(); Vault.put('gevents', ev); App.render(); }
});
app.addEventListener('compositionend', (e) => { if (e.target.id === 'q') { S.q = e.target.value; App.render(); } if (e.target.id === 'kHhQ') { S.hhq = e.target.value; App.render(); } });
const ov = $('ovRoot');
let NE = null; // 正在編輯的筆記（拖曳／貼上圖片會加到這裡）
async function shrink(file, max = 2400, q = 0.85) { // 截圖縮到合理大小，文字仍清楚
  const bmp = await createImageBitmap(file).catch(() => null); if (!bmp) return null;
  const r = Math.min(1, max / Math.max(bmp.width, bmp.height));
  const c = document.createElement('canvas'); c.width = Math.round(bmp.width * r); c.height = Math.round(bmp.height * r);
  const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.drawImage(bmp, 0, 0, c.width, c.height);
  return await new Promise((ok) => c.toBlob((b) => ok(b), 'image/jpeg', q));
}
const isPdfFile = (f) => f.type === 'application/pdf' || /\.pdf$/i.test(f.name || '');
async function addNoteImages(n, files) { // 範本／SOP 附件：圖片幾乎不縮（步驟圖小字要清楚），PDF 原檔保存
  const imgs = [...files].filter((f) => /^image\//.test(f.type)), pdfs = [...files].filter(isPdfFile); let added = 0;
  for (const f of imgs) { const blob = await shrink(f, 5000, 0.92); if (!blob) continue; const id = await Files.add(blob, n.title || '附圖'); n.images = [...(n.images || []), id]; added++; }
  for (const f of pdfs) { const name = (f.name || n.title || '附件').replace(/\.pdf$/i, ''); const id = await Files.add(new Blob([await f.arrayBuffer()], { type: 'application/pdf' }), name); n.pdfs = [...(n.pdfs || []), { id, name }]; added++; }
  if (added) Vault.put('notes', n); imgs.push(...pdfs);
  if (imgs.length > added) toast('有圖片打不開，換一張試試');
  return added;
}
const tplRowHTML = (t) => `<div class="etpl" data-tid="${t?.id || ''}"><div class="etplhead"><span class="tags etch">${[...new Set([...TPLGROUPS, ...(t ? chOf(t) : [])])].map((g) => `<button type="button" class="tag sm${(t ? chOf(t) : ['LINE']).includes(g) ? ' on' : ''}" data-t="${esc(g)}">${esc(g)}</button>`).join('')}</span><input class="ett" value="${esc(t?.title || '')}" placeholder="範本標題（可不填，用 SOP 標題）" aria-label="範本標題"><button type="button" class="tldel etx" aria-label="取消連結" title="取消連結（範本會留在範本頁）">✕</button></div><textarea class="etb" rows="5" placeholder="{客戶}您好，…" aria-label="範本內容">${esc(t?.body || '')}</textarea></div>`;
function editNote(id, isNew) {
  const n = Vault.get('notes', id);
  const alsoHTML = () => `<div class="f" style="font-size:13px;color:var(--muted)">也放在（可不選）<div class="tags" id="eAlso">${(n.alsoCats || []).map((k) => `<button type="button" class="tag sm on" data-also="${esc(k)}">${esc(k)} ✕</button>`).join('')}<select id="eAlsoSel" class="linktpl" style="padding:3px 8px;font-size:13px"><option value="">＋ 也放在其他分類…</option>${catOptions('', '')}</select></div></div>`; const withImgs = n.kind !== 'quick';
  NE = withImgs ? n : null;
  const imgsBlock = () => `<div class="sub">附圖 · 可以把圖片拖進來，或按 Ctrl+V 貼上截圖</div><div class="nimgs edit">${(n.images || []).map((f, i) => `<div class="nimgwrap"><button class="nimg" data-vimg="${f}" aria-label="放大看圖"><img data-fid="${f}" alt=""></button><button class="nimgmk" data-mkimg="${i}" aria-label="標註重點" title="標註重點">✏️</button>${n.imgMarks?.[f]?.note || hasMark(n.imgMarks?.[f]) ? '<span class="nimgdot" title="有標註"></span>' : ''}<button class="nimgrot" data-rotimg="${i}" aria-label="向右轉 90 度" title="轉方向">↻</button><button class="nimgdel" data-delimg="${i}" aria-label="移除這張圖">✕</button></div>`).join('')}<button class="adddoc nimgadd" id="eCam">${ICON.scan}拍照／掃描</button><button class="adddoc nimgadd" id="eAddImg">＋ 選圖片／PDF</button></div>${(n.pdfs || []).length ? `<div class="npdfs">${n.pdfs.map((p, i) => `<span class="npdf"><button type="button" class="npdfo" data-vpdf="${i}">📄 ${esc(p.name)}</button><button type="button" class="npdfx" data-delpdf="${i}" aria-label="移除這個 PDF">✕</button></span>`).join('')}</div>` : ''}<input type="file" id="eImgs" accept="image/*,application/pdf,.pdf" multiple>`;
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${n.kind === 'quick' ? '電話' : '編輯'}</h2><button class="btn" id="eCancel">取消</button><button class="btn pri" id="eSave">儲存</button></div><div class="ovbody" style="flex-direction:column;max-width:720px;margin:0 auto;width:100%">${n.kind === 'sop' || n.kind === 'tpl' ? `<div class="f">業務別${lineSeg(lineN(n), 'eline', NLINES)}</div>` : ''}${n.kind === 'sop' ? `<label class="f">分類<select id="eC">${catOptions(catOf(n), '通用（不屬於特定分類）')}</select></label>${alsoHTML()}${Object.keys(TAGS).map((key) => `<div class="f" data-tagrow="${key}" style="font-size:13px;color:var(--muted)${tagShown(key, lineN(n)) ? '' : ';display:none'}">${TAGS[key].label}<div class="tags" data-etag="${key}">${[...new Set([...tagList(key), ...TAGS[key].of(n)])].map((t) => `<button type="button" class="tag sm${TAGS[key].of(n).includes(t) ? ' on' : ''}" data-t="${esc(t)}">${esc(t)}</button>`).join('')}</div></div>`).join('')}` : ''}${n.kind === 'tpl' ? `<label class="f">分類<select id="eC">${catOptions(n.cat, '通用')}</select></label>${alsoHTML()}<div class="f" style="font-size:13px;color:var(--muted)">用在哪裡（可複選）<div class="tags" data-etag="channels">${[...new Set([...TPLGROUPS, ...chOf(n)])].map((g) => `<button type="button" class="tag sm${chOf(n).includes(g) ? ' on' : ''}" data-t="${esc(g)}">${esc(g)}</button>`).join('')}</div></div><div class="f">掛在哪些 SOP 底下<div class="tags" id="eSops">${sopsOf(n).map((id) => Vault.get('notes', id)).filter(Boolean).map((x) => `<button type="button" class="tag sm on" data-sopid="${x.id}">${esc(x.title)} ✕</button>`).join('')}</div><select id="eS"><option value="">＋ 連結到 SOP…</option>${notes().filter((x) => x.kind === 'sop').sort((a, b) => (catOf(b) === n.cat) - (catOf(a) === n.cat) || (a.title || '').localeCompare(b.title || '')).map((x) => `<option value="${x.id}">${esc(x.title || '未命名')}${catOf(x) ? '（' + esc(catOf(x)) + '）' : ''}</option>`).join('')}</select></div><div class="sub">可以寫 {客戶}、{日期}，從案件複製時會自動帶入。</div>` : ''}<label class="f">${n.kind === 'quick' ? '名稱' : '標題'}<input id="eT" value="${esc(n.title)}"></label>${n.kind === 'quick' ? `<label class="f">電話<input id="eB" inputmode="tel" value="${esc(n.body)}"></label>` : `<label class="f">${n.kind === 'sop' ? '作業步驟' : '內容'}<textarea id="eB" rows="${n.kind === 'sop' ? 8 : 10}">${esc(n.body)}</textarea></label><div id="eImgBox">${imgsBlock()}</div>`}${n.kind === 'sop' ? `<div class="f etplbox"><b style="font-size:14px;color:var(--ink)">給客戶的範本</b><span class="sub">這個作業要傳給客戶的 LINE／簡訊，可以寫 {客戶}、{日期}。會同時出現在「範本」頁和同類案件裡。</span><div id="eTpls">${notes().filter((t) => t.kind === 'tpl' && sopsOf(t).includes(n.id)).map(tplRowHTML).join('')}</div><div class="actions" style="margin:0"><button type="button" class="btn" id="eAddTpl">＋ 寫一則新範本</button><select id="eLinkTpl" class="linktpl"><option value="">🔗 連結已有的範本…</option>${notes().filter((t) => t.kind === 'tpl' && !sopsOf(t).includes(n.id)).sort((a, b) => (b.cat === catOf(n)) - (a.cat === catOf(n)) || (a.title || '').localeCompare(b.title || '')).map((t) => `<option value="${t.id}">${esc(t.title || '未命名')}${t.cat ? '（' + esc(t.cat) + '）' : ''}</option>`).join('')}</select></div></div>` : ''}${n.kind === 'quick' && !isNew ? '<div class="actions"><button class="btn danger" id="eDel">刪除這支電話</button></div>' : ''}</div></div>`;
  const close = () => { NE = null; ov.innerHTML = ''; App.render(); };
  if ($('eS')) {
    $('eS').onchange = (e) => { const id = e.target.value; e.target.value = ''; if (!id || $('eSops').querySelector(`[data-sopid="${id}"]`)) return; const x = Vault.get('notes', id); $('eSops').insertAdjacentHTML('beforeend', `<button type="button" class="tag sm on" data-sopid="${id}">${esc(x.title || '未命名')} ✕</button>`); };
    $('eSops').onclick = (e) => { const b = e.target.closest('[data-sopid]'); if (b) b.remove(); };
  }
  if ($('eAlsoSel')) {
    $('eAlsoSel').value = '';
    $('eAlsoSel').onchange = (e) => { const k = e.target.value; e.target.value = ''; if (!k || $('eAlso').querySelector(`[data-also="${CSS.escape(k)}"]`)) return; e.target.insertAdjacentHTML('beforebegin', `<button type="button" class="tag sm on" data-also="${esc(k)}">${esc(k)} ✕</button>`); };
    $('eAlso').onclick = (e) => { const b = e.target.closest('[data-also]'); if (b) b.remove(); };
  }
  if ($('eLinkTpl')) $('eLinkTpl').onchange = (e) => { const t = Vault.get('notes', e.target.value); e.target.value = ''; if (!t || $('eTpls').querySelector(`[data-tid="${t.id}"]`)) return; $('eTpls').insertAdjacentHTML('beforeend', tplRowHTML(t)); toast(`已連結「${t.title}」，按儲存才會生效`); };
  if ($('eAddTpl')) {
    $('eAddTpl').onclick = () => { $('eTpls').insertAdjacentHTML('beforeend', tplRowHTML(null)); $('eTpls').lastElementChild.querySelector('.etb').focus(); };
    $('eTpls').onclick = (e) => { const ch = e.target.closest('.etch [data-t]'); if (ch) { ch.classList.toggle('on'); return; } const x = e.target.closest('.etx'); if (!x) return; const row = x.closest('.etpl'); row.hidden = true; row.dataset.del = 1; if (row.dataset.tid) toast('已取消連結，範本還會留在「範本」頁'); };
  }
  const saveTpls = () => { // SOP 底下的範本跟著 SOP 一起存
    ov.querySelectorAll('.etpl').forEach((row) => {
      const tid = row.dataset.tid, old = tid && Vault.get('notes', tid);
      if (row.dataset.del) { if (old) { old.sopIds = sopsOf(old).filter((x) => x !== n.id); delete old.sopId; Vault.put('notes', old); } row.remove(); return; }
      const body = row.querySelector('.etb').value, title = row.querySelector('.ett').value.trim(), channels = [...row.querySelectorAll('.etch .tag.on')].map((x) => x.dataset.t), group = channels[0] || '其他';
      if (!old && !body.trim() && !title) return;
      const t = old || { kind: 'tpl', images: [], cat: n.cat || '', line: n.line || lineN(n) }; // 已有的範本只更新內容和連結，不改它自己的分類
      Object.assign(t, { group, channels, title: title || n.title || '未命名', body, sopIds: [...new Set([...sopsOf(t), n.id])] }); delete t.sopId;
      Vault.put('notes', t); row.dataset.tid = t.id;
    });
  };
  ov.querySelectorAll('[data-eline]').forEach((b) => (b.onclick = () => {
    ov.querySelectorAll('[data-eline]').forEach((x) => x.classList.remove('on', 'st-go')); b.classList.add('on', 'st-go');
    const ln = b.dataset.eline; ov.querySelectorAll('[data-tagrow]').forEach((r) => { r.style.display = tagShown(r.dataset.tagrow, ln) ? '' : 'none'; });
  }));
  ov.querySelectorAll('[data-etag]').forEach((box) => (box.onclick = (e) => { const t = e.target.closest('[data-t]'); if (t) t.classList.toggle('on'); }));
  const collect = () => {
    n.title = $('eT').value.trim() || '未命名'; n.body = $('eB').value;
    if ($('eG')) n.group = $('eG').value; if ($('eC')) n.cat = $('eC').value; if ($('eSops')) { n.sopIds = [...$('eSops').querySelectorAll('[data-sopid]')].map((b) => b.dataset.sopid); delete n.sopId; }
    const ln = ov.querySelector('[data-eline].on'); if (ln) n.line = ln.dataset.eline;
    if ($('eAlso')) n.alsoCats = [...$('eAlso').querySelectorAll('[data-also]')].map((b) => b.dataset.also).filter((k) => k !== n.cat);
    if (n.kind === 'tpl') { const box = ov.querySelector('[data-etag="channels"]'); if (box) { n.channels = [...box.querySelectorAll('.tag.on')].map((x) => x.dataset.t); n.group = n.channels[0] || '其他'; } }
    if (n.kind === 'sop') { n.v2 = true; ov.querySelectorAll('[data-etag]').forEach((box) => { n[box.dataset.etag] = [...box.querySelectorAll('.tag.on')].map((x) => x.dataset.t); }); saveTpls(); }
  };
  const wireImgs = () => {
    if (!withImgs) return;
    $('eImgBox').innerHTML = imgsBlock(); drawThumbs();
    $('eAddImg').onclick = () => $('eImgs').click();
    $('eCam').onclick = () => { // 先把正在打的字存起來，掃描完再回到編輯
      collect(); delete n.refresh; Vault.put('notes', n);
      NE = null;
      openScanner(n, {
        onDone: async (pages) => { for (const p of pages) { n.images = [...(n.images || []), await Files.add(p.blob, n.title || p.name)]; URL.revokeObjectURL(p.url); } if (pages.length) Vault.put('notes', n); editNote(id, isNew); },
        onCancel: () => editNote(id, isNew),
      });
    };
    $('eImgs').onchange = async (e) => { const fs = [...e.target.files]; e.target.value = ''; toast('加入中…'); await addNoteImages(n, fs); wireImgs(); };
    $('eImgBox').querySelectorAll('[data-vimg]').forEach((b) => (b.onclick = () => openViewer({ fileId: b.dataset.vimg, name: n.title || '附圖' }, true)));
    $('eImgBox').querySelectorAll('[data-mkimg]').forEach((b) => (b.onclick = () => { // 標註：先存好正在打的字，標完回到編輯
      const f = n.images[+b.dataset.mkimg], m = n.imgMarks?.[f] || {};
      collect(); delete n.refresh; Vault.put('notes', n); NE = null;
      openMask({ docs: [{ fileId: f, name: n.title || '附圖', masks: m.masks || [], marks: m.marks || [], note: m.note || '' }] }, 0, 'notes', {
        title: '標註', tool: 'circle',
        onSave: (r) => { n.imgMarks = { ...(n.imgMarks || {}) }; if (hasMark(r) || r.note) n.imgMarks[f] = r; else delete n.imgMarks[f]; Vault.put('notes', n); editNote(id, isNew); toast('已存標註，原圖保留'); },
        onCancel: () => editNote(id, isNew),
      });
    }));
    $('eImgBox').querySelectorAll('[data-rotimg]').forEach((b) => (b.onclick = async () => { // 轉方向：存成新的一張，換掉舊的
      if (b.disabled) return; b.disabled = true; const i = +b.dataset.rotimg, old = n.images[i];
      try { const blob = await rotateBlob(old); const nid = await Files.add(blob, n.title || '附圖'); n.images[i] = nid; if (n.imgMarks?.[old]) { n.imgMarks[nid] = rotateMarks(n.imgMarks[old]); delete n.imgMarks[old]; } Files.remove(old); Vault.put('notes', n); wireImgs(); }
      catch (e) { toast('轉不了，請確認網路後再試'); b.disabled = false; }
    }));
    $('eImgBox').querySelectorAll('[data-vpdf]').forEach((b) => (b.onclick = () => { const p = n.pdfs[+b.dataset.vpdf]; openViewer({ fileId: p.id, name: p.name, type: 'pdf' }, true); }));
    $('eImgBox').querySelectorAll('[data-delpdf]').forEach((b) => (b.onclick = () => { const [p] = n.pdfs.splice(+b.dataset.delpdf, 1); Files.remove(p.id); Vault.put('notes', n); wireImgs(); }));
    $('eImgBox').querySelectorAll('[data-delimg]').forEach((b) => (b.onclick = () => { const [f] = n.images.splice(+b.dataset.delimg, 1); Files.remove(f); if (n.imgMarks) delete n.imgMarks[f]; Vault.put('notes', n); wireImgs(); }));
  };
  NE && (NE.refresh = wireImgs);
  wireImgs();
  $('eCancel').onclick = () => { if (isNew) { (n.images || []).forEach((f) => Files.remove(f)); (n.pdfs || []).forEach((p) => Files.remove(p.id)); notes().filter((t) => t.kind === 'tpl' && sopsOf(t).includes(id)).forEach((t) => { if (sopsOf(t).length === 1) Vault.del('notes', t.id); else { t.sopIds = sopsOf(t).filter((x) => x !== id); Vault.put('notes', t); } }); Vault.del('notes', id); } close(); };
  $('eSave').onclick = () => { collect(); delete n.refresh; Vault.put('notes', n); close(); };
  if ($('eDel')) $('eDel').onclick = () => { Vault.del('notes', id); close(); };
}

/* ================= 批次匯入（Claude 整理好的匯入碼） ================= */
const KIND_LABEL = { sop: 'SOP', quick: '電話', tpl: '範本' };
function parseImport(text) {
  const t = text.trim().replace(/^```[a-z]*\s*|```\s*$/g, '');
  let arr; try { arr = JSON.parse(t); } catch (e) { return { err: '匯入碼格式不對，請整段完整複製貼上' }; }
  if (!Array.isArray(arr)) arr = [arr];
  const items = arr.filter((x) => x && typeof x === 'object' && KIND_LABEL[x.kind] && (x.title || x.body)).map((x) => ({
    kind: x.kind,
    group: x.kind === 'sop' ? String(x.group || '') : x.kind === 'tpl' ? (TPLGROUPS.includes(x.group) ? x.group : '其他') : '電話',
    title: String(x.title || '未命名').slice(0, 200), body: String(x.body || ''), cat: CATS.includes(x.cat) ? x.cat : x.kind === 'sop' ? mapGroup(x.group) : '',
    ...(x.kind === 'tpl' ? { channels: Array.isArray(x.channels) ? x.channels.map(String) : [TPLGROUPS.includes(x.group) ? x.group : '其他'] } : {}),
    ...(x.kind === 'sop' ? { v2: true, kinds: Array.isArray(x.kinds) ? x.kinds.map(String) : [], tools: Array.isArray(x.tools) ? x.tools.map(String) : (x.group === LEGACY_T ? ['T字障'] : []) } : {}),
  }));
  if (!items.length) return { err: '裡面沒有可以匯入的項目' };
  return { items };
}
function openImport() {
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>批次匯入</h2><button class="btn" id="imCancel">取消</button><button class="btn pri" id="imGo">檢查</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:760px;margin:0 auto;width:100%">
   <div class="note">把 Claude 給你的匯入碼整段貼進來，按「檢查」，確認內容後再匯入。之後每一張都可以再點「編輯」修改。</div>
   <label class="f">匯入碼<textarea id="imText" rows="12" style="font-family:var(--f-num);font-size:13px"></textarea></label>
   <div class="err" id="imErr" style="color:var(--danger);font-size:13px"></div><div id="imPrev"></div></div></div>`;
  $('imCancel').onclick = () => (ov.innerHTML = '');
  $('imText').oninput = () => { $('imErr').textContent = ''; $('imPrev').innerHTML = ''; $('imGo').textContent = '檢查'; $('imGo').onclick = check; };
  const check = () => {
    const r = parseImport($('imText').value);
    if (r.err) { $('imErr').textContent = r.err; return; }
    const dup = new Set(notes().map((n) => n.kind + '|' + n.title));
    $('imPrev').innerHTML = `<div class="sub" style="margin:4px 0 8px">共 ${r.items.length} 項${r.items.some((x) => dup.has(x.kind + '|' + x.title)) ? '（標「已有」的是同名項目，會另外新增一張，不會蓋掉）' : ''}</div><div class="cards">${r.items.map((x) => `<div class="card"><h3><span>${esc(x.title)}</span><span class="sub">${KIND_LABEL[x.kind]} · ${esc(x.group)}${dup.has(x.kind + '|' + x.title) ? ' · 已有' : ''}</span></h3><pre>${esc(x.body)}</pre></div>`).join('')}</div>`;
    $('imGo').textContent = `匯入 ${r.items.length} 項`;
    $('imGo').onclick = () => { r.items.forEach((x) => Vault.put('notes', { ...x })); ov.innerHTML = ''; App.render(); toast(`已匯入 ${r.items.length} 項`); };
  };
  $('imGo').onclick = check;
  setTimeout(() => $('imText')?.focus(), 50);
}

/* ================= 掃描 ================= */
const fileIn = $('fileIn'), fileLib = $('fileLib');
let SC = null;
const CASE_DOC_NAMES = ['醫療收據', '診斷證明', '申請書', '其他'];
const CLIENT_DOC_NAMES = ['身分證正面', '身分證反面', '存摺封面', '健保卡', '其他'];
function openScanner(c, opts = {}) { SC = { c, folder: opts.folder || '', coll: opts.coll || 'cases', names: opts.names || CASE_DOC_NAMES, pages: [], shots: [], cur: -1, img: null, corners: null, filter: opts.filter || 'color', level: 50, drag: -1, queue: [], onDone: opts.onDone, onCancel: opts.onCancel }; renderScanner(); }
function scanForClient(cl) { if (!cl) { toast('先選一位客戶'); return; } openScanner(cl, { coll: 'clients', names: CLIENT_DOC_NAMES, filter: 'color' }); }
async function scanMeta(p) { // 留原本的照片和四個角，之後「裁切」可以從原圖重新調
  if (!p.orig) return {}; try { const b = await new Promise((r) => p.orig.toBlob(r, 'image/jpeg', 0.88)); return { scan: { src: await Files.add(b, '原圖'), k: p.k.map((q) => q.map((v) => Math.round(v))), filter: p.filter, level: p.level } }; } catch (e) { return {}; }
}
async function mergePages(pages) { // 好幾頁上下接成一張（身分證、健保卡正反面放一起）
  try { const ims = []; for (const p of pages) ims.push(await createImageBitmap(p.blob));
    const W = Math.min(1600, Math.max(...ims.map((i) => i.width))), gap = 24, hs = ims.map((i) => Math.round(i.height * W / i.width)), H = hs.reduce((a, b) => a + b, 0) + gap * (ims.length - 1);
    const cv = document.createElement('canvas'); cv.width = W; cv.height = H; const g = cv.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, W, H);
    let y = 0; ims.forEach((im, i) => { g.drawImage(im, 0, y, W, hs[i]); y += hs[i] + gap; });
    return await new Promise((r) => cv.toBlob(r, 'image/jpeg', 0.85)); } catch (e) { toast('合成失敗，改成分開存'); return null; }
}
const scMargin = (cv) => { const w = cv.width, h = cv.height, m = 0.05; return [[w * m, h * m], [w * (1 - m), h * m], [w * (1 - m), h * (1 - m)], [w * m, h * (1 - m)]]; };
const scNameAt = (i) => SC.names[Math.min(i, SC.names.length - 1)];
async function addShots(files) { // 連續拍：先全部收進來（自動找邊），拍完再一張一張調
  const my = SC; SC.loading = (SC.loading || 0) + files.length; if (!SC.img) renderScanner();
  for (const f of files) { const cv = f instanceof HTMLCanvasElement ? capCanvas(f) : await fileToCanvas(f); if (SC !== my) return; SC.loading--; if (!cv) { toast('有一張圖片打不開'); continue; }
    SC.shots.push({ img: cv, k: findPaper(cv) || scMargin(cv), name: scNameAt(SC.shots.length) }); if (!SC.img) renderScanner(); }
}
function scSaveCur() { const t = SC.shots[SC.cur]; if (!t || !SC.img) return; t.img = SC.img; t.k = SC.corners; const n = $('scName'); if (n) t.name = n.value || t.name; }
function scEdit(i) { scSaveCur(); const t = SC.shots[i]; if (!t) { SC.cur = -1; SC.img = null; renderScanner(); return; } SC.cur = i; SC.img = t.img; SC.corners = t.k; renderScanner(); }
function scList() { scSaveCur(); SC.cur = -1; SC.img = null; renderScanner(); }
function scThumbs() { const my = SC; let i = 0; const next = () => { if (SC !== my || SC.img) return; const cv = ov.querySelector(`.scth canvas[data-i="${i}"]`), t = SC.shots[i]; if (!cv || !t) return;
  const key = JSON.stringify([t.k, SC.filter, SC.level, t.img.width]); if (t.tk !== key) { t.th = warp(t.img, t.k, SC.filter, SC.level, 320, true); t.tk = key; } cv.width = t.th.width; cv.height = t.th.height; cv.getContext('2d').drawImage(t.th, 0, 0); i++; setTimeout(next, 0); }; next(); }
function renderScanner() {
  const batch = !SC.editDoc, n = SC.shots.length, editing = !!SC.img;
  const flt = `<div><div class="sub" style="margin-bottom:4px">效果（每一頁都套用）</div><div class="seg">${[['color', '原色'], ['gray', '灰階增強'], ['bw', '黑白']].map(([k, l]) => `<button data-flt="${k}" class="${SC.filter === k ? 'on' : ''}">${l}</button>`).join('')}</div></div>
   ${SC.filter !== 'color' ? `<label class="f">${SC.filter === 'bw' ? '黑白程度' : '對比程度'}<span class="sub">（字太淡往右，糊成一團往左）</span><input type="range" id="scLv" min="0" max="100" value="${SC.level}"></label>` : ''}`;
  const busy = SC.loading ? `<div class="sub">處理照片中…還有 ${SC.loading} 張</div>` : '';
  let body;
  if (editing) body = `<div class="stage"><canvas id="scCv"></canvas></div>
  <div class="side"><div class="note">拖四個角對齊文件邊緣，拖的時候會出現放大鏡；拖四邊中間的點可以整條邊一起移。</div>${flt}
   <div class="scprev"><div class="sub" style="margin-bottom:4px">完成後的樣子</div><canvas id="scPv"></canvas></div>
   <label class="f">文件名稱<input id="scName" value="${esc(batch ? SC.shots[SC.cur]?.name || '' : SC.names[0] || '')}"></label>
   <div class="actions">${batch ? `<button class="btn pri" id="scBack">← 回全部（${n} 張）</button>${SC.cur < n - 1 ? '<button class="btn" id="scNext">下一張 ›</button>' : ''}` : ''}<button class="btn" id="scAuto">自動找邊</button><button class="btn" id="scFull">用整張圖</button><button class="btn" id="scRot">↻ 轉方向</button>${batch ? '<button class="btn danger" id="scDel">刪掉這張</button>' : ''}</div></div>`;
  else if (n || SC.loading) body = `<div class="sclist"><div class="actions"><button class="btn pri" id="scLive">📷 連續拍</button><button class="btn" id="scCam">相機拍一張</button><button class="btn" id="scLib">從相簿加</button></div>${busy}
   <div class="sub">點一張可以調四個角、改名字；順序就是存進去的順序。</div>
   <div class="scgrid">${SC.shots.map((t, i) => `<div class="sccard"><button class="scth" data-sci="${i}"><canvas data-i="${i}"></canvas><span>${i + 1}. ${esc(t.name)}</span></button><div class="sccb">${i ? `<button data-scmv="${i}" data-d="-1" aria-label="往前">‹</button>` : ''}<button data-sci="${i}">調整</button><button data-scdel="${i}" aria-label="刪掉">✕</button>${i < n - 1 ? `<button data-scmv="${i}" data-d="1" aria-label="往後">›</button>` : ''}</div></div>`).join('')}</div></div>
   <div class="side">${flt}<button class="btn pri" id="scDone2">全部存進去（${n} 頁）</button></div>`;
  else body = `<div class="pick">${ICON.scan}<div>可以連續拍好幾頁，拍完再一起調整；<br>也可以從相簿一次選好幾張，或把圖片拖進來、按 Ctrl+V 貼上</div><div class="actions" style="justify-content:center"><button class="btn pri" id="scLive">📷 連續拍</button><button class="btn" id="scCam">相機拍一張</button><button class="btn" id="scLib">從相簿選</button></div></div>`;
  ov.innerHTML = `<div class="ov"><canvas id="scLoupe" class="scloupe" width="260" height="260"></canvas><div class="ovhead">${SC.editDoc ? `<h2>編輯 · ${esc(SC.names[0] || '')}</h2><div class="edtabs"><button class="on">裁切・調色</button><button id="scToMk">標註、遮罩</button></div>` : `<h2>掃描文件</h2><span class="sub">${n ? `${editing ? `第 ${SC.cur + 1} / ` : ''}${n} 張` : ''}</span><label class="scmerge"><input type="checkbox" id="scMerge"${SC.merge ? ' checked' : ''}> 正反面合成一張</label>`}<button class="btn" id="scCancel">取消</button><button class="btn pri" id="scDone">${SC.editDoc ? '儲存' : `完成（${n}）`}</button></div>
  <div class="ovbody">${body}</div></div>`;
  $('scCancel').onclick = () => { if (batch && n && !SC.cancelOk) { SC.cancelOk = 1; $('scCancel').textContent = `${n} 張還沒存，再按一次放棄`; return; } const s = SC; ov.innerHTML = ''; SC = null; if (s.onCancel) s.onCancel(); else App.render(); };
  $('scDone').onclick = async () => {
    $('scDone').disabled = true;
    if (batch) { scSaveCur(); if (SC.loading) { toast('照片還在處理，等一下再按'); $('scDone').disabled = false; return; } toast('整理中…');
      for (const t of SC.shots) SC.pages.push({ name: t.name || '文件', blob: await warp(t.img, t.k, SC.filter, SC.level), url: '', orig: t.img, k: t.k.map((q) => [...q]), filter: SC.filter, level: SC.level }); }
    else if (SC.img) SC.pages.push({ name: $('scName')?.value || SC.names[0] || '文件', blob: await warp(SC.img, SC.corners, SC.filter, SC.level), url: '', orig: SC.img, k: SC.corners.map((q) => [...q]), filter: SC.filter, level: SC.level });
    const s = SC; ov.innerHTML = ''; SC = null;
    if (s.merge && s.pages.length > 1) { toast('合成中…'); const blob = await mergePages(s.pages); if (blob) s.pages = [{ name: (s.pages[0].name || '文件') + '（正反面）', blob, url: '' }]; }
    if (s.onDone) { if (s.pages.length && (!s.editDoc || s.changed)) toast('處理中…'); await s.onDone(s.pages, s); return; }
    if (s.pages.length) {
      for (const p of s.pages) { const fileId = await Files.add(p.blob, p.name); s.c.docs.push({ id: uid(), name: p.name, fileId, masks: [], folder: s.folder || '', date: localDay(), ...(await scanMeta(p)) }); }
      Vault.put(s.coll, s.c); toast(`已加入 ${s.pages.length} 頁`);
    }
    App.render();
  };
  if ($('scDone2')) $('scDone2').onclick = () => $('scDone').click();
  if ($('scMerge')) $('scMerge').onchange = (e) => { SC.merge = e.target.checked; };
  if ($('scToMk')) $('scToMk').onclick = () => { SC.thenMask = true; $('scDone').click(); };
  ov.querySelectorAll('[data-flt]').forEach((b) => (b.onclick = () => { if (editing) scSaveCur(); SC.filter = b.dataset.flt; SC.changed = true; renderScanner(); }));
  if ($('scLv')) $('scLv').oninput = (e) => { SC.level = +e.target.value; SC.changed = true; if (editing) scPreview(); else { clearTimeout(SC.lvT); SC.lvT = setTimeout(scThumbs, 150); } };
  if (!editing) {
    if ($('scLive')) $('scLive').onclick = openLiveCam; if ($('scCam')) $('scCam').onclick = () => fileIn.click(); if ($('scLib')) $('scLib').onclick = () => fileLib.click();
    ov.querySelectorAll('[data-sci]').forEach((b) => (b.onclick = () => scEdit(+b.dataset.sci)));
    ov.querySelectorAll('[data-scdel]').forEach((b) => (b.onclick = () => { SC.shots.splice(+b.dataset.scdel, 1); renderScanner(); }));
    ov.querySelectorAll('[data-scmv]').forEach((b) => (b.onclick = () => { const i = +b.dataset.scmv, j = i + +b.dataset.d, a = SC.shots; [a[i], a[j]] = [a[j], a[i]]; renderScanner(); }));
    scThumbs(); return;
  }
  if ($('scBack')) $('scBack').onclick = scList;
  if ($('scNext')) $('scNext').onclick = () => scEdit(SC.cur + 1);
  if ($('scDel')) $('scDel').onclick = () => { const i = SC.cur; SC.img = null; SC.shots.splice(i, 1); SC.cur = -1; renderScanner(); };
  $('scRot').onclick = () => { SC.changed = true; const h = SC.img.height; SC.img = rotateCanvas(SC.img); SC.corners = SC.corners.map(([x, y]) => [h - y, x]); SC.corners = [3, 0, 1, 2].map((i) => SC.corners[i]); if (batch) scSaveCur(); renderScanner(); };
  $('scAuto').onclick = () => { const k = findPaper(SC.img); if (k) { SC.corners = k; SC.changed = true; if (batch) scSaveCur(); renderScanner(); } else toast('找不到明顯的紙張邊緣，請手動拖四個角'); };
  $('scFull').onclick = () => { SC.changed = true; const w = SC.img.width, h = SC.img.height; SC.corners = [[0, 0], [w, 0], [w, h], [0, h]]; if (batch) scSaveCur(); renderScanner(); };
  setupCornerCanvas(); scPreview();
}
let LIVE = null;
async function openLiveCam() { // 連續拍：相機一直開著，按快門一張接一張，按「拍好了」再一起調
  let st; try { st = await navigator.mediaDevices.getUserMedia({ video: { facingMode: { ideal: 'environment' }, width: { ideal: 3840 }, height: { ideal: 2160 } }, audio: false }); } catch (e) { toast('打不開相機，改用「相機拍一張」'); fileIn.click(); return; }
  const el = document.createElement('div'); el.className = 'livecam'; el.innerHTML = `<video playsinline autoplay muted></video><div class="lcflash"></div><div class="lcbar"><button class="btn" id="lcX">拍好了</button><button class="lcshot" id="lcShot" aria-label="拍照"></button><span class="lccnt" id="lcCnt">${SC.shots.length} 張</span></div><div class="lctip">把文件放平、光線亮一點，從正上方拍；邊會自動找</div>`;
  document.body.appendChild(el); const v = el.querySelector('video'); v.srcObject = st; LIVE = { st, el };
  const close = () => { st.getTracks().forEach((t) => t.stop()); el.remove(); LIVE = null; if (SC) renderScanner(); };
  el.querySelector('#lcX').onclick = close;
  el.querySelector('#lcShot').onclick = () => { if (!v.videoWidth) return; const cv = document.createElement('canvas'); cv.width = v.videoWidth; cv.height = v.videoHeight; cv.getContext('2d').drawImage(v, 0, 0);
    const fl = el.querySelector('.lcflash'); fl.classList.remove('on'); void fl.offsetWidth; fl.classList.add('on'); addShots([cv]).then(() => { const c = el.querySelector('#lcCnt'); if (c && SC) c.textContent = `${SC.shots.length} 張`; }); };
}
/* 拖曳／貼上圖片：在任何畫面都可以，會加進目前的案件（沒有就新建一個） */
let addingImgs = Promise.resolve();
function addImagesDirect(rec, coll, files, folder) { // 貼上、拖曳、上傳的圖片直接加入，不經過拉四個角
  addingImgs = addingImgs.then(async () => {
    toast(files.length > 1 ? `加入 ${files.length} 張中…` : '加入中…');
    let n = 0;
    for (const f of files) { const blob = await shrink(f); if (!blob) continue; const fileId = await Files.add(blob, '圖片'); rec.docs = rec.docs || []; rec.docs.push({ id: uid(), name: (f.name && !/^image\.(png|jpe?g)$/i.test(f.name) ? f.name.replace(/\.[a-z]+$/i, '') : '圖片'), fileId, masks: [], folder: folder || '', date: localDay() }); n++; }
    if (n) { Vault.put(coll, rec); App.render(); toast(`已加入 ${n} 張`); } else toast('圖片打不開，換一張試試');
  });
}
async function pasteFromClipboard() { // iPad：在 LINE 長按圖片 › 拷貝，再按「貼上圖片」
  try {
    const items = await navigator.clipboard.read(); const files = [];
    for (const it of items) { const t = it.types.find((x) => x.startsWith('image/')); if (t) { const b = await it.getType(t); files.push(new File([b], 'image.' + (t.split('/')[1] || 'png'), { type: t })); } }
    if (!files.length) { toast('剪貼簿裡沒有圖片。先在 LINE 長按圖片選「拷貝」'); return; }
    takeImages(files);
  } catch (e) { toast('這裡不能讀剪貼簿。電腦請直接按 Ctrl+V'); }
}
function takeImages(files) {
  const imgs = [...files].filter((f) => /^image\//.test(f.type));
  const pdfs = [...files].filter((f) => f.type === 'application/pdf' || /\.pdf$/i.test(f.name || ''));
  if (NE && !SC) { toast('加入中…'); addNoteImages(NE, [...imgs, ...pdfs]).then(() => NE?.refresh?.()); return; }
  if (pdfs.length) {
    if (SC || (!NE && (S.view === 'sop' || S.view === 'tpl'))) toast('PDF 請在編輯畫面按「＋ 選圖片／PDF」加入');
    else if (S.view === 'clients') { const cl = curClient(); if (cl) addPdfs(cl, 'clients', pdfs); else toast('先選一位客戶'); }
    else { let t = S.view === 'cases' ? cur() : null; if (!t) { t = newCase('理賠'); S.view = 'cases'; } addPdfs(t, 'cases', pdfs, curFolder(t)); }
  }
  if (!imgs.length) { if (files.length && !pdfs.length) toast('只能放圖片或 PDF'); return; }
  if (NE) { toast('加入中…'); addNoteImages(NE, imgs).then(() => NE?.refresh?.()); return; }
  if (!SC && S.view === 'clients') { const cl = curClient(); if (!cl) { toast('先選一位客戶，再把證件拖進來'); return; } addImagesDirect(cl, 'clients', imgs, ''); return; }
  if (!SC && (S.view === 'sop' || S.view === 'tpl')) { const n = Vault.put('notes', { kind: S.view, group: S.view === 'sop' ? '' : '其他', ...(S.view === 'sop' ? { v2: true, cat: S.sc !== '全部' ? S.sc : '', kinds: S.sk ? [S.sk] : [], tools: S.st ? [S.st] : [] } : {}), title: '', body: '', images: [] }); editNote(n.id, true); toast('加入中…'); addNoteImages(n, imgs).then(() => NE?.refresh?.()); return; }
  if (!SC) { let t = S.view === 'cases' ? cur() : null; if (!t) { t = newCase('理賠'); S.view = 'cases'; } addImagesDirect(t, 'cases', imgs, curFolder(t)); return; }
  onFiles(imgs);
}
// ── 文件拖曳：排順序、拖進資料夾（滑鼠直接拖；觸控長按後拖）──
let DD = null;
function ddRec(p) { return p === 'c' ? [curClient(), 'clients'] : [cur(), 'cases']; }
function ddScroller(el) { for (let n = el; n && n !== document.body; n = n.parentElement) { const o = getComputedStyle(n).overflowY; if ((o === 'auto' || o === 'scroll') && n.scrollHeight > n.clientHeight) return n; } return document.scrollingElement; }
function ddClear() { document.querySelectorAll('.ins-before,.ins-after,.droptgt').forEach((n) => n.classList.remove('ins-before', 'ins-after', 'droptgt')); }
function ddBegin() {
  const t = DD.tile, r = t.getBoundingClientRect(), g = t.cloneNode(true);
  t.querySelectorAll('canvas').forEach((cv, k) => { const gc = g.querySelectorAll('canvas')[k]; gc.getContext('2d').drawImage(cv, 0, 0); });
  g.classList.add('ddghost'); g.style.width = r.width + 'px'; g.style.left = r.left + 'px'; g.style.top = r.top + 'px';
  DD.dx = DD.x0 - r.left; DD.dy = DD.y0 - r.top; DD.ghost = g; DD.on = true; DD.scroller = ddScroller(t);
  document.body.appendChild(g); t.classList.add('ddsrc'); document.body.classList.add('dragging-doc');
  navigator.vibrate?.(15);
  DD.tick = setInterval(() => { if (!DD?.on) return; const h = window.innerHeight, v = DD.y < 70 ? -12 : DD.y > h - 70 ? 12 : 0; if (v) { DD.scroller.scrollBy(0, v); ddMove(DD.x, DD.y); } }, 16);
}
function ddMove(x, y) {
  DD.x = x; DD.y = y; if (!DD.on) return;
  DD.ghost.style.transform = `translate(${x - DD.dx - parseFloat(DD.ghost.style.left)}px,${y - DD.dy - parseFloat(DD.ghost.style.top)}px) scale(.9) rotate(-2deg)`;
  ddClear(); DD.target = null;
  const el = document.elementFromPoint(x, y); if (!el) return;
  const chip = DD.p === '' && el.closest('.chip[data-folder]');
  if (chip && chip.dataset.folder !== '全部') { chip.classList.add('droptgt'); DD.target = { folder: chip.dataset.folder }; return; }
  const t = el.closest('.doc[data-di]');
  if (t && t !== DD.tile && t.parentElement === DD.tile.parentElement) { const r = t.getBoundingClientRect(), before = x < r.left + r.width / 2; t.classList.add(before ? 'ins-before' : 'ins-after'); DD.target = { di: +t.dataset.di, before }; }
}
function ddEnd(cancel) {
  const d = DD; DD = null; if (!d) return; clearTimeout(d.timer); clearInterval(d.tick);
  if (!d.on) return;
  d.ghost.remove(); d.tile.classList.remove('ddsrc'); document.body.classList.remove('dragging-doc'); ddClear();
  window.addEventListener('click', (e) => { e.stopPropagation(); e.preventDefault(); }, { capture: true, once: true }); setTimeout(() => window.dispatchEvent(new Event('click')), 0);
  if (cancel || !d.target) return;
  const [rec, coll] = ddRec(d.p); if (!rec) return; const src = d.di;
  if (d.target.folder != null) {
    const f = d.target.folder === '未分類' ? '' : d.target.folder;
    if ((rec.docs[src].folder || '') === f) return;
    rec.docs[src].folder = f; Vault.put(coll, rec); App.render(); toast(`已移到「${d.target.folder}」`); return;
  }
  const order = docIdx(rec).filter((i) => i !== src); let pos = order.indexOf(d.target.di); if (pos < 0) return;
  order.splice(d.target.before ? pos : pos + 1, 0, src);
  rec.docs = order.map((i) => rec.docs[i]); rec.docManual = true; Vault.put(coll, rec); App.render();
}
function ddDown(e, x, y, touch) {
  if (!Vault.key || DD) return;
  const tile = e.target.closest?.('.doc[data-di]'); if (!tile || e.target.closest('button,input,select,label,a,textarea')) return;
  DD = { tile, p: tile.dataset.dp || '', di: +tile.dataset.di, x0: x, y0: y, x, y, touch, on: false };
  if (touch) { const me = DD; DD.timer = setTimeout(() => { if (DD === me) ddBegin(); }, 380); }
}
document.addEventListener('mousedown', (e) => { if (e.button === 0) ddDown(e, e.clientX, e.clientY, false); });
document.addEventListener('mousemove', (e) => { if (!DD || DD.touch) return; if (!DD.on && Math.hypot(e.clientX - DD.x0, e.clientY - DD.y0) > 6) ddBegin(); if (DD.on) { e.preventDefault(); ddMove(e.clientX, e.clientY); } });
document.addEventListener('mouseup', () => { if (DD && !DD.touch) ddEnd(false); });
document.addEventListener('touchstart', (e) => { if (e.touches.length === 1) ddDown(e, e.touches[0].clientX, e.touches[0].clientY, true); else ddEnd(true); }, { passive: true });
document.addEventListener('touchmove', (e) => { if (!DD || !DD.touch) return; const t = e.touches[0]; if (!DD.on) { if (Math.hypot(t.clientX - DD.x0, t.clientY - DD.y0) > 10) { clearTimeout(DD.timer); DD = null; } return; } e.preventDefault(); ddMove(t.clientX, t.clientY); }, { passive: false });
document.addEventListener('touchend', () => { if (DD?.touch) ddEnd(false); });
document.addEventListener('touchcancel', () => ddEnd(true));
document.addEventListener('contextmenu', (e) => { if (DD || e.target.closest?.('.doc[data-di] canvas')) e.preventDefault(); });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && DD) ddEnd(true); });
const hasFiles = (e) => [...(e.dataTransfer?.types || [])].includes('Files');
let dragDepth = 0;
document.addEventListener('dragenter', (e) => { if (!Vault.key || !hasFiles(e)) return; e.preventDefault(); dragDepth++; document.body.classList.add('dropping'); });
document.addEventListener('dragover', (e) => { if (!Vault.key || !hasFiles(e)) return; e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; });
document.addEventListener('dragleave', () => { if (--dragDepth <= 0) { dragDepth = 0; document.body.classList.remove('dropping'); } });
document.addEventListener('drop', (e) => { if (!Vault.key || !hasFiles(e)) return; e.preventDefault(); dragDepth = 0; document.body.classList.remove('dropping'); if (MK) { toast('請先關閉遮罩畫面'); return; } if (DSC) { discAddFiles([...e.dataTransfer.files], false); return; } takeImages(e.dataTransfer.files); });
document.addEventListener('paste', (e) => {
  if (!Vault.key || MK) return;
  const files = [...(e.clipboardData?.items || [])].filter((i) => i.kind === 'file' && /^image\//.test(i.type)).map((i) => i.getAsFile()).filter(Boolean);
  if (!files.length) return; // 一般文字照常貼上
  e.preventDefault(); if (DSC) { discAddFiles(files, true); return; } if (CRMI) { crmFromImage(files[0]); return; } if (KPH) { callPhotoFrom(files[0]); return; } takeImages(files);
});
function nextQueued() { if (SC.queue.length) loadFile(SC.queue.shift()); else renderScanner(); }
function onFiles(files) { if (!SC || !files.length) return; if (SC.editDoc) { loadFile(files[0]); return; } if (SC.img) scList(); addShots([...files]); }
fileIn.onchange = () => { onFiles(fileIn.files); fileIn.value = ''; };
fileLib.onchange = () => { onFiles(fileLib.files); fileLib.value = ''; };
function capCanvas(src, max = 3600) { const s = Math.min(1, max / Math.max(src.width, src.height)); if (s === 1) return src; const cv = document.createElement('canvas'); cv.width = Math.round(src.width * s); cv.height = Math.round(src.height * s); cv.getContext('2d').drawImage(src, 0, 0, cv.width, cv.height); return cv; }
async function fileToCanvas(f, max = 3600) {
  const bmp = await createImageBitmap(f).catch(() => null); if (!bmp) return null;
  const s = Math.min(1, max / Math.max(bmp.width, bmp.height)); // 原圖保留夠大，掃描後字才清楚
  const cv = document.createElement('canvas'); cv.width = Math.round(bmp.width * s); cv.height = Math.round(bmp.height * s); cv.getContext('2d').drawImage(bmp, 0, 0, cv.width, cv.height);
  return cv;
}
async function loadFile(f) {
  const cv = await fileToCanvas(f);
  if (!cv) { toast('這張圖片打不開，換一張試試'); return; }
  SC.img = cv; const w = cv.width, h = cv.height, m = 0.06; SC.corners = findPaper(cv) || [[w * m, h * m], [w * (1 - m), h * m], [w * (1 - m), h * (1 - m)], [w * m, h * (1 - m)]];
  renderScanner();
}
let scPvT = null;
function scPreview() { // 側邊的小預覽，用小尺寸算，拖曳時不卡
  clearTimeout(scPvT); scPvT = setTimeout(async () => {
    const pv = $('scPv'); if (!pv || !SC?.img) return;
    const out = await warp(SC.img, SC.corners, SC.filter, SC.level, 520, true);
    pv.width = out.width; pv.height = out.height; pv.getContext('2d').drawImage(out, 0, 0);
  }, 60);
}
function setupCornerCanvas() {
  const cv = $('scCv'); cv.width = SC.img.width; cv.height = SC.img.height; const x = cv.getContext('2d'); const R = Math.max(cv.width, cv.height) / 40;
  const draw = () => {
    x.drawImage(SC.img, 0, 0); const k = SC.corners;
    x.fillStyle = 'rgba(20,22,16,.45)'; x.beginPath(); x.rect(0, 0, cv.width, cv.height); x.moveTo(...k[0]); x.lineTo(...k[3]); x.lineTo(...k[2]); x.lineTo(...k[1]); x.closePath(); x.fill('evenodd');
    x.strokeStyle = '#9DBA88'; x.lineWidth = R / 4; x.beginPath(); k.forEach((p, i) => (i ? x.lineTo(...p) : x.moveTo(...p))); x.closePath(); x.stroke();
    k.forEach((p) => { x.beginPath(); x.arc(p[0], p[1], R, 0, 7); x.fillStyle = 'rgba(157,186,136,.35)'; x.fill(); x.lineWidth = R / 5; x.stroke(); });
    mids().forEach((p) => { x.beginPath(); x.arc(p[0], p[1], R * 0.62, 0, 7); x.fillStyle = 'rgba(255,255,255,.85)'; x.fill(); x.lineWidth = R / 5; x.stroke(); });
  };
  // 四邊中間的點：拖它會讓這條邊的兩個角一起移動（0-1 上、1-2 右、2-3 下、3-0 左）
  const EDGE = [[0, 1], [1, 2], [2, 3], [3, 0]];
  const mids = () => EDGE.map(([a, b]) => [(SC.corners[a][0] + SC.corners[b][0]) / 2, (SC.corners[a][1] + SC.corners[b][1]) / 2]);
  const clamp = (p) => [Math.max(0, Math.min(cv.width, p[0])), Math.max(0, Math.min(cv.height, p[1]))];
  draw();
  const pt = (e) => { const r = cv.getBoundingClientRect(); return [(e.clientX - r.left) * cv.width / r.width, (e.clientY - r.top) * cv.height / r.height]; };
  let start = null;
  cv.onpointerdown = (e) => {
    const p = pt(e); let best = -1, bd = R * 3.5;
    [...SC.corners, ...mids()].forEach((c, i) => { const d = Math.hypot(c[0] - p[0], c[1] - p[1]) + (i >= 4 ? R * 0.3 : 0); if (d < bd) { bd = d; best = i; } }); // 角和中點很近時，優先抓角
    SC.drag = best; start = best >= 4 ? { p, k: SC.corners.map((c) => [...c]) } : null;
    if (best >= 0) { cv.setPointerCapture(e.pointerId); loupe(e, best < 4 ? SC.corners[best] : mids()[best - 4]); }
  };
  cv.onpointermove = (e) => {
    if (SC.drag < 0) return; const p = pt(e);
    SC.changed = true; if (SC.drag < 4) SC.corners[SC.drag] = clamp(p);
    else { const [a, b] = EDGE[SC.drag - 4], dx = p[0] - start.p[0], dy = p[1] - start.p[1]; SC.corners[a] = clamp([start.k[a][0] + dx, start.k[a][1] + dy]); SC.corners[b] = clamp([start.k[b][0] + dx, start.k[b][1] + dy]); }
    if (SC.shots && SC.cur >= 0 && SC.shots[SC.cur]) SC.shots[SC.cur].k = SC.corners;
    draw(); loupe(e, SC.drag < 4 ? SC.corners[SC.drag] : mids()[SC.drag - 4]);
  };
  const L = $('scLoupe'), lx = L.getContext('2d');
  const loupe = (e, c) => { // 拖角的時候，手指旁邊放大顯示那一角，才看得清楚邊線
    const z = 3, sz = 260, src = sz / z * (cv.width / cv.getBoundingClientRect().width);
    lx.save(); lx.clearRect(0, 0, sz, sz); lx.beginPath(); lx.arc(sz / 2, sz / 2, sz / 2 - 3, 0, 7); lx.clip(); lx.fillStyle = '#222'; lx.fillRect(0, 0, sz, sz);
    lx.drawImage(SC.img, c[0] - src / 2, c[1] - src / 2, src, src, 0, 0, sz, sz); lx.strokeStyle = '#e74c3c'; lx.lineWidth = 2; lx.beginPath(); lx.moveTo(sz / 2 - 18, sz / 2); lx.lineTo(sz / 2 + 18, sz / 2); lx.moveTo(sz / 2, sz / 2 - 18); lx.lineTo(sz / 2, sz / 2 + 18); lx.stroke(); lx.restore();
    const up = e.clientY > 220; L.style.left = Math.max(6, Math.min(innerWidth - 136, e.clientX - 65)) + 'px'; L.style.top = (up ? e.clientY - 170 : e.clientY + 40) + 'px'; L.classList.add('on'); };
  cv.onpointerup = cv.onpointercancel = () => { if (SC.drag >= 0) scPreview(); SC.drag = -1; start = null; L.classList.remove('on'); };
}
async function rotateBlob(fileId) { // 向右轉 90 度
  const u = await Files.url(fileId); if (!u) throw new Error('讀不到圖片');
  const bmp = await createImageBitmap(await (await fetch(u)).blob());
  const cv = document.createElement('canvas'); cv.width = bmp.height; cv.height = bmp.width; const x = cv.getContext('2d');
  x.translate(cv.width, 0); x.rotate(Math.PI / 2); x.drawImage(bmp, 0, 0);
  return await new Promise((ok) => cv.toBlob(ok, 'image/jpeg', 0.9));
}
let pdfjsReady = null;
function loadPdfjs() { // 讀 PDF 的元件，第一次用到才載入
  if (window.pdfjsLib) return Promise.resolve(window.pdfjsLib);
  return (pdfjsReady ||= new Promise((ok, no) => { const sc = document.createElement('script'); sc.src = 'vendor/pdfjs/pdf.min.js'; sc.onload = () => { window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdfjs/pdf.worker.min.js'; ok(window.pdfjsLib); }; sc.onerror = () => { pdfjsReady = null; no(new Error('load')); }; document.head.appendChild(sc); }));
}
async function pdfToImages(rec, coll, i, btn) { // PDF 每一頁轉成清楚的圖片，放在 PDF 後面；原本的 PDF 保留
  const d = rec.docs[i]; if (!d || btn.disabled) return; btn.disabled = true; const label = btn.textContent;
  try {
    const lib = await loadPdfjs(); const u = await Files.url(d.fileId); if (!u) throw new Error('file');
    const pdf = await lib.getDocument({ data: new Uint8Array(await (await fetch(u)).arrayBuffer()), cMapUrl: 'vendor/pdfjs/cmaps/', cMapPacked: true }).promise;
    const out = [];
    for (let n = 1; n <= pdf.numPages; n++) {
      btn.textContent = `轉換中 ${n}/${pdf.numPages}`;
      const page = await pdf.getPage(n); const v0 = page.getViewport({ scale: 1 }); const sc = Math.min(4, 2400 / Math.max(v0.width, v0.height));
      const vp = page.getViewport({ scale: sc }); const cv = document.createElement('canvas'); cv.width = Math.round(vp.width); cv.height = Math.round(vp.height);
      const x = cv.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, cv.width, cv.height);
      await page.render({ canvasContext: x, viewport: vp }).promise;
      const blob = await new Promise((ok) => cv.toBlob(ok, 'image/jpeg', 0.92)); const name = pdf.numPages > 1 ? `${d.name} 第${n}頁` : d.name;
      out.push({ id: uid(), name, fileId: await Files.add(blob, name), masks: [], folder: d.folder || '', date: localDay() });
    }
    rec.docs.splice(i + 1, 0, ...out); coll === 'cases' ? saveCase(rec) : Vault.put(coll, rec); App.render();
    toast(`已轉成 ${out.length} 張圖片，原本的 PDF 還在`);
  } catch (e) { console.warn(e); toast('轉不了，請確認網路後再試'); btn.disabled = false; btn.textContent = label; }
}
async function recropDoc(rec, coll, i) { // 編輯文件第一頁：裁切・調色（有原圖就從原圖），上面可以切到「標註、遮罩」
  const d = rec.docs[i]; if (!d) return; toast('打開中…');
  try { const sc = d.scan, blob = await (await fetch(await Files.url(sc?.src || d.fileId))).blob(); const cv = await fileToCanvas(blob, sc?.src ? 1e5 : 3600); if (!cv) throw 0; // 原圖照原尺寸打開，存好的四個角才會對準（相機拍的可能超過 3600）
    openScanner({ docs: [] }, { names: [d.name], filter: sc?.filter || 'color', onCancel: () => App.render(), onDone: async (pages, st) => { const p = pages[0];
      if (p && st.changed) { const old = d.fileId; d.fileId = await Files.add(p.blob, d.name);
        if (sc?.src && p.k) d.scan = { src: sc.src, k: p.k.map((q) => q.map((v) => Math.round(v))), filter: p.filter, level: p.level }; else Object.assign(d, await scanMeta(p));
        if ((d.masks || []).length || (d.marks || []).length) { d.masks = []; d.marks = []; toast('已存；裁切後原本的遮罩、標註位置不準，已清掉'); } else toast('已存');
        Files.remove(old); coll === 'cases' ? saveCase(rec) : Vault.put(coll, rec); }
      if (st.thenMask) openMask(rec, rec.docs.indexOf(d), coll); else App.render(); } });
    SC.editDoc = true; SC.img = cv; if (sc?.level != null) SC.level = sc.level; const w = cv.width, h = cv.height; SC.corners = sc?.k && sc.src ? sc.k.map((q) => [...q]) : [[0, 0], [w, 0], [w, h], [0, h]]; renderScanner();
  } catch (e) { toast('打不開這份，請確認網路後再試'); }
}
async function rotateDoc(rec, coll, i, btn) { // 案件、客戶文件轉方向：遮罩和記號跟著轉
  const d = rec.docs[i]; if (!d || btn.disabled) return; btn.disabled = true;
  try {
    const old = d.fileId, blob = await rotateBlob(old); d.fileId = await Files.add(blob, d.name);
    const r = rotateMarks({ masks: d.masks || [], marks: d.marks || [] }); d.masks = r.masks; d.marks = r.marks; if (d.scan) { Files.remove(d.scan.src); delete d.scan; } // 轉過方向就不再從原圖重裁
    Files.remove(old); coll === 'cases' ? saveCase(rec) : Vault.put(coll, rec); App.render();
  } catch (e) { toast('轉不了，請確認網路後再試'); btn.disabled = false; }
}
function rotateCanvas(src) { const cv = document.createElement('canvas'); cv.width = src.height; cv.height = src.width; const x = cv.getContext('2d'); x.translate(cv.width, 0); x.rotate(Math.PI / 2); x.drawImage(src, 0, 0); return cv; }
function solveH(dst, src) {
  const A = [];
  for (let i = 0; i < 4; i++) { const [u, v] = dst[i], [x, y] = src[i]; A.push([u, v, 1, 0, 0, 0, -u * x, -v * x, x]); A.push([0, 0, 0, u, v, 1, -u * y, -v * y, y]); }
  for (let c = 0; c < 8; c++) { let p = c; for (let r = c + 1; r < 8; r++) if (Math.abs(A[r][c]) > Math.abs(A[p][c])) p = r; [A[c], A[p]] = [A[p], A[c]]; for (let r = 0; r < 8; r++) { if (r === c) continue; const f = A[r][c] / A[c][c]; for (let k = c; k < 9; k++) A[r][k] -= f * A[c][k]; } }
  return A.map((r, i) => r[8] / r[i]);
}
function warp(img, k, filter, level = 50, max = 2800, raw = false) { // level 0–100：越大越黑白分明
  const out = warpCv(img, k, filter, level, max);
  if (raw) return out;
  return new Promise((ok) => out.toBlob((b) => ok(b), 'image/jpeg', 0.9));
}
function paperRatio(k, iw, ih) { // 斜拍時紙會看起來變矮：用透視推回真正的寬高比（Zhang 白板校正法）
  try { const u0 = iw / 2, v0 = ih / 2, P = (q) => [q[0], q[1], 1], m1 = P(k[0]), m2 = P(k[1]), m3 = P(k[3]), m4 = P(k[2]);
    const cr = (a, b) => [a[1] * b[2] - a[2] * b[1], a[2] * b[0] - a[0] * b[2], a[0] * b[1] - a[1] * b[0]], dt = (a, b) => a[0] * b[0] + a[1] * b[1] + a[2] * b[2];
    const k2 = dt(cr(m1, m4), m3) / dt(cr(m2, m4), m3), k3 = dt(cr(m1, m4), m2) / dt(cr(m3, m4), m2);
    const n2 = m2.map((v, i) => k2 * v - m1[i]), n3 = m3.map((v, i) => k3 * v - m1[i]);
    const f2 = -((n2[0] * n3[0] - (n2[0] * n3[2] + n2[2] * n3[0]) * u0 + n2[2] * n3[2] * u0 * u0) + (n2[1] * n3[1] - (n2[1] * n3[2] + n2[2] * n3[1]) * v0 + n2[2] * n3[2] * v0 * v0)) / (n2[2] * n3[2]);
    const M = Math.max(iw, ih), ok = f2 > 0 && Math.sqrt(f2) > 0.45 * M && Math.sqrt(f2) < 2.5 * M, F2 = ok ? f2 : (0.8 * M) ** 2; // 只有一個方向斜時算不出焦距，就用手機常見的焦距
    const q = (n) => ((n[0] - u0 * n[2]) ** 2 + (n[1] - v0 * n[2]) ** 2) / F2 + n[2] ** 2, r = Math.sqrt(q(n2) / q(n3));
    return isFinite(r) && r > 0.25 && r < 4 ? r : null; } catch (e) { return null; }
}
function warpCv(img,k,filter,level,max){ // 跟 Chorus 共用：去陰影、紙變白、去小黑點（原色也會整理）
  const d=(a,b)=>Math.hypot(a[0]-b[0],a[1]-b[1]);
  let W=Math.max(d(k[0],k[1]),d(k[3],k[2])),H=Math.max(d(k[0],k[3]),d(k[1],k[2]));{const r=paperRatio(k,img.width,img.height);if(r){const A=Math.sqrt(W*H);W=A*Math.sqrt(r);H=A/Math.sqrt(r)}}const s=Math.min(1,(max||2200)/Math.max(W,H));W=Math.max(1,Math.round(W*s));H=Math.max(1,Math.round(H*s));
  const h=solveH([[0,0],[W,0],[W,H],[0,H]],k),sd=img.getContext('2d').getImageData(0,0,img.width,img.height).data,iw=img.width,ih=img.height;
  const out=document.createElement('canvas');out.width=W;out.height=H;const ox=out.getContext('2d'),od=ox.createImageData(W,H),o=od.data;
  for(let v=0;v<H;v++)for(let u=0;u<W;u++){ // bilinear sampling keeps thin staff lines sharp
    const z=h[6]*u+h[7]*v+1;let x=(h[0]*u+h[1]*v+h[2])/z,y=(h[3]*u+h[4]*v+h[5])/z;
    x=Math.min(iw-1.001,Math.max(0,x));y=Math.min(ih-1.001,Math.max(0,y));
    const x0=x|0,y0=y|0,fx=x-x0,fy=y-y0,i00=(y0*iw+x0)*4,i10=i00+4,i01=i00+iw*4,i11=i01+4,oi=(v*W+u)*4;
    for(let c=0;c<3;c++)o[oi+c]=(sd[i00+c]*(1-fx)+sd[i10+c]*fx)*(1-fy)+(sd[i01+c]*(1-fx)+sd[i11+c]*fx)*fy;
    o[oi+3]=255;
  }
  {
    // Shadow removal: estimate the paper brightness around every spot (notes removed by a max filter, then blurred) and divide it out.
    const gs=Math.max(6,Math.round(Math.max(W,H)/130)),bw=Math.ceil(W/gs),bh=Math.ceil(H/gs);let bg=new Float32Array(bw*bh);
    for(let j=0;j<bh;j++)for(let i=0;i<bw;i++){let m=0;for(let y=j*gs;y<Math.min(H,(j+1)*gs);y+=2)for(let x=i*gs;x<Math.min(W,(i+1)*gs);x+=2){const q=(y*W+x)*4,g=.3*o[q]+.59*o[q+1]+.11*o[q+2];if(g>m)m=g}bg[j*bw+i]=m}
    const pass=(src,f,R)=>{const r=new Float32Array(bw*bh);for(let j=0;j<bh;j++)for(let i=0;i<bw;i++){let acc=0,n=0;for(let dj=-R;dj<=R;dj++)for(let di=-R;di<=R;di++){const jj=j+dj,ii=i+di;if(jj<0||ii<0||jj>=bh||ii>=bw)continue;const val=src[jj*bw+ii];acc=f===Math.max?Math.max(acc,val):acc+val;n++}r[j*bw+i]=f===Math.max?acc:acc/n}return r};
    bg=pass(pass(pass(bg,Math.max,1),null,2),null,2);
    const N=W*H,lum=new Uint8ClampedArray(N),hist=new Float64Array(256);
    for(let v=0;v<H;v++){const gy=Math.min(bh-1.001,Math.max(0,v/gs-.5)),j0=gy|0,ty=gy-j0;
      for(let u=0;u<W;u++){const gx=Math.min(bw-1.001,Math.max(0,u/gs-.5)),i0=gx|0,tx=gx-i0,q=j0*bw+i0;
        const b=(bg[q]*(1-tx)+bg[q+1]*tx)*(1-ty)+(bg[q+bw]*(1-tx)+bg[q+bw+1]*tx)*ty,oi=(v*W+u)*4,f=255/Math.max(40,b);
        for(let c=0;c<3;c++)o[oi+c]=Math.min(255,o[oi+c]*f);
        const r=.3*o[oi]+.59*o[oi+1]+.11*o[oi+2];lum[v*W+u]=r;hist[r|0]++;
      }}
    // Split ink from paper with Otsu's threshold on the shadow-free image, then make everything on the paper side pure white.
    let tot=0,sb=0,wb=0,best=-1,T=180;for(let i=0;i<256;i++)tot+=i*hist[i];
    for(let t=0;t<255;t++){wb+=hist[t];if(!wb)continue;const wf=N-wb;if(!wf)break;sb+=t*hist[t];const mb=sb/wb,mf=(tot-sb)/wf,vv=wb*wf*(mb-mf)**2;if(vv>best){best=vv;T=t}}
    T=Math.max(120,Math.min(225,T));
    const L=Math.max(0,Math.min(100,level))/100,sh=(L-.5)*70; // slider: right = darker notes
    const wp=Math.min(252,T+(255-T)*.55+sh*.6),bp=Math.max(0,Math.min(wp-30,T*.45+sh)),cut=Math.max(60,Math.min(245,T+sh));
    const ink=new Uint8Array(N);
    for(let i=0;i<N;i++){const r=lum[i],oi=i*4;
      if(filter==='bw'){const g=r<cut?0:255;o[oi]=o[oi+1]=o[oi+2]=g;ink[i]=g?0:1;continue}
      if(r>=wp){o[oi]=o[oi+1]=o[oi+2]=255;continue}
      const st=t=>Math.max(0,Math.min(255,255*(t-bp)/(wp-bp)));
      if(filter==='gray'){const g=st(r);o[oi]=o[oi+1]=o[oi+2]=g}
      else{const g=st(r),fd=Math.max(0,Math.min(1,(wp-r)/Math.max(1,wp-T*.85)));for(let c=0;c<3;c++)o[oi+c]=Math.max(0,Math.min(255,g+(o[oi+c]-r)*fd*1.25))} // 原色：只拉亮暗，不放大顏色；越接近紙色越淡，淡黃底、光線偏色不會變濃，紅藍筆跡照樣留著 // colour: same stretch per channel keeps the hue
      ink[i]=r<wp-4?1:0;
    }
    // Remove specks: tiny dots with no other ink nearby (dots inside characters and notes have neighbours, dust usually does not),
    // and dark strips along the cut edge (table or paper edge left by a loose crop).
    const sc=Math.max(W,H)/2200,minA=Math.max(3,Math.round(30*sc*sc)),near=Math.max(3,Math.round(14*sc)),mx=Math.round(W*.03),my=Math.round(H*.03),lab=new Int32Array(N),stk=[];let id=0;
    for(let s0=0;s0<N;s0++){if(!ink[s0]||lab[s0])continue;id++;lab[s0]=id;stk.push(s0);const mem=[];let x0=W,x1=0,y0=H,y1=0;
      while(stk.length){const p=stk.pop(),px=p%W,py=(p-px)/W;mem.push(p);if(px<x0)x0=px;if(px>x1)x1=px;if(py<y0)y0=py;if(py>y1)y1=py;
        for(let dy=-1;dy<=1;dy++)for(let dx=-1;dx<=1;dx++){if(!dx&&!dy)continue;const qx=px+dx,qy=py+dy;if(qx<0||qy<0||qx>=W||qy>=H)continue;const q=qy*W+qx;if(ink[q]&&!lab[q]){lab[q]=id;stk.push(q)}}}
      const edge=(x1<mx&&x0===0)||(x0>W-1-mx&&x1===W-1)||(y1<my&&y0===0)||(y0>H-1-my&&y1===H-1);
      let drop=edge;
      if(!drop&&mem.length<minA){drop=true;
        for(let yy=Math.max(0,y0-near);drop&&yy<=Math.min(H-1,y1+near);yy++)for(let xx=Math.max(0,x0-near);xx<=Math.min(W-1,x1+near);xx++){const q=yy*W+xx;if(ink[q]&&lab[q]!==id){drop=false;break}}}
      if(drop)for(const p of mem){const q=p*4;o[q]=o[q+1]=o[q+2]=255}
    }
  }
  ox.putImageData(od,0,0);
  return out;
}
/* 自動找紙張四個角（跟 Chorus 共用） */
function findPaper(img){
  const S=Math.min(1,320/Math.max(img.width,img.height)),w=Math.max(8,Math.round(img.width*S)),h=Math.max(8,Math.round(img.height*S));
  const c=document.createElement('canvas');c.width=w;c.height=h;const x=c.getContext('2d');x.filter='blur(2px)';x.drawImage(img,0,0,w,h);
  const d=x.getImageData(0,0,w,h).data,n=w*h,sc=new Float32Array(n),hist=new Array(256).fill(0);
  for(let i=0;i<n;i++){const r=d[i*4],g=d[i*4+1],b=d[i*4+2],mx=Math.max(r,g,b),mn=Math.min(r,g,b);const v=Math.max(0,Math.min(255,(r+g+b)/3-(mx-mn)*.8));sc[i]=v;hist[v|0]++}
  let sum=0;for(let i=0;i<256;i++)sum+=i*hist[i];let sb=0,wb=0,best=0,th=128; // Otsu threshold
  for(let t=0;t<256;t++){wb+=hist[t];if(!wb)continue;const wf=n-wb;if(!wf)break;sb+=t*hist[t];const mb=sb/wb,mf=(sum-sb)/wf,v=wb*wf*(mb-mf)**2;if(v>best){best=v;th=t}}
  const lab=new Int32Array(n).fill(-1);let bestId=-1,bestScore=0,id=0;const sizes=[];
  for(let s0=0;s0<n;s0++){if(lab[s0]>=0||sc[s0]<=th)continue;let cnt=0,cx=0,cy=0;const st=[s0];lab[s0]=id;
    while(st.length){const p=st.pop(),px=p%w,py=(p-px)/w;cnt++;cx+=px;cy+=py;for(const q of[p-1,p+1,p-w,p+w]){if(q<0||q>=n||lab[q]>=0||sc[q]<=th)continue;if((q===p-1&&px===0)||(q===p+1&&px===w-1))continue;lab[q]=id;st.push(q)}}
    const dc=Math.hypot(cx/cnt/w-.5,cy/cnt/h-.5),score=cnt*(1-dc);if(score>bestScore){bestScore=score;bestId=id}sizes[id]=cnt;id++}
  if(bestId<0||sizes[bestId]<n*.15)return null;
  let k=[[0,0,1e9],[0,0,-1e9],[0,0,-1e9],[0,0,1e9]];
  for(let i=0;i<n;i++){if(lab[i]!==bestId)continue;const px=i%w,py=(i-px)/w,a=px+py,b=px-py;
    if(a<k[0][2])k[0]=[px,py,a];if(b>k[1][2])k[1]=[px,py,b];if(a>k[2][2])k[2]=[px,py,a];if(b<k[3][2])k[3]=[px,py,b]}
  return k.map(([px,py])=>[Math.min(img.width,(px+.5)/S),Math.min(img.height,(py+.5)/S)]);
}

/* ================= 看原圖 ================= */
// 依畫面上的排列順序翻頁看文件
function openGallery(btn, docs, key, rec, coll) {
  const tiles = [...btn.closest('.docs').querySelectorAll('.doc[data-di]')];
  const list = tiles.map((t) => docs[+t.dataset.di]).filter(Boolean);
  const i = list.indexOf(docs[+btn.dataset[key]]);
  openViewer(list[i], false, { list, i, rec, coll });
}
/* 掃描文件縮放：兩指縮放、點兩下放大／還原、＋－按鈕、電腦用滾輪＋Ctrl 或拖曳；單擊交給 onTap（沒放大時才用） */
function zoomable(img, box, onTap) {
  let s = 1, base = 0, lastT = 0, lastX = 0, lastY = 0, tapTimer = 0, moved = false;
  img.classList.add('zimg'); box.classList.add('zbox');
  const bar = document.createElement('div'); bar.className = 'zbar';
  bar.innerHTML = '<button class="btn" data-z="-1" aria-label="縮小">－</button><button class="btn zpct" data-z="0" aria-label="回到原本大小">100%</button><button class="btn" data-z="1" aria-label="放大">＋</button>';
  box.appendChild(bar); const pct = bar.querySelector('.zpct');
  const set = (ns, cx, cy) => {
    const r = img.getBoundingClientRect(), br = box.getBoundingClientRect(); if (!r.width) return;
    if (cx == null) { cx = br.left + br.width / 2; cy = br.top + Math.min(br.height, r.bottom - br.top) / 2; }
    const fx = (cx - r.left) / r.width, fy = (cy - r.top) / r.height;
    if (s === 1) base = r.width;
    const nh = img.naturalHeight / (img.naturalWidth || 1), fitS = Math.min(1, (box.clientHeight - 90) / (base * nh || 1)); // 最小：整頁看得到
    s = Math.min(6, Math.max(fitS, ns)); if (Math.abs(s - 1) < 0.03) s = 1;
    if (s === 1) { img.style.width = ''; img.style.maxWidth = ''; box.classList.remove('zoomed'); }
    else { img.style.maxWidth = 'none'; img.style.width = Math.round(base * s) + 'px'; box.classList.toggle('zoomed', s > 1); }
    const r2 = img.getBoundingClientRect();
    box.scrollLeft += r2.left + fx * r2.width - cx; box.scrollTop += r2.top + fy * r2.height - cy;
    pct.textContent = Math.round(s * 100) + '%';
  };
  bar.onclick = (e) => { const b = e.target.closest('[data-z]'); if (!b) return; const k = +b.dataset.z; set(k ? s * (k > 0 ? 1.5 : 1 / 1.5) : 1); };
  let d0 = 0, s0 = 1;
  const dist = (t) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
  box.addEventListener('touchstart', (e) => { if (e.touches.length === 2) { d0 = dist(e.touches); s0 = s; moved = true; } }, { passive: true });
  box.addEventListener('touchmove', (e) => { if (e.touches.length !== 2 || !d0) return; e.preventDefault(); const t = e.touches; set(s0 * dist(t) / d0, (t[0].clientX + t[1].clientX) / 2, (t[0].clientY + t[1].clientY) / 2); }, { passive: false });
  box.addEventListener('touchend', (e) => { if (e.touches.length < 2) d0 = 0; }, { passive: true });
  ['gesturestart', 'gesturechange', 'gestureend'].forEach((k) => box.addEventListener(k, (e) => e.preventDefault(), { passive: false })); // iPhone：別讓整個畫面跟著放大
  box.addEventListener('wheel', (e) => { if (!e.ctrlKey && !e.metaKey) return; e.preventDefault(); set(s * Math.exp(-e.deltaY / 200), e.clientX, e.clientY); }, { passive: false });
  let drag = null; // 電腦：放大後按住拖曳移動
  img.addEventListener('pointerdown', (e) => { moved = false; if (e.pointerType !== 'mouse' || s === 1) return; drag = { x: e.clientX, y: e.clientY, l: box.scrollLeft, t: box.scrollTop }; e.preventDefault(); });
  window.addEventListener('pointermove', (e) => { if (!drag) return; const dx = e.clientX - drag.x, dy = e.clientY - drag.y; if (Math.abs(dx) + Math.abs(dy) > 4) moved = true; box.scrollLeft = drag.l - dx; box.scrollTop = drag.t - dy; });
  window.addEventListener('pointerup', () => (drag = null));
  img.addEventListener('dragstart', (e) => e.preventDefault());
  img.onclick = (e) => {
    if (moved) { moved = false; return; }
    const now = Date.now();
    if (now - lastT < 320 && Math.abs(e.clientX - lastX) < 40 && Math.abs(e.clientY - lastY) < 40) { clearTimeout(tapTimer); lastT = 0; set(s === 1 ? 2.5 : 1, e.clientX, e.clientY); return; }
    lastT = now; lastX = e.clientX; lastY = e.clientY;
    if (onTap && s <= 1) { const x = e.clientX, r = img.getBoundingClientRect(); tapTimer = setTimeout(() => s <= 1 && onTap(x, r), 320); }
  };
  return () => s > 1;
}
async function openViewer(d, overEdit, nav) {
  if (nav && (nav.list.length > 1 || nav.masked)) return showGallery(nav);
  const url = await Files.url(d.fileId); if (!url) { toast('檔案讀取失敗，請確認網路'); return; }
  if (isPdf(d)) {
    ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${esc(d.name)}</h2><button class="btn" id="vShare">分享／儲存</button><button class="btn pri" id="vClose">關閉</button></div><div class="sub" style="padding:6px 16px">如果只看到第一頁，按「分享／儲存」用「檔案」或 PDF 閱讀器打開。</div><iframe src="${url}" title="${esc(d.name)}" style="flex:1;width:100%;border:0;background:#fff"></iframe></div>`;
    $('vClose').onclick = () => (ov.innerHTML = '');
    $('vShare').onclick = async () => { const blob = await (await fetch(url)).blob(); shareOrSave([new File([blob], d.name.replace(/[\\/:*?"<>|]/g, '_') + '.pdf', { type: 'application/pdf' })]); };
    return;
  }
  const nm = !d.masks && noteMark(d.fileId), vurl = hasMark(nm) ? await noteImgURL(d.fileId) : url, vnote = nm?.note ? `<div class="note" style="white-space:pre-wrap;margin:8px 16px 0">${esc(nm.note)}</div>` : '';
  if (overEdit) { const v = document.createElement('div'); v.innerHTML = `<div class="ov" style="z-index:30"><div class="ovhead"><h2>${esc(d.name)}</h2><button class="btn pri">關閉</button></div>${vnote}<div class="ovbody" style="justify-content:center"><img src="${vurl}" alt="" style="max-width:100%;height:auto;align-self:flex-start;border-radius:6px"></div></div>`; v.querySelector('button').onclick = () => v.remove(); document.body.appendChild(v); zoomable(v.querySelector('img'), v.querySelector('.ovbody')); return; }
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${esc(d.name)}${hasMark(nm) ? '' : '（原圖）'}</h2><button class="btn" id="vShare">分享</button><button class="btn pri" id="vClose">關閉</button></div>${vnote}<div class="ovbody" style="justify-content:center"><img src="${vurl}" alt="${esc(d.name)}" style="max-width:100%;height:auto;align-self:flex-start;border-radius:6px"></div></div>`;
  $('vClose').onclick = () => (ov.innerHTML = '');
  $('vShare').onclick = () => shareImg(vurl, d.name);
  zoomable(ov.querySelector('.ovbody img'), ov.querySelector('.ovbody'));
}

/* 傳送：文字＋圖片（剪貼簿一次只能放一樣，所以分開複製，或用分享一次傳） */
async function pngBlob(fileId) {
  const u = await noteImgURL(fileId); if (!u) throw new Error('讀不到圖片');
  const bmp = await createImageBitmap(await (await fetch(u)).blob());
  const cv = document.createElement('canvas'); cv.width = bmp.width; cv.height = bmp.height; cv.getContext('2d').drawImage(bmp, 0, 0);
  return await new Promise((ok) => cv.toBlob(ok, 'image/png'));
}
async function openSend(n, c) { // 傳送前可以微調文字、勾選要附的圖片
  const txt = fillTpl(n.body, c), imgs = n.images || [], pdfs = n.pdfs || [];
  const canShare = !!navigator.canShare;
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${n.kind === 'sop' ? '分享' : '傳送'} · ${esc(n.title)}</h2><button class="btn pri" id="sdX">關閉</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:680px;margin:0 auto;width:100%">
   <div class="sendbox"><div class="sub">可以直接在這裡改，改的只用在這次，不會動到範本${c?.client ? `（已帶入 ${esc(c.client)}）` : ''}</div>
    <textarea id="sdTxt" class="grow" rows="6">${esc(txt)}</textarea>
    <div class="actions" style="margin:0"><button class="btn pri" id="sdText">複製文字</button><button class="linkbtn" id="sdReset">恢復原文</button><button class="linkbtn" id="sdSave">把修改存回${n.kind === 'sop' ? ' SOP' : '範本'}</button><label class="sdtx"><input type="checkbox" id="sdWithTxt" checked> 分享時附文字</label></div></div>
   ${imgs.length ? `<div class="sdpick"><span class="sub">圖片 · 點圖片勾選或取消，只傳要的（<b id="sdN">${imgs.length}</b> / ${imgs.length} 張）</span><button class="btn sm" id="sdAll">全選</button><button class="btn sm" id="sdNone">全不選</button></div>
   <div class="sendimgs">${imgs.map((f, i) => `<div class="sendimg on" data-sdi="${i}"><img data-sdimg="${f}" alt=""><span class="sdcheck">✓</span><button class="btn" data-sdcopy="${i}">複製這張</button></div>`).join('')}</div>` : ''}
   ${pdfs.length ? `<div class="sub">PDF · 點一下取消勾選；按「存檔」可以另外存到手機再傳</div><div class="npdfs">${pdfs.map((p, i) => `<span class="sendpdf on" data-sdp="${i}"><span class="sdcheck">✓</span>📄 ${esc(p.name)}<button class="btn sm" data-sdpsave="${i}">存檔</button></span>`).join('')}</div>` : ''}
   ${canShare ? `<button class="btn pri" id="sdShare" style="align-self:flex-start">分享（${imgs.length ? '勾選的圖片' : '文字'}${pdfs.length ? '＋PDF' : ''}）</button><div class="sub">會跳出分享選單，選 LINE 或要傳的人。LINE 有時只收圖片、沒帶到文字，那就再按「複製文字」貼上。</div>` : imgs.length ? '<div class="sub">電腦上剪貼簿一次只能放一樣：先複製文字貼上，再一張一張複製圖片貼上。</div>' : ''}
  </div></div>`;
  fitNotes();
  ov.querySelectorAll('[data-sdimg]').forEach((im) => Files.url(im.dataset.sdimg).then((u) => { if (u) im.src = u; }));
  const cnt = () => { if ($('sdN')) $('sdN').textContent = ov.querySelectorAll('.sendimg.on').length; };
  ov.querySelectorAll('.sendimg').forEach((el) => (el.onclick = (e) => { if (e.target.closest('button')) return; el.classList.toggle('on'); cnt(); }));
  if ($('sdAll')) { $('sdAll').onclick = () => { ov.querySelectorAll('.sendimg').forEach((el) => el.classList.add('on')); cnt(); }; $('sdNone').onclick = () => { ov.querySelectorAll('.sendimg').forEach((el) => el.classList.remove('on')); cnt(); }; }
  const picked = () => [...ov.querySelectorAll('.sendimg.on')].map((el) => imgs[+el.dataset.sdi]);
  const pdfFile = async (p) => { const u = await Files.url(p.id); if (!u) throw new Error('讀不到 PDF'); return new File([await (await fetch(u)).blob()], p.name.replace(/[\\/:*?"<>|]/g, '_') + '.pdf', { type: 'application/pdf' }); };
  ov.querySelectorAll('.sendpdf').forEach((el) => (el.onclick = (e) => { if (e.target.closest('button')) return; el.classList.toggle('on'); }));
  ov.querySelectorAll('[data-sdpsave]').forEach((b) => (b.onclick = async () => { try { shareOrSave([await pdfFile(pdfs[+b.dataset.sdpsave])]); } catch (e) { toast('PDF 讀取失敗，請確認網路'); } }));
  $('sdTxt').oninput = (e) => fitNote(e.target);
  $('sdX').onclick = () => (ov.innerHTML = '');
  $('sdReset').onclick = () => { $('sdTxt').value = txt; fitNote($('sdTxt')); };
  $('sdSave').onclick = () => {
    let body = $('sdTxt').value; if (c?.client) body = body.split(c.client.trim()).join('{客戶}'); body = body.split(fmtDay(localDay())).join('{日期}');
    n.body = body; Vault.put('notes', n); App.render(); toast('已存回範本');
  };
  $('sdText').onclick = async () => { try { await navigator.clipboard.writeText($('sdTxt').value); toast('文字已複製'); } catch (e) { toast('無法自動複製，請長按文字選取'); } };
  ov.querySelectorAll('[data-sdcopy]').forEach((b) => (b.onclick = async () => {
    try { await navigator.clipboard.write([new ClipboardItem({ 'image/png': pngBlob(imgs[+b.dataset.sdcopy]) })]); toast('圖片已複製，到 LINE 貼上'); }
    catch (e) { toast('這個瀏覽器不能複製圖片，請用「分享」或長按圖片儲存'); }
  }));
  if ($('sdShare')) $('sdShare').onclick = async () => {
    try {
      const sel = picked();
      const files = await Promise.all(sel.map(async (f, i) => new File([await pngBlob(f)], `${(n.title || '圖片').replace(/[\\/:*?"<>|]/g, '_')}-${i + 1}.png`, { type: 'image/png' })));
      for (const el of ov.querySelectorAll('.sendpdf.on')) files.push(await pdfFile(pdfs[+el.dataset.sdp]));
      const wt = $('sdWithTxt').checked && $('sdTxt').value.trim();
      if (!files.length && !wt) { toast('至少勾一張圖片，或勾「分享時附文字」'); return; }
      const data = files.length ? (wt ? { text: $('sdTxt').value, files } : { files }) : { text: $('sdTxt').value };
      if (!navigator.canShare(data)) { toast('這台裝置不能一次分享圖片，請一張一張複製'); return; }
      await navigator.share(data);
    } catch (e) { if (e.name !== 'AbortError') toast('分享失敗，請改用複製'); }
  };
}
let GV = null;
async function showGallery(nav) {
  GV = nav; const d = nav.list[nav.i], n = nav.list.length;
  let url = null; try { url = nav.masked && !isPdf(d) ? (await renderDoc(d, true)).toDataURL('image/jpeg', 0.9) : await Files.url(d.fileId); } catch (e) { } // 理賠參考：看的是遮罩版
  if (GV !== nav) return; if (!url) { toast('檔案讀取失敗，請確認網路'); return; }
  const body = isPdf(d) ? `<iframe src="${url}" title="${esc(d.name)}" style="flex:1;width:100%;border:0;background:#fff;min-height:70vh"></iframe>` : `<img src="${url}" alt="${esc(d.name)}" class="gvimg">`;
  ov.innerHTML = `<div class="ov gv"><div class="ovhead"><h2>${esc(d.name)}</h2><span class="gvcnt">${nav.i + 1} / ${n}</span>${nav.rec && !isPdf(d) ? '<button class="btn" id="gvMask">編輯</button>' : ''}<button class="btn" id="gvPrev" ${nav.i ? '' : 'disabled'} aria-label="上一張">‹ 上一張</button><button class="btn" id="gvNext" ${nav.i < n - 1 ? '' : 'disabled'} aria-label="下一張">下一張 ›</button>${isPdf(d) ? '<button class="btn" id="vShare">分享／儲存</button>' : '<button class="btn" id="vShare">分享</button>'}<button class="btn pri" id="vClose">關閉</button></div>
   <div class="ovbody gvbody">${body}<button class="gvside l" id="gvL" ${nav.i ? '' : 'hidden'} aria-label="上一張">‹</button><button class="gvside r" id="gvR" ${nav.i < n - 1 ? '' : 'hidden'} aria-label="下一張">›</button></div></div>`;
  const go = (k) => { const j = nav.i + k; if (j < 0 || j >= n) return; showGallery({ ...nav, i: j }); };
  $('gvPrev').onclick = $('gvL').onclick = () => go(-1);
  $('gvNext').onclick = $('gvR').onclick = () => go(1);
  $('vClose').onclick = () => { ov.innerHTML = ''; GV = null; };
  if ($('gvMask')) { const j = nav.rec.docs.indexOf(d); $('gvMask').onclick = () => { GV = null; ov.innerHTML = ''; openMask(nav.rec, j, nav.coll); }; }
  if ($('vShare')) $('vShare').onclick = isPdf(d) ? async () => { const blob = await (await fetch(url)).blob(); shareOrSave([new File([blob], d.name.replace(/[\\/:*?"<>|]/g, '_') + '.pdf', { type: 'application/pdf' })]); } : () => shareImg(url, d.name);
  const img = ov.querySelector('.gvimg');
  if (img) {
    let sx = null, sy = 0;
    img.addEventListener('touchstart', (e) => { if (e.touches.length === 1) { sx = e.touches[0].clientX; sy = e.touches[0].clientY; } else sx = null; }, { passive: true });
    const zoomed = zoomable(img, img.parentElement, (x, r) => go(x < r.left + r.width / 3 ? -1 : 1)); // 沒放大時：點右邊／中間下一張，點左邊三分之一上一張
    img.addEventListener('touchend', (e) => { if (sx == null || zoomed()) return; const t = e.changedTouches[0], dx = t.clientX - sx, dy = t.clientY - sy; sx = null; if (Math.abs(dx) > 50 && Math.abs(dx) > Math.abs(dy)) { e.preventDefault(); go(dx < 0 ? 1 : -1); } });
  }
}
document.addEventListener('keydown', (e) => { if (!GV || !ov.querySelector('.gv')) return; if (e.key === 'ArrowRight') $('gvNext')?.click(); else if (e.key === 'ArrowLeft') $('gvPrev')?.click(); else if (e.key === 'Escape') $('vClose')?.click(); });

/* ================= 遮罩 ================= */
/* 新契約清單：測試頁（不存任何資料，關掉就清空） */
const NC_PREP = [
  ['要問客戶的', ['身分證件', '身高體重', '工作', '法定繼承人（受益人）', '方便電話聯絡的時間']],
  ['我要準備', ['金三角', '建議書', '商品簡介、重點條款、DM', '保單健檢（保險存摺）', 'T字障', '好解說']],
  ['我要帶的', ['紙本或電子投保', '繳費：自動轉帳、信用卡、讀卡機、印泥', '文具：自動筆、原子筆、立可帶、釘書機', '其他文件：開通行動服務、A式變更（受益人）、產險投保', 'APP 更新、網路']],
];
const NC_FLOW = [
  ['個人', ['基本資料（★工作）', '投保紀錄、保險存摺、保單健檢']],
  ['生調表', ['★婚姻、服役、學歷', '菸酒檳榔安眠藥、身體健康', '★財務狀況', '貸款、解約']],
  ['健康告知', ['兩個月、一年、兩年、五年的健檢', '看診用藥、血壓血糖血脂、身高體重']],
  ['投資評估', ['外幣收付', '投資型風險適性問卷'], 'inv'],
  ['高齡', ['高齡量表：婚姻、學歷、健康、居住、投保經驗、投資經驗、可支應年數、生活變化、認知評估', '錄音：要保人、被保人、繳款人誰超過 65 歲就錄誰（傳統、外幣、投資型）'], 'old'],
  ['電訪提醒', ['投資型保費來源、有無解約']],
  ['收尾', ['Fitback', '電子投保確認書、保費授權、上傳成功', '開通行動服務、國泰人壽 APP、證券戶', '截圖存檔：身分證、存摺封面']],
];
const NC_LOG = [['認識', ['名單來源', '背景', '關係建立']], ['需求', ['缺口與觀念', '預算', '體況與核保']], ['方案', ['規劃', '促約關鍵', '結果']], ['後續', ['待辦', '下次', '一句話心得（早會用）']]];
/* 新契約、建議書案件裡的三塊：準備清單、流程提醒、過程紀錄。項目存在設定（所有案件共用），每件的打勾和文字存在案件 c.nc */
function ncDefault() { let i = 0; const mk = (arr) => arr.map(([g, l, k]) => ({ g, k: k || '', items: l.map((t) => ({ id: 'd' + (++i), t, on: true })) })); const t = { id: 'nctpl', prep: mk(NC_PREP), flow: mk(NC_FLOW), log: mk(NC_LOG) }; ncAddMob(t); return t; }
function ncAddMob(t) { // 「我要準備」加「行動投保預備」（固定編號，不影響已經打勾的其他項目）
  if (t.prep.some((g) => g.items.some((x) => x.id === 'dmob'))) return false; const g = t.prep.find((x) => x.g === '我要準備') || t.prep[1]; if (!g) return false; g.items.push({ id: 'dmob', t: '行動投保預備', on: true }); return true; }
function ncTpl() { const t = Vault.get('settings', 'nctpl'); if (!t?.prep) return ncDefault(); if (!t.mob1) { ncAddMob(t); t.mob1 = true; Vault.put('settings', t); } return t; }
const NC_SECS = [['prep', '一、準備清單', '見客戶前要準備、要帶、要問到的'], ['flow', '二、流程提醒', '簽約當下照順序走'], ['log', '三、過程紀錄', '早會分享、自己的業務紀錄']];
function ncCaseHTML(c) {
  const t = ncTpl(), st = c.nc || {}, chk = st.chk || {}, val = st.val || {};
  const prepDocs = (c.docs || []).filter((d) => d.folder === '準備資料').length;
  const total = (sk) => t[sk].reduce((a, g) => a + ((!g.k || st[g.k]) ? g.items.length : 0), 0), done = (sk) => t[sk].reduce((a, g) => a + ((!g.k || st[g.k]) ? g.items.filter((it) => chk[it.id]).length : 0), 0);
  let n = 0; const box = (it) => `<label class="ncit"><input type="checkbox" data-ncc="${it.id}"${chk[it.id] ? ' checked' : ''}><span class="ncno">${++n}</span><span>${esc(it.t)}</span></label>`;
  const grp = (g) => `<div class="ncgrp"${g.k && !st[g.k] ? ' hidden' : ''}><div class="ncg">${esc(g.g)}${g.k ? '<span class="ncif">' + (g.k === 'inv' ? '外幣或投資型才出現' : '有人超過 65 歲才出現') + '</span>' : ''}</div>${g.items.map(box).join('')}</div>`;
  return `<div class="sec nccase"><h2>這件有沒有： <button class="btn sm" data-act="nctpl">✎ 編修清單</button></h2><div class="tags"><button class="tag${st.inv ? ' on' : ''}" data-ncflag="inv">外幣或投資型</button><button class="tag${st.old ? ' on' : ''}" data-ncflag="old">有人超過 65 歲</button></div></div>
  ${NC_SECS.map(([sk, title, sub]) => `<details class="sec" ${sk === 'log' || done(sk) < total(sk) ? 'open' : ''}><summary><h2 style="display:inline">${title} <span class="sub">${sk === 'log' ? sub : `${sub}・完成 ${done(sk)}/${total(sk)}`}</span></h2></summary>
   ${sk === 'prep' ? `<div class="sub">建議書、保費明細表、商品簡介放進文件的「準備資料」資料夾${prepDocs ? `，目前有 ${prepDocs} 份 📎` : '，就不會忘記準備過什麼'}。</div>` : ''}
   ${sk === 'log' ? `<div class="ncgrid">${t.log.map((g) => `<div class="nclg"><div class="ncg">${esc(g.g)}</div>${g.items.filter((it) => it.on).map((it) => `<label class="f">${esc(it.t)}<textarea class="grow" rows="2" data-ncv="${it.id}">${esc(val[it.id] || '')}</textarea></label>`).join('')}</div>`).join('')}</div>`
    : `<div class="ncgrid${sk === 'prep' ? ' three' : ''}">${t[sk].map(grp).join('')}</div>`}</details>`).join('')}`;
}
function ncLogText(c) { // 匯出備註時，過程紀錄一起帶出來
  const t = ncTpl(), val = c.nc?.val || {}; const out = [];
  t.log.forEach((g) => g.items.forEach((it) => { const v = (val[it.id] || '').trim(); if (v) out.push(`【${it.t}】${v}`); }));
  return out.join('\n');
}
function openNcTplEditor() { // 編修清單：改字、刪除、新增、拖曳排序（改的是所有新契約、建議書共用的清單）
  const tpl = JSON.parse(JSON.stringify(ncTpl())); let nid = Date.now(); const v = document.createElement('div'); document.body.appendChild(v);
  const render = () => {
    v.innerHTML = `<div class="ov" style="z-index:30"><div class="ovhead"><h2>編修清單</h2><button class="btn" id="ntReset">恢復預設</button><button class="btn" id="ntX">取消</button><button class="btn pri" id="ntOk">儲存</button></div>
    <div class="ovbody" style="flex-direction:column;max-width:1100px;margin:0 auto;width:100%">
     <div class="note">這份清單所有新契約、建議書共用。可以改字、刪除（按兩次）、新增，按住 ⠿ 拖曳排序（也能拖到別的分類）。過程紀錄勾掉的項目不會出現。已經寫過的內容不會因為改名而消失。</div>
     ${NC_SECS.map(([sk, title]) => `<div class="sec"><h2>${title}</h2><div class="ncgrid${sk === 'prep' ? ' three' : ''}" data-sec="${sk}">${tpl[sk].map((g, gi) => `<div class="ncgrp" data-gi="${gi}">
       <div class="ncg"><span class="ncdrag ncgdrag">⠿</span><input class="nctxt ncgname" data-ntg="${sk}:${gi}" value="${esc(g.g)}"></div>
       <div class="ncbody">${g.items.map((it) => `<div class="ncrow${it.on ? '' : ' off'}" data-iid="${it.id}"><span class="ncdrag">⠿</span>${sk === 'log' ? `<input type="checkbox" class="ncon" data-nton="${it.id}"${it.on ? ' checked' : ''} aria-label="使用">` : ''}<input class="nctxt" data-ntt="${it.id}" value="${esc(it.t)}"><button class="btn sm ncdel" data-ntd="${it.id}">✕</button></div>`).join('')}</div>
       <button class="btn sm ncadd" data-nta="${sk}:${gi}">＋ 新增一項</button></div>`).join('')}</div></div>`).join('')}</div></div>`;
    const find = (id) => { for (const sk of ['prep', 'flow', 'log']) for (const g of tpl[sk]) { const it = g.items.find((x) => x.id === id); if (it) return [g, it]; } return []; };
    v.querySelector('#ntX').onclick = () => v.remove();
    v.querySelector('#ntOk').onclick = () => { Vault.put('settings', tpl); v.remove(); App.render(); toast('清單已儲存'); };
    v.querySelector('#ntReset').onclick = (e) => { const b = e.currentTarget; if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = '確定恢復預設？'; return; } const d = ncDefault(); tpl.prep = d.prep; tpl.flow = d.flow; tpl.log = d.log; render(); };
    v.querySelectorAll('[data-ntg]').forEach((x) => (x.oninput = () => { const [sk, gi] = x.dataset.ntg.split(':'); tpl[sk][+gi].g = x.value; }));
    v.querySelectorAll('[data-ntt]').forEach((x) => (x.oninput = () => { const [, it] = find(x.dataset.ntt); if (it) it.t = x.value; }));
    v.querySelectorAll('[data-nton]').forEach((x) => (x.onchange = () => { const [, it] = find(x.dataset.nton); if (it) it.on = x.checked; x.closest('.ncrow').classList.toggle('off', !x.checked); }));
    v.querySelectorAll('[data-ntd]').forEach((b) => (b.onclick = () => { if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = '刪？'; return; } const [g] = find(b.dataset.ntd); if (g) g.items = g.items.filter((x) => x.id !== b.dataset.ntd); render(); }));
    v.querySelectorAll('[data-nta]').forEach((b) => (b.onclick = () => { const [sk, gi] = b.dataset.nta.split(':'); const it = { id: 'u' + (++nid), t: '', on: true }; tpl[sk][+gi].items.push(it); render(); v.querySelector(`[data-ntt="${it.id}"]`)?.focus(); }));
    makeSortable(v, () => { for (const sk of ['prep', 'flow', 'log']) { const all = {}; tpl[sk].forEach((g) => g.items.forEach((it) => (all[it.id] = it))); const old = tpl[sk]; const box = v.querySelector(`[data-sec="${sk}"]`); tpl[sk] = [...box.querySelectorAll(':scope > .ncgrp')].map((ge) => ({ ...old[+ge.dataset.gi], items: [...ge.querySelectorAll('.ncrow')].map((r) => all[r.dataset.iid]).filter(Boolean) })); }
      // 項目可能跨區拖不過去（只限同一區），所以每區各自重建即可
      render(); });
  };
  render();
}
let NCT = null;
function ncInit() {
  let id = 0; const mk = (arr) => arr.map(([g, l, k]) => ({ g, k, items: l.map((t) => ({ id: 'n' + (++id), t, on: true })) }));
  return { inv: false, old: false, edit: false, chk: {}, val: {}, sec: { prep: mk(NC_PREP), flow: mk(NC_FLOW), log: mk(NC_LOG) }, nid: id };
}
function openNcTest() {
  NCT = NCT || ncInit();
  const keepScroll = ov.querySelector('.ovbody')?.scrollTop || 0;
  const ed = NCT.edit; let n = 0;
  const cond = (k) => k ? '<span class="ncif">' + (k === 'inv' ? '勾了外幣或投資型才出現' : '勾了超過 65 歲才出現') + '</span>' : '';
  const row = (sk, it) => {
    if (ed) return `<div class="ncrow${it.on ? '' : ' off'}" data-iid="${it.id}"><span class="ncdrag" aria-label="拖曳排序">⠿</span>${sk === 'log' ? `<input type="checkbox" class="ncon" data-on="${it.id}"${it.on ? ' checked' : ''} aria-label="使用">` : ''}<input class="nctxt" data-txt="${it.id}" value="${esc(it.t)}"><button class="btn sm ncdel" data-del="${it.id}" aria-label="刪除">✕</button></div>`;
    if (sk === 'log') return it.on ? `<label class="f">${esc(it.t)}<textarea rows="2" data-nval="${it.id}">${esc(NCT.val[it.id] || '')}</textarea></label>` : '';
    return `<label class="ncit"><input type="checkbox" data-nck2="${it.id}"${NCT.chk[it.id] ? ' checked' : ''}><span class="ncno">${++n}</span><span>${esc(it.t)}</span></label>`;
  };
  const grp = (sk, g, gi) => `<div class="ncgrp" data-gi="${gi}"${!ed && g.k ? ` data-nck="${g.k}"${NCT[g.k] ? '' : ' hidden'}` : ''}>
    <div class="ncg">${ed ? `<span class="ncdrag ncgdrag" aria-label="拖曳分類">⠿</span><input class="nctxt ncgname" data-gname="${sk}:${gi}" value="${esc(g.g)}">` : esc(g.g)}${cond(g.k)}</div>
    <div class="ncbody" data-sk="${sk}" data-gi="${gi}">${g.items.map((it) => row(sk, it)).join('')}</div>
    ${ed ? `<button class="btn sm ncadd" data-add="${sk}:${gi}">＋ 新增一項</button>` : ''}</div>`;
  const sec = (sk, title, sub) => `<div class="sec"><h2>${title} <span class="sub">${sub}</span></h2><div class="ncgrid${sk === 'prep' ? ' three' : ''}" data-sec="${sk}">${NCT.sec[sk].map((g, gi) => grp(sk, g, gi)).join('')}</div></div>`;
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>新契約清單 · 測試頁</h2><button class="btn${ed ? ' pri' : ''}" id="ncEd">${ed ? '✓ 改好了' : '✎ 編修模式'}</button><button class="btn" id="ncX">關閉</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:1180px;margin:0 auto;width:100%">
   <div class="note">${ed ? '編修模式：可以改字、刪除（✕）、新增，按住 ⠿ 拖曳排順序（也可以拖到別的分類）。過程紀錄勾掉的項目不會出現。改好按右上角「改好了」。' : '這是測試頁，可以打勾、打字試用，<b>不會存任何資料</b>，關掉就清空。要改項目，按右上角「編修模式」。'}</div>
   ${ed ? '' : `<div class="sec"><h2>這件有沒有：</h2><div class="tags"><button class="tag${NCT.inv ? ' on' : ''}" data-nct="inv">外幣或投資型</button><button class="tag${NCT.old ? ' on' : ''}" data-nct="old">有人超過 65 歲</button></div></div>`}
   ${sec('prep', '一、準備清單', '見客戶前要準備、要帶、要問到的')}
   ${sec('flow', '二、流程提醒', '簽約當下照順序走')}
   ${sec('log', '三、過程紀錄', '早會分享、自己的業務紀錄')}
  </div></div>`;
  ov.querySelector('.ovbody').scrollTop = keepScroll;
  $('ncX').onclick = () => { NCT = null; ov.innerHTML = ''; };
  $('ncEd').onclick = () => { NCT.edit = !NCT.edit; openNcTest(); };
  const find = (id) => { for (const sk in NCT.sec) for (const g of NCT.sec[sk]) { const i = g.items.findIndex((x) => x.id === id); if (i >= 0) return [g, i]; } return [null, -1]; };
  ov.querySelectorAll('[data-nct]').forEach((b) => (b.onclick = () => { const k = b.dataset.nct; NCT[k] = !NCT[k]; b.classList.toggle('on', NCT[k]); ov.querySelectorAll(`[data-nck="${k}"]`).forEach((x) => (x.hidden = !NCT[k])); }));
  ov.querySelectorAll('[data-nck2]').forEach((c) => (c.onchange = () => { NCT.chk[c.dataset.nck2] = c.checked; }));
  ov.querySelectorAll('[data-nval]').forEach((t) => (t.oninput = () => { NCT.val[t.dataset.nval] = t.value; }));
  if (!ed) return;
  ov.querySelectorAll('[data-txt]').forEach((t) => (t.oninput = () => { const [g, i] = find(t.dataset.txt); if (g) g.items[i].t = t.value; }));
  ov.querySelectorAll('[data-gname]').forEach((t) => (t.oninput = () => { const [sk, gi] = t.dataset.gname.split(':'); NCT.sec[sk][+gi].g = t.value; }));
  ov.querySelectorAll('[data-on]').forEach((c) => (c.onchange = () => { const [g, i] = find(c.dataset.on); if (g) g.items[i].on = c.checked; c.closest('.ncrow').classList.toggle('off', !c.checked); }));
  ov.querySelectorAll('[data-del]').forEach((b) => (b.onclick = () => { if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = '刪？'; setTimeout(() => { if (b.isConnected) { delete b.dataset.sure; b.textContent = '✕'; } }, 3000); return; } const [g, i] = find(b.dataset.del); if (g) { g.items.splice(i, 1); openNcTest(); } }));
  ov.querySelectorAll('[data-add]').forEach((b) => (b.onclick = () => { const [sk, gi] = b.dataset.add.split(':'); const it = { id: 'n' + (++NCT.nid), t: '', on: true }; NCT.sec[sk][+gi].items.push(it); openNcTest(); ov.querySelector(`[data-txt="${it.id}"]`)?.focus(); }));
  // 拖曳排序：按住 ⠿ 拖；項目可以拖到同一區的別的分類，分類也可以拖
  const syncFromDom = () => {
    const all = {}; for (const sk in NCT.sec) NCT.sec[sk].forEach((g) => g.items.forEach((it) => (all[it.id] = it)));
    for (const sk in NCT.sec) {
      const old = NCT.sec[sk];
      NCT.sec[sk] = [...ov.querySelectorAll(`[data-sec="${sk}"] > .ncgrp`)].map((ge) => ({ ...old[+ge.dataset.gi], items: [...ge.querySelectorAll('.ncrow')].map((r) => all[r.dataset.iid]) }));
    }
  };
  ov.querySelectorAll('.ncdrag').forEach((h) => (h.onpointerdown = (e) => {
    e.preventDefault(); const isG = h.classList.contains('ncgdrag'); const el = h.closest(isG ? '.ncgrp' : '.ncrow'); const home = el.closest('[data-sec]');
    el.classList.add('ncdragging');
    const mv = (ev) => {
      const under = document.elementFromPoint(ev.clientX, ev.clientY); if (!under) return;
      if (isG) { const t = under.closest('.ncgrp'); if (!t || t === el || t.parentElement !== home) return; const r = t.getBoundingClientRect(); const after = ev.clientY > r.top + r.height / 2 || (ev.clientX > r.left + r.width / 2 && ev.clientY > r.top); t.parentElement.insertBefore(el, after ? t.nextSibling : t); return; }
      const t = under.closest('.ncrow'), body = under.closest('.ncbody');
      if (t && t !== el && t.closest('[data-sec]') === home) { const r = t.getBoundingClientRect(); t.parentElement.insertBefore(el, ev.clientY > r.top + r.height / 2 ? t.nextSibling : t); }
      else if (!t && body && body.closest('[data-sec]') === home && !body.contains(el)) body.appendChild(el);
    };
    const up = () => { window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up); el.classList.remove('ncdragging'); syncFromDom(); openNcTest(); };
    window.addEventListener('pointermove', mv); window.addEventListener('pointerup', up); window.addEventListener('pointercancel', up);
  }));
}
let MK = null;
async function openMask(c, i, coll = 'cases', opts = null) { const d = c.docs[i]; const im = await getImg(d.fileId); if (!im) { toast('圖片讀取失敗，請確認網路'); return; } MK = { c, coll, d, im, masks: d.masks.map((m) => ({ ...m })), marks: (d.marks || []).map((m) => ({ ...m, pts: m.pts ? m.pts.map((p) => [...p]) : undefined })), tool: opts?.tool || 'mask', color: MARK_COLORS[0], hist: [], sel: -1, mode: null, start: null, preview: false, opts }; renderMask(); }
// 遮罩畫面：復原（Ctrl+Z）、刪除鍵、Ctrl+滾輪／雙指縮放
const mkState = () => JSON.stringify({ masks: MK.masks, marks: MK.marks });
function mkCommit(pre) { if (pre && pre !== mkState()) { MK.hist.push(pre); if (MK.hist.length > 80) MK.hist.shift(); } }
function mkUndo() { const h = MK?.hist.pop(); if (!h) { toast('沒有可以復原的'); return; } const o = JSON.parse(h); MK.masks = o.masks; MK.marks = o.marks; MK.sel = -1; renderMask(); }
function mkDelSel() { if (MK.sel < 0) { toast('先點選一個框'); return; } const pre = mkState(); MK.masks.splice(MK.sel, 1); MK.sel = -1; mkCommit(pre); renderMask(); }
document.addEventListener('keydown', (e) => {
  if (!MK || !$('mkCv') || /^(TEXTAREA|INPUT)$/.test(e.target.tagName)) return;
  if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.key.toLowerCase() === 'z') { e.preventDefault(); mkUndo(); }
  else if ((e.key === 'Delete' || e.key === 'Backspace') && MK.sel >= 0) { e.preventDefault(); mkDelSel(); }
});
let mkWheelT = null;
document.addEventListener('wheel', (e) => {
  if (!MK || !e.ctrlKey || !e.target.closest?.('#ovRoot .stage')) return;
  e.preventDefault();
  const cv = $('mkCv'); MK.zoom = Math.max(1, Math.min(6, MK.zoom * Math.exp(-e.deltaY * 0.002)));
  if (MK.fit) cv.style.cssText += `;max-width:none;max-height:none;width:${MK.fit * MK.zoom}px`;
  clearTimeout(mkWheelT); mkWheelT = setTimeout(() => { if (MK) renderMask(); }, 250);
}, { passive: false });
function renderMask() {
  const st0 = document.querySelector('#ovRoot .stage'), keepScroll = st0 ? [st0.scrollLeft, st0.scrollTop] : null; // 重畫後留在原本放大的位置
  if (MK.note == null) MK.note = MK.d.note || ''; MK.zoom = MK.zoom || 1;
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>${MK.opts?.title || '編輯'} · ${esc(MK.d.name)}</h2>${MK.opts?.onSave || isPdf(MK.d) ? '' : '<div class="edtabs"><button id="mkToSc">裁切・調色</button><button class="on">標註、遮罩</button></div>'}<button class="btn" id="mkCancel">取消</button><button class="btn pri" id="mkSave">儲存</button></div>
  <div class="ovbody"><div class="stage${MK.zoom > 1 ? ' zoomed' : ''}${MK.pan ? ' panning' : ''}"><canvas id="mkCv"></canvas></div>
  <div class="side"><div class="actions zoombar" style="margin:0"><button class="btn" id="mkZo" aria-label="縮小" ${MK.zoom > 1 ? '' : 'disabled'}>－</button><span class="sub">${Math.round(MK.zoom * 100)}%</span><button class="btn" id="mkZi" aria-label="放大" ${MK.zoom < 4 ? '' : 'disabled'}>＋</button>${MK.zoom > 1 ? `<button class="btn${MK.pan ? ' on' : ''}" id="mkPan">${MK.pan ? '✋ 移動中' : '✋ 移動畫面'}</button>` : ''}</div>
  <div class="mktools">${[['mask', '▭ 遮罩'], ['pen', '✏️ 畫筆'], ['circle', '◯ 圈選'], ['stamp', '🔖 印章'], ['erase', '⌫ 橡皮擦']].map(([k, l]) => `<button class="btn${MK.tool === k && !MK.pan ? ' on' : ''}" data-mktool="${k}">${l}</button>`).join('')}</div>
  ${MK.tool === 'pen' || MK.tool === 'circle' ? `<div class="mkcolors">${MARK_COLORS.map((c) => `<button class="mkcolor${MK.color === c ? ' on' : ''}" data-mkcolor="${c}" style="background:${c}" aria-label="顏色"></button>`).join('')}</div>` : ''}
  ${MK.tool === 'stamp' ? stampPanelHTML() : ''}<div class="note">${MK.tool === 'stamp' ? '點一個章，再點頁面要蓋的地方，可以連續蓋。點已經蓋好的章可以選取：拖曳移動、拉右下角改大小。' : MK.tool === 'mask' ? '在要遮的地方拖曳畫框。點一下框可以選取、拖曳移動。' : MK.tool === 'pen' ? '直接在圖上畫。' : MK.tool === 'circle' ? '拖曳畫出圈圈，把重點圈起來。' : '在畫過的記號上點或拖，就會擦掉。'}原圖不會被改動。${MK.zoom > 1 ? '放大後要移動畫面，按「✋ 移動畫面」再拖。' : ''}</div>
  <div class="actions" style="margin:0;align-items:center"><button class="btn" id="mkUndo" ${MK.hist.length ? '' : 'disabled'}>← 復原</button><span class="sub">Ctrl+Z 也可以${MK.marks.length ? `・記號 ${MK.marks.length} 個` : ''}</span></div>
  <label class="f">筆記<textarea id="mkNote" class="grow" rows="3" placeholder="這份文件的重點，例如：急診 2 天、住院日額可申請">${esc(MK.note)}</textarea></label>
  <div class="actions"><button class="btn${MK.preview ? ' on' : ''}" id="mkPrev">${MK.preview ? '回到編輯' : '看分享版效果'}</button></div>
  <div class="actions"><button class="btn danger" id="mkDel">刪除選取的框</button><button class="btn" id="mkClear">全部清除</button></div>
  <div class="sub">目前 ${MK.masks.length} 個框</div></div></div></div>`;
  $('mkCancel').onclick = () => { const o = MK.opts; ov.innerHTML = ''; MK = null; o?.onCancel?.(); };
  $('mkNote').oninput = (e) => { MK.note = e.target.value; fitNote(e.target); }; fitNote($('mkNote'));
  $('mkZi').onclick = () => { MK.zoom = Math.min(4, MK.zoom * 1.5); renderMask(); };
  $('mkZo').onclick = () => { MK.zoom = Math.max(1, MK.zoom / 1.5); if (MK.zoom < 1.05) { MK.zoom = 1; MK.pan = false; } renderMask(); };
  if ($('mkPan')) $('mkPan').onclick = () => { MK.pan = !MK.pan; renderMask(); };
  ov.querySelectorAll('[data-mktool]').forEach((b) => (b.onclick = () => { MK.tool = b.dataset.mktool; MK.pan = false; MK.sel = -1; MK.ssel = -1; renderMask(); }));
  ov.querySelectorAll('[data-mkcolor]').forEach((b) => (b.onclick = () => { MK.color = b.dataset.mkcolor; renderMask(); }));
  $('mkUndo').onclick = mkUndo;
  $('mkSave').onclick = () => { stampSaveRecent(); if (MK.opts?.onSave) { const o = MK.opts, r = { masks: MK.masks, marks: MK.marks, note: MK.note.trim() }; ov.innerHTML = ''; MK = null; o.onSave(r); return; } MK.d.masks = MK.masks; MK.d.marks = MK.marks; MK.d.note = MK.note.trim(); Vault.put(MK.coll, MK.c); ov.innerHTML = ''; MK = null; App.render(); toast('已儲存，原圖保留'); };
  if ($('mkToSc')) $('mkToSc').onclick = () => { const m = MK; m.d.masks = m.masks; m.d.marks = m.marks; m.d.note = m.note.trim(); Vault.put(m.coll, m.c); ov.innerHTML = ''; MK = null; recropDoc(m.c, m.coll, m.c.docs.indexOf(m.d)); };
  $('mkPrev').onclick = () => { MK.preview = !MK.preview; renderMask(); };
  $('mkDel').onclick = mkDelSel;
  $('mkClear').onclick = () => { const pre = mkState(); MK.masks = []; MK.sel = -1; mkCommit(pre); renderMask(); };
  const cv = $('mkCv'); cv.width = MK.im.width; cv.height = MK.im.height; const x = cv.getContext('2d'); const W = cv.width, H = cv.height;
  const draw = (tmp) => { x.drawImage(MK.im, 0, 0); const all = tmp ? [...MK.masks, tmp] : MK.masks; all.forEach((m, i) => { if (MK.preview) { x.fillStyle = '#111'; x.fillRect(m.x * W, m.y * H, m.w * W, m.h * H); } else { x.fillStyle = 'rgba(17,17,17,.6)'; x.fillRect(m.x * W, m.y * H, m.w * W, m.h * H); x.lineWidth = Math.max(2, W / 300); x.strokeStyle = i === MK.sel ? '#E2B56A' : '#9DBA88'; x.strokeRect(m.x * W, m.y * H, m.w * W, m.h * H); } }); drawMarks(x, MK.cur ? [...MK.marks, MK.cur] : MK.marks, 0, 0, W, H); const sm = MK.marks[MK.ssel]; if (MK.tool === 'stamp' && sm?.t === 'stamp' && !MK.preview) { x.save(); x.setLineDash([W / 120, W / 160]); x.lineWidth = Math.max(2, W / 400); x.strokeStyle = '#1E6FD9'; const pd = W / 200; x.strokeRect(sm.x * W - pd, sm.y * H - pd, sm.w * W + pd * 2, sm.h * H + pd * 2); x.setLineDash([]); x.fillStyle = '#1E6FD9'; const hs = Math.max(10, W / 70); x.fillRect((sm.x + sm.w) * W + pd - hs / 2, (sm.y + sm.h) * H + pd - hs / 2, hs, hs); x.restore(); } }; MK.redraw = draw;
  draw();
  MK.fit = cv.getBoundingClientRect().width;
  if (MK.zoom > 1) { cv.style.maxWidth = 'none'; cv.style.maxHeight = 'none'; cv.style.width = MK.fit * MK.zoom + 'px'; }
  // 雙指縮放（iPad）：第二根手指放上來就取消正在畫的那筆，改成縮放
  const ptrs = new Map(); let pinch = null;
  const dist = () => { const [a, b] = [...ptrs.values()]; return Math.hypot(a[0] - b[0], a[1] - b[1]); };
  cv.addEventListener('pointerdown', (e) => {
    ptrs.set(e.pointerId, [e.clientX, e.clientY]);
    if (ptrs.size === 2) { e.stopImmediatePropagation(); if (MK.pre) { const o = JSON.parse(MK.pre); MK.masks = o.masks; MK.marks = o.marks; } MK.mode = null; MK.cur = null; MK.pre = null; pinch = { d0: dist(), z0: MK.zoom }; draw(); }
  }, true);
  cv.addEventListener('pointermove', (e) => {
    if (!ptrs.has(e.pointerId)) return; ptrs.set(e.pointerId, [e.clientX, e.clientY]);
    if (pinch && ptrs.size >= 2) { e.stopImmediatePropagation(); MK.zoom = Math.max(1, Math.min(6, pinch.z0 * dist() / pinch.d0)); cv.style.maxWidth = 'none'; cv.style.maxHeight = 'none'; cv.style.width = MK.fit * MK.zoom + 'px'; }
  }, true);
  const up = (e) => { ptrs.delete(e.pointerId); if (pinch) { e.stopImmediatePropagation(); if (!ptrs.size) { pinch = null; if (MK.zoom < 1.05) MK.zoom = 1; renderMask(); } } };
  cv.addEventListener('pointerup', up, true); cv.addEventListener('pointercancel', up, true);
  if (keepScroll) { const st = ov.querySelector('.stage'); st.scrollLeft = keepScroll[0]; st.scrollTop = keepScroll[1]; }
  if (MK.preview || MK.pan) return;
  const pt = (e) => { const r = cv.getBoundingClientRect(); return [(e.clientX - r.left) / r.width, (e.clientY - r.top) / r.height]; };
  let tmp = null;
  if (MK.tool === 'stamp') { wireStamps(cv, pt, W, H, draw); return; }
  if (MK.tool !== 'mask') {
    const eraseAt = (px, py) => { const n = MK.marks.length; MK.marks = MK.marks.filter((m) => { if (m.t === 'stamp') return !(px >= m.x - 0.01 && px <= m.x + m.w + 0.01 && py >= m.y - 0.01 && py <= m.y + m.h + 0.01); if (m.t === 'pen') return !m.pts.some(([a, b]) => Math.hypot(a - px, b - py) < 0.025); const rx = m.w / 2, ry = m.h / 2, v = ((px - m.x - rx) / (rx || 1e-3)) ** 2 + ((py - m.y - ry) / (ry || 1e-3)) ** 2; return !(v > 0.55 && v < 1.6); }); const k = MK.masks.length; MK.masks = MK.masks.filter((m) => !(px >= m.x && px <= m.x + m.w && py >= m.y && py <= m.y + m.h)); if (MK.marks.length !== n || MK.masks.length !== k) { MK.sel = -1; draw(); } };
    cv.onpointerdown = (e) => { const [px, py] = pt(e); cv.setPointerCapture(e.pointerId); MK.pre = mkState(); MK.mode = MK.tool; if (MK.tool === 'pen') MK.cur = { t: 'pen', c: MK.color, pts: [[px, py]] }; else if (MK.tool === 'circle') { MK.cur = { t: 'circle', c: MK.color, x: px, y: py, w: 0, h: 0 }; MK.start = [px, py]; } else eraseAt(px, py); draw(); };
    cv.onpointermove = (e) => { if (!MK.mode) return; const [px, py] = pt(e); if (MK.mode === 'pen') { MK.cur.pts.push([+px.toFixed(4), +py.toFixed(4)]); draw(); } else if (MK.mode === 'circle') { const [sx, sy] = MK.start; Object.assign(MK.cur, { x: Math.min(sx, px), y: Math.min(sy, py), w: Math.abs(px - sx), h: Math.abs(py - sy) }); draw(); } else eraseAt(px, py); };
    cv.onpointerup = cv.onpointercancel = () => { if (!MK.mode) return; if (MK.cur && (MK.cur.t === 'pen' || MK.cur.w > 0.01 || MK.cur.h > 0.01)) MK.marks.push(MK.cur); MK.cur = null; MK.mode = null; mkCommit(MK.pre); MK.pre = null; renderMask(); };
    return;
  }
  cv.onpointerdown = (e) => { const [px, py] = pt(e); cv.setPointerCapture(e.pointerId); MK.pre = mkState(); const hit = MK.masks.findIndex((m) => px >= m.x && px <= m.x + m.w && py >= m.y && py <= m.y + m.h); if (hit >= 0) { MK.sel = hit; MK.mode = 'move'; MK.start = [px, py, { ...MK.masks[hit] }]; } else { MK.sel = -1; MK.mode = 'draw'; MK.start = [px, py]; } draw(); };
  cv.onpointermove = (e) => { if (!MK.mode) return; const [px, py] = pt(e); if (MK.mode === 'move') { const [sx, sy, o] = MK.start; const m = MK.masks[MK.sel]; m.x = Math.max(0, Math.min(1 - m.w, o.x + px - sx)); m.y = Math.max(0, Math.min(1 - m.h, o.y + py - sy)); draw(); } else { const [sx, sy] = MK.start; tmp = { x: Math.min(sx, px), y: Math.min(sy, py), w: Math.abs(px - sx), h: Math.abs(py - sy) }; draw(tmp); } };
  cv.onpointerup = cv.onpointercancel = () => { if (!MK.mode) return; if (MK.mode === 'draw' && tmp && tmp.w > 0.01 && tmp.h > 0.008) { MK.masks.push(tmp); MK.sel = MK.masks.length - 1; } MK.mode = null; tmp = null; mkCommit(MK.pre); MK.pre = null; renderMask(); };
}

function stampPanelHTML() {
  const lib = stampLib(); MK.lib = lib; const cur = MK.stampPick;
  const chip = (it, key) => `<button class="stbtn${cur && cur.key === key ? ' on' : ''}" data-stk="${key}">${stampChip(it)}</button>`;
  const recent = [...(MK.recent || []), ...(lib.recent || [])].filter((it, i, a) => a.findIndex((y) => y.k === it.k && y.s === it.s && y.c === it.c) === i).slice(0, 8);
  MK.recentShown = recent;
  const sm = MK.marks[MK.ssel]; const sel = sm?.t === 'stamp' ? sm : null;
  return `<div class="stpal">${recent.length ? `<div class="stcat">最近用過</div><div class="stchips">${recent.map((it, i) => chip(it, 'r' + i)).join('')}</div>` : ''}
   ${lib.groups.map((g, gi) => `<div class="stcat">${esc(g.g)}</div><div class="stchips">${g.items.map((it, ii) => chip(it, gi + ':' + ii)).join('')}</div>`).join('')}
   <button class="btn sm" id="stEdit" style="margin-top:8px">✎ 編修印章</button></div>
   ${sel ? `<div class="stprop"><div class="stcat">選到的印章</div>
    <div class="stchips">${STAMP_COLORS.map((c) => `<button class="mkcolor${sel.c === c ? ' on' : ''}" data-stc="${c}" style="background:${c};width:26px;height:26px" aria-label="顏色"></button>`).join('')}</div>
    <label class="f">大小<input type="range" id="stSize" min="20" max="300" value="100"></label>
    <label class="f">透明度<input type="range" id="stAlpha" min="10" max="100" value="${Math.round((sel.a ?? 1) * 100)}"></label>
    <div class="actions" style="margin:0"><button class="btn sm" id="stDup">複製一個</button><button class="btn sm danger" id="stDel">刪除這個章</button></div></div>` : ''}`;
}
function stampSaveRecent() {
  if (!MK?.recent?.length) return; const lib = stampLib();
  lib.recent = [...MK.recent, ...(lib.recent || [])].filter((it, i, a) => a.findIndex((y) => y.k === it.k && y.s === it.s && y.c === it.c) === i).slice(0, 8);
  Vault.put('settings', lib); MK.recent = [];
}
function wireStamps(cv, pt, W, H, draw) {
  const lib = MK.lib || stampLib();
  const pick = (key) => key[0] === 'r' ? MK.recentShown[+key.slice(1)] : (() => { const [gi, ii] = key.split(':').map(Number); return lib.groups[gi].items[ii]; })();
  ov.querySelectorAll('[data-stk]').forEach((b) => (b.onclick = () => { const key = b.dataset.stk; MK.stampPick = MK.stampPick?.key === key ? null : { key, ...pick(key) }; MK.ssel = -1; renderMask(); }));
  if ($('stEdit')) $('stEdit').onclick = () => openStampEditor(() => { MK.lib = null; MK.stampPick = null; renderMask(); });
  const sel = () => { const m = MK.marks[MK.ssel]; return m?.t === 'stamp' ? m : null; };
  ov.querySelectorAll('[data-stc]').forEach((b) => (b.onclick = () => { const m = sel(); if (!m) return; const pre = mkState(); m.c = b.dataset.stc; mkCommit(pre); renderMask(); }));
  if ($('stSize')) { let base = null, pre = null; $('stSize').oninput = (e) => { const m = sel(); if (!m) return; if (!base) { base = { w: m.w, h: m.h }; pre = mkState(); } const f = +e.target.value / 100; m.h = base.h * f; m.w = base.w * f; if (['text', 'uline', 'dot'].includes(m.k)) stampFit(m, W, H); draw(); }; $('stSize').onchange = () => { mkCommit(pre); base = null; renderMask(); }; }
  if ($('stAlpha')) { let pre = null; $('stAlpha').oninput = (e) => { const m = sel(); if (!m) return; pre = pre || mkState(); m.a = +e.target.value / 100; draw(); }; $('stAlpha').onchange = () => { mkCommit(pre); pre = null; }; }
  if ($('stDel')) $('stDel').onclick = () => { const pre = mkState(); MK.marks.splice(MK.ssel, 1); MK.ssel = -1; mkCommit(pre); renderMask(); };
  if ($('stDup')) $('stDup').onclick = () => { const m = sel(); if (!m) return; const pre = mkState(); MK.marks.push({ ...m, x: Math.min(1 - m.w, m.x + 0.02), y: Math.min(1 - m.h, m.y + 0.02) }); MK.ssel = MK.marks.length - 1; mkCommit(pre); renderMask(); };
  const hit = (px, py) => { for (let i = MK.marks.length - 1; i >= 0; i--) { const m = MK.marks[i]; if (m.t !== 'stamp') continue; const pd = 0.012; if (px >= m.x - pd && px <= m.x + m.w + pd && py >= m.y - pd && py <= m.y + m.h + pd) return i; } return -1; };
  let mode = null, start = null;
  cv.onpointerdown = (e) => {
    const [px, py] = pt(e); cv.setPointerCapture(e.pointerId); MK.pre = mkState();
    const s = sel(); const hr = 0.03;
    if (s && Math.abs(px - (s.x + s.w)) < hr && Math.abs(py - (s.y + s.h)) < hr) { mode = 'size'; start = { px, py, w: s.w, h: s.h }; return; }
    const i = hit(px, py);
    if (i >= 0) { MK.ssel = i; const m = MK.marks[i]; mode = 'move'; start = { px, py, x: m.x, y: m.y }; renderMaskSide(); draw(); return; }
    if (MK.stampPick) {
      const it = MK.stampPick; const k = it.k;
      const m = { t: 'stamp', k, s: it.s, c: it.c, a: it.a ?? stampAlpha(k), x: px, y: py, w: 0.3, h: 0.032 };
      if (k === 'hl') { m.w = 0.3; m.h = 0.028; } else if (k === 'brace') { m.w = 0.03; m.h = 0.14; } else if (k === 'line') { m.w = 0.2; m.h = 0.006; } else if (k === 'tag') { m.w = 0; m.h = 0.032; }
      stampFit(m, W, H); m.x = Math.max(0, Math.min(1 - m.w, px - (k === 'hl' || k === 'line' ? 0 : m.w / 2))); m.y = Math.max(0, Math.min(1 - m.h, py - m.h / 2));
      MK.marks.push(m); MK.ssel = MK.marks.length - 1; MK.recent = [{ k: it.k, s: it.s, c: it.c, a: it.a }, ...(MK.recent || [])].slice(0, 8);
      mode = 'move'; start = { px, py, x: m.x, y: m.y }; draw(); return;
    }
    MK.ssel = -1; mode = null; renderMaskSide(); draw();
  };
  cv.onpointermove = (e) => {
    if (!mode) return; const [px, py] = pt(e); const m = sel(); if (!m) return;
    if (mode === 'move') { m.x = Math.max(-m.w * 0.5, Math.min(1 - m.w * 0.5, start.x + px - start.px)); m.y = Math.max(-m.h * 0.5, Math.min(1 - m.h * 0.5, start.y + py - start.py)); }
    else { const nw = Math.max(0.01, start.w + px - start.px), nh = Math.max(0.004, start.h + py - start.py);
      if (['text', 'uline', 'dot'].includes(m.k)) { m.h = nh; stampFit(m, W, H); } else if (m.k === 'tag') { m.w = nw; m.h = nh; stampFit(m, W, H); } else { m.w = nw; m.h = nh; } }
    draw();
  };
  cv.onpointerup = cv.onpointercancel = () => { if (!mode) return; mode = null; mkCommit(MK.pre); MK.pre = null; renderMaskSide(); };
}
function renderMaskSide() { renderMask(); } // 側欄跟著選取更新
function openStampEditor(done) { // 編修印章：改字、換顏色、換樣式、刪除、新增、拖曳排序
  const lib = JSON.parse(JSON.stringify(stampLib())); let nid = Date.now();
  const v = document.createElement('div'); document.body.appendChild(v);
  const render = () => {
    v.innerHTML = `<div class="ov" style="z-index:30"><div class="ovhead"><h2>編修印章</h2><button class="btn" id="seReset">恢復預設</button><button class="btn" id="seX">取消</button><button class="btn pri" id="seOk">儲存</button></div>
    <div class="ovbody" style="flex-direction:column;max-width:860px;margin:0 auto;width:100%">
     <div class="note">按住 ⠿ 拖曳排順序（也可以拖到別的分類）。刪除要按兩次。</div>
     <div data-sec="st">${lib.groups.map((g, gi) => `<div class="ncgrp sec" data-gi="${gi}" style="margin-bottom:12px">
       <div class="ncg"><span class="ncdrag ncgdrag">⠿</span><input class="nctxt ncgname" data-seg="${gi}" value="${esc(g.g)}"><button class="btn sm ncdel" data-segdel="${gi}">刪除分類</button></div>
       <div class="ncbody" data-gi="${gi}">${g.items.map((it) => `<div class="ncrow serow" data-iid="${it.id}"><span class="ncdrag">⠿</span><span class="seprev">${stampChip(it)}</span>
         <select data-sek="${it.id}">${STAMP_KINDS.map(([k, l]) => `<option value="${k}"${it.k === k ? ' selected' : ''}>${l}</option>`).join('')}</select>
         <input class="nctxt" data-ses="${it.id}" value="${esc(it.s)}" placeholder="${['hl', 'brace', 'line'].includes(it.k) ? '不用寫字' : '印章文字'}"${['hl', 'brace', 'line'].includes(it.k) ? ' disabled' : ''}>
         <span class="secols">${STAMP_COLORS.map((c) => `<button class="mkcolor${it.c === c ? ' on' : ''}" data-sec2="${it.id}" data-c="${c}" style="background:${c};width:22px;height:22px;border-width:2px" aria-label="顏色"></button>`).join('')}</span>
         <button class="btn sm ncdel" data-sedel="${it.id}">✕</button></div>`).join('')}</div>
       <button class="btn sm ncadd" data-seadd="${gi}">＋ 新增印章</button></div>`).join('')}</div>
     <button class="btn" id="seAddG">＋ 新增分類</button></div></div>`;
    const find = (id) => { for (const g of lib.groups) { const it = g.items.find((x) => x.id === id); if (it) return it; } };
    v.querySelector('#seX').onclick = () => v.remove();
    v.querySelector('#seOk').onclick = () => { Vault.put('settings', lib); v.remove(); toast('印章已儲存'); done?.(); };
    v.querySelector('#seReset').onclick = (e) => { const b = e.currentTarget; if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = '確定恢復？'; return; } lib.groups = stampDefaultLib().groups; render(); };
    v.querySelector('#seAddG').onclick = () => { lib.groups.push({ g: '新分類', items: [] }); render(); };
    v.querySelectorAll('[data-seg]').forEach((t) => (t.oninput = () => (lib.groups[+t.dataset.seg].g = t.value)));
    v.querySelectorAll('[data-segdel]').forEach((b) => (b.onclick = () => { if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = '確定刪除整個分類？'; return; } lib.groups.splice(+b.dataset.segdel, 1); render(); }));
    v.querySelectorAll('[data-sek]').forEach((t) => (t.onchange = () => { const it = find(t.dataset.sek); it.k = t.value; it.a = stampAlpha(it.k); render(); }));
    v.querySelectorAll('[data-ses]').forEach((t) => (t.oninput = () => { const it = find(t.dataset.ses); it.s = t.value; t.closest('.serow').querySelector('.seprev').innerHTML = stampChip(it); }));
    v.querySelectorAll('[data-sec2]').forEach((b) => (b.onclick = () => { find(b.dataset.sec2).c = b.dataset.c; render(); }));
    v.querySelectorAll('[data-sedel]').forEach((b) => (b.onclick = () => { if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = '刪？'; return; } for (const g of lib.groups) g.items = g.items.filter((x) => x.id !== b.dataset.sedel); render(); }));
    v.querySelectorAll('[data-seadd]').forEach((b) => (b.onclick = () => { lib.groups[+b.dataset.seadd].items.push({ id: 'st' + (++nid), k: 'text', s: '新印章', c: '#185FA5', a: 1 }); render(); }));
    makeSortable(v, () => { const all = {}; lib.groups.forEach((g) => g.items.forEach((it) => (all[it.id] = it))); lib.groups = [...v.querySelectorAll('[data-sec="st"] > .ncgrp')].map((ge) => ({ ...lib.groups[+ge.dataset.gi], items: [...ge.querySelectorAll('.ncrow')].map((r) => all[r.dataset.iid]) })); render(); });
  };
  render();
}
function makeSortable(root, onDone) { // 按住 ⠿ 拖曳：項目可換分類，分類也可以拖
  root.querySelectorAll('.ncdrag').forEach((h) => (h.onpointerdown = (e) => {
    e.preventDefault(); const isG = h.classList.contains('ncgdrag'); const el = h.closest(isG ? '.ncgrp' : '.ncrow'); const home = el.closest('[data-sec]');
    el.classList.add('ncdragging');
    const mv = (ev) => {
      const under = document.elementFromPoint(ev.clientX, ev.clientY); if (!under) return;
      if (isG) { const t = under.closest('.ncgrp'); if (!t || t === el || t.parentElement !== el.parentElement) return; const r = t.getBoundingClientRect(); t.parentElement.insertBefore(el, ev.clientY > r.top + r.height / 2 ? t.nextSibling : t); return; }
      const t = under.closest('.ncrow'), body = under.closest('.ncbody');
      if (t && t !== el && t.closest('[data-sec]') === home) { const r = t.getBoundingClientRect(); t.parentElement.insertBefore(el, ev.clientY > r.top + r.height / 2 ? t.nextSibling : t); }
      else if (!t && body && body.closest('[data-sec]') === home && !body.contains(el)) body.appendChild(el);
    };
    const up = () => { window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up); el.classList.remove('ncdragging'); onDone(); };
    window.addEventListener('pointermove', mv); window.addEventListener('pointerup', up); window.addEventListener('pointercancel', up);
  }));
}

/* ---------- 選頁做成 PDF／列印 ---------- */
function openPrintPick(docs, name) {
  const imgs = (docs || []).map((d, i) => [d, i]).filter(([d]) => !isPdf(d)); if (!imgs.length) { toast('沒有可以合成的圖片'); return; }
  const pick = new Set(imgs.map(([, i]) => i)); let mask = false;
  const render = () => {
    ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>選要印的頁</h2><span class="sub">已選 ${pick.size} 頁</span><button class="btn" id="ppAll">${pick.size === imgs.length ? '全部不選' : '全選'}</button><button class="btn" id="ppX">取消</button><button class="btn pri" id="ppGo">做成 PDF（可列印）</button></div>
    <div class="ovbody" style="flex-direction:column"><div class="note">點頁面勾選或取消。印章、圈選、畫筆都會一起印出來。做好後會跳出分享選單，選「列印」就能印，也可以傳 LINE。</div>
     <label class="ncit" style="font-size:14px"><input type="checkbox" id="ppMask"${mask ? ' checked' : ''}> 遮罩也印上去（給客戶以外的人看時才需要）</label>
     <div class="pppages">${imgs.map(([d, i]) => `<button class="pppage${pick.has(i) ? ' on' : ''}" data-pp="${i}"><canvas data-ppc="${i}" width="220" height="300"></canvas><span>${pick.has(i) ? '✓ ' : ''}${esc(d.name)}</span></button>`).join('')}</div></div></div>`;
    ov.querySelectorAll('[data-ppc]').forEach((cv) => drawThumbTo(cv, docs[+cv.dataset.ppc], false).catch(() => {}));
    ov.querySelectorAll('[data-pp]').forEach((b) => (b.onclick = () => { const i = +b.dataset.pp; pick.has(i) ? pick.delete(i) : pick.add(i); render(); }));
    $('ppAll').onclick = () => { if (pick.size === imgs.length) pick.clear(); else imgs.forEach(([, i]) => pick.add(i)); render(); };
    $('ppMask').onchange = (e) => (mask = e.target.checked);
    $('ppX').onclick = () => { ov.innerHTML = ''; };
    $('ppGo').onclick = async () => { if (!pick.size) { toast('先勾要印的頁'); return; } const sel = imgs.filter(([, i]) => pick.has(i)).map(([d]) => d); ov.innerHTML = ''; await makePDF(sel, mask, name); };
  };
  render();
}

/* ================= 分享版 / PDF ================= */
async function renderDoc(d, mask) { // 回傳 canvas
  const im = await getImg(d.fileId); if (!im) throw new Error('圖片讀取失敗');
  const cv = document.createElement('canvas'); cv.width = im.width; cv.height = im.height; const x = cv.getContext('2d'); x.drawImage(im, 0, 0);
  if (mask) { x.fillStyle = '#111'; d.masks.forEach((m) => x.fillRect(m.x * cv.width, m.y * cv.height, m.w * cv.width, m.h * cv.height)); }
  drawMarks(x, d.marks, 0, 0, cv.width, cv.height);
  return cv;
}
const toBlob = (cv, type = 'image/jpeg') => new Promise((ok) => cv.toBlob((b) => ok(b), type, 0.85));
async function shareImg(u, name) { // 圖片分享：照原本格式，檔名用標題
  try { const b = await (await fetch(u)).blob(), ext = (b.type.split('/')[1] || 'png').replace('jpeg', 'jpg'); await shareOrSave([new File([b], String(name || '圖片').replace(/[\\/:*?"<>|]/g, '_') + '.' + ext, { type: b.type || 'image/png' })]); } catch (e) { toast('分享失敗，再試一次'); }
}
async function shareOrSave(files) { // 有分享功能就跳分享（可以直接傳 LINE），沒有就下載
  try { if (navigator.canShare && navigator.canShare({ files })) { await navigator.share({ files }); return; } } catch (e) { if (e.name === 'AbortError') return; }
  files.forEach((f) => { const a = document.createElement('a'); a.href = URL.createObjectURL(f); a.download = f.name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000); });
}
async function openShare(c, pdfName, only) {
  if (!c) return;
  const docs = (only || c.docs).filter((d) => !isPdf(d)); if (!docs.length) { toast('PDF 檔請在文件上按「看」再分享'); return; }
  let canvases; try { canvases = await Promise.all(docs.map((d) => renderDoc(d, true))); } catch (e) { toast('圖片讀取失敗，請確認網路'); return; }
  const unmasked = docs.filter((d) => !d.masks.length).length;
  const urls = canvases.map((cv) => cv.toDataURL('image/jpeg', 0.85));
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>分享版</h2><button class="btn" id="shPdf">分享 PDF</button><button class="btn" id="shAll">分享全部圖片</button><button class="btn pri" id="shClose">關閉</button></div>
  <div class="ovbody" style="flex-direction:column;align-items:center">${unmasked ? `<div class="note" style="color:var(--warn);background:var(--warn-soft)">有 ${unmasked} 張文件還沒有遮罩，傳出去前請先檢查。</div>` : ''}
  <div class="note">遮罩已經直接畫進這些圖片裡，按「分享」可以直接傳到 LINE。案件裡的原圖不受影響。</div>
  <div class="shareimgs">${urls.map((s) => `<img src="${s}" alt="遮罩後的文件">`).join('')}</div></div></div>`;
  $('shClose').onclick = () => (ov.innerHTML = '');
  $('shAll').onclick = async () => { const files = await Promise.all(canvases.map(async (cv, i) => new File([await toBlob(cv)], `分享版-${docs[i].name}-${i + 1}.jpg`, { type: 'image/jpeg' }))); shareOrSave(files); };
  $('shPdf').onclick = () => makePDF(docs, true, pdfName || '理賠參考-' + refTitle(c));
}
async function makePDF(docs, mask, name) {
  if (!window.jspdf) { toast('PDF 元件沒有載入，請重新整理'); return; }
  toast('正在產生 PDF…');
  const { jsPDF } = window.jspdf; let pdf = null;
  try {
    for (const d of docs.filter((x) => !isPdf(x))) {
      const cv = await renderDoc(d, mask); const o = cv.width > cv.height ? 'l' : 'p'; const pw = o === 'p' ? 210 : 297, ph = o === 'p' ? 297 : 210;
      if (!pdf) pdf = new jsPDF({ orientation: o, unit: 'mm', format: 'a4' }); else pdf.addPage('a4', o);
      const s = Math.min(pw / cv.width, ph / cv.height); const w = cv.width * s, h = cv.height * s;
      pdf.addImage(cv.toDataURL('image/jpeg', 0.85), 'JPEG', (pw - w) / 2, (ph - h) / 2, w, h);
    }
  } catch (e) { toast('圖片讀取失敗，請確認網路'); return; }
  if (!pdf) return;
  shareOrSave([new File([pdf.output('blob')], name.replace(/[\\/:*?"<>|]/g, '_') + '.pdf', { type: 'application/pdf' })]);
}

/* ================= 登入／密碼 ================= */
const gate = $('gate');
function showGate(html) { app.hidden = true; gate.hidden = false; gate.innerHTML = `<div class="gate-card"><h1><i></i>工作手冊</h1>${html}</div>`; }
function gateLoading(msg) { showGate(`<p>${esc(msg)}</p>`); }
/* ================= 自動備份（每天一份 data.enc，保留 30 天） ================= */
const KEEP_DAYS = 30;
const Backup = {
  async daily() {
    const raw = Vault.raw; Vault.raw = null; if (!raw) return; // 只用剛從雲端讀到的版本（離線開啟就不備份）
    try {
      const name = 'backup/' + localDay() + '.enc';
      if (await Drive.getMeta(name)) return;
      await Drive.upload(name, raw.bytes);
      await this.prune();
    } catch (e) { console.warn('備份失敗', e); }
  },
  async list() { return (await Drive.list('backup')).filter((n) => /^\d{4}-\d{2}-\d{2}.*\.enc$/.test(n)).sort().reverse(); },
  async prune() {
    const all = await this.list(), daily = all.filter((n) => /^\d{4}-\d{2}-\d{2}\.enc$/.test(n)), before = all.filter((n) => !/^\d{4}-\d{2}-\d{2}\.enc$/.test(n));
    for (const n of [...daily.slice(KEEP_DAYS), ...before.slice(5)]) await Drive.remove('backup/' + n).catch(() => { });
  },
  async read(name) {
    const r = await Drive.download('backup/' + name); if (!r) throw new Error('找不到這份備份');
    const env = JSON.parse(dec.decode(r.bytes));
    if (env.salt !== b64(Vault.salt)) throw new Error('這份備份用的是不同的密碼，無法直接還原');
    return JSON.parse(dec.decode(await unseal(Vault.key, unb64(env.data))));
  },
  async restore(name) {
    const old = { ...emptyDb(), ...(await this.read(name)) };
    // 還原前先把現在的資料另存一份，還原錯了也能再回來
    const t = new Date(), hm = String(t.getHours()).padStart(2, '0') + String(t.getMinutes()).padStart(2, '0');
    await Drive.upload(`backup/${localDay()}-還原前-${hm}.enc`, await Vault.envelope());
    const now = t.toISOString(), db = emptyDb();
    COLLS.forEach((c) => {
      const cur = Vault.db[c] || {}, o = old[c] || {};
      Object.keys(cur).forEach((id) => { if (!o[id]) db[c][id] = { id, deleted: true, updatedAt: now }; });
      Object.entries(o).forEach(([id, r]) => { db[c][id] = { ...r, updatedAt: now }; });
    });
    Vault.db = db; Vault.markDirty(); await Vault.save(true);
    await this.prune();
  },
};
const bkLabel = (n) => { const m = n.match(/^(\d{4})-(\d{2})-(\d{2})(?:-還原前-(\d{2})(\d{2}))?\.enc$/); if (!m) return n; const day = `${m[1]}/${m[2]}/${m[3]}`; return m[4] ? `${day} ${m[4]}:${m[5]} 還原前的資料` : day + (n.startsWith(localDay()) ? '（今天開啟時）' : ''); };
async function openBackups() {
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>備份與還原</h2><button class="btn pri" id="bkX">關閉</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:600px;margin:0 auto;width:100%">
   <div class="note">每天第一次打開 App，會把前一次的資料另存一份到 OneDrive，保留最近 ${KEEP_DAYS} 天。只備份文字資料（案件、客戶、進度、備註…），照片本來就不會被改動，刪掉的照片在「最近刪除」放 30 天。</div>
   <div class="warnbox">還原會把<b>全部資料</b>變回那一天的樣子，之後新增或修改的會不見。所以還原前會自動把現在的資料再存一份，還原錯了可以再還原回來。</div>
   <div class="list" id="bkList" style="padding:0"><div class="sub">讀取中…</div></div></div></div>`;
  $('bkX').onclick = () => (ov.innerHTML = '');
  let names; try { names = await Backup.list(); } catch (e) { $('bkList').innerHTML = '<div class="sub">連不上 OneDrive，請確認網路。</div>'; return; }
  if (!$('bkList')) return;
  $('bkList').innerHTML = names.length ? names.map((n) => `<div class="linkrow"><span class="item" style="cursor:default"><span class="t">${esc(bkLabel(n))}</span></span><button class="btn" data-bk="${esc(n)}">還原到這份</button></div>`).join('') : '<div class="sub">還沒有備份。明天第一次打開 App 時會自動建立第一份。</div>';
  $('bkList').querySelectorAll('[data-bk]').forEach((b) => (b.onclick = async () => {
    if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = '確定？再按一次'; b.classList.add('danger'); setTimeout(() => { if (b.isConnected) { delete b.dataset.sure; b.textContent = '還原到這份'; b.classList.remove('danger'); } }, 4000); return; }
    b.disabled = true; b.textContent = '還原中…';
    try { await Backup.restore(b.dataset.bk); ov.innerHTML = ''; S.sel = null; S.csel = null; S.showDetail = false; App.render(); toast('已還原。還原前的資料也另存了一份'); }
    catch (e) { b.disabled = false; b.textContent = '還原到這份'; toast('還原失敗：' + (e.message || e)); }
  }));
}
function openTrash() {
  const draw = () => {
    const list = Files.trashed().filter((f) => f.trashCtx);
    const where = (x) => { const r = Vault.get(x.coll, x.recId); return r ? (x.coll === 'clients' ? '客戶 ' + (r.name || '') : '案件 ' + [r.client, r.title].filter(Boolean).join(' · ')) : '（原本的案件／客戶已刪除）'; };
    const left = (f) => Math.max(0, 30 - Math.floor((Date.now() - new Date(f.trashedAt)) / 864e5));
    $('trList').innerHTML = list.length ? `<div class="docs">${list.map((f) => `<div class="doc">${f.trashCtx.doc.type === 'pdf' ? `<div class="pdftile">PDF<small>${esc(f.trashCtx.doc.name)}</small></div>` : `<img data-trimg="${f.id}" alt="">`}<div class="bar" style="flex-direction:column;align-items:stretch;gap:2px"><b style="font-weight:500;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(f.trashCtx.doc.name)}</b><span class="sub" style="font-size:11px">${esc(where(f.trashCtx))}</span><span class="sub" style="font-size:11px">還有 ${left(f)} 天</span><button class="btn" data-trback="${f.id}" style="padding:3px 8px;font-size:12px;margin-top:4px">放回去</button></div></div>`).join('')}</div>` : '<div class="sub">沒有最近刪除的文件。</div>';
    $('trList').querySelectorAll('[data-trimg]').forEach((im) => Files.url(im.dataset.trimg).then((u) => { if (u) im.src = u; }));
    $('trList').querySelectorAll('[data-trback]').forEach((b) => (b.onclick = () => { if (Files.restore(b.dataset.trback)) { toast('已放回原本的地方'); draw(); App.render(); } else toast('原本的案件或客戶已經刪除，放不回去'); }));
  };
  ov.innerHTML = `<div class="ov"><div class="ovhead"><h2>最近刪除</h2><button class="btn pri" id="trX">關閉</button></div>
  <div class="ovbody" style="flex-direction:column;max-width:900px;margin:0 auto;width:100%"><div class="note">刪掉的文件會在這裡放 30 天，之後才真的刪除。按「放回去」會回到原本的案件或客戶。</div><div id="trList"></div></div></div>`;
  $('trX').onclick = () => (ov.innerHTML = '');
  draw();
}

async function boot() {
  ovWatch(); kbFit();
  gateLoading('載入中…');
  if (!CFG.CLIENT_ID && !MOCK) { showGate(`<p>還差一步：把 Azure「Work」應用程式的用戶端識別碼填進 <b>crm/config.js</b>。</p><p>想先試用，可以開測試模式，資料只會存在這台裝置。</p><a class="btn" href="?test">先用測試模式</a>`); return; }
  try { await Drive.init(); } catch (e) { console.warn(e); showGate(`<p>登入元件載入失敗，請重新整理。</p><div class="err">${esc(e.message || e)}</div>`); return; }
  if (!Drive.account) {
    showGate(`<p>用你的 Microsoft 帳號登入。資料會加密存在你自己的 OneDrive，只有你看得到。</p><button class="btn pri" id="gSign">用 Microsoft 帳號登入</button>`);
    $('gSign').onclick = () => Drive.signIn(); return;
  }
  gateLoading('正在連線 OneDrive…');
  let exists = false, offline = false;
  try { exists = !!(await Drive.getMeta('data.enc')); } catch (e) { offline = true; exists = !!(await Cache.get('data')); }
  if (!exists && offline) { showGate(`<p>連不上 OneDrive，請確認網路後再試一次。</p><button class="btn pri" id="gRetry">重試</button>`); $('gRetry').onclick = boot; return; }
  if (exists) { // 這台裝置記住過鑰匙：直接進去，不用再打密碼
    const saved = await Cache.get('remember');
    if (saved && saved.key) { try { gateLoading('解鎖中…'); const r = await Vault.load('', saved); if (r === 'ok') { enter(); return; } } catch (e) { if (e.badPassword) await Cache.del('remember'); } }
  }
  exists ? askUnlock() : askCreate();
}
// 記住這台裝置：存的是不能匯出的加密鑰匙（不是密碼），只放在這台裝置；OneDrive 上的資料照樣加密
async function rememberKey() { if (Vault.key && Vault.salt) await Cache.set('remember', { key: Vault.key, salt: b64(Vault.salt) }); }
function askCreate() {
  showGate(`<p>第一次使用，請設定一組密碼。所有資料（包含照片）都會用這組密碼加密後才存到 OneDrive。</p>
  <div class="warnbox">忘記密碼，資料就救不回來。請把它記在安全的地方。</div>
  <label class="f">密碼（至少 6 個字）<input type="password" id="gP1" autocomplete="new-password"></label>
  <label class="f">再輸入一次<input type="password" id="gP2" autocomplete="new-password"></label>
  <div class="err" id="gErr"></div><button class="btn pri" id="gGo">建立</button>
  <p style="font-size:12px">登入帳號：${esc(Drive.account.username)}</p>`);
  $('gGo').onclick = async () => {
    const a = $('gP1').value, b = $('gP2').value;
    if (a.length < 6) { $('gErr').textContent = '密碼至少要 6 個字'; return; }
    if (a !== b) { $('gErr').textContent = '兩次輸入的密碼不一樣'; return; }
    $('gGo').disabled = true; $('gErr').textContent = '';
    try { await Vault.create(a); await rememberKey(); enter(); } catch (e) { $('gGo').disabled = false; $('gErr').textContent = '建立失敗：' + (e.message || e); }
  };
}
function askUnlock() {
  showGate(`<p>輸入密碼解鎖。這台裝置會記住，之後打開就不用再輸入；按左下「鎖定」才會再問。</p>
  <label class="f">密碼<input type="password" id="gP" autocomplete="current-password"></label>
  <div class="err" id="gErr"></div><button class="btn pri" id="gGo">解鎖</button>
  <p style="font-size:12px">登入帳號：${esc(Drive.account.username)}　<button class="btn" id="gOut" style="padding:2px 8px;font-size:12px">換帳號</button></p>`);
  const go = async () => {
    $('gGo').disabled = true; $('gErr').textContent = '';
    try { const r = await Vault.load($('gP').value); if (r === 'new') { askCreate(); return; } await rememberKey(); enter(); }
    catch (e) { $('gGo').disabled = false; $('gErr').textContent = e.badPassword ? '密碼不正確' : '讀取失敗：' + (e.message || e); }
  };
  $('gGo').onclick = go; $('gP').onkeydown = (e) => { if (e.key === 'Enter') go(); };
  $('gOut').onclick = () => Drive.signOut();
  setTimeout(() => $('gP')?.focus(), 50);
}
let lastAct = Date.now();
if (MOCK) window.__crm = { get Vault() { return Vault; }, migrateLine: () => migrateLine(), migrateMarketing: () => migrateMarketing(), App }; // 只有測試模式才開，方便測試
function migrateLine() { // 一次性：「產險」大類拿掉，裡面的東西改成「產險」屬性
  if (Vault.get('settings', 'migr-line')) return;
  syncCats(); syncRefLists();
  const g = GROUPS.find((x) => x.name === '產險'), pcats = [...new Set([...(g ? g.cats : []), ...(CATS.includes('產險') ? ['產險'] : [])])];
  if (pcats.length) {
    const fb = CATS.includes('其他') && !pcats.includes('其他') ? '其他' : '';
    const kinds = pcats.filter((k) => k !== '產險');
    cases().forEach((c) => { if (!pcats.includes(c.cat)) return; const k = c.cat; c.line = '產險'; c.cat = fb || (GROUPS.find((x) => x !== g && x.cats.length)?.cats[0] || '其他'); if (k !== '產險' && !(c.items || []).includes(k)) c.items = [...(c.items || []), k]; saveCase(c); });
    notes().forEach((n) => { if ((n.kind !== 'sop' && n.kind !== 'tpl') || !pcats.includes(catOf(n))) return; const k = catOf(n); n.line = '產險'; n.cat = fb; if (n.kind === 'sop') n.v2 = true; if (k !== '產險') n.pkinds = [...new Set([...(n.pkinds || []), k])]; Vault.put('notes', n); });
    Vault.put('settings', { id: 'items-產險', list: [...new Set([...ITEMS.產險, ...kinds])] });
    Vault.put('settings', { id: 'tag-pkinds', list: [...new Set([...tagList('pkinds'), ...kinds])] });
    const groups = GROUPS.filter((x) => x !== g).map((x) => ({ name: x.name, cats: x.cats.filter((k) => !pcats.includes(k)) }));
    Vault.put('settings', { id: 'catgroups', list: groups }); Vault.put('settings', { id: 'cats', list: groups.flatMap((x) => x.cats) });
  }
  Vault.put('settings', { id: 'migr-line', done: true }); syncCats(); syncRefLists();
}
function migrateMarketing() { // 一次性：「整合行銷」大類拿掉，改成跟壽險、產險同一層
  if (Vault.get('settings', 'migr-mk')) return;
  syncCats(); syncRefLists();
  const g = GROUPS.find((x) => x.name === '整合行銷'), mcats = [...new Set([...(g ? g.cats : []), ...CATS.filter((k) => MK_WORDS.includes(k))])];
  if (mcats.length) {
    const fb = CATS.includes('其他') && !mcats.includes('其他') ? '其他' : '';
    cases().forEach((c) => { if (!mcats.includes(c.cat)) return; const k = c.cat; c.line = '整合行銷'; c.cat = fb || '其他'; if (!(c.items || []).includes(k)) c.items = [...(c.items || []), k]; saveCase(c); });
    notes().forEach((n) => { if ((n.kind !== 'sop' && n.kind !== 'tpl') || !mcats.includes(catOf(n))) return; const k = catOf(n); n.line = '整合行銷'; n.cat = fb; if (n.kind === 'sop') n.v2 = true; n.mkinds = [...new Set([...(n.mkinds || []), k])]; Vault.put('notes', n); });
    Vault.put('settings', { id: 'items-整合行銷', list: [...new Set([...ITEMS.整合行銷, ...mcats])] });
    Vault.put('settings', { id: 'tag-mkinds', list: [...new Set([...tagList('mkinds'), ...mcats])] });
    const groups = GROUPS.filter((x) => x !== g).map((x) => ({ name: x.name, cats: x.cats.filter((k) => !mcats.includes(k)) }));
    Vault.put('settings', { id: 'catgroups', list: groups }); Vault.put('settings', { id: 'cats', list: groups.flatMap((x) => x.cats) });
  }
  Vault.put('settings', { id: 'migr-mk', done: true }); syncCats(); syncRefLists();
}
function enter() {
  gate.hidden = true; app.hidden = false;
  syncCats(); syncRefLists(); migrateLine(); migrateMarketing();
  cases().filter((c) => c.client && !c.clientId).forEach((c) => { linkClient(c); saveCase(c); }); // 舊案件補連客戶
  cases().filter((c) => !c.date || c.docs.some((d) => !d.date)).forEach((c) => { c.date = caseDate(c); c.docs.forEach((d) => { if (!d.date) d.date = c.date; }); saveCase(c); }); // 舊資料補日期
  const first = cases().slice().sort((a, b) => (b.updatedAt || '').localeCompare(a.updatedAt || ''))[0];
  S.sel = first?.id || null; S.refSel = cases().find((c) => c.isRef)?.id || null; S.showDetail = false;
  lastAct = Date.now(); App.render(); Files.retryUploads();
  Backup.daily().then(() => Files.purge());
}
async function lock(auto) {
  if (auto && (await Cache.get('remember'))) return; // 記住這台裝置時，閒置不自動鎖
  if (Vault.dirty) await Vault.save();
  await Cache.del('remember'); // 手動按「鎖定」＝這台裝置忘記鑰匙，下次要打密碼
  S.showIds = false; S.showHealth = false; Vault.lock(); Files.clear(); imgCache.clear(); ov.innerHTML = ''; app.innerHTML = '';
  askUnlock();
}
['pointerdown', 'keydown'].forEach((t) => document.addEventListener(t, () => (lastAct = Date.now()), true));
setInterval(() => { if (Vault.key && Date.now() - lastAct > (CFG.AUTO_LOCK_MINUTES || 30) * 60000) lock(true); }, 30000);
setInterval(() => { if (Vault.key && document.visibilityState === 'visible' && !Vault.dirty && !Vault.saving && !MOCK) Vault.pull(); }, 45000); // 兩台同時開著：每 45 秒讀回另一台的更新
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && Vault.key) { if (Date.now() - lastAct > (CFG.AUTO_LOCK_MINUTES || 30) * 60000) { lastAct = Date.now(); lock(true); Vault.pull(); } else Vault.pull(); } else if (Vault.dirty) Vault.save(); });
window.addEventListener('online', () => { if (Vault.key) { Vault.save(); Files.retryUploads(); } });
window.addEventListener('beforeunload', (e) => { if (Vault.dirty) { Vault.save(); e.preventDefault(); e.returnValue = ''; } });

/* ================= 好打的日期欄位 =================
 * 原生日期欄位打一位數就跳格，改成一般文字欄位：
 * 8/21、0821（今年）、115/8/21、1150821（民國）、2026/8/21、20260821 都可以，離開欄位時自動整理成 2026-08-21。 */
function parseDay(raw, fallbackYear) {
  let t = String(raw || '').trim().replace(/[\uFF10-\uFF19]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).replace(/\s+/g, '');
  if (!t) return '';
  t = t.replace(/[年月.\-]/g, '/').replace(/日$/, '').replace(/^民國/, '');
  let y, m, d; const now = new Date(), Y = fallbackYear || now.getFullYear();
  if (/^\d+$/.test(t)) {
    if (t.length === 8) [y, m, d] = [t.slice(0, 4), t.slice(4, 6), t.slice(6)];
    else if (t.length === 7) [y, m, d] = [t.slice(0, 3), t.slice(3, 5), t.slice(5)];
    else if (t.length === 6) [y, m, d] = [t.slice(0, 2), t.slice(2, 4), t.slice(4)];
    else if (t.length === 4) [y, m, d] = [Y, t.slice(0, 2), t.slice(2)];
    else if (t.length === 3) [y, m, d] = [Y, t.slice(0, 1), t.slice(1)];
    else return null;
  } else {
    const p = t.split('/').filter(Boolean);
    if (p.length === 3) [y, m, d] = p; else if (p.length === 2) [y, m, d] = [Y, ...p]; else return null;
  }
  y = +y; m = +m; d = +d;
  if (y < 1911) y += 1911;
  const dt = new Date(y, m - 1, d);
  if (!(m >= 1 && m <= 12 && d >= 1 && d <= 31) || dt.getMonth() !== m - 1 || y < 1900 || y > 2200) return null;
  return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}
function upgradeDate(el) {
  if (el.dataset.dt) return; el.dataset.dt = '1';
  el.type = 'text'; el.setAttribute('inputmode', 'decimal'); el.setAttribute('autocomplete', 'off');
  if (!el.placeholder) el.placeholder = '例：8/21、115/8/21';
  el.classList.add('dtin');
  const wrap = document.createElement('span'); wrap.className = 'dtwrap'; el.parentNode.insertBefore(wrap, el); wrap.appendChild(el);
  const btn = document.createElement('button'); btn.type = 'button'; btn.className = 'dtpick'; btn.setAttribute('aria-label', '選日期'); btn.textContent = '📅'; wrap.appendChild(btn);
  btn.addEventListener('click', (e) => {
    e.preventDefault(); e.stopPropagation();
    const h = document.createElement('input'); h.type = 'date'; h.className = 'dthidden'; h.value = parseDay(el.value) || localDay();
    wrap.appendChild(h);
    h.addEventListener('change', () => { el.value = h.value; h.remove(); el.dispatchEvent(new Event('change', { bubbles: true })); });
    h.addEventListener('blur', () => setTimeout(() => h.remove(), 300));
    try { h.showPicker(); } catch (err) { h.focus(); h.click(); }
  });
}
new MutationObserver((ms) => { for (const m of ms) for (const n of m.addedNodes) { if (n.nodeType !== 1) continue; if (n.matches?.('input[type=date]')) upgradeDate(n); n.querySelectorAll?.('input[type=date]').forEach(upgradeDate); } }).observe(document.body, { childList: true, subtree: true });
document.addEventListener('focusin', (e) => { if (e.target.classList?.contains('dtin')) e.target.dataset.prev = e.target.value; }, true);
document.addEventListener('change', (e) => { // 先整理日期，再交給原本的處理
  const el = e.target; if (!el.classList?.contains('dtin')) return;
  const v = parseDay(el.value);
  if (v === null) { toast('看不懂這個日期，可以打 8/21、115/8/21 或 2026/8/21'); el.value = el.dataset.prev || ''; e.stopImmediatePropagation(); return; }
  el.value = v; el.dataset.prev = v;
}, true);
document.addEventListener('keydown', (e) => { if (e.key === 'Enter' && e.target.classList?.contains('dtin')) { e.preventDefault(); e.target.blur(); } }, true);

/* 有新版本時提示更新（不會自動重新整理，以免打到一半的字不見） */
if ('serviceWorker' in navigator) {
  const hadController = !!navigator.serviceWorker.controller;
  navigator.serviceWorker.register('sw.js').then((reg) => {
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') reg.update().catch(() => { }); });
  }).catch(() => { });
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (!hadController || document.querySelector('.updbar')) return;
    const bar = document.createElement('button'); bar.className = 'updbar'; bar.textContent = '有新版本，點這裡更新';
    bar.onclick = async () => { bar.textContent = '更新中…'; try { if (Vault.dirty) await Vault.save(); } catch (e) { } location.reload(); };
    document.body.appendChild(bar);
  });
}
boot();
})();
