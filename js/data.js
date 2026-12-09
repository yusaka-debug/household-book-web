// データの保存（端末の localStorage）とモデル。スプレッドシート同期は sync.js
// 固定費・支出・収入などを1件ずつのレコードで持ち、削除は deleted=true の墓標で残す（同期のため）
//
// レコード: { id, type, date, title, amount, extra, updatedAt, deleted }
//   fixed   固定費の項目   title=名前 amount=金額 extra={ months(何か月分の金額か), group, vehicle(乗り物名・乗り物の費用なら), note, order }
//   cat     変動費の分類   title=名前 extra={ order, budget }
//   spend   支出           date=日付 amount=金額 extra={ cat, note, source }
//   income  収入(手取り)   date=その月の1日 amount=手取り extra={ kind:'給与'|'賞与'|'その他', note, source:'manual'|'excel'|'annual' }
//   saving  貯金の残高     date=その月の1日 amount=残高 extra={ note }
//   vehicle 乗り物         title=名前 extra={ include, payer:'self'|'other', use:'plan'|'actual', actualMonthly, loanMonthly, loanBalance, loanEnd, source, importedAt, order }
//   settings 設定          id='settings' extra={ startSavings, startYm, avgMonths }

export const APP_VERSION = '1.2.0';

const KEY = 'kkb.v1';
const SYNC_KEY = 'kkb.sync';
const LINKS_KEY = 'kkb.links';   // 年収計算表・のりもの維持費の同期先（この端末だけに保存。家計簿の同期では送らない）

export const state = {
  records: [],
  sync: { url: '', token: '', lastPush: 0, lastSyncAt: 0, status: 'off', error: '' },
  links: { annual: { url: '', token: '', lastAt: 0 }, norimono: { url: '', token: '', lastAt: 0 } },
};

/** Windows版（WebView2）の中で動いているか */
export const host = window.chrome?.webview || null;

export function uid() {
  if (crypto.randomUUID) return crypto.randomUUID();
  return 'r' + Date.now().toString(36) + Math.random().toString(36).slice(2, 10);
}

export function load() {
  try {
    const raw = localStorage.getItem(KEY);
    state.records = raw ? (JSON.parse(raw).records || []) : [];
  } catch (e) { console.error(e); }
  // Windows版: exe の横のファイルの方が新しければ（別の PC で使った・端末の保存が空など）そちらを使う
  const newest = list => list.reduce((a, r) => Math.max(a, Number(r.updatedAt) || 0), 0);
  const fromHost = window.__hostData?.app === 'household-book' && Array.isArray(window.__hostData.records) ? window.__hostData.records : null;
  if (fromHost && (!state.records.length || newest(fromHost) > newest(state.records))) {
    state.records = fromHost;
    try { localStorage.setItem(KEY, JSON.stringify({ records: state.records })); } catch {}
  }
  try {
    const s = localStorage.getItem(SYNC_KEY);
    if (s) Object.assign(state.sync, JSON.parse(s));
  } catch (e) { console.error(e); }
  try {
    const l = localStorage.getItem(LINKS_KEY);
    if (l) { const v = JSON.parse(l); Object.assign(state.links.annual, v.annual || {}); Object.assign(state.links.norimono, v.norimono || {}); }
  } catch (e) { console.error(e); }
  ensureDefaults();
  migrate();
}

let hostTimer = null;
export function save() {
  try { localStorage.setItem(KEY, JSON.stringify({ records: state.records })); }
  catch (e) { alert('端末に保存できませんでした（空き容量を確認してください）: ' + e.message); }
  // Windows版: exe の横の kakeibo_data.json にも書く（少しまとめてから）
  if (host) {
    clearTimeout(hostTimer);
    hostTimer = setTimeout(() => host.postMessage({ type: 'save', json: exportBackup() }), 400);
  }
}
export function saveSync() {
  const { url, token, lastPush, lastSyncAt, checkedUrl } = state.sync;
  try { localStorage.setItem(SYNC_KEY, JSON.stringify({ url, token, lastPush, lastSyncAt, checkedUrl })); } catch {}
}
export function saveLinks() {
  try { localStorage.setItem(LINKS_KEY, JSON.stringify(state.links)); } catch {}
}

// ---------- レコード操作 ----------
export const live = type => state.records.filter(r => r.type === type && !r.deleted);
export const byId = id => state.records.find(r => r.id === id);

export function put(rec, store = true) {
  const r = { id: rec.id || uid(), type: rec.type, date: rec.date || '', title: rec.title || '', amount: Math.round(Number(rec.amount) || 0), extra: rec.extra || {}, updatedAt: Date.now(), deleted: false };
  const i = state.records.findIndex(x => x.id === r.id);
  if (i >= 0) state.records[i] = r; else state.records.push(r);
  if (store) save();
  return r;
}
export function remove(ids, store = true) {
  const now = Date.now();
  for (const id of [].concat(ids)) {
    const r = byId(id);
    if (r && !r.deleted) { r.deleted = true; r.updatedAt = now; }
  }
  if (store) save();
}

// ---------- 初期値 ----------
export const DEFAULT_CATS = ['食費', '日用品', '電気代', 'ガス代', '水道代', '交際費', '趣味・娯楽', 'ガソリン代', '高速代', '医療費', 'その他'];
export const FIXED_GROUPS = ['住まい', '通信', '保険', 'サブスク', '貯蓄・投資', 'その他'];

function ensureDefaults() {
  if (!byId('settings')) {
    const now = new Date();
    state.records.push({ id: 'settings', type: 'settings', date: '', title: '設定', amount: 0, extra: { startSavings: 0, startYm: '', avgMonths: 12 }, updatedAt: 0, deleted: false });
    void now;
  }
  if (!state.records.some(r => r.type === 'cat')) {
    DEFAULT_CATS.forEach((name, i) => state.records.push({ id: 'cat-' + name, type: 'cat', date: '', title: name, amount: 0, extra: { order: i }, updatedAt: 0, deleted: false }));
  }
}
// v1.0.0 で Excel から取り込んだ貯金の記録は月だけ（日付は1日にしている）
function migrate() {
  for (const r of state.records) {
    if (r.type === 'saving' && String(r.id).startsWith('sav-') && r.extra?.note === 'Excel から' && !r.extra.monthOnly) r.extra.monthOnly = true;
  }
}
export const settings = () => byId('settings')?.extra || {};
export function setSettings(patch) {
  const s = byId('settings');
  put({ ...s, extra: { ...s.extra, ...patch } });
}

export const cats = () => live('cat').sort((a, b) => (a.extra.order ?? 99) - (b.extra.order ?? 99));
export const vehicles = () => live('vehicle').sort((a, b) => (a.extra.order ?? 99) - (b.extra.order ?? 99));
export function ensureCat(name) {
  if (!name || cats().some(c => c.title === name)) return;
  put({ id: 'cat-' + name, type: 'cat', title: name, extra: { order: cats().length } }, false);
}
export function ensureVehicle(name, patch = {}) {
  let v = vehicles().find(x => x.title === name);
  if (!v) v = put({ id: 'veh-' + name, type: 'vehicle', title: name, extra: { include: true, payer: 'self', use: 'plan', order: vehicles().length, ...patch } }, false);
  return v;
}

// ---------- バックアップ ----------
export const exportBackup = () => JSON.stringify({ app: 'household-book', version: APP_VERSION, exportedAt: new Date().toISOString(), records: state.records }, null, 1);
export function importBackup(obj) {
  if (obj?.app !== 'household-book' || !Array.isArray(obj.records)) throw new Error('家計簿のバックアップではありません');
  const now = Date.now();
  for (const r of state.records) if (!r.deleted) { r.deleted = true; r.updatedAt = now; }
  for (const r of obj.records) {
    const rec = { ...r, updatedAt: now };
    const i = state.records.findIndex(x => x.id === rec.id);
    if (i >= 0) state.records[i] = rec; else state.records.push(rec);
  }
  ensureDefaults();
  save();
}
