// ほかのアプリからの取り込み
//  - 年収計算表: 給与明細の手取りを月ごとの収入にする（Windows版の income_data.json / Web版のバックアップ / 同期先のスプレッドシート）
//  - のりもの維持費: 乗り物ごとの直近の維持費の月平均とローンの返済額（バックアップ JSON / 同期先のスプレッドシート）
// ここの関数は保存しない。保存は import.js
import { loanStatus } from './loan.js';
import { addMonths, thisYm } from './calc.js';

const n = v => Number(v) || 0;
const pad = x => String(x).padStart(2, '0');
const today = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };

// ---------- 同期先から読むだけ（送るものは無い） ----------
export async function pullRecords(link, expectApp) {
  if (!link?.url || !link?.token) throw new Error('同期先の URL と合言葉を入れてください');
  let data;
  try {
    const res = await fetch(link.url, {
      method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ token: link.token, action: 'sync', changes: [] }), redirect: 'follow',
    });
    data = JSON.parse(await res.text());
  } catch (e) {
    throw new Error(e.message === 'Failed to fetch' || e.message === 'Load failed' ? 'オフラインか、URLに接続できません' : 'サーバーの応答を読めません（URLを確認）');
  }
  if (!data.ok) throw new Error(data.error === 'unauthorized' ? '合言葉が一致しません' : (data.error || '読み込みに失敗しました'));
  if (expectApp && data.app && data.app !== expectApp) throw new Error(`別のアプリの同期先です（${data.app}）`);
  return (data.records || []).map(r => {
    let extra = r.extra;
    if (typeof extra === 'string') { try { extra = extra ? JSON.parse(extra) : {}; } catch { extra = {}; } }
    return { ...r, extra: extra || {}, deleted: r.deleted === true || r.deleted === 'TRUE' || r.deleted === 'true' };
  });
}

// ---------- 年収計算表 ----------
const SLIP_DEDUCTIONS = ['health', 'care', 'childSupport', 'pension', 'employment', 'incomeTax', 'residentTax', 'otherDeduction'];
/** 手取り = 支給合計 − 立替経費 − 控除（年収計算表の「手取り」と同じ） */
const takeHome = s => n(s.payTotal) - n(s.expense) - SLIP_DEDUCTIONS.reduce((a, k) => a + n(s[k]), 0);

/** どの形式の年収計算表データか。月ごとの手取り [{ ym, kind, amount, count }] にする */
export function annualIncomes(obj) {
  let slips = [];
  if (Array.isArray(obj?.Slips)) {
    // Windows版 income_data.json（項目名が大文字始まり）
    slips = obj.Slips.map(s => ({
      date: String(s.PayDate || '').slice(0, 10), kind: s.Kind === '賞与' || s.Kind === 1 ? '賞与' : '給与',
      payTotal: s.PayTotal, expense: s.Expense, health: s.Health, care: s.Care, childSupport: s.ChildSupport, pension: s.Pension,
      employment: s.Employment, incomeTax: s.IncomeTax, residentTax: s.ResidentTax, otherDeduction: s.OtherDeduction,
    }));
  } else if (Array.isArray(obj?.records)) {
    // Web版のバックアップ・同期先のレコード（type=slip、金額は extra）
    slips = obj.records.filter(r => r.type === 'slip' && !r.deleted).map(r => ({ date: String(r.date || '').slice(0, 10), kind: r.extra?.kind === '賞与' ? '賞与' : '給与', ...r.extra }));
  } else {
    throw new Error('年収計算表のデータではありません（income_data.json か、年収計算表のバックアップを選んでください）');
  }
  const map = {};
  for (const s of slips) {
    if (!/^\d{4}-\d{2}/.test(s.date)) continue;
    const key = `${s.date.slice(0, 7)}/${s.kind}`;
    map[key] ??= { ym: s.date.slice(0, 7), kind: s.kind, amount: 0, count: 0 };
    map[key].amount += takeHome(s);
    map[key].count++;
  }
  return Object.values(map).sort((a, b) => a.ym.localeCompare(b.ym) || a.kind.localeCompare(b.kind));
}
export const isAnnualData = obj => Array.isArray(obj?.Slips) || (obj?.app === 'annual-income-calc' && Array.isArray(obj.records));

// ---------- のりもの維持費 ----------
const BUILTIN_NAMES = { 'settings': 'JB7 ライフ', 'settings-fl5': 'FL5', 'settings-mc51': 'MC51' };
// ガソリン代は家計簿の変動費(ガソリン代)で数えるので、乗り物の費用には入れない
const VEHICLE_COST_TYPES = ['doc', 'maint', 'custom', 'coating'];
export const isNorimonoData = obj => obj?.app === 'norimono-cost' || (Array.isArray(obj?.records) && obj.records.some(r => r.type === 'settings' && (r.extra?.vehicleName || BUILTIN_NAMES[r.id])));

/**
 * 乗り物ごとの月あたりの費用 [{ name, actualMonthly, months, byType, loanMonthly, loanBalance, loanEnd }]
 * 直近 months か月（先月まで）の維持費(書類・保険・税、メンテ、カスタム、コーティング)の合計 ÷ 月数。納車がその期間の途中なら納車からの月数で割る
 */
export function norimonoVehicles(obj, months = 12) {
  const recs = (obj.records || []).filter(r => !r.deleted);
  const to = addMonths(thisYm(), -1), from = addMonths(to, -(months - 1));
  return recs.filter(r => r.type === 'settings').map(v => {
    const ex = v.extra || {};
    const name = ex.vehicleName || BUILTIN_NAMES[v.id] || '乗り物';
    const own = recs.filter(r => r.type !== 'settings' && ((r.extra && r.extra.vid) || 'settings') === v.id);
    let start = from;
    if (ex.deliveryDate && ex.deliveryDate.slice(0, 7) > from) start = ex.deliveryDate.slice(0, 7);
    const span = Math.max(1, monthsBetween(start, to) + 1);
    const byType = {};
    for (const r of own) {
      const ym = String(r.date || '').slice(0, 7);
      if (!VEHICLE_COST_TYPES.includes(r.type) || !ym || ym < start || ym > to) continue;
      byType[r.type] = (byType[r.type] || 0) + n(r.amount);
    }
    const total = Object.values(byType).reduce((a, b) => a + b, 0);
    const st = ex.loan ? loanStatus(ex.loan, today()) : null;
    return {
      name, actualMonthly: Math.round(total / span), months: span, byType, total,
      loanMonthly: st && st.restCount > 0 ? Math.round(Number(st.payment) || 0) : 0,
      loanBalance: st ? Math.round(Number(st.balance) || 0) : 0, loanEnd: st?.finalDate || '',
    };
  });
}
function monthsBetween(a, b) {
  const [y1, m1] = a.split('-').map(Number), [y2, m2] = b.split('-').map(Number);
  return (y2 - y1) * 12 + (m2 - m1);
}
