// 取り込んだ内容をレコードとして保存する。同じものを2回取り込んでも増えないよう、id を内容から決める
import { state, put, remove, save, live, ensureCat, ensureVehicle, setSettings, settings } from './data.js';

const slug = s => String(s).replace(/[\s/\\#?%]+/g, '_');

/** Excel の家計表。戻り値は取り込んだ件数 */
export function applyExcel(p) {
  const c = { fixed: 0, vehicles: 0, items: 0, spends: 0, incomes: 0, savings: 0 };
  p.fixed.forEach((f, i) => {
    put({ id: `x-fixed-${slug(f.name)}`, type: 'fixed', title: f.name, amount: f.amount, extra: { months: f.months, group: f.group, order: i, source: 'excel' } }, false);
    c.fixed++;
  });
  p.vehicles.forEach((v, vi) => {
    const veh = ensureVehicle(v.name, { include: v.include, payer: v.payer, use: 'plan', order: vi });
    put({ ...veh, extra: { ...veh.extra, include: v.include, payer: v.payer, payerNote: v.payerNote || '', order: vi } }, false);
    v.items.forEach((it, i) => {
      put({ id: `x-fixed-${slug(v.name)}-${slug(it.name)}`, type: 'fixed', title: it.name, amount: it.amount, extra: { months: it.months, vehicle: v.name, note: it.note, order: i, source: 'excel' } }, false);
      c.items++;
    });
    c.vehicles++;
  });
  for (const loan of p.loans || []) {
    const veh = ensureVehicle(loan.vehicle);
    // ローンの返済額は Excel の乗り物の費用(「ローン」の行)に入っているので、ここでは残高などの表示用に持つだけ
    put({ ...veh, extra: { ...veh.extra, excelLoan: loan } }, false);
  }
  p.cats.forEach(cat => ensureCat(cat.name));
  for (const s of p.spends) {
    put({ id: `x-sp-${slug(s.cat)}-${s.ym}`, type: 'spend', date: `${s.ym}-01`, amount: s.amount, extra: { cat: s.cat, note: s.note || 'Excel から(月の合計)', source: 'excel' } }, false);
    c.spends++;
  }
  for (const s of p.incomes) {
    put({ id: `x-inc-${s.ym}`, type: 'income', date: `${s.ym}-01`, amount: s.amount, extra: { kind: '給与', note: 'Excel から(月の手取り)', source: 'excel' } }, false);
    c.incomes++;
  }
  for (const s of p.savings) {
    put({ id: `sav-${s.ym}`, type: 'saving', date: `${s.ym}-01`, amount: s.amount, extra: { note: 'Excel から', monthOnly: true } }, false);
    c.savings++;
  }
  if (p.start && !settings().startYm) setSettings({ startSavings: p.start.amount, startYm: p.start.ym });
  save();
  return c;
}

/** 年収計算表の手取り。前に取り込んだ年収計算表の分は入れ替える */
export function applyAnnual(list) {
  const keep = new Set();
  for (const x of list) {
    const id = `a-inc-${x.ym}-${x.kind}`;
    keep.add(id);
    put({ id, type: 'income', date: `${x.ym}-01`, amount: Math.round(x.amount), extra: { kind: x.kind, note: `年収計算表(明細${x.count}件)`, source: 'annual' } }, false);
  }
  remove(live('income').filter(r => r.extra?.source === 'annual' && !keep.has(r.id)).map(r => r.id), false);
  save();
  return list.length;
}

/** のりもの維持費の実績。名前が同じ乗り物に入れ、使う金額を「実績」にする */
export function applyNorimono(list) {
  const known = new Set(live('vehicle').map(v => v.title));
  const added = [];
  list.forEach((x, i) => {
    const isNew = !known.has(x.name);
    const veh = ensureVehicle(x.name, { include: false, use: 'actual', order: 50 + i });
    put({
      ...veh, extra: {
        ...veh.extra, use: 'actual', actualMonthly: x.actualMonthly, actualMonths: x.months, actualByType: x.byType,
        loanMonthly: x.loanMonthly, loanBalance: x.loanBalance, loanEnd: x.loanEnd, source: 'norimono', importedAt: Date.now(),
      },
    }, false);
    if (isNew) added.push(x.name);
  });
  save();
  return { count: list.length, added };
}

export { state };
