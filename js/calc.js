// 家計の計算（画面や保存に依存しない純粋な関数。テストは tests/calc.test.mjs）
// records: data.js のレコードの配列（deleted を含んでよい）

const pad = n => String(n).padStart(2, '0');
export const ymOf = date => String(date || '').slice(0, 7);
export const ymFirst = ym => `${ym}-01`;
export function addMonths(ym, n) {
  const [y, m] = ym.split('-').map(Number);
  const d = new Date(y, m - 1 + n, 1);
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}`;
}
export const thisYm = (d = new Date()) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}`;
export const ymLabel = ym => { const [y, m] = ym.split('-').map(Number); return `${y}年${m}月`; };

const liveOf = (records, type) => records.filter(r => r.type === type && !r.deleted);

/** 固定費1項目の月あたりの金額（年払い・2年ごとなどは月割り） */
export const fixedMonthly = r => (Number(r.amount) || 0) / Math.max(1, Number(r.extra?.months) || 1);

/** 月ごとの収入 { ym: { total, salary, bonus, other, source } }。年収計算表から取り込んだ月はそれを優先する */
export function incomeByMonth(records) {
  const groups = {};
  for (const r of liveOf(records, 'income')) {
    const ym = ymOf(r.date);
    if (!ym) continue;
    (groups[ym] ??= []).push(r);
  }
  const out = {};
  for (const [ym, list] of Object.entries(groups)) {
    const annual = list.filter(r => r.extra?.source === 'annual');
    // 手入力の「その他」収入は年収計算表の月でも足す
    const use = annual.length ? [...annual, ...list.filter(r => r.extra?.source !== 'annual' && r.extra?.kind === 'その他')] : list;
    const o = { total: 0, salary: 0, bonus: 0, other: 0, source: annual.length ? 'annual' : (use[0]?.extra?.source || 'manual') };
    for (const r of use) {
      const k = r.extra?.kind === '賞与' ? 'bonus' : r.extra?.kind === 'その他' ? 'other' : 'salary';
      o[k] += Number(r.amount) || 0;
      o.total += Number(r.amount) || 0;
    }
    out[ym] = o;
  }
  return out;
}

/** 月ごとの変動費 { ym: { 分類: 金額, ... } } */
export function spendByMonth(records) {
  const out = {};
  for (const r of liveOf(records, 'spend')) {
    const ym = ymOf(r.date);
    if (!ym) continue;
    const c = r.extra?.cat || 'その他';
    (out[ym] ??= {})[c] = (out[ym][c] || 0) + (Number(r.amount) || 0);
  }
  return out;
}

/** 平均に使う月: upTo 以前でデータのある月から新しい順に n か月（n=0 は全部） */
export function windowMonths(months, n, upTo) {
  const list = months.filter(m => !upTo || m <= upTo).sort().reverse();
  return (n > 0 ? list.slice(0, n) : list).sort();
}

/** 乗り物1台の月あたりの費用。use='actual' はのりもの維持費の実績＋ローン、'plan' は固定費の項目の合計 */
export function vehicleMonthly(records, v) {
  const items = liveOf(records, 'fixed').filter(f => f.extra?.vehicle === v.title);
  const plan = items.reduce((a, f) => a + fixedMonthly(f), 0);
  const actual = (Number(v.extra?.actualMonthly) || 0) + (Number(v.extra?.loanMonthly) || 0);
  const useActual = v.extra?.use === 'actual' && (v.extra?.actualMonthly || v.extra?.loanMonthly);
  return { plan, actual, monthly: useActual ? actual : plan, items, useActual: !!useActual };
}

/**
 * 毎月の家計の見込み（Excel の「予想」「リアル」シートと同じ考え方）
 * 貯金できる額 = 月の手取り(平均) − 固定費 − 変動費(平均) − 計算に含める乗り物
 * opts: { avgMonths(平均に使う月数。0=全期間), upTo(この月までのデータで平均。既定は先月) }
 */
export function summary(records, opts = {}) {
  const avgMonths = opts.avgMonths ?? 12;
  const upTo = opts.upTo ?? addMonths(thisYm(), -1);
  const inc = incomeByMonth(records);
  const incMonths = windowMonths(Object.keys(inc), avgMonths, upTo);
  const incomeAvg = incMonths.length ? incMonths.reduce((a, m) => a + inc[m].total, 0) / incMonths.length : 0;

  const fixed = liveOf(records, 'fixed').filter(f => !f.extra?.vehicle);
  const fixedGroups = {};
  for (const f of fixed) (fixedGroups[f.extra?.group || 'その他'] ??= []).push(f);
  const fixedTotal = fixed.reduce((a, f) => a + fixedMonthly(f), 0);

  const sp = spendByMonth(records);
  const spMonths = windowMonths(Object.keys(sp), avgMonths, upTo);
  const catNames = [...new Set([...liveOf(records, 'cat').sort((a, b) => (a.extra?.order ?? 99) - (b.extra?.order ?? 99)).map(c => c.title), ...Object.values(sp).flatMap(o => Object.keys(o))])];
  const variable = catNames.map(name => ({
    name, avg: spMonths.length ? spMonths.reduce((a, m) => a + (sp[m][name] || 0), 0) / spMonths.length : 0,
  }));
  const variableTotal = variable.reduce((a, v) => a + v.avg, 0);

  const vs = liveOf(records, 'vehicle').sort((a, b) => (a.extra?.order ?? 99) - (b.extra?.order ?? 99)).map(v => ({
    id: v.id, name: v.title, include: v.extra?.include !== false, payer: v.extra?.payer || 'self', ...vehicleMonthly(records, v),
  }));
  const own = vs.filter(v => v.payer !== 'other');
  const vehicleTotal = own.filter(v => v.include).reduce((a, v) => a + v.monthly, 0);

  const living = fixedTotal + variableTotal;
  const cost = living + vehicleTotal;
  // 乗り物を1台ずつ足していったときの比較（Excel のパターン比較）
  const scenarios = [{ label: '生活費だけ', cost: living, saveable: incomeAvg - living }];
  let acc = living;
  const names = [];
  for (const v of [...own].sort((a, b) => a.monthly - b.monthly)) {
    acc += v.monthly; names.push(v.name);
    scenarios.push({ label: `${names.join('と')}と生活費`, cost: acc, saveable: incomeAvg - acc });
  }
  return {
    incomeAvg, incMonths, fixed, fixedGroups, fixedTotal, variable, variableTotal, spMonths,
    vehicles: vs, vehicleTotal, living, cost, saveable: incomeAvg - cost, scenarios,
  };
}

/** 1か月の収支（その月の実際の手取りと支出。固定費・乗り物は月割りの金額） */
export function monthReport(records, ym, s = summary(records)) {
  const inc = incomeByMonth(records)[ym] || { total: 0, salary: 0, bonus: 0, other: 0 };
  const sp = spendByMonth(records)[ym] || {};
  const recorded = Object.values(sp).reduce((a, v) => a + v, 0);
  // 支出をまだ1件も入れていない月は、月平均の生活費で見積もる
  const estimated = recorded === 0;
  const spendTotal = estimated ? s.variableTotal : recorded;
  const cost = s.fixedTotal + s.vehicleTotal + spendTotal;
  return { ym, income: inc, spend: sp, spendTotal, estimated, fixedTotal: s.fixedTotal, vehicleTotal: s.vehicleTotal, cost, balance: inc.total - cost };
}

/** 貯金の実績と見込み。見込みは最後の実績（無ければ設定の開始額）から毎月 saveable ずつ増える */
export function savingsSeries(records, saveable, opts = {}) {
  const ahead = opts.ahead ?? 24;
  // 同じ月に何回か記録したときは、その月のいちばん新しい日付の残高を使う
  const byYm = {};
  for (const r of liveOf(records, 'saving').filter(r => r.date).sort((a, b) => a.date.localeCompare(b.date))) {
    byYm[ymOf(r.date)] = { ym: ymOf(r.date), date: r.date, amount: Number(r.amount) || 0, monthOnly: !!r.extra?.monthOnly };
  }
  const actual = Object.values(byYm).sort((a, b) => a.ym.localeCompare(b.ym));
  const st = records.find(r => r.id === 'settings')?.extra || {};
  const last = actual[actual.length - 1] || (st.startYm ? { ym: st.startYm, amount: Number(st.startSavings) || 0 } : { ym: thisYm(), amount: Number(st.startSavings) || 0 });
  const forecast = [];
  for (let i = 0; i <= ahead; i++) forecast.push({ ym: addMonths(last.ym, i), amount: last.amount + saveable * i });
  return { actual, forecast, base: last };
}

/** Excel の「=15000/24」「=4000*2/12」のような式を { amount, months } に分ける（年額・回数がわかる形で残す） */
export function splitFormula(f, value) {
  const s = String(f || '').replace(/^=/, '').replace(/\s/g, '');
  let m = s.match(/^(\d+(?:\.\d+)?)\/(\d+(?:\.\d+)?)$/);
  if (m) return { amount: Number(m[1]), months: Number(m[2]) };
  m = s.match(/^(\d+(?:\.\d+)?)\*(\d+(?:\.\d+)?)\/(\d+(?:\.\d+)?)$/);
  if (m) {
    const total = Number(m[1]) * Number(m[2]), months = Number(m[3]);
    // 「1年に2回」なら 年額÷12 のまま。割り切れる形にそろえる
    return { amount: total, months };
  }
  return { amount: Math.round(Number(value) || 0), months: 1 };
}
