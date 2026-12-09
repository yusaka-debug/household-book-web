// Excel の家計表（固定費・変動費・乗り物・手取り・貯金の表）を読み込む
// 想定している形: 「予想」「リアル」シート（B列=固定費、E/F列=変動費、1行目に乗り物名がある列=乗り物の費用、「給与」列=毎月の手取り）、
// 変動費ごとのシート（B列=月、C列=金額）、「貯金予想図」（D列=月、F列=実際の貯金額）、「◯◯ ローン計算」
import { splitFormula } from './calc.js';

const XLSX_URL = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';
let loader = null;
export function loadXLSX() {
  if (window.XLSX) return Promise.resolve(window.XLSX);
  loader ??= new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = XLSX_URL;
    s.onload = () => resolve(window.XLSX);
    s.onerror = () => { loader = null; reject(new Error('Excel を読む部品を取得できません（インターネットにつないで再試行してください）')); };
    document.head.appendChild(s);
  });
  return loader;
}

const KNOWN_HEADERS = ['固定費項目', '変動費項目', '平均値', '備考', '給与'];
const pad = n => String(n).padStart(2, '0');

/** ワークブックから家計のデータを取り出す（保存はしない） */
export function parseWorkbook(wb, XLSX) {
  const cell = (ws, c, r) => ws?.[XLSX.utils.encode_cell({ c, r })];
  const val = (ws, c, r) => cell(ws, c, r)?.v;
  const str = (ws, c, r) => { const v = val(ws, c, r); return v == null ? '' : String(v).trim(); };
  const num = (ws, c, r) => { const v = val(ws, c, r); return typeof v === 'number' ? v : (v != null && v !== '' && !isNaN(Number(v)) ? Number(v) : null); };
  const ym = (ws, c, r) => {
    const x = cell(ws, c, r);
    if (!x) return '';
    if (x.v instanceof Date) return `${x.v.getFullYear()}-${pad(x.v.getMonth() + 1)}`;
    if (typeof x.v === 'number' && x.v > 20000) { const d = XLSX.SSF.parse_date_code(x.v); return d ? `${d.y}-${pad(d.m)}` : ''; }
    const m = String(x.v).match(/(\d{4})\D+(\d{1,2})/);
    return m ? `${m[1]}-${pad(m[2])}` : '';
  };
  const rows = ws => ws?.['!ref'] ? XLSX.utils.decode_range(ws['!ref']).e.r : 0;
  const out = { fixed: [], vehicles: [], cats: [], spends: [], incomes: [], savings: [], start: null, warnings: [] };

  const main = wb.Sheets['リアル'] || wb.Sheets['予想'] || wb.Sheets[wb.SheetNames[0]];
  const plan = wb.Sheets['予想'];
  if (!main) throw new Error('シートが見つかりません');

  // ---- 固定費(B/C列) ----
  for (let r = 1; r <= rows(main); r++) {
    const name = str(main, 1, r);
    if (!name) continue;
    if (name.includes('合計')) break;
    const x = cell(main, 2, r);
    if (!x) continue;
    const { amount, months } = splitFormula(x.f, x.v);
    out.fixed.push({ name, amount, months, group: guessGroup(name) });
  }

  // ---- 変動費(E/F列)。AVERAGE(食費!C:C) なら分類、数字だけなら毎月決まった額(投資信託など)として固定費へ ----
  for (let r = 1; r <= rows(main); r++) {
    const name = str(main, 4, r);
    if (!name) continue;
    if (name.includes('合計')) break;
    const x = cell(main, 5, r);
    if (x?.f && /AVERAGE/i.test(x.f)) {
      const sheet = (x.f.match(/AVERAGE\(\s*'?([^'!]+)'?!/i) || [])[1] || name;
      out.cats.push({ name, sheet });
    } else if (x && typeof x.v === 'number') {
      out.fixed.push({ name, amount: Math.round(x.v), months: 1, group: /投資|積立|貯金|NISA|iDeCo/i.test(name) ? '貯蓄・投資' : 'その他' });
    }
  }

  // ---- 乗り物(1行目に乗り物名がある列: 名前・金額・備考の3列) ----
  const readVehicles = (ws, fromPlan) => {
    if (!ws?.['!ref']) return;
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let c = 0; c <= range.e.c; c++) {
      const head = str(ws, c, 0);
      if (!head || KNOWN_HEADERS.includes(head) || c <= 5) continue;
      if (str(ws, c + 1, 0) && !KNOWN_HEADERS.includes(str(ws, c + 1, 0))) continue;   // 金額の列ではない
      if (out.vehicles.some(v => v.name === head)) continue;
      const v = { name: head, items: [], payer: 'self', fromPlan };
      for (let r = 1; r <= range.e.r; r++) {
        const name = str(ws, c, r);
        if (!name) { if (v.items.length && !str(ws, c, r + 1)) break; continue; }
        if (name.includes('合計')) break;
        if (/負担/.test(name) && !/^[\d,.]+$/.test(name)) { v.payer = 'other'; v.payerNote = name; continue; }
        const x = cell(ws, c + 1, r);
        if (!x || typeof x.v !== 'number') continue;
        const isRef = x.f && /!/.test(x.f);   // 別シートを参照(ローン計算など)は計算結果の値を使う
        const { amount, months } = isRef ? { amount: Math.round(x.v), months: 1 } : splitFormula(x.f, x.v);
        v.items.push({ name, amount, months, note: str(ws, c + 2, r) });
      }
      if (v.items.length) out.vehicles.push(v);
    }
  };
  readVehicles(main, false);
  if (plan && plan !== main) readVehicles(plan, true);
  // 「予想」シートにだけある乗り物は、Excel でも生活費の計算に入れていないので「含めない」にしておく
  out.vehicles.forEach(v => { v.include = !v.fromPlan && v.payer !== 'other'; });

  // ---- 毎月の手取り(「給与」の列: 月・金額) ----
  if (main['!ref']) {
    const range = XLSX.utils.decode_range(main['!ref']);
    for (let c = 0; c <= range.e.c; c++) {
      if (str(main, c, 0) !== '給与') continue;
      for (let r = 1; r <= range.e.r; r++) {
        const m = ym(main, c, r), v = num(main, c + 1, r);
        if (m && v != null && v > 0) out.incomes.push({ ym: m, amount: Math.round(v) });
      }
    }
  }

  // ---- 変動費の月別(分類ごとのシート: B列=月、C列=金額、E列=メモ) ----
  for (const cat of out.cats) {
    const ws = wb.Sheets[cat.sheet] || wb.Sheets[cat.name];
    if (!ws) { out.warnings.push(`「${cat.name}」の月別シートが見つかりません`); continue; }
    for (let r = 1; r <= rows(ws); r++) {
      const m = ym(ws, 1, r), v = num(ws, 2, r);
      if (!m || v == null) continue;
      const note = str(ws, 4, r);
      out.spends.push({ ym: m, cat: cat.name, amount: Math.round(v), note: /^[\d,.]+$/.test(note) ? '' : note });
    }
  }

  // ---- 貯金(「貯金予想図」: D列=月、F列=実際の貯金額。B列に開始時の総貯金額) ----
  const sv = wb.Sheets['貯金予想図'];
  if (sv) {
    for (let r = 1; r <= rows(sv); r++) {
      const m = ym(sv, 3, r), v = num(sv, 5, r);
      if (m && v != null) out.savings.push({ ym: m, amount: Math.round(v) });
      if (str(sv, 1, r) === '総貯金額' && num(sv, 1, r + 1) != null) {
        const d = str(sv, 1, 1).match(/(\d{4})年(\d{1,2})月/);
        out.start = { amount: Math.round(num(sv, 1, r + 1)), ym: d ? `${d[1]}-${pad(d[2])}` : (out.savings[0]?.ym || '') };
      }
    }
  }

  // ---- ローン計算(「◯◯ ローン計算」: 借入金額・年利・返済期間・毎月の返済額・支払い履歴) ----
  for (const name of wb.SheetNames) {
    const m = name.match(/^(.+?)\s*ローン/);
    if (!m) continue;
    const ws = wb.Sheets[name];
    const label = r => str(ws, 1, r);
    const loan = { vehicle: m[1].trim() };
    for (let r = 0; r <= rows(ws); r++) {
      const l = label(r), v = num(ws, 2, r);
      if (v == null) continue;
      if (l === '借入金額') loan.amount = v;
      else if (l === '年利') loan.rate = v;
      else if (/返済期間/.test(l)) loan.years = v;
      else if (l === '毎月の返済額') loan.payment = Math.round(v);
    }
    let paid = 0, last = 0, count = 0, lastYm = '';
    // 残高は「前の残高 × (1 + 年利/12) − 支払った額」を支払いのたびに繰り返す（元利均等）
    let bal = loan.amount || 0;
    for (let r = 1; r <= rows(ws); r++) {
      const v = num(ws, 6, r), m = ym(ws, 5, r);
      if (v != null && v > 0 && m) { paid += v; last = v; count++; lastYm = m; bal = bal * (1 + (loan.rate || 0) / 12) - v; }
    }
    if (loan.amount) {
      loan.paid = paid; loan.paidCount = count; loan.lastPayment = Math.round(last || loan.payment || 0); loan.lastYm = lastYm;
      loan.balance = Math.max(0, Math.round(bal));
      out.loans = [...(out.loans || []), loan];
    }
  }
  return out;
}

function guessGroup(name) {
  if (/家賃|駐車|駐輪|管理費|更新料|保証会社|住宅/.test(name)) return '住まい';
  if (/ネット|インターネット|携帯|通信|電話|wi-?fi/i.test(name)) return '通信';
  if (/保険/.test(name)) return '保険';
  if (/サブスク|Netflix|prime|music|新聞/i.test(name)) return 'サブスク';
  if (/投資|積立|NISA|iDeCo|貯金/i.test(name)) return '貯蓄・投資';
  return 'その他';
}
