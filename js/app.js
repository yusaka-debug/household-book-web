// 家計簿: 画面
import { state, load, save, saveSync, saveLinks, put, remove, live, byId, cats, vehicles, settings, setSettings, ensureCat, host,
  exportBackup, importBackup, APP_VERSION, FIXED_GROUPS } from './data.js';
import { summary, monthReport, savingsSeries, fixedMonthly, incomeByMonth, spendByMonth, thisYm, addMonths, ymLabel, ymOf } from './calc.js';
import { loadXLSX, parseWorkbook } from './excel.js';
import { annualIncomes, isAnnualData, norimonoVehicles, isNorimonoData, pullRecords } from './links.js';
import { applyExcel, applyAnnual, applyNorimono } from './import.js';
import { syncNow, scheduleSync, flushSync, onSyncChange, syncConfigured } from './sync.js';
import { syncLink, parseSyncLink, qrSvg } from './syncqr.js';

const $main = document.getElementById('main');
const ui = { view: 'home', ym: thisYm(), cat: '' };
try { Object.assign(ui, JSON.parse(sessionStorage.getItem('kkb.ui') || '{}')); } catch {}
const saveUi = () => { try { sessionStorage.setItem('kkb.ui', JSON.stringify(ui)); } catch {} };

// ---------- 共通 ----------
const h = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const icon = (name, extra = '') => `<i class="ti ${name}" aria-hidden="true" ${extra}></i>`;
const yen = v => Math.round(v || 0).toLocaleString('ja-JP');
const yenU = v => `${yen(v)} 円`;
const man = v => `${(v / 10000).toLocaleString('ja-JP', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}万`;
const signed = v => v >= 0 ? `+${yen(v)}` : yen(v);
const pad = n => String(n).padStart(2, '0');
const todayStr = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
function parseYen(s) {
  const t = String(s ?? '').normalize('NFKC').replace(/[,\s円¥]/g, '');
  if (t === '') return 0;
  // 「15000/24」「4400*4/12」のような簡単な式も受け付ける
  if (/^[\d+\-*/().]+$/.test(t)) { try { const v = Function(`"use strict";return (${t})`)(); if (Number.isFinite(v)) return v; } catch {} }
  return NaN;
}
function toast(msg, ms = 2600) {
  const t = document.getElementById('toast');
  t.textContent = msg; t.hidden = false;
  clearTimeout(toast.timer); toast.timer = setTimeout(() => { t.hidden = true; }, ms);
}
function busy(text) {
  let el = document.getElementById('busy');
  if (!text) { el?.remove(); return; }
  if (!el) { el = document.createElement('div'); el.id = 'busy'; el.className = 'busy'; document.body.appendChild(el); }
  el.innerHTML = `${icon('ti-loader-2 spin')}<span>${h(text)}</span>`;
}
function go(view) { ui.view = view; saveUi(); render(); window.scrollTo(0, 0); }
document.getElementById('nav').addEventListener('click', e => { const b = e.target.closest('button[data-view]'); if (b) go(b.dataset.view); });
function changed() { render(); scheduleSync(); }

function sheet(html, setup = () => {}) {
  return new Promise(resolve => {
    const wrap = document.createElement('div');
    wrap.className = 'sheet-wrap';
    wrap.innerHTML = `<div class="sheet" role="dialog" aria-modal="true">${html}</div>`;
    let closed = false;
    const done = v => { if (closed) return; closed = true; wrap.remove(); if (!document.querySelector('.sheet-wrap')) document.body.classList.remove('no-scroll'); resolve(v); };
    wrap.addEventListener('click', e => { if (e.target === wrap) done(undefined); if (e.target.closest('[data-cancel]')) done(undefined); });
    document.body.appendChild(wrap);
    document.body.classList.add('no-scroll');
    setup(wrap.querySelector('.sheet'), done);
  });
}
function choose(title, message, buttons) {
  return sheet(`<h2>${h(title)}</h2><div class="msg">${h(message)}</div>
    <div class="btn-col">${buttons.map((b, i) => `<button class="btn ${b.cls || ''}" data-i="${i}">${h(b.label)}</button>`).join('')}</div>`,
  (el, done) => el.querySelectorAll('[data-i]').forEach(b => b.addEventListener('click', () => done(buttons[b.dataset.i].value))));
}
const confirmBox = (title, message, ok = 'OK', cls = 'primary') => choose(title, message, [{ label: ok, value: true, cls }, { label: 'キャンセル', value: false }]);
const alertBox = (title, message) => choose(title, message, [{ label: 'OK', value: true, cls: 'primary' }]);

/** 入力欄の並んだダイアログ。fields: [{ k, label, type, value, options, hint, unit }]。OK で値のオブジェクト、キャンセルで undefined */
function form(title, fields, { ok = '保存', del = false, note = '' } = {}) {
  const input = f => {
    if (f.type === 'select') return `<select name="${f.k}">${f.options.map(o => { const [v, l] = Array.isArray(o) ? o : [o, o]; return `<option value="${h(v)}" ${String(v) === String(f.value) ? 'selected' : ''}>${h(l)}</option>`; }).join('')}</select>`;
    if (f.type === 'yen') return `<div class="with-unit"><input name="${f.k}" inputmode="decimal" value="${f.value === '' || f.value == null ? '' : h(f.value)}" placeholder="0"><span>${f.unit || '円'}</span></div>`;
    if (f.type === 'check') return `<label class="check"><input type="checkbox" name="${f.k}" ${f.value ? 'checked' : ''}> ${h(f.text || '')}</label>`;
    return `<input name="${f.k}" type="${f.type || 'text'}" value="${h(f.value ?? '')}" ${f.list ? `list="dl-${f.k}"` : ''}>${f.list ? `<datalist id="dl-${f.k}">${f.list.map(x => `<option value="${h(x)}">`).join('')}</datalist>` : ''}`;
  };
  return sheet(`<h2>${h(title)}</h2>${note ? `<p class="muted">${note}</p>` : ''}
    <form class="kform">${fields.map(f => `<div class="field"><label>${h(f.label)}${f.hint ? `<span class="hint">${h(f.hint)}</span>` : ''}</label>${input(f)}</div>`).join('')}
    <p class="err" hidden></p>
    <div class="btn-row end">${del ? `<button type="button" class="btn danger" data-del>${icon('ti-trash')}削除</button><span class="grow"></span>` : ''}
      <button type="button" class="btn" data-cancel>キャンセル</button><button class="btn primary">${h(ok)}</button></div></form>`,
  (el, done) => {
    const f = el.querySelector('form');
    el.querySelector('[data-del]')?.addEventListener('click', () => done({ __delete: true }));
    f.querySelector('input,select')?.focus();
    f.addEventListener('submit', e => {
      e.preventDefault();
      const out = {};
      for (const fd of fields) {
        const inp = f.elements[fd.k];
        if (fd.type === 'check') out[fd.k] = inp.checked;
        else if (fd.type === 'yen') {
          const v = parseYen(inp.value);
          if (Number.isNaN(v)) { const er = el.querySelector('.err'); er.hidden = false; er.textContent = `${fd.label} は数字で入れてください`; inp.focus(); return; }
          out[fd.k] = v;
        } else out[fd.k] = inp.value.trim();
      }
      done(out);
    });
  });
}

function pickFiles(accept, multiple = false) {
  return new Promise(resolve => {
    const inp = document.createElement('input');
    inp.type = 'file'; inp.accept = accept; inp.multiple = multiple; inp.style.display = 'none';
    inp.addEventListener('change', () => { resolve([...inp.files]); inp.remove(); });
    document.body.appendChild(inp); inp.click();
  });
}
function download(name, text, type = 'application/json') {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([text], { type }));
  a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}

function syncPill() {
  const s = state.sync;
  if (!syncConfigured()) return `<button class="sync-pill" data-act="to-settings">${icon('ti-cloud-off')}端末のみ</button>`;
  const map = { ok: ['ok', 'ti-cloud-check', '同期済み'], syncing: ['', 'ti-refresh', '同期中…'], pending: ['', 'ti-cloud-upload', '未同期'], error: ['error', 'ti-cloud-x', '同期エラー'], off: ['', 'ti-cloud', '同期'] };
  const [cls, ic, label] = map[s.status] || map.off;
  return `<button class="sync-pill ${cls}" data-act="sync" title="${h(s.error)}">${icon(ic)}${label}</button>`;
}
const topbar = (title, right = '') => `<div class="topbar"><h1>${h(title)}</h1><div class="topbar-r">${right}${syncPill()}</div></div>`;
const monthNav = () => `<div class="month-nav"><button class="btn sm" data-act="ym-prev" aria-label="前の月">${icon('ti-chevron-left')}</button><b>${ymLabel(ui.ym)}</b><button class="btn sm" data-act="ym-next" aria-label="次の月">${icon('ti-chevron-right')}</button></div>`;
const narrow = () => window.innerWidth < 600;
let wasNarrow = narrow();
window.addEventListener('resize', () => { if (narrow() !== wasNarrow) { wasNarrow = narrow(); if (ui.view === 'home') render(); } });
const S = () => summary(state.records, { avgMonths: Number(settings().avgMonths ?? 12) });

// ================= ホーム =================
function viewHome() {
  const s = S();
  const hasAny = live('fixed').length || live('spend').length || live('income').length;
  if (!hasAny) {
    return topbar('家計簿') + `<div class="card empty-card">${icon('ti-pig-money')}
      <p><b>まずはデータを入れましょう</b></p>
      <p class="muted">今の家計表（Excel）があれば、そのまま取り込めます。<br>手取りは年収計算表、乗り物の費用はのりもの維持費からも取り込めます。</p>
      <div class="btn-col"><button class="btn primary" data-act="imp-excel">${icon('ti-file-spreadsheet')}家計表の Excel を取り込む</button>
      <button class="btn" data-act="imp-annual">${icon('ti-coin-yen')}年収計算表から手取りを取り込む</button>
      <button class="btn" data-act="imp-norimono">${icon('ti-car')}のりもの維持費から取り込む</button>
      <button class="btn" data-act="go-fixed">${icon('ti-pencil')}自分で固定費から入れる</button></div></div>`;
  }
  const save$ = s.saveable;
  const col = save$ >= 0 ? 'var(--c-good)' : 'var(--c-bad)';
  let html = topbar('家計簿');
  // 1. 毎月 貯金できる額 ＋ 手取りの使い道（1本の帯）
  const parts = [['固定費', s.fixedTotal, 'var(--c-fixed)'], ['生活費', s.variableTotal, 'var(--c-var)'], ['乗り物', s.vehicleTotal, 'var(--c-car)'], ['残り', Math.max(0, save$), 'var(--c-good)']];
  const base = Math.max(s.incomeAvg, s.cost) || 1;
  html += `<div class="card hero" style="--c:${col}">
    <div class="hero-t">毎月 貯金できる額<span class="tiny">月平均</span></div>
    <div class="hero-v">${signed(save$)}<small>円</small></div>
    <div class="stack">${parts.filter(p => p[1] > 0).map(p => `<span style="width:${p[1] / base * 100}%;background:${p[2]}" title="${p[0]} ${yen(p[1])}円"></span>`).join('')}</div>
    <div class="mini4">
      <div style="--c:var(--c-takehome)"><span>手取り</span><b>${man(s.incomeAvg)}</b></div>
      <div style="--c:var(--c-fixed)"><span>固定費</span><b>${man(s.fixedTotal)}</b></div>
      <div style="--c:var(--c-var)"><span>生活費</span><b>${man(s.variableTotal)}</b></div>
      <div style="--c:var(--c-car)"><span>乗り物</span><b>${man(s.vehicleTotal)}</b></div>
    </div></div>`;

  // 2. 月ごとの収支（棒グラフ）
  html += monthsChartCard(s);

  // 3. 乗り物のパターン比較（横棒）
  if (s.scenarios.length > 1) {
    const mx = Math.max(...s.scenarios.map(sc => Math.abs(sc.saveable)), 1);
    html += `<div class="card"><div class="card-t">${icon('ti-arrows-split')}乗り物ごとの残り<span class="tiny">月</span></div>
      ${s.scenarios.map(sc => `<div class="hbar-row"><span>${h(sc.label)}</span><div class="hbar"><i class="${sc.saveable >= 0 ? 'p' : 'n'}" style="width:${Math.abs(sc.saveable) / mx * 100}%"></i></div><b class="${sc.saveable >= 0 ? 'pos' : 'neg'}">${signed(sc.saveable)}</b></div>`).join('')}</div>`;
  }

  // 4. 貯金の推移
  html += savingsCard(s);
  return html;
}

/** 月ごとの収支: 手取り（青）と支出（固定費・生活費・乗り物の積み上げ）を並べた棒グラフ。棒をタップでその月の支出へ */
function monthsChartCard(s) {
  const inc = incomeByMonth(state.records), sp = spendByMonth(state.records);
  const yms = [...new Set([...Object.keys(inc), ...Object.keys(sp)])].filter(m => m <= thisYm()).sort().slice(-12);
  if (!yms.length) return '';
  const reps = yms.map(ym => monthReport(state.records, ym, s));
  const W = narrow() ? 380 : 640, H = narrow() ? 250 : 230, L = 40, R = 6, T = 16, B = 22;
  const top0 = Math.max(...reps.map(r => Math.max(r.income.total, r.cost)), 1);
  const step = niceStep(top0 / 4), top = Math.ceil(top0 / step) * step;
  const y = v => T + (1 - v / top) * (H - T - B);
  const slot = (W - L - R) / yms.length, bw = Math.min(16, slot * 0.34);
  let svg = `<svg class="mchart" viewBox="0 0 ${W} ${H}" role="img" aria-label="月ごとの収支">`;
  for (let v = 0; v <= top + 1; v += step) svg += `<line x1="${L}" x2="${W - R}" y1="${y(v)}" y2="${y(v)}" class="gl"/><text x="${L - 5}" y="${y(v) + 4}" text-anchor="end">${v ? man(v).replace('.0万', '万') : '0'}</text>`;
  reps.forEach((r, i) => {
    const cx = L + slot * i + slot / 2;
    svg += `<g class="mbar" data-act="open-month" data-ym="${r.ym}"><rect x="${cx - slot / 2}" y="${T}" width="${slot}" height="${H - T - B}" class="hit"/>`;
    if (r.income.total) svg += `<rect x="${cx - bw - 1}" y="${y(r.income.total)}" width="${bw}" height="${y(0) - y(r.income.total)}" rx="2" fill="var(--c-takehome)"/>`;
    let yy = y(0);
    for (const [v, c, est] of [[r.fixedTotal, 'var(--c-fixed)'], [r.vehicleTotal, 'var(--c-car)'], [r.spendTotal, 'var(--c-var)', r.estimated]]) {
      if (!v) continue;
      const hh = y(0) - y(v); yy -= hh;
      svg += `<rect x="${cx + 1}" y="${yy}" width="${bw}" height="${hh}" fill="${c}" ${est ? 'opacity=".4"' : ''}/>`;
    }
    svg += `<title>${ymLabel(r.ym)}\n手取り ${yen(r.income.total)}円\n支出 ${yen(r.cost)}円${r.estimated ? '（生活費は平均）' : ''}${r.income.total ? `\n残り ${signed(r.balance)}円` : ''}</title>`;
    svg += `<text x="${cx}" y="${H - 6}" text-anchor="middle">${Number(r.ym.slice(5))}月</text></g>`;
  });
  svg += '</svg>';
  const last = reps.filter(r => r.income.total).slice(-1)[0];
  return `<div class="card"><div class="card-t">${icon('ti-chart-bar')}月ごとの収支${last ? `<span class="grow"></span><span class="tiny">${ymLabel(last.ym)}の残り <b class="${last.balance >= 0 ? 'pos' : 'neg'}">${signed(last.balance)}</b></span>` : ''}</div>
    ${svg}
    <div class="legend"><span style="--c:var(--c-takehome)">手取り</span><span style="--c:var(--c-fixed)">固定費</span><span style="--c:var(--c-car)">乗り物</span><span style="--c:var(--c-var)">生活費</span></div>
    <details class="more"><summary class="tiny">表で見る</summary>${monthsTable(s, reps)}</details></div>`;
}

function savingsCard(s) {
  const ser = savingsSeries(state.records, s.saveable, { ahead: 24 });
  if (!ser.actual.length && !settings().startYm) {
    return `<div class="card"><div class="card-t">${icon('ti-pig-money')}貯金の見込み</div><p class="muted">今の貯金額を入れると、このペースで貯金がどう増えるかをグラフにします。</p>
      <button class="btn" data-act="add-saving">${icon('ti-plus')}今の貯金額を入れる</button></div>`;
  }
  const act = ser.actual.slice(-24);
  const pts = [...act, ...ser.forecast];
  const yms = [...new Set(pts.map(p => p.ym))].sort();
  const W = narrow() ? 400 : 680, H = narrow() ? 260 : 230, L = 56, R = 12, T = 14, B = 28;
  const vals = pts.map(p => p.amount);
  let lo = Math.min(0, ...vals), hi = Math.max(...vals, 1);
  const step = niceStep((hi - lo) / 4); lo = Math.floor(lo / step) * step; hi = Math.ceil(hi / step) * step;
  const x = ym => L + (yms.indexOf(ym) / Math.max(1, yms.length - 1)) * (W - L - R);
  const y = v => T + (1 - (v - lo) / (hi - lo || 1)) * (H - T - B);
  const path = list => list.map((p, i) => `${i ? 'L' : 'M'}${x(p.ym).toFixed(1)},${y(p.amount).toFixed(1)}`).join('');
  let grid = '';
  for (let v = lo; v <= hi + 1; v += step) grid += `<line x1="${L}" x2="${W - R}" y1="${y(v)}" y2="${y(v)}" class="gl"/><text x="${L - 6}" y="${y(v) + 4}" text-anchor="end">${man(v)}</text>`;
  const ticks = yms.filter((m, i) => m.endsWith('-01') || i === 0).map(m => `<text x="${x(m)}" y="${H - 8}" text-anchor="middle">${m.slice(0, 4)}</text><line x1="${x(m)}" x2="${x(m)}" y1="${T}" y2="${H - B}" class="gl"/>`).join('');
  const end = ser.forecast[ser.forecast.length - 1];
  const now = thisYm();
  return `<div class="card"><div class="card-t">${icon('ti-pig-money')}貯金の推移と見込み<span class="grow"></span><button class="btn sm" data-act="add-saving">${icon('ti-plus')}残高を記録</button></div>
    <svg class="sav-chart" viewBox="0 0 ${W} ${H}" role="img" aria-label="貯金の推移">${grid}${ticks}
      ${yms.includes(now) ? `<line x1="${x(now)}" x2="${x(now)}" y1="${T}" y2="${H - B}" class="nowl"/>` : ''}
      <path d="${path(ser.forecast)}" class="fc"/>${act.length ? `<path d="${path(act)}" class="ac"/>${act.map(p => `<circle cx="${x(p.ym)}" cy="${y(p.amount)}" r="3" class="ac-d"><title>${ymLabel(p.ym)} ${yen(p.amount)}円</title></circle>`).join('')}` : ''}
    </svg>
    <div class="legend"><span style="--c:var(--c-takehome)">実際</span><span class="dash" style="--c:var(--c-good)">見込み</span></div>
    <div class="sav2"><div><span>今（${ser.base.date ? savDate(ser.base) : ymLabel(ser.base.ym)}）</span><b>${man(ser.base.amount)}</b></div>${icon('ti-arrow-right')}<div><span>${ymLabel(end.ym)}</span><b class="${end.amount >= 0 ? 'pos' : 'neg'}">${man(end.amount)}</b></div></div></div>`;
}
function niceStep(raw) {
  if (raw <= 0) return 100000;
  const mag = Math.pow(10, Math.floor(Math.log10(raw)));
  for (const f of [1, 2, 2.5, 5, 10]) if (raw <= f * mag) return f * mag;
  return 10 * mag;
}

function monthsTable(s, reps) {
  const rows = [...reps].reverse().map(r => {
    const ym = r.ym;
    return `<tr data-act="open-month" data-ym="${ym}"><td>${ymLabel(ym)}</td><td>${r.income.total ? yen(r.income.total) : '<span class="tiny">—</span>'}</td><td class="${r.estimated ? 'est' : ''}">${r.estimated ? '(平均) ' : ''}${yen(r.spendTotal)}</td><td>${yen(r.fixedTotal + r.vehicleTotal)}</td>
      <td class="${r.income.total ? (r.balance >= 0 ? 'pos' : 'neg') : ''}">${r.income.total ? signed(r.balance) : '—'}</td></tr>`;
  }).join('');
  return `<div class="scroll-x"><table class="tbl"><thead><tr><th>月</th><th>手取り</th><th>生活費</th><th>固定費＋乗り物</th><th>残り</th></tr></thead><tbody>${rows}</tbody></table></div>`;
}

// ================= 支出 =================
function viewSpend() {
  const ym = ui.ym;
  if (!cats().some(c => c.title === ui.cat)) ui.cat = cats()[0]?.title || 'その他';
  const list = live('spend').filter(r => ymOf(r.date) === ym).sort((a, b) => b.date.localeCompare(a.date) || b.updatedAt - a.updatedAt);
  const byCat = {};
  for (const r of list) byCat[r.extra.cat || 'その他'] = (byCat[r.extra.cat || 'その他'] || 0) + r.amount;
  const total = list.reduce((a, r) => a + r.amount, 0);
  const s = S();
  const avg = Object.fromEntries(s.variable.map(v => [v.name, v.avg]));
  let html = topbar('支出', '') + monthNav();
  html += `<div class="card"><div class="card-t">${icon('ti-plus')}支出を入れる<span class="grow"></span><button class="btn sm" data-act="month-bulk">${icon('ti-table')}月ごとにまとめて入力</button></div>
    <form class="quick-add" data-form="spend">
      <div class="cat-chips">${cats().map(c => `<button type="button" class="tab ${ui.cat === c.title ? 'active' : ''}" data-cat="${h(c.title)}">${h(c.title)}</button>`).join('')}</div>
      <div class="qa-row"><input name="date" type="date" value="${ym === thisYm() ? todayStr() : ym + '-01'}" aria-label="日付">
        <div class="with-unit"><input name="amount" inputmode="decimal" placeholder="金額" aria-label="金額"><span>円</span></div></div>
      <div class="qa-row"><input name="note" placeholder="メモ（店・内容など。なくても可）" aria-label="メモ"><button class="btn primary">${icon('ti-check')}追加</button></div>
    </form></div>`;
  html += `<div class="total-line">${ymLabel(ym)}の生活費 <b>${yenU(total)}</b>　<span class="tiny">月平均 ${yen(s.variableTotal)} 円</span></div>`;
  html += `<div class="card"><div class="card-t">${icon('ti-category')}分類ごと</div>
    ${cats().map(c => { const v = byCat[c.title] || 0, a = avg[c.title] || 0; const pct = a ? Math.min(150, v / a * 100) : 0;
      return `<div class="cat-row"><span>${h(c.title)}</span><div class="cbar"><i style="width:${pct / 1.5}%" class="${v > a && a ? 'over' : ''}"></i><em style="left:${100 / 1.5}%"></em></div><b>${yen(v)}</b><span class="tiny">平均 ${yen(a)}</span></div>`; }).join('')}
    ${Object.keys(byCat).filter(k => !cats().some(c => c.title === k)).map(k => `<div class="cat-row"><span>${h(k)}</span><div></div><b>${yen(byCat[k])}</b><span></span></div>`).join('')}
    <p class="tiny">棒の縦線が月平均。平均より多い分類は赤くなります。<button class="link" data-act="edit-cats">分類を編集</button></p></div>`;
  html += `<div class="card"><div class="card-t">${icon('ti-list')}明細（${list.length}件）</div>
    ${list.length ? `<div class="rows">${list.map(r => `<button class="row" data-act="edit-spend" data-id="${r.id}"><span class="d">${isMonthly(r) ? '月計' : r.date.slice(5).replace('-', '/')}</span><span class="badge">${h(r.extra.cat)}</span><span class="t">${h(isMonthly(r) ? (r.extra.source === 'excel' ? 'Excel から（月の合計）' : '月のまとめ' + (r.extra.note ? '・' + r.extra.note : '')) : (r.extra.note || ''))}</span><b>${yen(r.amount)}</b></button>`).join('')}</div>` : '<p class="muted">この月の支出はまだありません。</p>'}</div>`;
  html += spendHistoryCard();
  return html;
}
function spendHistoryCard() {
  const sp = spendByMonth(state.records);
  const yms = Object.keys(sp).sort().reverse().slice(0, 12);
  if (!yms.length) return '';
  const names = cats().map(c => c.title).filter(n => yms.some(m => sp[m][n]));
  return `<div class="card"><div class="card-t">${icon('ti-table')}月別の生活費</div><div class="scroll-x"><table class="tbl small"><thead><tr><th>月</th>${names.map(n => `<th>${h(n)}</th>`).join('')}<th>合計</th></tr></thead><tbody>
    ${yms.map(m => `<tr data-act="open-month" data-ym="${m}"><td>${m.replace('-', '/')}</td>${names.map(n => `<td>${sp[m][n] ? yen(sp[m][n]) : ''}</td>`).join('')}<td><b>${yen(Object.values(sp[m]).reduce((a, b) => a + b, 0))}</b></td></tr>`).join('')}
    </tbody></table></div></div>`;
}
/** 月の合計として入れた支出（まとめ入力・Excel から） */
const isMonthly = r => r.extra?.source === 'monthly' || r.extra?.source === 'excel';
/** 支出を月ごとに分類でまとめて入れる。分類ごとに1件（月のまとめ）を持ち、日ごとの明細とは別に足す */
async function monthBulk() {
  let ym = ui.ym;
  const monthlyOf = (cat, m) => live('spend').find(r => ymOf(r.date) === m && r.extra.cat === cat && isMonthly(r));
  const dailyOf = (cat, m) => live('spend').filter(r => ymOf(r.date) === m && r.extra.cat === cat && !isMonthly(r)).reduce((a, r) => a + r.amount, 0);
  const s = S();
  const avg = Object.fromEntries(s.variable.map(v => [v.name, v.avg]));
  const rowsHtml = m => cats().map(c => {
    const r = monthlyOf(c.title, m), d = dailyOf(c.title, m);
    return `<div class="bulk-row"><label for="bk-${h(c.title)}">${h(c.title)}</label>
      <div class="with-unit"><input id="bk-${h(c.title)}" data-cat="${h(c.title)}" inputmode="decimal" value="${r ? r.amount : ''}" placeholder="${avg[c.title] ? '平均 ' + yen(avg[c.title]) : '0'}"><span>円</span></div>
      <span class="tiny">${d ? `ほかに明細 ${yen(d)}` : ''}</span></div>`;
  }).join('');
  const v = await sheet(`<h2>月ごとにまとめて入力</h2>
    <p class="muted">分類ごとに、その月の合計を入れます（レシートを1枚ずつ入れなくてよい）。式も可（例: 3200+1580）。空にするとまとめの金額を消します。日ごとに入れた明細はそのまま残り、合計に足されます。</p>
    <div class="field"><label>月</label><input type="month" id="bk-ym" value="${ym}"></div>
    <div id="bk-rows">${rowsHtml(ym)}</div>
    <div class="total-line" id="bk-total"></div>
    <p class="err" hidden></p>
    <div class="btn-row end"><button class="btn" data-cancel>キャンセル</button><button class="btn primary" data-ok>${icon('ti-check')}保存</button></div>`,
  (el, done) => {
    const total = () => {
      let t = 0;
      el.querySelectorAll('[data-cat]').forEach(i => { const v = parseYen(i.value); if (!Number.isNaN(v)) t += v; });
      const d = cats().reduce((a, c) => a + dailyOf(c.title, ym), 0);
      el.querySelector('#bk-total').innerHTML = `${ymLabel(ym)}の生活費 <b>${yenU(t + d)}</b>${d ? `<span class="tiny">（まとめ ${yen(t)}＋明細 ${yen(d)}）</span>` : ''}`;
    };
    el.querySelector('#bk-ym').addEventListener('change', e => { if (!e.target.value) return; ym = e.target.value; el.querySelector('#bk-rows').innerHTML = rowsHtml(ym); total(); });
    el.addEventListener('input', e => { if (e.target.dataset.cat) total(); });
    el.addEventListener('keydown', e => {
      if (e.key !== 'Enter' || !e.target.dataset.cat) return;
      e.preventDefault();
      const all = [...el.querySelectorAll('[data-cat]')]; const i = all.indexOf(e.target);
      (all[i + 1] || el.querySelector('[data-ok]')).focus();
    });
    el.querySelector('[data-ok]').addEventListener('click', () => {
      const out = {};
      for (const i of el.querySelectorAll('[data-cat]')) {
        const v = parseYen(i.value);
        if (Number.isNaN(v)) { const er = el.querySelector('.err'); er.hidden = false; er.textContent = `${i.dataset.cat} は数字で入れてください`; i.focus(); return; }
        out[i.dataset.cat] = Math.round(v);
      }
      done({ ym, out });
    });
    total();
    el.querySelector('[data-cat]')?.focus();
  });
  if (!v) return;
  let n = 0;
  for (const [cat, amount] of Object.entries(v.out)) {
    const r = monthlyOf(cat, v.ym);
    if (!amount) { if (r) { remove(r.id, false); n++; } continue; }
    if (r && r.amount === amount) continue;
    put(r ? { ...r, amount, extra: { ...r.extra, source: 'monthly', note: '' } } : { id: `m-sp-${cat}-${v.ym}`, type: 'spend', date: `${v.ym}-01`, amount, extra: { cat, note: '', source: 'monthly' } }, false);
    n++;
  }
  save();
  ui.ym = v.ym; saveUi();
  toast(n ? `${ymLabel(v.ym)}の生活費を保存しました（${n}分類）` : '変更はありません');
  changed();
}
async function editSpend(id) {
  const r = byId(id);
  const v = await form('支出を直す', [
    { k: 'date', label: '日付', type: 'date', value: r.date },
    { k: 'cat', label: '分類', type: 'select', options: [...new Set([...cats().map(c => c.title), r.extra.cat])], value: r.extra.cat },
    { k: 'amount', label: '金額', type: 'yen', value: r.amount },
    { k: 'note', label: 'メモ', value: r.extra.note || '' },
  ], { del: true });
  if (!v) return;
  if (v.__delete) { remove(id); toast('削除しました'); return changed(); }
  put({ ...r, date: v.date, amount: v.amount, extra: { ...r.extra, cat: v.cat, note: v.note } });
  changed();
}
// ================= 固定費 =================
function viewFixed() {
  const s = S();
  let html = topbar('固定費');
  html += `<div class="total-line">固定費の合計 <b>${yenU(s.fixedTotal)}</b> / 月　<span class="tiny">年 ${yen(s.fixedTotal * 12)} 円</span></div>`;
  const groups = [...new Set([...FIXED_GROUPS, ...Object.keys(s.fixedGroups)])].filter(g => s.fixedGroups[g]);
  for (const g of groups) {
    const items = s.fixedGroups[g].sort((a, b) => (a.extra.order ?? 99) - (b.extra.order ?? 99));
    const sum = items.reduce((a, f) => a + fixedMonthly(f), 0);
    html += `<div class="card"><div class="card-t">${icon(groupIcon(g))}${h(g)}<span class="grow"></span><span class="tiny">月 ${yen(sum)} 円</span></div><div class="rows">
      ${items.map(f => `<button class="row" data-act="edit-fixed" data-id="${f.id}"><span class="t">${h(f.title)}${f.extra.note ? `<span class="tiny"> ${h(f.extra.note)}</span>` : ''}</span>
        ${(f.extra.months || 1) > 1 ? `<span class="tiny">${yen(f.amount)}円 ÷ ${f.extra.months}か月</span>` : ''}<b>${yen(fixedMonthly(f))}</b></button>`).join('')}</div></div>`;
  }
  html += `<div class="btn-row"><button class="btn primary" data-act="add-fixed">${icon('ti-plus')}固定費を追加</button></div>
    <p class="tiny" style="margin-top:12px">年払い・2年ごとの更新料などは「金額」に1回分、「何か月分か」に12や24を入れると月割りで計算します（例: 15000 ÷ 24）。<br>投資信託・積立など毎月決まって出ていくものもここに入れます。乗り物の費用は「乗り物」タブへ。</p>`;
  return html;
}
const groupIcon = g => ({ '住まい': 'ti-home', '通信': 'ti-wifi', '保険': 'ti-shield-check', 'サブスク': 'ti-repeat', '貯蓄・投資': 'ti-trending-up' }[g] || 'ti-receipt');
async function editFixed(id, vehicleName = '') {
  const r = id ? byId(id) : { type: 'fixed', title: '', amount: '', extra: { months: 1, group: vehicleName ? '' : 'その他', vehicle: vehicleName } };
  const veh = r.extra.vehicle;
  const fields = [
    { k: 'title', label: '名前', value: r.title, list: veh ? ['ローン', '任意保険', '車検', '自動車税', 'エンジンオイル', 'オイルフィルター', 'タイヤ', '駐車場'] : ['家賃', '駐車場', 'インターネット', '携帯通信料', '生命保険', '投資信託'] },
    { k: 'amount', label: '金額（1回分）', type: 'yen', value: r.amount, hint: '式も可 例: 4400*4' },
    { k: 'months', label: '何か月分の金額か', type: 'yen', unit: 'か月', value: r.extra.months || 1, hint: '毎月=1、年払い=12、2年ごと=24' },
  ];
  if (!veh) fields.push({ k: 'group', label: '分類', type: 'select', options: [...new Set([...FIXED_GROUPS, r.extra.group || 'その他'])], value: r.extra.group || 'その他' });
  fields.push({ k: 'note', label: 'メモ', value: r.extra.note || '' });
  const v = await form(id ? (veh ? `${veh} の費用を直す` : '固定費を直す') : (veh ? `${veh} の費用を追加` : '固定費を追加'), fields, { del: !!id });
  if (!v) return;
  if (v.__delete) { remove(id); toast('削除しました'); return changed(); }
  if (!v.title) return toast('名前を入れてください');
  put({ ...r, title: v.title, amount: v.amount, extra: { ...r.extra, months: Math.max(1, v.months || 1), group: v.group ?? r.extra.group, note: v.note, order: r.extra.order ?? 99 } });
  changed();
}

// ================= 乗り物 =================
function viewVehicle() {
  const s = S();
  let html = topbar('乗り物');
  html += `<div class="total-line">家計に入れている乗り物の費用 <b>${yenU(s.vehicleTotal)}</b> / 月</div>`;
  if (!s.vehicles.length) html += `<div class="card empty-card">${icon('ti-car')}<p>乗り物はまだありません。</p><p class="muted">Excel の家計表、またはのりもの維持費のバックアップから取り込めます。</p></div>`;
  for (const v of s.vehicles) {
    const rec = byId(v.id), ex = rec.extra;
    html += `<div class="card veh ${v.include && v.payer !== 'other' ? '' : 'off'}"><div class="card-t">${icon(/MC|バイク|二輪/i.test(v.name) ? 'ti-motorbike' : 'ti-car')}${h(v.name)}<span class="grow"></span><b class="veh-m">${yen(v.monthly)} 円/月</b></div>
      <div class="btn-row">
        <label class="check"><input type="checkbox" data-act="veh-include" data-id="${v.id}" ${v.include ? 'checked' : ''} ${v.payer === 'other' ? 'disabled' : ''}> 家計の計算に含める</label>
        <label class="check"><input type="checkbox" data-act="veh-other" data-id="${v.id}" ${v.payer === 'other' ? 'checked' : ''}> 自分は払っていない${ex.payerNote ? `（${h(ex.payerNote)}）` : ''}</label>
      </div>
      ${(ex.actualMonthly || ex.loanMonthly) ? `<div class="seg2 veh-use"><button class="${v.useActual ? '' : 'active'}" data-act="veh-use" data-use="plan" data-id="${v.id}">予定の金額 ${yen(v.plan)}</button><button class="${v.useActual ? 'active' : ''}" data-act="veh-use" data-use="actual" data-id="${v.id}">実績 ${yen(v.actual)}</button></div>` : ''}
      ${ex.source === 'norimono' ? `<div class="note-box tiny">のりもの維持費: 維持費 月 ${yen(ex.actualMonthly)} 円（直近${ex.actualMonths}か月の平均・ガソリン代は生活費で計算）${ex.loanMonthly ? `、ローン返済 月 ${yen(ex.loanMonthly)} 円（残高 ${yen(ex.loanBalance)} 円${ex.loanEnd ? `・${ex.loanEnd.slice(0, 7).replace('-', '年')}月まで` : ''}）` : ''}　取り込み ${new Date(ex.importedAt).toLocaleDateString('ja-JP')}</div>` : ''}
      ${ex.excelLoan ? `<div class="tiny" style="margin:6px 0">ローン: ${yen(ex.excelLoan.amount)} 円・年利 ${(ex.excelLoan.rate * 100).toFixed(2)}%・${ex.excelLoan.years}年、支払い済み ${ex.excelLoan.paidCount} 回（残り約 ${yen(ex.excelLoan.balance)} 円）</div>` : ''}
      <div class="rows">${v.items.sort((a, b) => (a.extra.order ?? 99) - (b.extra.order ?? 99)).map(f => `<button class="row" data-act="edit-fixed" data-id="${f.id}"><span class="t">${h(f.title)}${f.extra.note ? `<span class="tiny"> ${h(f.extra.note)}</span>` : ''}</span>${(f.extra.months || 1) > 1 ? `<span class="tiny">${yen(f.amount)}円 ÷ ${f.extra.months}か月</span>` : ''}<b>${yen(fixedMonthly(f))}</b></button>`).join('')}</div>
      <div class="btn-row end"><button class="btn sm danger" data-act="del-vehicle" data-id="${v.id}">${icon('ti-trash')}乗り物を削除</button><span class="grow"></span><button class="btn sm" data-act="add-veh-item" data-name="${h(v.name)}">${icon('ti-plus')}費用を追加</button></div></div>`;
  }
  html += `<div class="btn-row"><button class="btn" data-act="add-vehicle">${icon('ti-plus')}乗り物を追加</button><button class="btn" data-act="imp-norimono">${icon('ti-refresh')}のりもの維持費から取り込む</button></div>
    <p class="tiny" style="margin-top:12px">「予定の金額」は上の費用（保険・車検・税金などの月割り）の合計、「実績」はのりもの維持費に記録した直近の維持費とローン返済です。ガソリン代・高速代は生活費（支出）で数えます。</p>`;
  return html;
}

// ================= 収入・貯金 =================
function viewIncome() {
  const inc = incomeByMonth(state.records);
  const s = S();
  const list = live('income').sort((a, b) => b.date.localeCompare(a.date));
  const yms = Object.keys(inc).sort().reverse();
  let html = topbar('収入・貯金');
  html += `<div class="total-line">手取りの月平均 <b>${yenU(s.incomeAvg)}</b>　<span class="tiny">平均に使う月数は設定で変えられます</span></div>`;
  html += `<div class="btn-row" style="margin-bottom:12px"><button class="btn primary" data-act="add-income">${icon('ti-plus')}収入を入れる</button><button class="btn" data-act="imp-annual">${icon('ti-coin-yen')}年収計算表から取り込む</button></div>`;
  html += `<div class="card"><div class="card-t">${icon('ti-wallet')}月ごとの手取り</div>${yms.length ? `<div class="rows">${yms.map(ym => {
    const o = inc[ym]; const recs = list.filter(r => ymOf(r.date) === ym);
    return `<div class="row static"><span class="d">${ymLabel(ym)}</span><span class="badge ${o.source === 'annual' ? 'b-annual' : ''}">${o.source === 'annual' ? '年収計算表' : o.source === 'excel' ? 'Excel' : '手入力'}</span>
      <span class="t tiny">${o.bonus ? `賞与 ${yen(o.bonus)}` : ''}${o.other ? ` その他 ${yen(o.other)}` : ''}</span><b>${yen(o.total)}</b>
      <span class="row-acts">${recs.map(r => `<button class="link" data-act="edit-income" data-id="${r.id}" title="${h(r.extra.note || '')}">${h(r.extra.kind)}${r.extra.source === 'annual' ? '' : ''}</button>`).join(' ')}</span></div>`;
  }).join('')}</div>` : '<p class="muted">まだありません。</p>'}
    <p class="tiny">年収計算表から取り込んだ月は、Excel や手入力の給与より年収計算表の金額を優先します（手入力の「その他」は足します）。</p></div>`;
  const sav = live('saving').sort((a, b) => b.date.localeCompare(a.date) || b.updatedAt - a.updatedAt);
  html += `<div class="card"><div class="card-t">${icon('ti-pig-money')}貯金の残高<span class="grow"></span><button class="btn sm" data-act="add-saving">${icon('ti-plus')}記録</button></div>
    ${sav.length ? `<div class="rows">${sav.map((r, i) => { const prev = sav[i + 1]; return `<button class="row" data-act="edit-saving" data-id="${r.id}"><span class="d">${savDate(r)}</span><span class="t tiny">${h(r.extra.note && r.extra.note !== 'Excel から' ? r.extra.note : '')}${prev ? ` 前回から ${signed(r.amount - prev.amount)}` : ''}</span><b>${yen(r.amount)}</b></button>`; }).join('')}</div>` : '<p class="muted">給料日の前や月末などに、口座の残高を日付つきで記録してください。見込みとくらべられます。</p>'}</div>`;
  return html;
}
async function editIncome(id) {
  const r = id ? byId(id) : { type: 'income', date: thisYm() + '-01', amount: '', extra: { kind: '給与', source: 'manual' } };
  const v = await form(id ? '収入を直す' : '収入を入れる', [
    { k: 'ym', label: '月', type: 'month', value: ymOf(r.date) },
    { k: 'kind', label: '種類', type: 'select', options: ['給与', '賞与', 'その他'], value: r.extra.kind },
    { k: 'amount', label: '手取り', type: 'yen', value: r.amount },
    { k: 'note', label: 'メモ', value: r.extra.note || '' },
  ], { del: !!id, note: r.extra.source === 'annual' ? '年収計算表から取り込んだ金額です。もう一度取り込むと上書きされます。' : '' });
  if (!v) return;
  if (v.__delete) { remove(id); return changed(); }
  if (!v.ym) return toast('月を入れてください');
  put({ ...r, date: v.ym + '-01', amount: v.amount, extra: { ...r.extra, kind: v.kind, note: v.note, source: r.extra.source === 'annual' ? 'annual' : 'manual' } });
  changed();
}
/** 貯金の記録の日付の表示。Excel から取り込んだ月だけの記録は「2024年5月」 */
const savDate = r => r.extra?.monthOnly || r.monthOnly ? ymLabel(ymOf(r.date)) : r.date.replace(/^(\d{4})-(\d{2})-(\d{2})$/, (_, y, m, d) => `${y}/${Number(m)}/${Number(d)}`);
async function editSaving(id) {
  const r = id ? byId(id) : { type: 'saving', date: todayStr(), amount: '', extra: {} };
  const v = await form(id ? '貯金の残高を直す' : '貯金の残高を記録', [
    { k: 'date', label: '日付', type: 'date', value: r.date, hint: 'この日の残高' },
    { k: 'amount', label: '残高', type: 'yen', value: r.amount },
    { k: 'note', label: 'メモ', value: r.extra.note || '', hint: '口座名など' },
  ], { del: !!id });
  if (!v) return;
  if (v.__delete) { remove(id); return changed(); }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v.date)) return toast('日付を入れてください');
  // 日付を変えたら「月だけ」の印は外す
  const extra = { ...r.extra, note: v.note };
  if (v.date !== r.date) delete extra.monthOnly;
  put({ ...r, date: v.date, amount: v.amount, extra });
  changed();
}

// ================= 設定 =================
function viewSettings() {
  const st = settings();
  const L = state.links;
  let html = topbar('設定');
  html += `<div class="card"><div class="card-t">${icon('ti-file-import')}取り込み</div>
    <div class="imp"><div><b>家計表の Excel</b><p class="tiny">「予想」「リアル」シートの固定費・変動費・乗り物・手取り、分類ごとのシート、貯金予想図、ローン計算を読みます。何度取り込んでも重なりません。</p></div><button class="btn" data-act="imp-excel">${icon('ti-file-spreadsheet')}選ぶ</button></div>
    <div class="imp"><div><b>年収計算表（手取り）</b><p class="tiny">給与明細の手取りを月ごとの収入にします。${host ? 'Windows版は同じフォルダの年収計算表のデータを直接読めます。' : 'Windows版の income_data.json か、Web版のバックアップ（設定 → バックアップ）を選びます。'}${L.annual.lastAt ? `<br>前回: ${new Date(L.annual.lastAt).toLocaleString('ja-JP')}` : ''}</p></div>
      <div class="btn-col tight">${host ? `<button class="btn primary" data-act="imp-annual-host">${icon('ti-folder')}同じフォルダから</button>` : ''}<button class="btn" data-act="imp-annual">${icon('ti-file')}ファイルを選ぶ</button>${L.annual.url ? `<button class="btn" data-act="pull-annual">${icon('ti-cloud-download')}同期先から</button>` : ''}</div></div>
    <div class="imp"><div><b>のりもの維持費（乗り物の費用・ローン）</b><p class="tiny">乗り物ごとの直近12か月の維持費（燃料を除く）とローンの返済額を取り込みます。のりもの維持費の「バックアップを保存」で作った JSON を選びます。${L.norimono.lastAt ? `<br>前回: ${new Date(L.norimono.lastAt).toLocaleString('ja-JP')}` : ''}</p></div>
      <div class="btn-col tight"><button class="btn" data-act="imp-norimono">${icon('ti-file')}ファイルを選ぶ</button>${L.norimono.url ? `<button class="btn" data-act="pull-norimono">${icon('ti-cloud-download')}同期先から</button>` : ''}</div></div>
    <details class="tiny"><summary>年収計算表・のりもの維持費の同期先から直接読む（上級者向け）</summary>
      <p>それぞれのアプリの設定にある同期の URL と合言葉を入れると、ファイルを経由せずに読めます。この端末だけに保存し、家計簿の同期では送りません。</p>
      ${['annual', 'norimono'].map(k => `<div class="field"><label>${k === 'annual' ? '年収計算表' : 'のりもの維持費'} の URL・合言葉</label><div class="two"><input data-link="${k}" data-f="url" value="${h(L[k].url)}" placeholder="https://script.google.com/…"><input data-link="${k}" data-f="token" value="${h(L[k].token)}" placeholder="合言葉" type="password"></div></div>`).join('')}
    </details></div>`;
  html += `<div class="card"><div class="card-t">${icon('ti-adjustments')}計算</div>
    <div class="field"><label>手取り・生活費の平均に使う月数</label><select data-set="avgMonths">${[[3, '直近3か月'], [6, '直近6か月'], [12, '直近12か月'], [24, '直近24か月'], [0, '全期間']].map(([v, l]) => `<option value="${v}" ${Number(st.avgMonths ?? 12) === v ? 'selected' : ''}>${l}</option>`).join('')}</select></div>
    <p class="tiny">今月はまだ途中なので、先月までのデータで平均します。</p></div>`;
  html += `<div class="card"><div class="card-t">${icon('ti-cloud')}端末どうしの同期（Google スプレッドシート）</div>
    <p class="tiny">スマホとパソコンで同じデータを使うときに設定します。年収計算表と同じ方法で、家計簿用の Apps Script を別に作ってください（gas/Code.gs）。</p>
    <div class="field"><label>Apps Script の URL</label><input id="sync-url" value="${h(state.sync.url)}" placeholder="https://script.google.com/macros/s/…/exec"></div>
    <div class="field"><label>合言葉</label><input id="sync-token" type="password" value="${h(state.sync.token)}"></div>
    <div class="btn-row"><button class="btn primary" data-act="sync-save">${icon('ti-device-floppy')}保存して同期</button>${syncConfigured() ? `<button class="btn" data-act="sync-qr">${icon('ti-qrcode')}別の端末へ QR で渡す</button>` : ''}</div>
    ${state.sync.error ? `<p class="err">${h(state.sync.error)}</p>` : ''}${state.sync.lastSyncAt ? `<p class="tiny">最後の同期: ${new Date(state.sync.lastSyncAt).toLocaleString('ja-JP')}</p>` : ''}</div>`;
  html += `<div class="card"><div class="card-t">${icon('ti-database')}バックアップ</div>
    <div class="btn-row"><button class="btn" data-act="backup">${icon('ti-download')}バックアップを保存</button><button class="btn" data-act="restore">${icon('ti-upload')}バックアップから戻す</button></div>
    <p class="tiny">${host ? 'Windows版は、データを exe と同じフォルダの kakeibo_data.json にも自動で保存しています。' : 'データはこの端末（ブラウザ）の中に保存しています。'}</p></div>`;
  html += `<p class="tiny center">家計簿 v${APP_VERSION}${host ? '（Windows版）' : ''}</p>`;
  return html;
}

// ================= 取り込み =================
async function readFileText(file) { return await file.text(); }
async function importFile(file) {
  if (/\.xlsx?$|\.xlsm$/i.test(file.name)) return importExcel(file);
  let obj;
  try { obj = JSON.parse(await readFileText(file)); } catch { return alertBox('読み込めません', `${file.name} は JSON でも Excel でもありません。`); }
  if (obj?.app === 'household-book') {
    if (!await confirmBox('バックアップから戻す', `${file.name} の内容で、今のデータを置き換えます。`, '置き換える', 'danger')) return;
    importBackup(obj); toast('バックアップから戻しました'); return changed();
  }
  if (isAnnualData(obj)) return importAnnualObj(obj);
  if (isNorimonoData(obj)) return importNorimonoObj(obj);
  return alertBox('読み込めません', '家計簿・年収計算表・のりもの維持費のどのデータでもありません。');
}
async function importExcel(file) {
  busy('Excel を読み込み中…');
  let p;
  try {
    const XLSX = await loadXLSX();
    const wb = XLSX.read(await file.arrayBuffer(), { cellDates: true, cellFormula: true });
    p = parseWorkbook(wb, XLSX);
  } catch (e) { busy(); return alertBox('読み込めません', e.message); }
  busy();
  const lines = [
    `固定費 ${p.fixed.length}項目（月 ${yen(p.fixed.reduce((a, f) => a + f.amount / f.months, 0))} 円）`,
    `変動費の分類 ${p.cats.length}（${p.cats.map(c => c.name).join('・')}）、月ごとの支出 ${p.spends.length}件`,
    `乗り物 ${p.vehicles.map(v => `${v.name}（${v.items.length}項目${v.payer === 'other' ? '・自分は払っていない' : v.include ? '' : '・計算に含めない'}）`).join('、') || 'なし'}`,
    `手取り ${p.incomes.length}か月${p.incomes.length ? `（${p.incomes[0].ym}〜${p.incomes[p.incomes.length - 1].ym}）` : ''}`,
    `貯金の残高 ${p.savings.length}か月${p.start ? `、開始 ${p.start.ym} ${yen(p.start.amount)} 円` : ''}`,
    ...(p.loans || []).map(l => `ローン ${l.vehicle}: ${yen(l.amount)} 円、${l.paidCount}回 支払い済み`),
    ...p.warnings,
  ];
  if (!await confirmBox('Excel を取り込む', `${file.name}\n\n${lines.join('\n')}\n\n同じ項目・同じ月は上書きします。`, '取り込む')) return;
  const c = applyExcel(p);
  toast(`取り込みました（固定費 ${c.fixed}・支出 ${c.spends}・手取り ${c.incomes}か月）`);
  changed();
}
async function importAnnualObj(obj) {
  let list;
  try { list = annualIncomes(obj); } catch (e) { return alertBox('読み込めません', e.message); }
  if (!list.length) return alertBox('給与明細がありません', '年収計算表に給与明細が登録されていません。');
  const first = list[0].ym, last = list[list.length - 1].ym;
  const recent = list.filter(x => x.kind === '給与').slice(-3).map(x => `${x.ym} ${yen(x.amount)}円`).join('\n');
  if (!await confirmBox('年収計算表から取り込む', `給与明細の手取り ${list.length}件（${first}〜${last}）\n\n最近の給与:\n${recent}\n\n取り込んだ月は Excel や手入力の給与より優先します。`, '取り込む')) return;
  applyAnnual(list);
  state.links.annual.lastAt = Date.now(); saveLinks();
  toast(`年収計算表の手取り ${list.length}件を取り込みました`);
  changed();
}
async function importNorimonoObj(obj) {
  const list = norimonoVehicles(obj, 12);
  if (!list.length) return alertBox('乗り物がありません', 'のりもの維持費のデータに乗り物が見つかりません。');
  const msg = list.map(v => `${v.name}: 維持費 月 ${yen(v.actualMonthly)} 円（${v.months}か月平均）${v.loanMonthly ? `＋ローン 月 ${yen(v.loanMonthly)} 円` : ''}`).join('\n');
  if (!await confirmBox('のりもの維持費から取り込む', `${msg}\n\n名前が同じ乗り物は「実績」で計算するようにします。新しい乗り物は「計算に含めない」で追加します。`, '取り込む')) return;
  const r = applyNorimono(list);
  state.links.norimono.lastAt = Date.now(); saveLinks();
  toast(`${r.count}台を取り込みました${r.added.length ? `（新しく追加: ${r.added.join('・')}）` : ''}`);
  changed();
}

// Windows版: exe と同じフォルダの年収計算表のデータを読んでもらう
const hostWaiters = {};
if (host) {
  host.addEventListener('message', e => {
    const m = e.data || {};
    if (m.type && hostWaiters[m.type]) { hostWaiters[m.type](m); delete hostWaiters[m.type]; }
  });
}
const askHost = (type, extra = {}) => new Promise(resolve => { hostWaiters[type] = resolve; host.postMessage({ type, ...extra }); });

// ================= 描画・配線 =================
const VIEWS = { home: viewHome, spend: viewSpend, fixed: viewFixed, vehicle: viewVehicle, income: viewIncome, settings: viewSettings };
function render() {
  if (!VIEWS[ui.view]) ui.view = 'home';
  document.querySelectorAll('#nav button[data-view]').forEach(b => b.classList.toggle('active', b.dataset.view === ui.view));
  $main.innerHTML = VIEWS[ui.view]();
}

$main.addEventListener('click', async e => {
  const cat = e.target.closest('[data-cat]');
  if (cat) { ui.cat = cat.dataset.cat; saveUi(); $main.querySelectorAll('[data-cat]').forEach(b => b.classList.toggle('active', b === cat)); $main.querySelector('[name=amount]')?.focus(); return; }
  const a = e.target.closest('[data-act]');
  if (!a || a.tagName === 'INPUT') return;
  const id = a.dataset.id;
  switch (a.dataset.act) {
    case 'to-settings': return go('settings');
    case 'go-fixed': return go('fixed');
    case 'sync': syncNow().then(() => { render(); toast('同期しました'); }).catch(err => toast(err.message)); render(); return;
    case 'ym-prev': ui.ym = addMonths(ui.ym, -1); saveUi(); return render();
    case 'ym-next': ui.ym = addMonths(ui.ym, 1); saveUi(); return render();
    case 'open-month': ui.ym = a.dataset.ym; return go('spend');
    case 'edit-spend': return editSpend(id);
    case 'month-bulk': return monthBulk();
    case 'edit-cats': return editCatsDialog();
    case 'add-fixed': return editFixed(null);
    case 'edit-fixed': return editFixed(id);
    case 'add-veh-item': return editFixed(null, a.dataset.name);
    case 'veh-use': { const r = byId(id); put({ ...r, extra: { ...r.extra, use: a.dataset.use } }); return changed(); }
    case 'add-vehicle': {
      const v = await form('乗り物を追加', [{ k: 'name', label: '名前', value: '' }]);
      if (!v?.name) return;
      if (vehicles().some(x => x.title === v.name)) return toast('同じ名前の乗り物があります');
      put({ type: 'vehicle', id: 'veh-' + v.name, title: v.name, extra: { include: true, payer: 'self', use: 'plan', order: vehicles().length } });
      return changed();
    }
    case 'del-vehicle': {
      const r = byId(id);
      const items = live('fixed').filter(f => f.extra.vehicle === r.title);
      if (!await confirmBox('乗り物を削除', `${r.title} と、その費用 ${items.length}項目を削除します。`, '削除する', 'danger')) return;
      remove([id, ...items.map(f => f.id)]); return changed();
    }
    case 'add-income': return editIncome(null);
    case 'edit-income': return editIncome(id);
    case 'add-saving': return editSaving(null);
    case 'edit-saving': return editSaving(id);
    case 'imp-excel': { const [f] = await pickFiles('.xlsx,.xlsm,.xls'); if (f) importExcel(f); return; }
    case 'imp-annual': { const [f] = await pickFiles('.json,application/json'); if (f) importFile(f); return; }
    case 'imp-norimono': { const [f] = await pickFiles('.json,application/json'); if (f) importFile(f); return; }
    case 'imp-annual-host': {
      const m = await askHost('readAnnual');
      if (!m.ok) return alertBox('見つかりません', m.error || '年収計算表のデータが見つかりません。');
      return importAnnualObj(JSON.parse(m.json));
    }
    case 'pull-annual': case 'pull-norimono': {
      const k = a.dataset.act === 'pull-annual' ? 'annual' : 'norimono';
      busy('読み込み中…');
      try {
        const recs = await pullRecords(state.links[k], k === 'annual' ? 'annual-income-calc' : 'jb7-running-cost');
        busy();
        return k === 'annual' ? importAnnualObj({ app: 'annual-income-calc', records: recs }) : importNorimonoObj({ app: 'norimono-cost', records: recs });
      } catch (err) { busy(); return alertBox('読み込めません', err.message); }
    }
    case 'sync-save': {
      state.sync.url = document.getElementById('sync-url').value.trim();
      state.sync.token = document.getElementById('sync-token').value.trim();
      saveSync();
      if (!syncConfigured()) { toast('同期をオフにしました'); return render(); }
      busy('同期中…');
      try { const r = await syncNow(); busy(); toast(`同期しました（送信 ${r.pushed}件・受信 ${r.pulled}件）`); } catch (err) { busy(); toast(err.message); }
      return render();
    }
    case 'sync-qr': {
      const link = syncLink(state.sync.url, state.sync.token);
      const svg = await qrSvg(link).catch(err => `<p class="err">${h(err.message)}</p>`);
      return sheet(`<h2>別の端末へ渡す</h2><div class="qr-box">${svg}</div><p class="tiny">もう一方の端末のカメラで読み取ると、同期の設定が入った家計簿が開きます。合言葉が入っているので、人に見せないでください。</p><div class="btn-row end"><button class="btn" data-cancel>閉じる</button></div>`);
    }
    case 'backup': {
      const d = new Date();
      return download(`kakeibo_backup_${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}.json`, exportBackup());
    }
    case 'restore': { const [f] = await pickFiles('.json,application/json'); if (f) importFile(f); return; }
  }
});
$main.addEventListener('change', e => {
  const t = e.target;
  if (t.dataset.act === 'veh-include' || t.dataset.act === 'veh-other') {
    const r = byId(t.dataset.id);
    const patch = t.dataset.act === 'veh-include' ? { include: t.checked } : { payer: t.checked ? 'other' : 'self', include: t.checked ? false : r.extra.include };
    put({ ...r, extra: { ...r.extra, ...patch } }); return changed();
  }
  if (t.dataset.set === 'avgMonths') { setSettings({ avgMonths: Number(t.value) }); return changed(); }
  if (t.dataset.link) { state.links[t.dataset.link][t.dataset.f] = t.value.trim(); saveLinks(); return render(); }
});
$main.addEventListener('submit', e => {
  const f = e.target.closest('[data-form=spend]');
  if (!f) return;
  e.preventDefault();
  const amount = parseYen(f.elements.amount.value);
  if (!amount || Number.isNaN(amount)) { toast('金額を入れてください'); f.elements.amount.focus(); return; }
  const cat = ui.cat || cats()[0]?.title || 'その他';
  const date = f.elements.date.value || todayStr();
  put({ type: 'spend', date, amount, extra: { cat, note: f.elements.note.value.trim(), source: 'manual' } });
  ui.ym = ymOf(date); saveUi();
  toast(`${cat} ${yen(amount)} 円を追加しました`);
  changed();
  $main.querySelector('[name=amount]')?.focus();
});

async function editCatsDialog() {
  const v = await sheet(`<h2>変動費の分類</h2><p class="muted">1行に1つ。上から順に並びます。消した分類に入っている支出は消えません。</p>
    <div class="field"><textarea rows="12" id="cat-text">${h(cats().map(c => c.title).join('\n'))}</textarea></div>
    <div class="btn-row end"><button class="btn" data-cancel>キャンセル</button><button class="btn primary" data-ok>保存</button></div>`,
  (el, done) => el.querySelector('[data-ok]').addEventListener('click', () => done(el.querySelector('#cat-text').value)));
  if (v == null) return;
  const names = [...new Set(v.split('\n').map(s => s.trim()).filter(Boolean))];
  if (!names.length) return toast('分類を1つ以上入れてください');
  const now = cats();
  remove(now.filter(c => !names.includes(c.title)).map(c => c.id), false);
  names.forEach((n, i) => { const c = now.find(x => x.title === n); if (c) put({ ...c, extra: { ...c.extra, order: i } }, false); else { ensureCat(n); const r = live('cat').find(x => x.title === n); put({ ...r, extra: { ...r.extra, order: i } }, false); } });
  save();
  if (!names.includes(ui.cat)) ui.cat = names[0];
  changed();
}

// ---------- ドラッグ＆ドロップ ----------
const $drop = document.getElementById('drop');
let dragDepth = 0;
window.addEventListener('dragenter', e => { if (e.dataTransfer?.types?.includes('Files')) { dragDepth++; $drop.hidden = false; } });
window.addEventListener('dragleave', () => { if (--dragDepth <= 0) { dragDepth = 0; $drop.hidden = true; } });
window.addEventListener('dragover', e => e.preventDefault());
window.addEventListener('drop', async e => {
  e.preventDefault(); dragDepth = 0; $drop.hidden = true;
  for (const f of e.dataTransfer?.files || []) await importFile(f);
});

// ---------- 起動 ----------
load();
// QR のリンクから開いたら同期設定を入れる
const fromLink = parseSyncLink(location.hash);
if (fromLink) {
  state.sync.url = fromLink.url; state.sync.token = fromLink.token; saveSync();
  history.replaceState(null, '', location.pathname);
  setTimeout(() => toast('同期の設定を入れました'), 300);
}
onSyncChange(() => { const p = document.querySelector('.sync-pill'); if (p) p.outerHTML = syncPill(); });
render();
if (syncConfigured()) syncNow().then(r => { if (r?.pulled) render(); }).catch(() => {});
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') flushSync(); });
if ('serviceWorker' in navigator && location.protocol === 'https:' && !host) navigator.serviceWorker.register('sw.js').catch(() => {});
