/* 納品価格帳 — 弥生販売の台帳と個別価格表を読み込み、端末内で動く配達用アプリ */
'use strict';
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"]/g, m => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[m]));
const yen = n => (n == null || n === '') ? '' : Math.round(n).toLocaleString('ja-JP');
const store = {
  get(k, d) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); return true; } catch (e) { return false; } }
};
try { navigator.storage && navigator.storage.persist && navigator.storage.persist(); } catch (e) {}

let DB = store.get('nh.data', null);          // {customers, products, indiv, importedAt, files}
let SET = store.get('nh.settings', { jodaiKeywords: ['Aコープ', 'ロッキー'] });
if (!Array.isArray(SET.hidden)) SET.hidden = [];
if (!SET.custProds || typeof SET.custProds !== 'object') SET.custProds = {};
if (!Array.isArray(SET.deliv)) SET.deliv = [];                     // 配達先（空なら全部の得意先を一覧に出す）
if (!Array.isArray(SET.areaOrder)) SET.areaOrder = [];              // 自分で決めたカテゴリの順番（空なら初期の順）
if (!SET.pins || typeof SET.pins !== 'object') SET.pins = {};       // 上に固定した店（得意先コード→固定した時刻。早い順に上から並ぶ）
if (!SET.memoFix || typeof SET.memoFix !== 'object') SET.memoFix = {}; // 価格帳で直したメモ（得意先コード→文章。空文字なら出さない）。弥生より優先
if (!SET.areaFix || typeof SET.areaFix !== 'object') SET.areaFix = {}; // 価格帳で直した地域（得意先コード→地域名）。弥生より優先
if (!Array.isArray(SET.removed)) SET.removed = [];                 // タブレットで一覧から外した得意先（閉業など）
if (!Array.isArray(SET.chains)) SET.chains = ['Aコープ', 'ロッキー']; // 地域とは別のタブにまとめるチェーン店
// 初期設定で「よく使う商品」に出さない商品（2026-10-29 指定の商品台帳でグレーの商品）。1回だけ追加する。
const DEFAULT_HIDDEN = '10,1010,1011,1012,1013,1014,1016,1018,1020,1024,1028,1029,1030,1036,1037,1038,1040,1080,1090,1091,1092,1093,1094,1095,1096,1097,1098,1099,1106,1110,1115,1120,1121,1122,1125,1130,1131,1135,1211,1212,1221,1222,20,2013,21,22,30,4018,4030,4031,4040,4050,4060,8001,9010,9020,9040,9050,1017,1027'.split(',');
// 1017・1027（18L）は 2026-10-29 に追加指定。
if ((SET.defaultHiddenApplied || 0) < 2) {
  SET.hidden = [...new Set([...SET.hidden, ...DEFAULT_HIDDEN])];
  SET.defaultHiddenApplied = 2;
  store.set('nh.settings', SET);
}
let LOCAL = store.get('nh.custLocal', []);     // タブレットで追加した得意先
let TEMP = store.get('nh.temp', {});           // 仮の価格 custCode -> {prodCode: {price, at}}
let SLIPS = store.get('nh.slips', []);        // saved delivery records
let DRAFT = store.get('nh.draft', {});        // custCode -> {qty:{code:n}, jodai:bool}
let UI = { area: store.get('nh.area', 'すべて'), q: '', sel: null, view: 'cust', mode: null, overlay: null, confirm: null, msg: null };

const TIER_IDX = { '上代': 0, '売上単価１': 1, '売上単価２': 2, '売上単価３': 3, '売上単価４': 4, '売上単価1': 1, '売上単価2': 2, '売上単価3': 3, '売上単価4': 4 };
const TIER_LABEL = ['上代（小売）', '単価１（一般）', '単価２（カナカン等）', '単価３（ロッキー等）', '単価４（道の駅）'];
const AREA_ORDER = ['富来', '門前', '志賀', '七尾', '羽咋', '金沢', '県外'];

/* ---------- 文字の正規化（ひらがな・カタカナ・半角を同一視） ---------- */
function norm(s) {
  s = String(s ?? '').normalize('NFKC').toLowerCase().replace(/[\s　・()（）]/g, '');
  return s.replace(/[ァ-ヶ]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0x60));
}

/* ---------- 端数処理 ---------- */
function roundBy(x, mode) {
  if (mode === '四捨五入') return Math.round(x);
  if (mode === '切り上げ') return Math.ceil(x - 1e-9);
  return Math.floor(x + 1e-9);
}

/* ---------- 読み込み ---------- */
function rowsOf(ws) { return XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true, blankrows: true }); }
function findHeader(rows, key) {
  for (let i = 0; i < Math.min(rows.length, 20); i++) if (rows[i] && rows[i].some(v => String(v ?? '').trim() === key)) return i;
  return -1;
}
function colOf(hdr, name) { return hdr.findIndex(v => String(v ?? '').trim() === name); }
const str = v => v == null ? '' : String(v).trim();
const num = v => { const n = Number(String(v ?? '').replace(/,/g, '')); return isFinite(n) ? n : 0; };

function parseCustomers(rows) {
  const h = findHeader(rows, '単価種類'); const hd = rows[h];
  const c = n => colOf(hd, n);
  const cA = c('分類１');
  const out = [];
  for (let i = h + 1; i < rows.length; i++) {
    const r = rows[i]; if (!r) continue;
    const code = str(r[c('コード')]); const name = str(r[c('名称')]);
    if (!code || !name) continue;
    out.push({
      code, name, kana: str(r[c('フリガナ')]), short: str(r[c('略称')]),
      zip: str(r[c('郵便番号')]), addr: [str(r[c('住所１')]), str(r[c('住所２')])].filter(Boolean).join(' '),
      tel: str(r[c('TEL')]), deal: str(r[c('取引区分')]), tier: str(r[c('単価種類')]),
      rate: num(r[c('掛率')]) || 100, area: cA >= 0 ? str(r[cA + 1]) : '',
      memo: str(r[c('メモ欄')]), amtRound: str(r[c('金額端数処理')]), taxRound: str(r[c('税端数処理')]),
      show: str(r[c('参照表示')]) !== '表示しない'
    });
  }
  return out;
}
function parseProducts(rows) {
  const h = findHeader(rows, '税抜上代'); const hd = rows[h];
  const c = n => colOf(hd, n);
  const pc = ['税抜上代', '税抜売上単価１', '税抜売上単価２', '税抜売上単価３', '税抜売上単価４'].map(c);
  const out = [];
  for (let i = h + 1; i < rows.length; i++) {
    const r = rows[i]; if (!r) continue;
    const code = str(r[c('コード')]); const name = str(r[c('名称')]);
    if (!code || !name) continue;
    const tax = str(r[c('課税区分')]);
    out.push({
      code, name, unit: str(r[c('単位')]), irisu: num(r[c('入数')]),
      p: pc.map(ix => ix >= 0 ? num(r[ix]) : 0),
      taxRate: tax.includes('軽') ? 8 : (tax.startsWith('課税') ? 10 : 0),
      show: str(r[c('参照表示')]) !== '表示しない' && !/^[×✕]/.test(name)
    });
  }
  return out;
}
function parseIndiv(rows) {
  const h = findHeader(rows, '得意先コード'); const hd = rows[h];
  const cc = colOf(hd, '得意先コード'), pc = colOf(hd, '商品コード');
  let vc = hd.findIndex(v => String(v ?? '').startsWith('個別価格'));
  const mc = hd.findIndex(v => String(v ?? '').includes('メモ'));
  const out = {}; let n = 0;
  for (let i = h + 1; i < rows.length; i++) {
    const r = rows[i]; if (!r) continue;
    const cu = str(r[cc]), pr = str(r[pc]), v = r[vc];
    if (!cu || !pr || v == null || v === '' || !isFinite(Number(v))) continue;
    (out[cu] = out[cu] || {})[pr] = { price: Number(v), note: mc >= 0 ? str(r[mc]) : '' };
    n++;
  }
  return { map: out, count: n };
}

// 弥生販売「商品価格表（得意先別）」価格表形式：得意先ごとの単価（税抜）。0は未設定。
function parsePriceList(rows) {
  const out = {}; let cust = null, cCode = -1, cTanka = -1, n = 0;
  for (const r of rows) {
    if (!r) continue;
    const cells = r.map(v => String(v ?? '').trim());
    if (cells.includes('単価種類')) { const i = cells.findIndex(v => /^\d+$/.test(v)); cust = i >= 0 ? cells[i] : null; if (cust) out[cust] = out[cust] || {}; continue; }
    if (cells.includes('商品コード') && cells.includes('販売価格')) { cCode = cells.indexOf('商品コード'); cTanka = cells.indexOf('単価'); continue; }
    if (!cust || cCode < 0 || cTanka < 0) continue;
    const code = cells[cCode], v = Number(r[cTanka]);
    if (code && isFinite(v) && v > 0) { out[cust][code] = { price: v, note: '弥生販売の商品価格表' }; n++; }
  }
  return { map: out, count: n, custs: Object.keys(out) };
}
function combineIndiv(d) {
  const all = Object.assign({}, d.indivSheet || {});
  for (const k in (d.indivYayoi || {})) all[k] = d.indivYayoi[k];   // 弥生の価格表がある店は、そちらを優先
  d.indiv = all;
  d.indivCount = Object.values(all).reduce((a, m) => a + Object.keys(m).length, 0);
}
async function importFiles(files) {
  const found = {}; const names = [];
  for (const f of files) {
    const buf = await f.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    let used = false;
    for (const sn of wb.SheetNames) {
      const rows = rowsOf(wb.Sheets[sn]);
      if (findHeader(rows, '販売価格') >= 0 && findHeader(rows, '商品コード') >= 0) { const pl = parsePriceList(rows); found.plist = found.plist || { map: {}, count: 0, custs: [] }; Object.assign(found.plist.map, pl.map); found.plist.count += pl.count; found.plist.custs.push(...pl.custs); used = true; }
      else if (findHeader(rows, '得意先コード') >= 0 && !found.indiv) { found.indiv = parseIndiv(rows); used = true; }
      else if (findHeader(rows, '単価種類') >= 0 && findHeader(rows, '取引区分') >= 0) { found.customers = (found.customers || []).concat(parseCustomers(rows)); used = true; }
      else if (findHeader(rows, '税抜上代') >= 0) { found.products = (found.products || []).concat(parseProducts(rows)); used = true; }
    }
    names.push(f.name + (used ? '' : '（読めませんでした）'));
  }
  if (!found.customers && !found.products && !found.indiv && !found.plist) throw new Error('得意先台帳・商品台帳・個別価格表のどれとも判別できませんでした。弥生販売から書き出したExcelファイルか確認してください。');
  const next = Object.assign({ customers: [], products: [], indiv: {}, indivCount: 0 }, DB || {});
  // 一部だけ書き出したファイルでも消えないよう、コードが同じものは置き換え、新しいものは追加する
  const merge = (old, add) => { const m = new Map((old || []).map(x => [x.code, x])); add.forEach(x => m.set(x.code, x)); return [...m.values()]; };
  if (found.customers) next.customers = merge(next.customers, found.customers);
  if (found.products) next.products = merge(next.products, found.products);
  if (!next.indivSheet && !next.indivYayoi) next.indivSheet = next.indiv || {};   // 以前の版からの引き継ぎ
  if (found.indiv) next.indivSheet = found.indiv.map;
  if (found.plist) next.indivYayoi = Object.assign({}, next.indivYayoi || {}, found.plist.map);
  combineIndiv(next);
  next.importedAt = new Date().toISOString();
  next.files = names;
  if (!store.set('nh.data', next)) throw new Error('端末に保存できませんでした。ブラウザの保存領域を確認してください。');
  DB = next;
  return found;
}

/* ---------- 価格計算 ---------- */
const allCustomers = () => DB ? DB.customers.concat(LOCAL) : [];
const custByCode = code => DB && allCustomers().find(c => c.code === code);
const isRemoved = c => SET.removed.includes(c.code);
const prodByCode = code => DB && DB.products.find(p => p.code === code);
function tierIdx(c) { return TIER_IDX[c.tier] ?? 1; }
function basePrice(c, p) {
  let v = p.p[tierIdx(c)];
  if (!v) return null;
  if (c.rate && c.rate !== 100) v = roundBy(v * c.rate / 100, c.amtRound);
  return v;
}
function yayoiPrice(c, p) {
  const k = DB.indiv[c.code] && DB.indiv[c.code][p.code];
  if (k) return { v: k.price, indiv: true };
  const v = basePrice(c, p);
  return v == null ? null : { v, indiv: false };
}
function tempOf(c, p) { return TEMP[c.code] && TEMP[c.code][p.code]; }
function saveTemp() { for (const k in TEMP) if (!Object.keys(TEMP[k]).length) delete TEMP[k]; store.set('nh.temp', TEMP); }
function tempCount() { return Object.values(TEMP).reduce((a, m) => a + Object.keys(m).length, 0); }
// 弥生のデータを読み込んだあと、弥生の価格が仮の価格と同じになったものは「反映済み」として消す
function settleTemp() {
  let done = 0;
  for (const cc in TEMP) {
    const c = custByCode(cc);
    for (const pc in TEMP[cc]) {
      const p = prodByCode(pc); const y = c && p ? yayoiPrice(c, p) : null;
      if (y && y.v === TEMP[cc][pc].price) { delete TEMP[cc][pc]; done++; }
    }
  }
  saveTemp(); return done;
}
function priceFor(c, p) {
  const t = tempOf(c, p);
  if (t) return { v: t.price, temp: true, indiv: false };
  const k = DB.indiv[c.code] && DB.indiv[c.code][p.code];
  if (k) return { v: k.price, indiv: true, note: k.note };
  const v = basePrice(c, p);
  return v == null ? null : { v, indiv: false };
}
function isJodaiCust(c) { return (SET.jodaiKeywords || []).some(k => k && norm(c.name).includes(norm(k))); }
function draftOf(c) {
  if (!DRAFT[c.code]) DRAFT[c.code] = { qty: {}, jodai: isJodaiCust(c) };
  return DRAFT[c.code];
}
function saveDraft() { for (const k in DRAFT) if (!Object.keys(DRAFT[k].qty).length && DRAFT[k].jodai === isJodaiCust(custByCode(k) || { name: '' })) delete DRAFT[k]; store.set('nh.draft', DRAFT); }

function buildSlip(c, d) {
  const lines = [];
  for (const p of DB.products) {
    const q = d.qty[p.code]; if (!q) continue;
    const pr = priceFor(c, p);
    const unit = pr ? pr.v : 0;
    const jodai = p.p[0] || 0;
    lines.push({ code: p.code, name: p.name, unitLabel: p.unit, qty: q, price: unit, amount: roundBy(unit * q, c.amtRound),
      indiv: pr ? pr.indiv : false, temp: pr ? !!pr.temp : false, jprice: jodai, jamount: jodai * q, taxRate: p.taxRate, noPrice: !pr });
  }
  const sub = lines.reduce((a, l) => a + l.amount, 0);
  const byRate = {};
  lines.forEach(l => { if (l.taxRate) byRate[l.taxRate] = (byRate[l.taxRate] || 0) + l.amount; });
  const taxes = Object.keys(byRate).sort().map(r => ({ rate: +r, base: byRate[r], tax: roundBy(byRate[r] * r / 100, c.taxRound) }));
  const tax = taxes.reduce((a, t) => a + t.tax, 0);
  const jsub = lines.reduce((a, l) => a + l.jamount, 0);
  const count = lines.reduce((a, l) => a + l.qty, 0);
  return { lines, sub, taxes, tax, total: sub + tax, jsub, count, jodai: d.jodai };
}

/* ---------- 一覧 ---------- */
function activeCustomers() { return allCustomers().filter(c => c.show && !isRemoved(c)); }
// 配達先を選んであれば、ふだんの一覧には配達先だけを出す（検索はいつも全部から探す）
const isDeliv = c => !!c.local || SET.deliv.includes(c.code);
const delivOnly = () => SET.deliv.length > 0;
function listCustomers() { const a = activeCustomers(); if (!delivOnly()) return a; const s = new Set(SET.deliv); return a.filter(c => c.local || s.has(c.code)); }
function chainOf(c) { return (SET.chains || []).find(k => k && norm(c.name).includes(norm(k))) || null; }
// 一覧のタブ：Aコープ・ロッキーなどのチェーン店は地域とは別のタブ、それ以外は地域（在所）
function areaOf(c) { return SET.areaFix[c.code] || chainOf(c) || c.area || '未分類'; }
function areaOrd(a) { const k = SET.areaOrder.indexOf(a); return k >= 0 ? k - 10000 : areaOrd0(a); }
function areaOrd0(a) { const ci = (SET.chains || []).indexOf(a); if (ci >= 0) return -100 + ci; const i = AREA_ORDER.indexOf(a); return i < 0 ? (a === '未分類' ? 99 : 50) : i; }
function areas() {
  const set = new Set(listCustomers().map(areaOf));
  const ord = areaOrd;
  return [...set].sort((a, b) => ord(a) - ord(b) || a.localeCompare(b, 'ja'));
}
// よく使う順：この90日に、店を開いた日（この端末）と納品記録のある日（全端末）の日数で数える。
// 使っている最中に並びが動かないよう、数え直すのは開き直したときと日付が変わったときだけ
const dayOf = t => { const d = new Date(t); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
/* ---------- 伝票の日付（売上日） ----------
   r.date（YYYY-MM-DD）があればその日、なければ保存した日。r.at は保存した日時のまま変えない。 */
const saleDay = r => r.date || dayOf(r.at);
const dayLabel = (s, opt) => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d).toLocaleDateString('ja-JP', opt || { year: 'numeric', month: 'long', day: 'numeric', weekday: 'short' }); };
const plusDay = n => { const d = new Date(); d.setDate(d.getDate() + n); return dayOf(d); };
const validDay = s => /^20\d\d-\d\d-\d\d$/.test(s || '');
// これから作る納品書の日付。続けて何店か作れるよう覚えておき、日が変わるか開き直すと今日に戻る
let SLIPDAY = { set: '', day: '' };
const slipDay = () => SLIPDAY.set === plusDay(0) && SLIPDAY.day ? SLIPDAY.day : plusDay(0);
function dateRow(day, note) {
  const t = plusDay(0), t1 = plusDay(1), b = (v, l) => `<button data-act="setday" data-v="${v}" aria-pressed="${day === v}">${l}</button>`;
  return `<div class="dayrow ${day === t ? '' : 'other'}"><label for="slipday"><b>伝票の日付</b></label>
    <input type="date" id="slipday" value="${day}" min="2020-01-01" max="2099-12-31" required>
    <span class="seg">${b(t, '今日')}${b(t1, '明日')}</span>
    <span class="daynote">${esc(dayLabel(day))}${day === t ? '' : '（今日ではない日付です）'}</span>${note ? `<span class="small dayfull">${note}</span>` : ''}</div>`;
}
function setSlipDay(v) {
  const o = UI.overlay; if (!o) return;
  if (validDay(v)) {
    if (o.type === 'slip') SLIPDAY = { set: plusDay(0), day: v };
    else { const r = SLIPS.find(x => x.id === o.id); if (r && saleDay(r) !== v) { r.date = v; store.set('nh.slips', SLIPS); renderDetail(); } }
  }
  // 日付の欄そのものは作り直さない（キーボードで入力している途中でカーソルが外れないように）
  const t = document.createElement('div'); t.innerHTML = overlayHTML();
  $('#ov .dayrow').className = t.querySelector('.dayrow').className;
  ['.dayrow .seg', '.dayrow .daynote', '.pv-zoom'].forEach(q => { const a = $('#ov ' + q), b = t.querySelector(q); if (a && b) a.innerHTML = b.innerHTML; });
}
function repaintOv() { const sc = $('#ov .overlay').scrollTop; $('#ov').innerHTML = overlayHTML(); fitPreview(); $('#ov .overlay').scrollTop = sc; }
const shownDay = () => { const o = UI.overlay; if (o.type === 'slip') return slipDay(); const r = SLIPS.find(x => x.id === o.id); return r ? saleDay(r) : ''; };
let USE = store.get('nh.use', {}), RANK = { day: '', n: {} };
function useCount(code) {
  const today = dayOf(Date.now());
  if (RANK.day !== today) {
    const from = dayOf(Date.now() - 90 * 864e5), m = {};
    const add = (k, d) => { if (d >= from) (m[k] = m[k] || new Set()).add(d); };
    for (const k in USE) USE[k].forEach(d => add(k, d));
    SLIPS.forEach(r => add(r.custCode, dayOf(r.at)));
    RANK = { day: today, n: {} }; for (const k in m) RANK.n[k] = m[k].size;
  }
  return RANK.n[code] || 0;
}
function noteUse(code) {
  const today = dayOf(Date.now()), a = USE[code] || []; if (a.includes(today)) return;
  const from = dayOf(Date.now() - 90 * 864e5);
  USE[code] = a.filter(d => d >= from).concat(today); store.set('nh.use', USE);
}
function renderChips() {
  const as = areas(); if (!as.includes(UI.area)) UI.area = as[0] || 'すべて';
  const q = norm(UI.q);   // 検索中は地域に関係なく全部から探すので、どのタブも選んでいない表示にする
  $('#chips').innerHTML = as.map(a => `<button class="chip ${(SET.chains || []).includes(a) ? 'chain' : ''}" data-a="${esc(a)}" aria-pressed="${!q && a === UI.area}">${esc(a)}</button>`).join('');
}
function renderList() {
  if (!DB) { $('#list').innerHTML = '<div class="empty">データがまだありません。「データ更新」から読み込んでください。</div>'; return; }
  const q = norm(UI.q);
  let rows = (q ? activeCustomers() : listCustomers()).filter(c => (q || areaOf(c) === UI.area) &&
    (!q || norm(c.name).includes(q) || norm(c.kana).includes(q) || norm(c.short).includes(q) || c.code.includes(q)));
  const ord = areaOrd;
  rows.sort((a, b) => ord(areaOf(a)) - ord(areaOf(b)) || areaOf(a).localeCompare(areaOf(b), 'ja') || (SET.pins[a.code] || Infinity) - (SET.pins[b.code] || Infinity) || useCount(b.code) - useCount(a.code) || norm(a.kana || a.name).localeCompare(norm(b.kana || b.name), 'ja'));
  let html = `<div class="listhead"><button class="btn" data-act="pickdeliv">配達先を選ぶ</button><button class="btn" data-act="bulkarea">地域を直す</button></div>`, cur = null;
  const head = html;
  for (const c of rows) {
    const a = areaOf(c);
    if (q && a !== cur) { cur = a; html += `<div class="grp">${esc(a)}</div>`; }
    const ti = tierIdx(c);
    const hasInd = DB.indiv[c.code] && Object.keys(DB.indiv[c.code]).length;
    const dr = DRAFT[c.code] && Object.keys(DRAFT[c.code].qty).length;
    html += `<button class="row" data-c="${esc(c.code)}" aria-current="${UI.view === 'cust' && UI.sel === c.code}">
      <div class="grow"><div class="nm">${esc(c.name)}</div><div class="sub">${c.local ? '' : esc(c.code)}${chainOf(c) && c.area && !SET.areaFix[c.code] ? '　' + esc(c.area) : ''}${c.addr ? '　' + esc(c.addr.replace(/^石川県/, '')) : ''}</div></div>
      ${SET.pins[c.code] ? '<span class="tag pin">固定</span>' : ''}
      ${c.local ? '<span class="tag tmp">追加</span>' : ''}
      ${q && SET.deliv.length && !isDeliv(c) ? '<span class="tag">配達先以外</span>' : ''}
      ${dr ? '<span class="tag draft">入力中</span>' : ''}
      ${c.deal.includes('現金') ? '<span class="tag cash">現金</span>' : ''}
      ${TEMP[c.code] ? '<span class="tag tmp">仮</span>' : ''}
      ${hasInd ? '<span class="tag gold">個別</span>' : ''}
      <span class="tag ${ti === 1 && c.rate === 100 ? '' : 'acc'}">${esc(['上代', '単価1', '単価2', '単価3', '単価4'][ti])}${c.rate !== 100 ? ' ' + c.rate + '%' : ''}</span></button>`;
  }
  $('#list').innerHTML = (html !== head ? html : head + `<div class="empty">当てはまる得意先がありません。</div>`) +
    `<div class="listfoot"><button class="btn" data-act="addcust">＋ 得意先を追加</button>${SET.removed.length ? `<button class="btn" data-act="showremoved">外した得意先（${SET.removed.length}）</button>` : ''}</div>`;
}

/* ---------- 商品の分類 ---------- */
function groupOf(p) {
  const n = Number(p.code);
  if (n < 1000) return [9, '容器・空瓶'];
  const d = String(p.code)[0];
  if (/セット|ギフト|詰合/.test(p.name)) return [7, 'ギフト・セット'];
  if (/入り|×\d+本/.test(p.name)) return [6, 'ケース'];
  return ({ '1': [1, '醤油'], '2': [2, '味醤油'], '3': [3, '酢'], '4': [4, 'みりん・その他'], '5': [5, '味噌'], '8': [7, 'ギフト・セット'], '9': [8, '送料・資材'] })[d] || [8, 'その他'];
}

/* ---------- 表示する商品 ---------- */
function usualCodes(c) {
  if (Array.isArray(SET.custProds[c.code])) return new Set(SET.custProds[c.code]);
  const set = new Set();
  SLIPS.forEach(r => { if (r.custCode === c.code) r.slip.lines.forEach(l => set.add(l.code)); });
  Object.keys((DB.indiv[c.code] || {})).forEach(k => set.add(k));
  return set;
}
const isHidden = code => SET.hidden.includes(code);
// 「商品を選ぶ」に出すか：終売でも、その店にすでに入っている商品は（外せるように）出す
const pickShown = (code, o) => !isHidden(code) || o.keep.has(code);
function setCustProds(code, set) { SET.custProds[code] = [...set]; store.set('nh.settings', SET); }

/* ---------- 詳細 ---------- */
function renderDetail() {
  const el = $('#detail');
  if (!DB) { el.innerHTML = welcomeHTML(); return; }
  if (UI.view === 'rec') { el.innerHTML = recordsHTML(); return; }
  const c = custByCode(UI.sel);
  if (!c) { el.innerHTML = `<div class="wrap"><p class="info">左の一覧から得意先を選ぶと、その店の納品価格が表示されます。</p>${dataSummaryHTML()}</div>`; return; }
  const d = draftOf(c);
  const ti = tierIdx(c);
  const indiv = DB.indiv[c.code] || {};
  const meta = [c.local ? 'タブレットで追加' : c.code, ...new Set([areaOf(c), SET.areaFix[c.code] ? '' : c.area]), TIER_LABEL[ti] + (c.rate !== 100 ? `・掛率${c.rate}%` : '')].filter(Boolean);
  let h = `<div class="wrap">
    <button class="back" data-act="back">← 得意先一覧</button>
    <div><h1 class="cname">${esc(c.name)}</h1>
      <div class="meta">${meta.map(m => `<span>${esc(m)}</span>`).join('')}${c.deal ? `<span class="${c.deal.includes('現金') ? 'cash' : ''}">${esc(c.deal)}</span>` : ''}</div>
      ${c.addr || c.tel ? `<div class="info" style="margin-top:6px">${esc(c.addr)}${c.tel ? '　TEL ' + esc(c.tel) : ''}</div>` : ''}
    </div>`;
  if (memoOf(c)) h += `<div class="note">${esc(memoOf(c))}</div>`;
  if (c.local) h += `<div class="small">この得意先はタブレットで追加したものです。弥生販売にも登録してください（「データ更新」から一覧を書き出せます）。弥生に登録して読み込んだら、こちらは削除してください。</div>`;
  if (UI.confirm === 'rmcustomer') h += `<div class="confirm">${esc(c.name)} を${c.local ? '削除' : '一覧から外'}しますか？${c.local ? '' : '（弥生販売のデータは変わりません。あとで元に戻せます）'}<span class="btns"><button class="btn" data-act="cancelrm">やめる</button><button class="btn dan" data-act="dormcustomer">${c.local ? '削除する' : '外す'}</button></span></div>`;
  const tmp = TEMP[c.code] || {};
  if (Object.keys(tmp).length) {
    h += `<div class="box tmpbox"><h2>仮の価格（弥生販売にまだ入れていない価格・税抜）</h2>` + Object.keys(tmp).map(k => {
      const p = prodByCode(k); const y = p ? yayoiPrice(c, p) : null;
      return `<div class="it"><span>${esc(p ? p.name : '商品コード ' + k)}<br><small>弥生 ${y ? yen(y.v) + '円' : 'なし'} → ${new Date(tmp[k].at).toLocaleDateString('ja-JP')} 変更</small></span><span class="pr">${yen(tmp[k].price)}<small style="font-size:13px;font-weight:400">円</small></span></div>`;
    }).join('') + `</div>`;
  }
  const indKeys = Object.keys(indiv).filter(k => { const p = prodByCode(k); return !p || p.show; });
  if (indKeys.length) {
    // 個別価格は商品の一覧にも「個別」の印で出るので、上の欄はたたんでおき、押すと開く
    const open = UI.indOpen === c.code;
    h += `<div class="box indbox"><button class="indhead" data-act="indtoggle" aria-expanded="${open}"><span><b>この店だけの価格</b>　${indKeys.length}商品（下の一覧に「個別」の印）</span><span class="small">${open ? '閉じる ▲' : '一覧を見る ▼'}</span></button>` +
      (open ? indKeys.map(k => {
        const p = prodByCode(k);
        return `<div class="it"><span>${esc(p ? p.name : '商品コード ' + k)}</span><span class="pr">${yen(indiv[k].price)}<small style="font-size:13px;font-weight:400">円</small></span></div>`;
      }).join('') : '') + `</div>`;
  }
  const usual = usualCodes(c);
  h += `<div class="tools">
    <div class="seg" style="align-items:center">
      <b style="font-size:17px;margin-right:6px">この店の商品（${usual.size}）</b>
      <button data-act="pickcust">この店の商品を選ぶ</button>
    </div>
    <button class="tgl" data-act="jodai" aria-pressed="${d.jodai}">上代（小売）も計算 ${d.jodai ? 'ON' : 'OFF'}</button>
  </div>`;
  const prods = DB.products.filter(p => p.show).map(p => ({ p, pr: priceFor(c, p), g: groupOf(p) }))
    .filter(x => usual.has(x.p.code) || d.qty[x.p.code])
    .sort((a, b) => a.g[0] - b.g[0] || Number(a.p.code) - Number(b.p.code));
  let rows = '', cat = null;
  for (const x of prods) {
    if (x.g[1] !== cat) { cat = x.g[1]; rows += `<div class="pcat">${esc(cat)}</div>`; }
    const q = d.qty[x.p.code] || '';
    rows += `<div class="prow ${q ? 'has' : ''}" data-p="${esc(x.p.code)}">
      <div class="pn"><span class="k">${esc(x.p.name)}</span><span class="s">${esc(x.p.code)}${x.p.unit ? '・' + esc(x.p.unit) : ''}${x.p.irisu ? '・入数' + x.p.irisu : ''}</span>${usual.has(x.p.code) ? `<button class="mini" data-act="rmcust">この店から外す</button>` : `<button class="mini" data-act="addcust">＋この店に追加</button>`}</div>
      <button class="pp" data-act="editprice" aria-label="${esc(x.p.name)} の価格を変更">${x.pr ? `<span class="v">${x.pr.temp ? '<span class="ind tmp">仮</span>' : (x.pr.indiv ? '<span class="ind">個別</span>' : '')}${yen(x.pr.v)}</span>` : '<span class="v na">価格なし</span>'}
        ${d.jodai ? `<span class="j">上代 ${x.p.p[0] ? yen(x.p.p[0]) : '－'}</span>` : ''}</button>
      <div class="step"><button data-act="dec" aria-label="1つ減らす">−</button><input type="number" inputmode="numeric" min="0" value="${q}" placeholder="0" aria-label="${esc(x.p.name)} の数量" data-act="qty"><button class="plus" data-act="inc" aria-label="1つ増やす">＋</button></div>
    </div>`;
  }
  h += `<div class="plist">${rows || '<div class="empty">この店の商品がまだ決まっていません。上の「この店の商品を選ぶ」を押して、納品する商品にチェックを入れてください。</div>'}</div>
    <div class="custacts"><button class="btn" data-act="openarea">地域を直す</button>${SET.deliv.length && !c.local ? `<button class="btn" data-act="togdeliv">${isDeliv(c) ? '配達先から外す' : '配達先に入れる'}</button>` : ''}${c.local ? '<button class="btn" data-act="editcustomer">得意先の情報を直す</button>' : ''}<button class="btn" data-act="togpin">${SET.pins[c.code] ? '固定を外す' : '上に固定'}</button><button class="btn" data-act="openmemo">${memoOf(c) ? 'メモを直す' : 'メモを書く'}</button><button class="btn dan" data-act="rmcustomer">${c.local ? 'この得意先を削除' : '閉業などで一覧から外す'}</button></div>
    <p class="small">価格の数字を押すと、その店の仮の価格に変えられます。価格はすべて税抜。弥生販売の単価種類${c.rate !== 100 ? '・掛率' : ''}と個別価格表から計算しています。</p></div>`;
  const s = buildSlip(c, d);
  h += `<div class="slipbar"><div class="sum">
      <span><b>${s.lines.length}</b> 品・計 <b>${s.count}</b> 点</span>
      <span><small>金額（税抜）</small><b>${yen(s.sub)}</b> 円</span>
      ${d.jodai ? `<span><small>上代金額</small><b>${yen(s.jsub)}</b> 円</span>` : ''}
    </div><button data-act="slip" ${s.lines.length ? '' : 'disabled'}>納品書を見る</button></div>`;
  const st = el.scrollTop; el.innerHTML = h; el.scrollTop = st;
}

function slipTableHTML(s) {
  const j = s.jodai;
  return `<div class="tblwrap"><table><thead><tr><th>商品</th><th class="n">数量</th><th class="n">単価</th><th class="n">金額</th>${j ? '<th class="n">上代</th><th class="n">上代金額</th>' : ''}</tr></thead><tbody>
    ${s.lines.map(l => `<tr><td class="nm">${esc(l.name)}${l.temp ? ' <span class="tag tmp">仮</span>' : (l.indiv ? ' <span class="tag gold">個別</span>' : '')}${l.noPrice ? ' <span class="tag cash">価格なし</span>' : ''}</td><td class="n">${l.qty}${esc(l.unitLabel)}</td><td class="n">${yen(l.price)}</td><td class="n">${yen(l.amount)}</td>${j ? `<td class="n">${l.jprice ? yen(l.jprice) : '－'}</td><td class="n">${l.jprice ? yen(l.jamount) : '－'}</td>` : ''}</tr>`).join('')}
  </tbody><tfoot>
    <tr><td>合計（税抜）</td><td class="n">${s.count}</td><td></td><td class="n">${yen(s.sub)}</td>${j ? `<td></td><td class="n">${yen(s.jsub)}</td>` : ''}</tr>
    ${s.taxes.map(t => `<tr><td colspan="3" class="small">消費税 ${t.rate}%（対象 ${yen(t.base)}円・参考）</td><td class="n">${yen(t.tax)}</td>${j ? '<td></td><td></td>' : ''}</tr>`).join('')}
    <tr><td colspan="3">税込合計（参考）</td><td class="n">${yen(s.total)}</td>${j ? '<td></td><td></td>' : ''}</tr>
  </tfoot></table></div>`;
}

function overlayHTML() {
  const o = UI.overlay; if (!o) return '';
  if (o.type === 'slip') {
    const c = custByCode(UI.sel); const s = buildSlip(c, draftOf(c));
    const conf = UI.confirm === 'clear' ? `<div class="confirm">入力した数量をすべて消しますか？<span class="btns"><button class="btn" data-act="cancelc">やめる</button><button class="btn dan" data-act="doclear">消す</button></span></div>` : '';
    return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="納品書">
      <h2>${esc(c.name)} 様　納品内容</h2>
      <div class="small">${esc(TIER_LABEL[tierIdx(c)])}${c.rate !== 100 ? '・掛率' + c.rate + '%' : ''}　${esc(c.deal)}</div>
      ${dateRow(slipDay())}
      ${slipTableHTML(s)}${conf}
      <div class="btns"><button class="btn dan" data-act="clear">数量をクリア</button><button class="btn" data-act="close">閉じる</button><button class="btn" data-act="save">納品記録に保存</button><button class="btn pri" data-act="printslip">保存して伝票を印刷</button></div>
      <div class="small">「保存して伝票を印刷」を押すと、伝票番号を付けて納品記録に保存し、印刷の画面を開きます。</div>
    </div></div>`;
  }
  if (o.type === 'sync') return SYNC.overlay();
  if (o.type === 'print') return printOverlayHTML(o);
  if (o.type === 'company') return companyOverlayHTML();
  if (o.type === 'rec') {
    const r = SLIPS.find(x => x.id === o.id); if (!r) return '';
    const conf = UI.confirm === 'del' ? `<div class="confirm">この記録を削除しますか？<span class="btns"><button class="btn" data-act="cancelc">やめる</button><button class="btn dan" data-act="dodel">削除する</button></span></div>` : '';
    return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="納品記録">
      <h2>${esc(r.custName)} 様</h2><div class="small">${new Date(r.at).toLocaleString('ja-JP')} 保存　得意先コード ${esc(r.custCode)}${r.no ? '　伝票 No. ' + esc(r.no) + (r.printed ? '（印刷 ' + r.printed + '回）' : '') : ''}</div>
      ${dateRow(saleDay(r), r.printed ? '印刷済みです。日付を変えたときは、伝票を印刷し直してください。' : '')}
      ${slipTableHTML(r.slip)}${conf}
      <div class="btns"><button class="btn dan" data-act="del">削除</button><button class="btn" data-act="close">閉じる</button><button class="btn pri" data-act="printrec">伝票を印刷</button></div>
    </div></div>`;
  }
  if (o.type === 'deliv') return delivHTML(o);
  if (o.type === 'area') return areaHTML(o);
  if (o.type === 'memo') return memoHTML(o);
  if (o.type === 'aorder') return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="カテゴリの順番">
    <h2>カテゴリの順番（全端末共通）</h2>
    <div class="small">「▲」「▼」で動かし、「保存」を押してください。上から順に、一覧の上のタブが左から並びます。</div>
    <div class="plist">${o.list.map((a, i) => `<div class="aord"><b>${i + 1}．${esc(a)}</b><span><button class="btn" data-act="aup" data-i="${i}" aria-label="${esc(a)}を上へ" ${i ? '' : 'disabled'}>▲</button><button class="btn" data-act="adown" data-i="${i}" aria-label="${esc(a)}を下へ" ${i < o.list.length - 1 ? '' : 'disabled'}>▼</button><button class="btn" data-act="atop" data-i="${i}" ${i ? '' : 'disabled'}>一番上</button></span></div>`).join('')}</div>
    <div class="btns stick"><button class="btn" data-act="close">やめる</button><button class="btn pri" data-act="saveaorder">保存</button></div>
  </div></div>`;
  if (o.type === 'endsale') {   // 終売などで「商品を選ぶ」に出さない商品（全店・全端末共通）
    let rows = '', cat = null;
    const prods = DB.products.filter(p => p.show).map(p => ({ p, g: groupOf(p) })).sort((a, b) => a.g[0] - b.g[0] || Number(a.p.code) - Number(b.p.code));
    for (const x of prods) {
      if (x.g[1] !== cat) { cat = x.g[1]; rows += `<div class="pcat">${esc(cat)}</div>`; }
      const on = o.checked.has(x.p.code);
      rows += `<button class="pick ${on ? 'on' : ''}" data-act="togp" data-code="${esc(x.p.code)}" aria-pressed="${on}"><span class="box2">${on ? '✓' : ''}</span><span class="pn"><span class="k"${on ? ' style="text-decoration:line-through;opacity:.6"' : ''}>${esc(x.p.name)}</span><span class="s">${esc(x.p.code)}${on ? '・一覧に出さない' : ''}</span></span></button>`;
    }
    return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="終売商品を整理">
      <h2>終売商品を整理（全店共通）</h2>
      <div class="small"><b>チェックした商品</b>は、どの店の「この店の商品を選ぶ」にも出なくなります。チェックを外せば元に戻ります。すでに「この店の商品」に入れてある店では、そのまま残ります。</div>
      <div class="small">一覧に出さない商品：${prods.filter(x => o.checked.has(x.p.code)).length} / ${prods.length}</div>
      <div class="plist">${rows}</div>
      <div class="btns stick"><button class="btn" data-act="backend">やめる</button><button class="btn pri" data-act="saveend">保存</button></div>
    </div></div>`;
  }
  if (o.type === 'pick') {
    let rows = '', cat = null;
    const prods = DB.products.filter(p => p.show && pickShown(p.code, o)).map(p => ({ p, g: groupOf(p) })).sort((a, b) => a.g[0] - b.g[0] || Number(a.p.code) - Number(b.p.code));
    for (const x of prods) {
      if (x.g[1] !== cat) { cat = x.g[1]; rows += `<div class="pcat">${esc(cat)}</div>`; }
      const on = o.checked.has(x.p.code);
      rows += `<button class="pick ${on ? 'on' : ''}" data-act="togp" data-code="${esc(x.p.code)}" aria-pressed="${on}"><span class="box2">${on ? '✓' : ''}</span><span class="pn"><span class="k">${esc(x.p.name)}</span><span class="s">${esc(x.p.code)}</span></span></button>`;
    }
    const n = prods.filter(x => o.checked.has(x.p.code)).length;
    const oc = o.cust ? custByCode(o.cust) : null;
    return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="商品を選ぶ">
      <h2>${esc(oc ? oc.name : '')} の商品を選ぶ</h2>
      <div class="small">チェックした商品だけが「この店の商品」に出ます。この店にだけ反映されます。</div>
      <div class="btns" style="justify-content:flex-start"><button class="btn" data-act="pickall">すべてチェック</button><button class="btn" data-act="picknone">すべて外す</button><button class="btn" data-act="endsale">終売商品を整理</button><span class="small" style="align-self:center">表示 ${n} / ${prods.length} 商品</span></div>
      <div class="plist">${rows}</div>
      <div class="btns stick"><button class="btn" data-act="close">やめる</button><button class="btn pri" data-act="savepick">保存</button></div>
    </div></div>`;
  }
  if (o.type === 'price') {
    const c = custByCode(UI.sel); const p = prodByCode(o.p); const y = yayoiPrice(c, p); const t = tempOf(c, p);
    return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="仮の価格">
      <h2>仮の価格を入れる</h2>
      <div><b>${esc(c.name)}</b>　${esc(p.name)}</div>
      <div class="stat"><div><span class="small">弥生販売の価格${y && y.indiv ? '（個別）' : ''}</span><b>${y ? yen(y.v) + '円' : 'なし'}</b></div>${t ? `<div><span class="small">今の仮の価格</span><b>${yen(t.price)}円</b></div>` : ''}</div>
      ${UI.msg ? `<div class="msg err">${esc(UI.msg.text)}</div>` : ''}
      <div class="field"><label for="tp"><b>新しい価格（税抜・円）</b></label><input id="tp" type="number" inputmode="numeric" min="0" step="1" value="${t ? t.price : (y ? y.v : '')}"></div>
      <div class="small">この店のこの商品だけ、この価格で計算します。弥生販売の価格は変わりません。会社で弥生販売も直して読み込み直すと、仮の価格は自動で消えます。</div>
      <div class="btns">${t ? '<button class="btn dan" data-act="deltemp">仮の価格を消す</button>' : ''}<button class="btn" data-act="close">やめる</button><button class="btn pri" data-act="savetemp">保存</button></div>
    </div></div>`;
  }
  if (o.type === 'custform') {
    const c = o.code ? custByCode(o.code) : { name: '', kana: '', area: UI.area !== 'すべて' && !(SET.chains || []).includes(UI.area) ? UI.area : '', tier: '売上単価１', rate: 100, deal: '掛売上', addr: '', tel: '', memo: '' };
    const areaList = [...new Set(DB.customers.map(x => x.area).filter(Boolean))];
    const tiers = ['上代', '売上単価１', '売上単価２', '売上単価３', '売上単価４'];
    return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="得意先">
      <h2>${o.code ? '得意先の情報を直す' : '得意先を追加'}</h2>
      ${UI.msg ? `<div class="msg err">${esc(UI.msg.text)}</div>` : ''}
      <div class="small">弥生販売には入りません。あとで弥生販売にも登録してください。名前に「${esc((SET.chains || []).join('」「'))}」が入っていると、その店のタブに入ります。</div>
      <div class="form2">
        <div class="field"><label for="cf_name"><b>名称（必須）</b></label><input id="cf_name" value="${esc(c.name)}"></div>
        <div class="field"><label for="cf_kana">ふりがな</label><input id="cf_kana" value="${esc(c.kana)}"></div>
        <div class="field"><label for="cf_area">地域（在所）</label><input id="cf_area" list="cf_areas" value="${esc(c.area)}"><datalist id="cf_areas">${areaList.map(a => `<option value="${esc(a)}">`).join('')}</datalist></div>
        <div class="field"><label for="cf_tier">単価種類</label><select id="cf_tier">${tiers.map((t, i) => `<option value="${t}" ${t === c.tier ? 'selected' : ''}>${esc(TIER_LABEL[i])}</option>`).join('')}</select></div>
        <div class="field"><label for="cf_rate">掛率（%）</label><input id="cf_rate" type="number" inputmode="numeric" value="${c.rate}"></div>
        <div class="field"><label for="cf_deal">取引区分</label><select id="cf_deal">${['掛売上', '現金売上'].map(t => `<option ${t === c.deal ? 'selected' : ''}>${t}</option>`).join('')}</select></div>
        <div class="field"><label for="cf_addr">住所</label><input id="cf_addr" value="${esc(c.addr)}"></div>
        <div class="field"><label for="cf_tel">TEL</label><input id="cf_tel" type="tel" value="${esc(c.tel)}"></div>
      </div>
      <div class="field"><label for="cf_memo">メモ（定休日など）</label><input id="cf_memo" value="${esc(c.memo)}"></div>
      <div class="btns"><button class="btn" data-act="close">やめる</button><button class="btn pri" data-act="savecust">保存</button></div>
    </div></div>`;
  }
  if (o.type === 'removed') {
    const list = SET.removed.map(k => custByCode(k) || { code: k, name: '得意先コード ' + k });
    return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="外した得意先">
      <h2>一覧から外した得意先</h2>
      <div class="small">一覧から外した得意先です。「戻す」を押すと一覧に戻ります。弥生販売で「参照表示」を「表示しない」にしておくと、どのタブレットでも出なくなります。</div>
      <div class="plist">${list.map(c => `<div class="prow"><div class="pn"><span class="k">${esc(c.name)}</span><span class="s">${esc(c.code)}</span></div><span></span><button class="btn" data-act="restorecust" data-code="${esc(c.code)}">戻す</button></div>`).join('') || '<div class="empty">ありません。</div>'}</div>
      <div class="btns"><button class="btn" data-act="close">閉じる</button></div>
    </div></div>`;
  }
  if (o.type === 'data') {
    return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="データ更新">
      <h2>データ更新</h2>
      ${UI.msg ? `<div class="msg ${UI.msg.err ? 'err' : ''}">${esc(UI.msg.text)}</div>` : ''}
      ${dataSummaryHTML()}
      <div class="small">弥生販売から書き出した「得意先台帳」「商品台帳」と「個別価格の得意先一覧」のExcelを選んでください。まとめて選んでも、1つずつでもかまいません。選んだファイルの分だけ置き換わります。</div>
      <label class="filebtn">ファイルを選んで読み込む<input type="file" id="files" multiple></label>
      <div class="tmpline"><div><b>仮の価格 ${tempCount()}件</b><br><span class="small">配達先で変えた価格です。一覧を書き出して、弥生販売に入れてください。</span></div>
        <span class="btns">${tempCount() ? '<button class="btn" data-act="exporttemp">一覧をExcelで書き出す</button><button class="btn dan" data-act="cleartemp">すべて消す</button>' : ''}</span></div>
      <div class="tmpline"><div><b>タブレットで追加した得意先 ${LOCAL.length}件</b>${SET.removed.length ? `／<b>外した得意先 ${SET.removed.length}件</b>` : ''}<br><span class="small">追加した得意先は、一覧を書き出して弥生販売に登録してください。</span></div>
        <span class="btns"><button class="btn" data-act="addcust2">＋ 得意先を追加</button>${LOCAL.length ? '<button class="btn" data-act="exportcust">一覧をExcelで書き出す</button>' : ''}${SET.removed.length ? '<button class="btn" data-act="showremoved2">外した得意先</button>' : ''}</span></div>
      ${UI.confirm === 'cleartemp' ? '<div class="confirm">仮の価格をすべて消しますか？弥生販売の価格に戻ります。<span class="btns"><button class="btn" data-act="cancelc">やめる</button><button class="btn dan" data-act="docleartemp">消す</button></span></div>' : ''}
      <div class="field"><label for="kw"><b>上代（小売）も計算する得意先</b>（名前に含まれる言葉。読点で区切る）</label>
        <input id="kw" value="${esc((SET.jodaiKeywords || []).join('、'))}"></div>
      <div class="btns"><button class="btn" data-act="company">伝票の会社情報</button><button class="btn" data-act="close">閉じる</button><button class="btn pri" data-act="savekw">設定を保存</button></div>
    </div></div>`;
  }
  return '';
}
function dataSummaryHTML() {
  if (!DB) return '';
  const at = DB.importedAt ? new Date(DB.importedAt).toLocaleString('ja-JP') : '－';
  return `<div class="stat">
    <div><span class="small">得意先（取引中）</span><b>${activeCustomers().length}</b></div>
    <div><span class="small">商品</span><b>${DB.products.filter(p => p.show).length}</b></div>
    <div><span class="small">個別価格</span><b>${DB.indivCount || 0}</b></div>
    <div><span class="small">最終読み込み</span><b style="font-size:15px">${esc(at)}</b></div></div>`;
}
function welcomeHTML() {
  return `<div class="welcome"><h1>はじめに、データを読み込みます</h1>
    <p>会社のパソコンで弥生販売から次のファイルを書き出し、タブレットから開ける場所（Googleドライブなど）に保存してください。</p>
    <ol><li>得意先台帳（Excel）</li><li>商品台帳（Excel）</li><li>個別価格の得意先一覧（Excel）</li></ol>
    <p>読み込んだデータはこのタブレットの中だけに保存されます。インターネットがなくても使えます。</p>
    <div><button class="filebtn" data-act="data">データを読み込む</button></div></div>`;
}
function recordsHTML() {
  const list = SLIPS.slice().sort((a, b) => saleDay(b).localeCompare(saleDay(a)) || b.at.localeCompare(a.at));
  let h = `<div class="wrap"><button class="back" data-act="back">← 得意先一覧</button><h1 class="cname">納品記録</h1>
    <p class="info">「納品記録に保存」した納品内容です。このタブレットの中に保存されています。</p>`;
  let day = null;
  for (const r of list) {
    const d = dayLabel(saleDay(r));
    if (d !== day) { day = d; h += `<h2 style="font-size:15px;color:var(--muted);margin:8px 0 0">${esc(d)}</h2>`; }
    h += `<button class="rec" data-rec="${esc(r.id)}"><span><b>${esc(r.custName)}</b><br><span class="small">${saleDay(r) === dayOf(r.at) ? new Date(r.at).toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' }) : dayLabel(dayOf(r.at), { month: 'numeric', day: 'numeric' }) + ' 作成'}${r.no ? '・No.' + esc(r.no) : ''}・${r.slip.lines.length}品 ${r.slip.count}点${r.slip.jodai ? '・上代 ' + yen(r.slip.jsub) + '円' : ''}</span></span><span class="amt">${yen(r.slip.sub)}円</span></button>`;
  }
  if (!list.length) h += '<p class="empty">まだ記録はありません。</p>';
  return h + '</div>';
}

function render() {
  renderChips(); renderList(); renderDetail();
  $('#ov').innerHTML = overlayHTML(); if (typeof fitPreview === 'function') fitPreview();
  $('#recBtn').setAttribute('aria-pressed', UI.view === 'rec');
  $('#qclr').hidden = !UI.q;
}

/* ---------- 操作 ---------- */
function setQty(code, v) {
  const c = custByCode(UI.sel); const d = draftOf(c);
  v = Math.max(0, Math.floor(Number(v) || 0));
  if (v) d.qty[code] = v; else delete d.qty[code];
  saveDraft(); renderDetail(); renderList();
}
$('#chips').addEventListener('click', e => { const b = e.target.closest('.chip'); if (!b) return; UI.area = b.dataset.a; store.set('nh.area', UI.area); UI.q = ''; $('#q').value = ''; $('#qclr').hidden = true; renderChips(); renderList(); $('#list').scrollTop = 0; });
$('#list').addEventListener('click', e => {
  const f = e.target.closest('[data-act]');
  if (f && f.dataset.act === 'addcust') { openCustForm(null); return; }
  if (f && f.dataset.act === 'pickdeliv') { openDeliv(); return; }
  if (f && f.dataset.act === 'bulkarea') { if (!DB) return; UI.overlay = { type: 'deliv', mode: 'area', checked: new Set(), area: UI.area, q: '' }; UI.confirm = null; render(); paintDeliv(); return; }
  if (f && f.dataset.act === 'showremoved') { UI.overlay = { type: 'removed' }; UI.confirm = null; render(); return; }
  const b = e.target.closest('.row'); if (!b) return; UI.confirm = null;
  UI.sel = b.dataset.c; UI.view = 'cust'; UI.mode = null; noteUse(UI.sel);
  document.body.classList.add('show-detail'); render(); $('#detail').scrollTop = 0;
});
$('#detail').addEventListener('click', e => {
  const t = e.target.closest('[data-act],[data-rec]'); if (!t) return;
  if (t.dataset.rec) { UI.overlay = { type: 'rec', id: t.dataset.rec }; UI.confirm = null; render(); return; }
  const a = t.dataset.act; const row = t.closest('.prow');
  if (a === 'back') { document.body.classList.remove('show-detail'); if (UI.view === 'rec') UI.view = 'cust'; render(); }
  else if (a === 'jodai') { const c = custByCode(UI.sel); const d = draftOf(c); d.jodai = !d.jodai; saveDraft(); renderDetail(); }
  else if (a === 'inc' || a === 'dec') { const c = custByCode(UI.sel); const cur = draftOf(c).qty[row.dataset.p] || 0; setQty(row.dataset.p, cur + (a === 'inc' ? 1 : -1)); }
  else if (a === 'rmcust' || a === 'addcust') {
    const c = custByCode(UI.sel); const set = usualCodes(c); const k = row.dataset.p;
    a === 'rmcust' ? set.delete(k) : set.add(k); setCustProds(c.code, set); renderDetail();
  }
  else if (a === 'pickcust') { openPick(UI.sel); }
  else if (a === 'togpin') { if (SET.pins[UI.sel]) delete SET.pins[UI.sel]; else SET.pins[UI.sel] = Date.now(); store.set('nh.settings', SET); render(); }
  else if (a === 'openmemo') { UI.overlay = { type: 'memo', code: UI.sel }; UI.confirm = null; render(); }
  else if (a === 'openarea') { UI.overlay = { type: 'area', codes: [UI.sel] }; UI.confirm = null; render(); }
  else if (a === 'togdeliv') { SET.deliv = SET.deliv.includes(UI.sel) ? SET.deliv.filter(k => k !== UI.sel) : SET.deliv.concat(UI.sel); store.set('nh.settings', SET); render(); }
  else if (a === 'rmcustomer') { UI.confirm = 'rmcustomer'; renderDetail(); $('#detail').scrollTop = 0; }
  else if (a === 'cancelrm') { UI.confirm = null; renderDetail(); }
  else if (a === 'dormcustomer') {
    const c = custByCode(UI.sel);
    if (c.local) { LOCAL = LOCAL.filter(x => x.code !== c.code); store.set('nh.custLocal', LOCAL); }
    else { SET.removed.push(c.code); store.set('nh.settings', SET); }
    UI.sel = null; UI.confirm = null; document.body.classList.remove('show-detail'); render();
  }
  else if (a === 'editcustomer') { openCustForm(UI.sel); }
  else if (a === 'indtoggle') { UI.indOpen = UI.indOpen === UI.sel ? null : UI.sel; renderDetail(); }
  else if (a === 'editprice') { UI.overlay = { type: 'price', p: row.dataset.p }; UI.confirm = null; UI.msg = null; render(); setTimeout(() => { const i = $('#tp'); if (i) { i.focus(); i.select(); } }, 50); }
  else if (a === 'slip') { UI.overlay = { type: 'slip' }; UI.confirm = null; render(); }
  else if (a === 'data') { openData(); }
});
$('#detail').addEventListener('change', e => { if (e.target.dataset.act === 'qty') setQty(e.target.closest('.prow').dataset.p, e.target.value); });
$('#ov').addEventListener('click', async e => {
  const t = e.target.closest('[data-act]'); if (!t) return;
  const a = t.dataset.act;
  if (a === 'close' && t !== e.target) return; // backdrop only when clicked directly
  if (a.startsWith('sync-')) { SYNC.action(a); return; }
  if (a === 'close') { UI.overlay = null; UI.confirm = null; UI.msg = null; render(); }
  else if (a === 'clear') { UI.confirm = 'clear'; $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'cancelc') { UI.confirm = null; $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'doclear') { const c = custByCode(UI.sel); draftOf(c).qty = {}; saveDraft(); UI.overlay = null; UI.confirm = null; render(); }
  else if (a === 'save') {
    const c = custByCode(UI.sel); const d = draftOf(c); const slip = buildSlip(c, d);
    SLIPS.push(recordFromDraft(c, slip));
    store.set('nh.slips', SLIPS); d.qty = {}; saveDraft(); UI.overlay = null; render();
  }
  else if (a === 'printslip') {
    const c = custByCode(UI.sel); const d = draftOf(c); const r = recordFromDraft(c, buildSlip(c, d));
    SLIPS.push(r); ensureNo(r); d.qty = {}; saveDraft();
    UI.overlay = { type: 'print', id: r.id }; UI.confirm = null; render();
  }
  else if (a === 'printrec') { const r = SLIPS.find(x => x.id === UI.overlay.id); if (!r) return; ensureNo(r); UI.overlay = { type: 'print', id: r.id }; UI.confirm = null; render(); }
  else if (a === 'setday') { $('#slipday').value = t.dataset.v; setSlipDay(t.dataset.v); }
  else if (a === 'popt') { const v = t.dataset.v; UI.overlay[t.dataset.k] = v === 'true' ? true : v === 'false' ? false : v; repaintOv(); }
  else if (a === 'cutline') { CO.cutLine = !!t.dataset.v; saveCompany(); repaintOv(); }
  else if (a === 'doprint') { const o = UI.overlay; const r = SLIPS.find(x => x.id === o.id); if (r) printRecord(r, formOpts(r, o)); }
  else if (a === 'company') { UI.overlay = { type: 'company' }; UI.msg = null; UI.confirm = null; render(); }
  else if (a === 'saveco') { readCompanyForm(); UI.msg = saveCompany() ? { text: '保存しました。' } : { err: true, text: '保存できませんでした。' }; $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'delseal') { readCompanyForm(); CO.seal = ''; saveCompany(); UI.msg = { text: '角印を外しました。' }; $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'del') { UI.confirm = 'del'; $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'dodel') { SLIPS = SLIPS.filter(x => x.id !== UI.overlay.id); store.set('nh.slips', SLIPS); UI.overlay = null; UI.confirm = null; render(); }
  else if (a === 'togp') { const h = UI.overlay.checked, k = t.dataset.code; h.has(k) ? h.delete(k) : h.add(k); const sc = $('#ov .overlay').scrollTop; $('#ov').innerHTML = overlayHTML(); $('#ov .overlay').scrollTop = sc; }
  else if (a === 'pickall') { DB.products.forEach(p => { if (p.show && pickShown(p.code, UI.overlay)) UI.overlay.checked.add(p.code); }); $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'picknone') { UI.overlay.checked.clear(); $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'savememo') { setMemo(UI.overlay.code, $('#mm').value.trim()); }
  else if (a === 'clearmemo') { setMemo(UI.overlay.code, ''); }
  else if (a === 'resetmemo') { setMemo(UI.overlay.code, null); }
  else if (a === 'aorder') { UI.overlay = { type: 'aorder', list: areas() }; render(); }
  else if (a === 'aup' || a === 'adown' || a === 'atop') {
    const l = UI.overlay.list, i = +t.dataset.i, j = a === 'aup' ? i - 1 : a === 'adown' ? i + 1 : 0;
    if (j >= 0 && j < l.length) l.splice(j, 0, l.splice(i, 1)[0]);
    const sc = $('#ov .overlay').scrollTop; $('#ov').innerHTML = overlayHTML(); $('#ov .overlay').scrollTop = sc;
  }
  else if (a === 'saveaorder') { const l = UI.overlay.list; SET.areaOrder = l.concat(SET.areaOrder.filter(x => !l.includes(x))); store.set('nh.settings', SET); UI.overlay = null; render(); }
  else if (a === 'toarea') { if (UI.overlay.checked.size) { UI.overlay = { type: 'area', codes: [...UI.overlay.checked], back: UI.overlay }; render(); } }
  else if (a === 'backdeliv') { UI.overlay = UI.overlay.back; render(); paintDeliv(); }
  else if (a === 'setarea') { setArea(UI.overlay.codes, t.dataset.a); }
  else if (a === 'newarea') { const v = $('#na').value.trim(); if (v && !['すべて', 'チェック済み'].includes(v)) setArea(UI.overlay.codes, v); else $('#na').focus(); }
  else if (a === 'resetarea') { setArea(UI.overlay.codes, null); }
  else if (a === 'togd') { const h = UI.overlay.checked, k = t.dataset.code; h.has(k) ? h.delete(k) : h.add(k); paintDeliv(); }
  else if (a === 'darea') { UI.overlay.area = t.dataset.a; paintDeliv(); }
  else if (a === 'dall' || a === 'dnone') { document.querySelectorAll('#ov .pick').forEach(b => { if (!b.hidden) a === 'dall' ? UI.overlay.checked.add(b.dataset.code) : UI.overlay.checked.delete(b.dataset.code); }); paintDeliv(); }
  else if (a === 'savedeliv') { SET.deliv = [...UI.overlay.checked]; store.set('nh.settings', SET); UI.area = 'すべて'; UI.overlay = null; render(); $('#list').scrollTop = 0; }
  else if (a === 'endsale') { UI.overlay = { type: 'endsale', checked: new Set(SET.hidden), back: UI.overlay }; render(); $('#ov .overlay').scrollTop = 0; }
  else if (a === 'backend') { UI.overlay = UI.overlay.back; render(); }
  else if (a === 'saveend') { SET.hidden = [...UI.overlay.checked]; store.set('nh.settings', SET); UI.overlay = UI.overlay.back; render(); }
  else if (a === 'savepick') {
    const o = UI.overlay;
    setCustProds(o.cust, o.checked);
    UI.overlay = null; render();
  }
  else if (a === 'savetemp' || a === 'deltemp') {
    const c = custByCode(UI.sel); const code = UI.overlay.p;
    if (a === 'savetemp') {
      const raw = $('#tp').value.trim(); const v = Number(raw);
      if (raw === '' || !isFinite(v) || v < 0) { UI.msg = { err: true, text: '価格を数字で入れてください（例：590）。' }; $('#ov').innerHTML = overlayHTML(); return; }
      const y = yayoiPrice(c, prodByCode(code));
      if (y && y.v === Math.round(v)) { if (TEMP[c.code]) delete TEMP[c.code][code]; }
      else { (TEMP[c.code] = TEMP[c.code] || {})[code] = { price: Math.round(v), at: new Date().toISOString() }; }
    } else if (TEMP[c.code]) delete TEMP[c.code][code];
    saveTemp(); UI.overlay = null; UI.msg = null; render();
  }
  else if (a === 'savecust') {
    const g = id => $('#' + id).value.trim(); const name = g('cf_name');
    if (!name) { UI.msg = { err: true, text: '名称を入れてください。' }; $('#ov').innerHTML = overlayHTML(); return; }
    const o = UI.overlay; const rate = Number(g('cf_rate')) || 100;
    const data = { name, kana: g('cf_kana'), short: '', area: g('cf_area'), tier: g('cf_tier'), rate, deal: g('cf_deal'), addr: g('cf_addr'), tel: g('cf_tel'), memo: g('cf_memo') };
    if (o.code) { Object.assign(LOCAL.find(x => x.code === o.code), data); }
    else { const code = 'T' + Date.now().toString(36).toUpperCase(); LOCAL.push(Object.assign({ code, amtRound: '切り捨て', taxRound: '切り捨て', show: true, local: true, at: new Date().toISOString() }, data)); UI.sel = code; UI.mode = 'all'; document.body.classList.add('show-detail'); }
    store.set('nh.custLocal', LOCAL); UI.overlay = null; UI.msg = null; render();
  }
  else if (a === 'restorecust') { SET.removed = SET.removed.filter(k => k !== t.dataset.code); store.set('nh.settings', SET); render(); }
  else if (a === 'addcust2') { openCustForm(null); }
  else if (a === 'showremoved2') { UI.overlay = { type: 'removed' }; render(); }
  else if (a === 'exportcust') {
    const rows = [['名称', 'ふりがな', '地域', '単価種類', '掛率', '取引区分', '住所', 'TEL', 'メモ', '追加日']];
    LOCAL.forEach(c => rows.push([c.name, c.kana, c.area, c.tier, c.rate, c.deal, c.addr, c.tel, c.memo, new Date(c.at).toLocaleDateString('ja-JP')]));
    downloadXlsx(rows, '追加した得意先', '追加した得意先', [30, 24, 10, 12, 6, 10, 36, 14, 24, 12]);
  }
  else if (a === 'exporttemp') {
    const rows = [['得意先コード', '得意先名', '商品コード', '商品名', '弥生販売の価格（税抜）', '仮の価格（税抜）', '変更日']];
    for (const cc in TEMP) { const c = custByCode(cc); for (const pc in TEMP[cc]) { const p = prodByCode(pc); const y = c && p ? yayoiPrice(c, p) : null;
      rows.push([cc, c ? c.name : '', pc, p ? p.name : '', y ? y.v : '', TEMP[cc][pc].price, new Date(TEMP[cc][pc].at).toLocaleDateString('ja-JP')]); } }
    downloadXlsx(rows, '仮の価格', '仮の価格', [12, 30, 10, 30, 18, 16, 12]);
  }
  else if (a === 'cleartemp') { UI.confirm = 'cleartemp'; $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'docleartemp') { TEMP = {}; saveTemp(); UI.confirm = null; UI.msg = { text: '仮の価格をすべて消しました。' }; render(); }
  else if (a === 'savekw') {
    SET.jodaiKeywords = $('#kw').value.split(/[、,，\s]+/).map(s => s.trim()).filter(Boolean);
    store.set('nh.settings', SET); UI.msg = { text: '設定を保存しました。新しく開いた得意先から反映されます。' }; render();
  }
});
$('#ov').addEventListener('focusout', e => { if (e.target.id === 'slipday' && UI.overlay && !validDay(e.target.value)) e.target.value = shownDay(); });
$('#ov').addEventListener('change', async e => {
  if (e.target.id === 'slipday') { setSlipDay(e.target.value); return; }
  if (e.target.id === 'sealfile' && e.target.files.length) {
    const f = e.target.files[0]; readCompanyForm();
    const url = await new Promise((ok, ng) => { const fr = new FileReader(); fr.onload = () => ok(fr.result); fr.onerror = ng; fr.readAsDataURL(f); });
    CO.seal = url; UI.msg = saveCompany() ? { text: '角印を読み込みました。' } : { err: true, text: '画像が大きすぎて保存できませんでした。' };
    if (UI.msg.err) CO.seal = '';
    $('#ov').innerHTML = overlayHTML(); return;
  }
  if (e.target.id !== 'files' || !e.target.files.length) return;
  try {
    const f = await importFiles([...e.target.files]);
    const parts = [];
    if (f.customers) parts.push(`得意先 ${f.customers.length}件を更新${f.customers.length <= 5 ? '（' + f.customers.map(c => c.name).join('・') + '）' : ''}`);
    if (f.products) parts.push(`商品 ${f.products.length}件を更新`);
    if (f.indiv) parts.push(`個別価格 ${f.indiv.count}件`);
    if (f.plist) parts.push(`弥生の商品価格表 ${f.plist.custs.map(k => (custByCode(k) || { name: '得意先 ' + k }).name).join('・')}（${f.plist.count}件）`);
    const dup = LOCAL.filter(l => DB.customers.some(c => norm(c.name) === norm(l.name)));
    if (dup.length) parts.push(`タブレットで追加した得意先のうち、弥生にも同じ名前がある：${dup.map(c => c.name).join('・')}（不要なら削除してください）`);
    const done = settleTemp(); const left = tempCount();
    if (done) parts.push(`弥生に反映済みの仮の価格 ${done}件を消去`);
    if (left) parts.push(`まだ弥生と違う仮の価格が ${left}件 あります`);
    UI.msg = { text: '読み込みました：' + parts.join('、') };
  } catch (err) { UI.msg = { err: true, text: err.message || String(err) }; }
  render();
});
/* ---------- 配達先を選ぶ ---------- */
// 初めて選ぶときは、使ったことのある得意先（納品記録・店の商品・仮の価格・個別価格がある）にチェックを入れておく
function openDeliv() {
  if (!DB) return;
  let checked = new Set(SET.deliv); const first = !checked.size;
  if (first) {
    const used = new Set([...SLIPS.map(r => r.custCode), ...Object.keys(SET.custProds), ...Object.keys(TEMP), ...Object.keys(DB.indiv).filter(k => Object.keys(DB.indiv[k]).length)]);
    checked = new Set(activeCustomers().filter(c => !c.local && used.has(c.code)).map(c => c.code));
  }
  UI.overlay = { type: 'deliv', checked, first, area: 'すべて', q: '' }; UI.confirm = null; render(); paintDeliv();
}
/* ---------- 地域を直す ---------- */
function setArea(codes, name) {   // name が null なら弥生のとおりに戻す
  codes.forEach(k => {
    const l = LOCAL.find(x => x.code === k);
    if (l) { if (name) l.area = name; delete SET.areaFix[k]; }
    else if (name) SET.areaFix[k] = name; else delete SET.areaFix[k];
  });
  store.set('nh.settings', SET); store.set('nh.custLocal', LOCAL);
  const b = UI.overlay.back;
  if (b) { b.checked = new Set(); b.done = name ? `${codes.length}店を「${name}」にしました。` : `${codes.length}店を弥生のとおりに戻しました。`; if (b.area !== 'すべて' && !listCustomers().some(c => areaOf(c) === b.area)) b.area = 'すべて'; }
  UI.overlay = b || null; render(); if (b) paintDeliv();
}
function areaHTML(o) {
  const cs = o.codes.map(custByCode).filter(Boolean), cur = new Set(cs.map(areaOf));
  const as = [...new Set([...AREA_ORDER, ...activeCustomers().map(areaOf)])].filter(a => a !== '未分類').sort((a, b) => areaOrd(a) - areaOrd(b) || a.localeCompare(b, 'ja'));
  const fixed = cs.filter(c => SET.areaFix[c.code]);
  return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="地域を直す">
    <h2>地域を直す（全端末共通）</h2>
    <div><b>${esc(cs.slice(0, 5).map(c => c.name).join('、'))}</b>${cs.length > 5 ? ` ほか${cs.length - 5}店` : ''}</div>
    <div class="small">移す先を押してください。弥生販売のデータは変わりません。弥生を読み込み直しても、ここで直した地域が残ります。</div>
    <div class="seg">${as.map(a => `<button data-act="setarea" data-a="${esc(a)}" aria-pressed="${cur.size === 1 && cur.has(a)}">${esc(a)}</button>`).join('')}</div>
    <div class="field"><label for="na"><b>新しい地域・分類を作る</b></label><div style="display:flex;gap:8px"><input id="na" maxlength="12" placeholder="例：輪島、直売所" autocomplete="off" style="flex:1;min-width:0"><button class="btn" data-act="newarea">作って移す</button></div></div>
    <div class="btns">${fixed.length ? '<button class="btn" data-act="resetarea">弥生のとおりに戻す</button>' : ''}<button class="btn" data-act="${o.back ? 'backdeliv' : 'close'}">やめる</button></div>
  </div></div>`;
}
const memoOf = c => c.code in SET.memoFix ? SET.memoFix[c.code] : (c.memo || '');
function memoHTML(o) {
  const c = custByCode(o.code), fixed = c.code in SET.memoFix;
  return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="メモを直す">
    <h2>メモを直す（全端末共通）</h2>
    <div><b>${esc(c.name)}</b></div>
    <div class="field"><label for="mm"><b>店の画面に出すメモ</b>（空にして保存すると、出なくなります）</label><textarea id="mm" rows="4" style="width:100%;box-sizing:border-box;font:inherit;padding:10px;border:1px solid var(--line);border-radius:10px;background:var(--surface);color:inherit">${esc(memoOf(c))}</textarea></div>
    ${c.local ? '' : `<div class="small">弥生販売のメモは変わりません。弥生を読み込み直しても、ここで直した内容が残ります。${fixed && c.memo ? '<br>弥生のメモ：' + esc(c.memo) : ''}</div>`}
    <div class="btns">${fixed ? '<button class="btn" data-act="resetmemo">弥生のとおりに戻す</button>' : ''}<button class="btn" data-act="clearmemo">メモを消す</button><button class="btn" data-act="close">やめる</button><button class="btn pri" data-act="savememo">保存</button></div>
  </div></div>`;
}
function setMemo(code, v) {   // v が null なら弥生のとおりに戻す
  const l = LOCAL.find(x => x.code === code), c = custByCode(code);
  if (l) { l.memo = v || ''; store.set('nh.custLocal', LOCAL); }
  else { if (v === null || v === (c.memo || '')) delete SET.memoFix[code]; else SET.memoFix[code] = v; store.set('nh.settings', SET); }
  UI.overlay = null; render();
}
function delivHTML(o) {
  const am = o.mode === 'area';
  const cs = am ? listCustomers() : activeCustomers().filter(c => !c.local);
  cs.sort((a, b) => areaOrd(areaOf(a)) - areaOrd(areaOf(b)) || areaOf(a).localeCompare(areaOf(b), 'ja') || norm(a.kana || a.name).localeCompare(norm(b.kana || b.name), 'ja'));
  const as = ['すべて', ...new Set(cs.map(areaOf)), 'チェック済み']; let rows = '', cur = null;
  for (const c of cs) {
    const a = areaOf(c); if (a !== cur) { cur = a; rows += `<div class="pcat" data-a="${esc(a)}">${esc(a)}</div>`; }
    const on = o.checked.has(c.code);
    rows += `<button class="pick ${on ? 'on' : ''}" data-act="togd" data-code="${esc(c.code)}" data-a="${esc(a)}" data-n="${esc(norm(c.name) + ' ' + norm(c.kana) + ' ' + c.code)}" aria-pressed="${on}"><span class="box2">${on ? '✓' : ''}</span><span class="pn"><span class="k">${esc(c.name)}</span><span class="s">${esc(c.code)}${c.addr ? '　' + esc(c.addr.replace(/^石川県/, '')) : ''}</span></span></button>`;
  }
  return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="${am ? '地域を直す' : '配達先を選ぶ'}">
    <h2>${am ? '地域をまとめて直す' : '配達先を選ぶ（全端末共通）'}</h2>
    ${o.done ? `<div class="msg">${esc(o.done)}</div>` : ''}
    <div class="small">${am ? '直したい得意先にチェックを入れて、下の「移す先を選ぶ」を押してください。' : 'チェックした得意先だけが、ふだんの一覧に出ます。ほかの得意先も消えません。名前で検索すると出ます。弥生販売のデータは変わりません。'}</div>
    ${o.first ? '<div class="small"><b>納品記録・店の商品・仮の価格・個別価格のある得意先に、先にチェックを入れてあります。</b></div>' : ''}
    <div class="field"><input id="dq" type="search" placeholder="得意先名・ふりがな・コードでしぼる" autocomplete="off" value="${esc(o.q)}"></div>
    <div class="seg dseg">${as.map(a => `<button data-act="darea" data-a="${esc(a)}">${esc(a)}</button>`).join('')}</div>
    <div class="btns" style="justify-content:flex-start"><button class="btn" data-act="dall">出ている店を全部チェック</button><button class="btn" data-act="dnone">出ている店を全部外す</button>${am ? '<button class="btn" data-act="aorder">カテゴリの順番を変える</button>' : ''}</div>
    <div class="plist">${rows}</div>
    <div class="btns stick"><span class="small" id="dcount" style="align-self:center;margin-right:auto"></span><button class="btn" data-act="close">やめる</button>${am ? '<button class="btn pri" data-act="toarea">移す先を選ぶ</button>' : '<button class="btn pri" data-act="savedeliv">保存</button>'}</div>
  </div></div>`;
}
function paintDeliv() {   // 件数が多いので、作り直さずに表示だけ変える
  const o = UI.overlay, q = norm(o.q), seen = new Set(); let n = 0;
  document.querySelectorAll('#ov .pick').forEach(b => {
    const on = o.checked.has(b.dataset.code); if (on) n++;
    if (b.classList.contains('on') !== on) { b.classList.toggle('on', on); b.setAttribute('aria-pressed', on); b.firstElementChild.textContent = on ? '✓' : ''; }
    b.hidden = !((o.area === 'すべて' || (o.area === 'チェック済み' ? on : b.dataset.a === o.area)) && (!q || b.dataset.n.includes(q)));
    if (!b.hidden) seen.add(b.dataset.a);
  });
  document.querySelectorAll('#ov .pcat').forEach(x => { x.hidden = !seen.has(x.dataset.a); });
  document.querySelectorAll('#ov .dseg button').forEach(b => b.setAttribute('aria-pressed', b.dataset.a === o.area));
  $('#dcount').textContent = o.mode === 'area' ? `${n}店を選択中` : `配達先 ${n}店`;
}
$('#ov').addEventListener('input', e => { if (e.target.id === 'dq') { UI.overlay.q = e.target.value; paintDeliv(); } });
function openPick(cust) {
  if (!DB) return;
  const checked = usualCodes(custByCode(cust));
  UI.overlay = { type: 'pick', cust, checked, keep: new Set(checked) }; UI.confirm = null; render();
}
function downloadXlsx(rows, sheet, base, widths) {
  const ws = XLSX.utils.aoa_to_sheet(rows); ws['!cols'] = widths.map(w => ({ wch: w }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, sheet);
  const d = new Date(); const name = `${base}_${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}.xlsx`;
  const blob = new Blob([XLSX.write(wb, { bookType: 'xlsx', type: 'array' })], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob); const link = document.createElement('a'); link.href = url; link.download = name;
  document.body.appendChild(link); link.click(); link.remove(); setTimeout(() => URL.revokeObjectURL(url), 5000);
}
function openCustForm(code) { if (!DB) return; UI.overlay = { type: 'custform', code }; UI.msg = null; UI.confirm = null; render(); setTimeout(() => { const i = $('#cf_name'); if (i && !code) i.focus(); }, 50); }
function openData() { UI.overlay = { type: 'data' }; UI.msg = null; render(); }
$('#dataBtn').addEventListener('click', openData);
$('#recBtn').addEventListener('click', () => { UI.view = UI.view === 'rec' ? 'cust' : 'rec'; if (UI.view === 'rec') document.body.classList.add('show-detail'); render(); $('#detail').scrollTop = 0; });
$('#q').addEventListener('input', e => { UI.q = e.target.value; $('#qclr').hidden = !UI.q; renderChips(); renderList(); });
$('#qclr').addEventListener('click', () => { UI.q = ''; $('#q').value = ''; $('#qclr').hidden = true; renderChips(); renderList(); $('#q').focus(); });

render();
if ('serviceWorker' in navigator && location.protocol.startsWith('http')) {
  navigator.serviceWorker.register('sw.js').catch(() => {});
}
