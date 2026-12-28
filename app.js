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
function chainOf(c) { return (SET.chains || []).find(k => k && norm(c.name).includes(norm(k))) || null; }
// 一覧のタブ：Aコープ・ロッキーなどのチェーン店は地域とは別のタブ、それ以外は地域（在所）
function areaOf(c) { return chainOf(c) || c.area || '未分類'; }
function areaOrd(a) { const ci = (SET.chains || []).indexOf(a); if (ci >= 0) return -100 + ci; const i = AREA_ORDER.indexOf(a); return i < 0 ? (a === '未分類' ? 99 : 50) : i; }
function areas() {
  const set = new Set(activeCustomers().map(areaOf));
  const ord = areaOrd;
  return ['すべて', ...[...set].sort((a, b) => ord(a) - ord(b))];
}
function renderChips() {
  const as = areas(); if (!as.includes(UI.area)) UI.area = 'すべて';
  $('#chips').innerHTML = as.map(a => `<button class="chip ${(SET.chains || []).includes(a) ? 'chain' : ''}" data-a="${esc(a)}" aria-pressed="${a === UI.area}">${esc(a)}</button>`).join('');
}
function renderList() {
  if (!DB) { $('#list').innerHTML = '<div class="empty">データがまだありません。「データ更新」から読み込んでください。</div>'; return; }
  const q = norm(UI.q);
  let rows = activeCustomers().filter(c => (UI.area === 'すべて' || areaOf(c) === UI.area) &&
    (!q || norm(c.name).includes(q) || norm(c.kana).includes(q) || norm(c.short).includes(q) || c.code.includes(q)));
  const ord = areaOrd;
  rows.sort((a, b) => ord(areaOf(a)) - ord(areaOf(b)) || norm(a.kana || a.name).localeCompare(norm(b.kana || b.name), 'ja'));
  let html = '', cur = null;
  for (const c of rows) {
    const a = areaOf(c);
    if (a !== cur) { cur = a; html += `<div class="grp">${esc(a)}</div>`; }
    const ti = tierIdx(c);
    const hasInd = DB.indiv[c.code] && Object.keys(DB.indiv[c.code]).length;
    const dr = DRAFT[c.code] && Object.keys(DRAFT[c.code].qty).length;
    html += `<button class="row" data-c="${esc(c.code)}" aria-current="${UI.view === 'cust' && UI.sel === c.code}">
      <div class="grow"><div class="nm">${esc(c.name)}</div><div class="sub">${c.local ? '' : esc(c.code)}${chainOf(c) && c.area ? '　' + esc(c.area) : ''}${c.addr ? '　' + esc(c.addr.replace(/^石川県/, '')) : ''}</div></div>
      ${c.local ? '<span class="tag tmp">追加</span>' : ''}
      ${dr ? '<span class="tag draft">入力中</span>' : ''}
      ${c.deal.includes('現金') ? '<span class="tag cash">現金</span>' : ''}
      ${TEMP[c.code] ? '<span class="tag tmp">仮</span>' : ''}
      ${hasInd ? '<span class="tag gold">個別</span>' : ''}
      <span class="tag ${ti === 1 && c.rate === 100 ? '' : 'acc'}">${esc(['上代', '単価1', '単価2', '単価3', '単価4'][ti])}${c.rate !== 100 ? ' ' + c.rate + '%' : ''}</span></button>`;
  }
  $('#list').innerHTML = (html || `<div class="empty">当てはまる得意先がありません。地域を「すべて」にすると見つかる場合があります。</div>`) +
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
  const meta = [c.local ? 'タブレットで追加' : c.code, chainOf(c), c.area, TIER_LABEL[ti] + (c.rate !== 100 ? `・掛率${c.rate}%` : '')].filter(Boolean);
  let h = `<div class="wrap">
    <button class="back" data-act="back">← 得意先一覧</button>
    <div><h1 class="cname">${esc(c.name)}</h1>
      <div class="meta">${meta.map(m => `<span>${esc(m)}</span>`).join('')}${c.deal ? `<span class="${c.deal.includes('現金') ? 'cash' : ''}">${esc(c.deal)}</span>` : ''}</div>
      ${c.addr || c.tel ? `<div class="info" style="margin-top:6px">${esc(c.addr)}${c.tel ? '　TEL ' + esc(c.tel) : ''}</div>` : ''}
    </div>`;
  if (c.memo) h += `<div class="note">${esc(c.memo)}</div>`;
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
    <div class="custacts">${c.local ? '<button class="btn" data-act="editcustomer">得意先の情報を直す</button>' : ''}<button class="btn dan" data-act="rmcustomer">${c.local ? 'この得意先を削除' : '閉業などで一覧から外す'}</button></div>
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
      <div class="small">${new Date().toLocaleDateString('ja-JP')}　${esc(TIER_LABEL[tierIdx(c)])}${c.rate !== 100 ? '・掛率' + c.rate + '%' : ''}　${esc(c.deal)}</div>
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
      <h2>${esc(r.custName)} 様</h2><div class="small">${new Date(r.at).toLocaleString('ja-JP')}　得意先コード ${esc(r.custCode)}${r.no ? '　伝票 No. ' + esc(r.no) + (r.printed ? '（印刷 ' + r.printed + '回）' : '') : ''}</div>
      ${slipTableHTML(r.slip)}${conf}
      <div class="btns"><button class="btn dan" data-act="del">削除</button><button class="btn" data-act="close">閉じる</button><button class="btn pri" data-act="printrec">伝票を印刷</button></div>
    </div></div>`;
  }
  if (o.type === 'pick') {
    let rows = '', cat = null;
    const prods = DB.products.filter(p => p.show).map(p => ({ p, g: groupOf(p) })).sort((a, b) => a.g[0] - b.g[0] || Number(a.p.code) - Number(b.p.code));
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
      <div class="btns" style="justify-content:flex-start"><button class="btn" data-act="pickall">すべてチェック</button><button class="btn" data-act="picknone">すべて外す</button><span class="small" style="align-self:center">表示 ${n} / ${prods.length} 商品</span></div>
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
  const list = SLIPS.slice().sort((a, b) => b.at.localeCompare(a.at));
  let h = `<div class="wrap"><button class="back" data-act="back">← 得意先一覧</button><h1 class="cname">納品記録</h1>
    <p class="info">「納品記録に保存」した納品内容です。このタブレットの中に保存されています。</p>`;
  let day = null;
  for (const r of list) {
    const d = new Date(r.at).toLocaleDateString('ja-JP', { year: 'numeric', month: 'long', day: 'numeric', weekday: 'short' });
    if (d !== day) { day = d; h += `<h2 style="font-size:15px;color:var(--muted);margin:8px 0 0">${esc(d)}</h2>`; }
    h += `<button class="rec" data-rec="${esc(r.id)}"><span><b>${esc(r.custName)}</b><br><span class="small">${new Date(r.at).toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' })}${r.no ? '・No.' + esc(r.no) : ''}・${r.slip.lines.length}品 ${r.slip.count}点${r.slip.jodai ? '・上代 ' + yen(r.slip.jsub) + '円' : ''}</span></span><span class="amt">${yen(r.slip.sub)}円</span></button>`;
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
$('#chips').addEventListener('click', e => { const b = e.target.closest('.chip'); if (!b) return; UI.area = b.dataset.a; store.set('nh.area', UI.area); renderChips(); renderList(); });
$('#list').addEventListener('click', e => {
  const f = e.target.closest('[data-act]');
  if (f && f.dataset.act === 'addcust') { openCustForm(null); return; }
  if (f && f.dataset.act === 'showremoved') { UI.overlay = { type: 'removed' }; UI.confirm = null; render(); return; }
  const b = e.target.closest('.row'); if (!b) return; UI.confirm = null;
  UI.sel = b.dataset.c; UI.view = 'cust'; UI.mode = null;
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
  else if (a === 'third') { UI.overlay.third = t.dataset.v; $('#ov').innerHTML = overlayHTML(); fitPreview(); }
  else if (a === 'doprint') { const o = UI.overlay; const r = SLIPS.find(x => x.id === o.id); if (r) printRecord(r, o.third || r.third || defaultThird(r)); }
  else if (a === 'company') { UI.overlay = { type: 'company' }; UI.msg = null; UI.confirm = null; render(); }
  else if (a === 'saveco') { readCompanyForm(); UI.msg = saveCompany() ? { text: '保存しました。' } : { err: true, text: '保存できませんでした。' }; $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'delseal') { readCompanyForm(); CO.seal = ''; saveCompany(); UI.msg = { text: '角印を外しました。' }; $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'del') { UI.confirm = 'del'; $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'dodel') { SLIPS = SLIPS.filter(x => x.id !== UI.overlay.id); store.set('nh.slips', SLIPS); UI.overlay = null; UI.confirm = null; render(); }
  else if (a === 'togp') { const h = UI.overlay.checked, k = t.dataset.code; h.has(k) ? h.delete(k) : h.add(k); const sc = $('#ov .overlay').scrollTop; $('#ov').innerHTML = overlayHTML(); $('#ov .overlay').scrollTop = sc; }
  else if (a === 'pickall') { DB.products.forEach(p => UI.overlay.checked.add(p.code)); $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'picknone') { UI.overlay.checked.clear(); $('#ov').innerHTML = overlayHTML(); }
  else if (a === 'savepick') {
    const o = UI.overlay;
    if (o.cust) { setCustProds(o.cust, o.checked); UI.mode = 'usual'; }
    else { SET.hidden = DB.products.map(p => p.code).filter(k => !o.checked.has(k)); store.set('nh.settings', SET); }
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
$('#ov').addEventListener('change', async e => {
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
function openPick(cust) {
  if (!DB) return;
  const checked = cust ? usualCodes(custByCode(cust)) : new Set(DB.products.map(p => p.code).filter(k => !isHidden(k)));
  UI.overlay = { type: 'pick', cust: cust || null, checked }; UI.confirm = null; render();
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
$('#q').addEventListener('input', e => { UI.q = e.target.value; $('#qclr').hidden = !UI.q; renderList(); });
$('#qclr').addEventListener('click', () => { UI.q = ''; $('#q').value = ''; $('#qclr').hidden = true; renderList(); $('#q').focus(); });

render();
if ('serviceWorker' in navigator && location.protocol.startsWith('http')) {
  navigator.serviceWorker.register('sw.js').catch(() => {});
}
