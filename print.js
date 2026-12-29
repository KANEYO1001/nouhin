/* 納品価格帳 — 伝票の印刷
   月締め＝納品書＋納品書（写）の2枚、都度＝納品書 兼 請求書＋（写）＋領収書の3枚。
   A4の2分割（148.5mm）・3分割（99mm）のミシン目用紙に位置を合わせてある。
   会社情報・角印・伝票番号は 'nh.company' に保存する（角印と伝票番号は同期しない）。 */
'use strict';
const COMPANY_DEFAULT = {
  name: 'カネヨ醤油株式会社', zip: '925-0576', addr: '石川県羽咋郡志賀町鹿頭ムの2',
  tel: '0767-46-1001', fax: '0767-46-1001', regno: 'T9220001016304',
  bank: '', seal: '', prefix: 'T', nextNo: 1, sealOn: { seikyu: true, ryoshu: true }
};
let CO = Object.assign({}, COMPANY_DEFAULT, store.get('nh.company', {}));
function saveCompany() { return store.set('nh.company', CO); }

const wareki = day => { const [y, m, d] = day.split('-').map(Number); return `${y}年${m}月${d}日`; };
const fmtNo = r => r.no || '';
function nextSlipNo() {
  const n = Math.max(1, Math.floor(Number(CO.nextNo) || 1));
  CO.nextNo = n + 1; saveCompany();
  return (CO.prefix || '') + String(n).padStart(5, '0');
}
/* 伝票の種類。r.form＝'tsuki'（月締め）/'tsudo'（都度）、r.taxRef＝月締めに税込も参考で載せる、r.receipt＝領収書を付ける。
   同じ店で前に印刷した形があればそれに合わせ、なければ弥生の取引区分と店名で決める。 */
const TAXREF_NAMES = ['いこいの村', 'とぎ海街道'];
const FORM_LINES = { tsuki: 12, tsudo: 6 };
function lastPrinted(r) {
  let b = null; SLIPS.forEach(x => { if (x !== r && x.custCode === r.custCode && x.form && x.printed && (!b || x.at > b.at)) b = x; }); return b;
}
function formOpts(r, o = {}) {
  const pick = (k, def) => o[k] !== undefined ? o[k] : r[k] !== undefined ? r[k] : (p && p[k] !== undefined ? p[k] : def);
  const p = lastPrinted(r), cash = (r.deal || '').includes('現金');
  const form = pick('form', cash ? 'tsudo' : 'tsuki');
  return { form, taxRef: pick('taxRef', TAXREF_NAMES.some(n => norm(r.custName).includes(norm(n)))),
    receipt: pick('receipt', r.third ? r.third === 'ryoshu' : cash) };
}

function custBlock(r) {
  return `<div class="pv-to">
    ${r.custZip ? `<div>〒${esc(r.custZip)}</div>` : ''}${r.custAddr ? `<div>${esc(r.custAddr)}</div>` : ''}
    <div class="pv-name"><span>${esc(r.custName)}</span><span class="sama">様</span></div></div>`;
}
function coBlock(kind) {
  const seal = CO.seal && ((kind === 'seikyu' && CO.sealOn.seikyu) || (kind === 'ryoshu' && CO.sealOn.ryoshu));
  return `<div class="pv-co">
    <div>〒${esc(CO.zip)}　${esc(CO.addr)}</div>
    <div class="pv-coname">${esc(CO.name)}</div>
    <div>TEL ${esc(CO.tel)}${CO.fax ? '　FAX ' + esc(CO.fax) : ''}</div>
    ${kind !== 'juryo' && CO.regno ? `<div>登録番号 ${esc(CO.regno)}</div>` : ''}
    ${seal ? `<img class="pv-seal" src="${CO.seal}" alt="">` : ''}</div>`;
}
function headHTML(kind, r, reissue) {
  const co = kind === 'ken' ? 'seikyu' : kind === 'kenU' ? 'copy' : kind === 'ryoshu' ? 'ryoshu' : 'juryo';
  return `<div class="pv-head">
    <div class="pv-left">${custBlock(r)}</div>
    <div class="pv-right">
      <div class="pv-titlerow"><span class="pv-title ${/^ken/.test(kind) ? 'long' : ''}">${TITLES[kind]}</span>${reissue ? '<span class="pv-re">再発行</span>' : ''}</div>
      <div class="pv-meta"><span>No. ${esc(fmtNo(r))}</span><span>${kind === 'ryoshu' ? '領収日' : '納品日'} ${wareki(saleDay(r))}</span></div>
      ${coBlock(co)}
    </div></div>`;
}
function taxRows(s) {
  return [...s.taxes].sort((a, b) => a.rate - b.rate).map(t => `${t.rate}%${t.rate === 8 ? '（軽減）' : ''}対象 ${yen(t.base)}円　消費税 ${yen(t.tax)}円`).join('<br>');
}
const SIGN = '<div class="pv-sign"><b>受領サイン</b><span>上記の品を受け取りました。</span></div>';
// mode：'ex'＝税抜だけ、'ref'＝税込も参考で、'tax'＝税抜・税込（正式）
function itemTable(r, rows, mode, sign) {
  const s = r.slip; let body = '';
  for (let i = 0; i < rows; i++) {
    const l = s.lines[i];
    body += l ? `<tr><td class="nm">${esc(l.name)}</td><td class="n">${l.qty}</td><td class="u">${esc(l.unitLabel)}</td><td class="n">${yen(l.price)}</td><td class="n">${yen(l.amount)}</td><td class="bk">${l.taxRate === 8 ? '軽' : ''}</td></tr>`
      : '<tr><td class="nm">&nbsp;</td><td></td><td></td><td></td><td></td><td></td></tr>';
  }
  const kei = s.taxes.some(t => t.rate === 8) ? '<br>「軽」は軽減税率（8%）対象' : '';
  const note = `<div class="pv-taxnote">${mode === 'ex' ? '価格はすべて税抜です。消費税は月締めの請求書で計算します。'
    : (mode === 'ref' ? '消費税と税込計は参考です（正式な額は請求書で）。<br>' : '') + taxRows(s)}${kei}</div>`;
  const sum = mode === 'ex' ? `<div class="pv-sum s1"><span class="k tot">合計（税抜）</span><span class="v tot">${yen(s.sub)}</span></div>`
    : `<div class="pv-sum"><span class="k">税抜額</span><span class="v">${yen(s.sub)}</span><span class="k">消費税額</span><span class="v">${yen(s.tax)}</span><span class="k tot">${mode === 'ref' ? '税込計' : '合計'}</span><span class="v tot">${yen(s.total)}</span></div>`;
  return `<table class="pv-t"><colgroup><col style="width:43%"><col style="width:9%"><col style="width:6%"><col style="width:13%"><col style="width:16%"><col style="width:13%"></colgroup>
    <thead><tr><th>商品名</th><th>数量</th><th>単位</th><th>単価</th><th>金額</th><th>備考</th></tr></thead>
    <tbody>${body}</tbody></table>
    <div class="pv-foot">${sign && mode === 'tax' ? `${SIGN}<div class="pv-rside">${sum}${note.replace(taxRows(s), taxRows(s).replace(/<br>/g, '　／　'))}</div>` : note + sum}</div>${sign && mode !== 'tax' ? SIGN : ''}`;
}
function ryoshuBody(r) {
  const s = r.slip;
  const stamp = s.sub >= 50000;   // 消費税額を分けて書いているので、税抜金額で判定（5万円以上は収入印紙が必要）
  return `<div class="pv-ry">
    <div class="pv-amt"><span class="k">金額</span><span class="v">￥${yen(s.total)}－</span></div>
    <div class="pv-tadashi">但し　商品代として（納品書 No. ${esc(fmtNo(r))}）<br>上記の金額を正に領収いたしました。</div>
    <div class="pv-rybot">
      <table class="pv-t pv-tx"><thead><tr><th>税率</th><th>税抜金額</th><th>消費税額</th><th>税込金額</th></tr></thead><tbody>
        ${[...s.taxes].sort((a, b) => a.rate - b.rate).map(t => `<tr><td>${t.rate}%${t.rate === 8 ? '（軽減税率）' : ''}</td><td class="n">${yen(t.base)}</td><td class="n">${yen(t.tax)}</td><td class="n">${yen(t.base + t.tax)}</td></tr>`).join('')}
        <tr><td>合計</td><td class="n">${yen(s.sub)}</td><td class="n">${yen(s.tax)}</td><td class="n">${yen(s.total)}</td></tr></tbody></table>
      ${stamp ? '<div class="pv-inshi">収入<br>印紙</div>' : ''}
    </div></div>`;
}
const TITLES = { nohin: '納　品　書', nohinU: '納品書（写）', ken: '納品書 兼 請求書', kenU: '納品書 兼 請求書（写）', ryoshu: '領　収　書' };
function partHTML(kind, r, rows, reissue, f) {
  let body = '';
  if (kind === 'ryoshu') body = ryoshuBody(r);
  else if (kind === 'ken' || kind === 'kenU') body = itemTable(r, rows, 'tax', kind === 'kenU') + (kind === 'ken' && CO.bank && !f.receipt ? `<div class="pv-bank">［振込先］${esc(CO.bank)}</div>` : '');
  else body = itemTable(r, rows, f.taxRef ? 'ref' : 'ex', kind === 'nohinU');
  return `<section class="pv-part ${kind}">${headHTML(kind, r, reissue)}${body}</section>`;
}
const fitsOne = (r, f) => r.slip.lines.length <= FORM_LINES[f.form];
// 決まった行数までなら1枚のA4に、それより多ければ1枚ずつ別のページに
function printDocHTML(r, f, reissue) {
  const n = r.slip.lines.length;
  const kinds = f.form === 'tsuki' ? ['nohin', 'nohinU'] : f.receipt ? ['ken', 'kenU', 'ryoshu'] : ['ken', 'kenU'];
  if (fitsOne(r, f)) {
    const m = f.form === 'tsuki' ? 2 : 3, cuts = CO.cutLine === false ? '' : Array.from({ length: m - 1 }, (_, i) => `<i class="pv-cut" style="top:${297 / m * (i + 1)}mm"></i>`).join('');
    return `<div class="pv-page ${m === 2 ? 'two' : 'three'}">${kinds.map(k => partHTML(k, r, FORM_LINES[f.form], reissue, f)).join('')}${cuts}</div>`;
  }
  return kinds.map(k => `<div class="pv-page one ${n > 32 ? 'dense' : ''}">${partHTML(k, r, Math.max(n, 12), reissue, f)}</div>`).join('');
}
function printRecord(r, f) {
  const reissue = (r.printed || 0) > 0;
  $('#print').innerHTML = printDocHTML(r, f, reissue);
  r.printed = (r.printed || 0) + 1; Object.assign(r, f);
  store.set('nh.slips', SLIPS);
  setTimeout(() => window.print(), 80);
}
function recordFromDraft(c, slip) {
  return { id: Date.now().toString(36), at: new Date().toISOString(), date: slipDay(), custCode: c.code, custName: c.name,
    custZip: c.zip || '', custAddr: c.addr || '', deal: c.deal || '', slip };
}
function ensureNo(r) { if (!r.no) { r.no = nextSlipNo(); store.set('nh.slips', SLIPS); } return r.no; }

/* ---------- 画面：印刷の確認 ---------- */
function printOverlayHTML(o) {
  const r = SLIPS.find(x => x.id === o.id); if (!r) return '';
  const f = formOpts(r, o), one = fitsOne(r, f);
  const reissue = (r.printed || 0) > 0;
  const b = (k, v, l) => `<button data-act="popt" data-k="${k}" data-v="${v}" aria-pressed="${String(f[k]) === String(v)}">${l}</button>`;
  const cut = CO.cutLine !== false;
  return `<div class="overlay" data-act="close"><div class="sheet wide" role="dialog" aria-modal="true" aria-label="伝票を印刷">
    <h2>伝票を印刷　<span class="small">No. ${esc(fmtNo(r))}${reissue ? '（印刷済み・再発行になります）' : ''}</span></h2>
    ${dateRow(saleDay(r), reissue ? '印刷済みです。日付を変えたときは、伝票を印刷し直してください。' : '')}
    <div class="popts">
      <div class="seg" role="group" aria-label="伝票の種類"><span class="lab">伝票の種類</span>${b('form', 'tsuki', '月締め（納品書 2枚）')}${b('form', 'tsudo', '都度（納品書 兼 請求書）')}</div>
      ${f.form === 'tsuki' ? `<div class="seg" role="group" aria-label="金額"><span class="lab">金額</span>${b('taxRef', false, '税抜だけ')}${b('taxRef', true, '税込の合計も載せる')}</div>`
      : `<div class="seg" role="group" aria-label="領収書"><span class="lab">領収書</span>${b('receipt', true, '付ける（その場で受け取った）')}${b('receipt', false, '付けない')}</div>`}
      ${one ? `<div class="seg" role="group" aria-label="切り取り線"><span class="lab">切り取り線</span><button data-act="cutline" data-v="1" aria-pressed="${cut}">印刷する</button><button data-act="cutline" data-v="" aria-pressed="${!cut}">しない（ミシン目の用紙）</button></div>` : ''}
    </div>
    <div class="small">用紙：${one ? `A4 1枚（ミシン目の用紙なら${f.form === 'tsuki' ? '2分割' : '3分割'}）` : `品数が多いので、ミシン目のない普通のA4に1枚ずつ印刷します`}</div>
    ${!CO.seal ? '<div class="small">角印が未設定です。「データ更新」→「伝票の会社情報」で角印の画像を読み込めます。</div>' : ''}
    <div class="pv-scroll"><div class="pv-zoom">${printDocHTML(r, f, reissue)}</div></div>
    <div class="small">プリンターの設定で「用紙 A4」「倍率 100%（実際のサイズ）」を選んでください。「白黒」にするとインクが長持ちします（角印は灰色になります）。</div>
    <div class="btns"><button class="btn" data-act="close">閉じる</button><button class="btn pri" data-act="doprint">印刷する</button></div>
  </div></div>`;
}
function fitPreview() {
  const sc = document.querySelector('.pv-scroll'), z = document.querySelector('.pv-zoom');
  if (!sc || !z) return;
  z.style.zoom = 1; const w = z.scrollWidth || 794;
  z.style.zoom = Math.min(1, (sc.clientWidth - 4) / w);
}
window.addEventListener('resize', fitPreview);

/* ---------- 画面：会社情報 ---------- */
function companyOverlayHTML() {
  const f = (id, label, v, extra = '') => `<div class="field"><label for="${id}">${label}</label><input id="${id}" value="${esc(v)}" ${extra}></div>`;
  return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="伝票の会社情報">
    <h2>伝票の会社情報</h2>
    ${UI.msg ? `<div class="msg ${UI.msg.err ? 'err' : ''}">${esc(UI.msg.text)}</div>` : ''}
    <div class="small">伝票に印刷する自社の情報です。会社名・住所・振込先などは、同期するとほかの端末にも入ります。角印と伝票番号は端末ごとに設定します。</div>
    <div class="form2">
      ${f('co_name', '会社名', CO.name)}${f('co_zip', '郵便番号', CO.zip)}
      ${f('co_addr', '住所', CO.addr)}${f('co_regno', '登録番号（インボイス）', CO.regno)}
      ${f('co_tel', 'TEL', CO.tel, 'type="tel"')}${f('co_fax', 'FAX', CO.fax, 'type="tel"')}
    </div>
    ${f('co_bank', '振込先（納品書 兼 請求書で、領収書を付けないときに印刷。空欄なら印刷しない）', CO.bank)}
    <div class="form2">
      ${f('co_prefix', '伝票番号の頭の文字（端末ごとに変える。例：T、S）', CO.prefix)}
      ${f('co_next', '次の伝票番号', CO.nextNo, 'type="number" inputmode="numeric" min="1"')}
    </div>
    <div class="tmpline"><div><b>角印</b><br><span class="small">背景が透明な画像（PNG）を選んでください。</span>
      <div class="small"><label><input type="checkbox" id="co_s1" ${CO.sealOn.seikyu ? 'checked' : ''}> 納品書 兼 請求書に押す</label>　<label><input type="checkbox" id="co_s2" ${CO.sealOn.ryoshu ? 'checked' : ''}> 領収書に押す</label></div></div>
      <span class="btns">${CO.seal ? `<img src="${CO.seal}" alt="角印" style="width:56px;height:56px">` : ''}
        <label class="btn">画像を選ぶ<input type="file" id="sealfile" accept="image/*" hidden></label>${CO.seal ? '<button class="btn dan" data-act="delseal">外す</button>' : ''}</span></div>
    <div class="btns"><button class="btn" data-act="close">閉じる</button><button class="btn pri" data-act="saveco">保存</button></div>
  </div></div>`;
}
function readCompanyForm() {
  const g = id => $('#' + id).value.trim();
  Object.assign(CO, { name: g('co_name'), zip: g('co_zip'), addr: g('co_addr'), regno: g('co_regno'), tel: g('co_tel'), fax: g('co_fax'),
    bank: g('co_bank'), prefix: g('co_prefix'), nextNo: Math.max(1, Math.floor(Number(g('co_next')) || 1)),
    sealOn: { seikyu: $('#co_s1').checked, ryoshu: $('#co_s2').checked } });
}
