/* 納品価格帳 — 複数の端末のデータを同じにする（同期）
   ・ふだんは今までどおり端末内のデータで動く。変えた内容は「送信待ち」に入れ、つながったときに送る。
   ・同じ項目を2台で変えたときは、後で変えたほうが残る。
   ・数量の入力途中・角印・次の伝票番号・選んでいる地域は、端末ごとのまま。 */
'use strict';
const SYNC = (() => {
  const KEYS = ['nh.settings', 'nh.temp', 'nh.custLocal', 'nh.slips', 'nh.company', 'nh.data'];
  const CO_SHARED = ['name', 'zip', 'addr', 'tel', 'fax', 'regno', 'bank'];
  const PREFIXES = ['T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'K', 'M', 'N'];
  const OVERLAP = 10 * 60 * 1000, KEEP_DAYS = 365, CHUNK = 200000;
  const rawSet = store.set;
  let user, ready = false, busy = false, fetching = false, unsub = null, err = '', wait = [], renderT = 0;

  const load = () => Object.assign({ joined: false, cursor: 0, pending: {}, dataVer: '', dataN: 0, want: null, devs: {}, lastOk: '' }, store.get('nh.sync', {}));
  function mut(fn) { const s = load(); fn(s); if (!rawSet('nh.sync', s)) err = 'この端末の保存領域がいっぱいです。古い納品記録を削除してください。'; return s; }
  { const s = load(); if (!s.dev) mut(x => { x.dev = Math.random().toString(36).slice(2, 10); }); }
  const DEV = load().dev;
  const isPC = () => matchMedia('(hover:hover) and (pointer:fine)').matches;
  const now = () => new Date().toISOString();

  /* ---- 端末内のデータ ⇔ 1件ずつの項目 ---- */
  function flatten() {
    const o = {}; const put = (id, v) => { o[id] = JSON.stringify(v); };
    for (const c in TEMP) for (const p in TEMP[c]) put(`temp~${c}~${p}`, TEMP[c][p]);
    for (const c in SET.custProds) put(`cprod~${c}`, SET.custProds[c]);
    SET.removed.forEach(c => put(`removed~${c}`, 1));
    SET.hidden.forEach(c => put(`hid~${c}`, 1));
    SET.deliv.forEach(c => put(`deliv~${c}`, 1));
    for (const c in SET.areaFix) put(`area~${c}`, SET.areaFix[c]);
    LOCAL.forEach(c => put(`cust~${c.code}`, c));
    SLIPS.forEach(r => put(`slip~${r.id}`, r));
    put('set~jodai', SET.jodaiKeywords || []);
    for (const c in SET.pins) put(`pin~${c}`, SET.pins[c]);
    for (const c in SET.memoFix) put(`memo~${c}`, SET.memoFix[c]);
    if (SET.areaOrder.length) put('set~areas', SET.areaOrder);
    put('co~main', CO_SHARED.map(k => CO[k] || ''));
    put(`dev~${DEV}`, { prefix: CO.prefix || '', kind: isPC() ? 'パソコン' : 'タブレット' });
    return o;
  }
  // 届いた1件を端末内のデータに入れる。変えた保存先のキーを touched に加える
  function applyOne(id, json, touched) {
    const v = json == null ? null : JSON.parse(json); const [k, a, b] = id.split('~');
    if (k === 'temp') { if (v) (TEMP[a] = TEMP[a] || {})[b] = v; else if (TEMP[a]) { delete TEMP[a][b]; if (!Object.keys(TEMP[a]).length) delete TEMP[a]; } touched.add('nh.temp'); }
    else if (k === 'cprod') { if (v) SET.custProds[a] = v; else delete SET.custProds[a]; touched.add('nh.settings'); }
    else if (k === 'removed') { SET.removed = SET.removed.filter(x => x !== a); if (v) SET.removed.push(a); touched.add('nh.settings'); }
    else if (k === 'hid') { SET.hidden = SET.hidden.filter(x => x !== a); if (v) SET.hidden.push(a); touched.add('nh.settings'); }
    else if (k === 'deliv') { SET.deliv = SET.deliv.filter(x => x !== a); if (v) SET.deliv.push(a); touched.add('nh.settings'); }
    else if (k === 'pin') { if (v) SET.pins[a] = v; else delete SET.pins[a]; touched.add('nh.settings'); }
    else if (k === 'memo') { if (v !== null) SET.memoFix[a] = v; else delete SET.memoFix[a]; touched.add('nh.settings'); }
    else if (k === 'area') { if (v) SET.areaFix[a] = v; else delete SET.areaFix[a]; touched.add('nh.settings'); }
    else if (k === 'cust' || k === 'slip') {
      const arr = k === 'cust' ? LOCAL : SLIPS, key = k === 'cust' ? 'code' : 'id', i = arr.findIndex(x => x[key] === a);
      if (!v) { if (i >= 0) arr.splice(i, 1); }
      else if (i >= 0) arr[i] = v;
      else if (k === 'cust' || Date.now() - new Date(v.at) < KEEP_DAYS * 864e5) arr.push(v);
      if (k === 'slip') arr.sort((x, y) => x.at < y.at ? -1 : x.at > y.at ? 1 : 0);
      touched.add(k === 'cust' ? 'nh.custLocal' : 'nh.slips');
    }
    else if (id === 'set~jodai') { if (v) SET.jodaiKeywords = v; touched.add('nh.settings'); }
    else if (id === 'set~areas') { SET.areaOrder = v || []; touched.add('nh.settings'); }
    else if (id === 'co~main') { if (v) CO_SHARED.forEach((x, i) => { CO[x] = v[i]; }); touched.add('nh.company'); }
  }
  const valueOf = { 'nh.settings': () => SET, 'nh.temp': () => TEMP, 'nh.custLocal': () => LOCAL, 'nh.slips': () => SLIPS, 'nh.company': () => CO };
  function persist(touched) {
    let ok = true; touched.forEach(k => { if (!rawSet(k, valueOf[k]())) ok = false; });
    if (!ok) err = 'この端末の保存領域がいっぱいです。古い納品記録を削除してください。';
    shadow = flatten(); return ok;
  }

  /* ---- 端末での変更を「送信待ち」に入れる ---- */
  let shadow = flatten();
  // v14で「終売商品」も同期するようにした。前の版ですでに同期を始めた端末では、最初に1回だけ、
  // 初期設定と違う分を送り、全部を受け取り直す（日時を古くしておき、ほかの端末で直した分を優先する）
  function hiddenDiff(at) {
    const d = {}, def = new Set(DEFAULT_HIDDEN), cur = new Set(SET.hidden);
    cur.forEach(c => { if (!def.has(c)) d[`hid~${c}`] = { v: '1', at }; }); def.forEach(c => { if (!cur.has(c)) d[`hid~${c}`] = { v: null, at }; });
    return d;
  }
  if (!load().hidV) mut(s => { if (s.joined) { s.pending = Object.assign(hiddenDiff('2026-01-01T00:00:00.000Z'), s.pending); s.cursor = 0; } s.hidV = 1; });
  // 同期する項目が増えた版では、1回だけ全部を受け取り直す（前の版が読み飛ばした項目を取りこぼさないため）
  if ((load().sch || 0) < 19) mut(s => { s.cursor = 0; s.sch = 19; });
  function changed(k) {
    if (k === 'nh.data') { if (load().joined) mut(s => { s.pending.data = { at: now() }; }); flushSoon(); return; }
    const cur = flatten(), at = now(), diff = {};
    for (const id in cur) if (cur[id] !== shadow[id]) diff[id] = { v: cur[id], at };
    for (const id in shadow) if (!(id in cur)) diff[id] = { v: null, at };
    shadow = cur;
    if (Object.keys(diff).length && load().joined) { mut(s => Object.assign(s.pending, diff)); flushSoon(); }
  }
  store.set = (k, v) => { const ok = rawSet(k, v); if (ok && KEYS.includes(k)) changed(k); return ok; };
  // 同じ端末で2つのタブを開いているとき、もう一方のタブでの変更を取り込む
  addEventListener('storage', e => {
    if (e.key === 'nh.sync') { paint(); return; }
    if (!KEYS.includes(e.key) || !e.newValue) return;
    const v = JSON.parse(e.newValue);
    if (e.key === 'nh.settings') { SET = v; if (!Array.isArray(SET.deliv)) SET.deliv = []; if (!SET.areaFix) SET.areaFix = {}; if (!SET.memoFix) SET.memoFix = {}; if (!SET.pins) SET.pins = {}; if (!Array.isArray(SET.areaOrder)) SET.areaOrder = []; } else if (e.key === 'nh.temp') TEMP = v; else if (e.key === 'nh.custLocal') LOCAL = v;
    else if (e.key === 'nh.slips') SLIPS = v; else if (e.key === 'nh.company') CO = v; else DB = v;
    shadow = flatten(); renderSoon();
  });

  /* ---- 受け取る ---- */
  function onDocs(docs, synced) {
    if (!load().joined) {
      wait.push(...docs); if (!synced) { ready = false; paint(); return; }
      const all = wait; wait = []; firstMerge(all);
    } else if (docs.length) {
      const s = load(), touched = new Set(), drop = []; let cur = s.cursor, want = null; const devs = {};
      for (const d of docs) {
        cur = Math.max(cur, d.u); const p = s.pending[d.id];
        if (p && p.at >= d.at) continue;         // この端末の変更のほうが新しい
        if (p) drop.push(d.id);
        if (d.id === 'data') want = JSON.parse(d.v);
        else if (d.id.startsWith('dev~')) devs[d.id.slice(4)] = JSON.parse(d.v);
        else if (shadow[d.id] !== (d.v == null ? undefined : d.v)) applyOne(d.id, d.v, touched);
      }
      const ok = touched.size ? persist(touched) : true;
      mut(x => { drop.forEach(id => delete x.pending[id]); Object.assign(x.devs, devs); if (want && want.ver !== x.dataVer) x.want = want; if (ok) x.cursor = cur; });
      if (touched.size) renderSoon();
    }
    ready = synced; if (synced) mut(x => { x.lastOk = now(); });
    fetchData(); flushSoon(); paint();
  }
  // この端末で初めて同期するとき：先に同期した端末のデータと合わせる。どちらかにしかないものは残す
  function firstMerge(docs) {
    rawSet('nh.presync', { at: now(), SET, TEMP, LOCAL, SLIPS });
    const local = flatten(), remote = {}, touched = new Set(), pend = {}, at = now(), devs = {}; let cur = 0, want = null;
    docs.forEach(d => { remote[d.id] = d; cur = Math.max(cur, d.u); });
    for (const id in remote) {
      const r = remote[id], l = local[id];
      if (id === 'data') { want = JSON.parse(r.v); continue; }
      if (id.startsWith('dev~')) { devs[id.slice(4)] = JSON.parse(r.v); continue; }
      if (l !== undefined && l !== r.v) {
        if (id.startsWith('temp~') && (JSON.parse(l).at || '') > (r.v ? JSON.parse(r.v).at || '' : r.at)) { pend[id] = { v: l, at }; continue; }
        if (id.startsWith('cprod~') && r.v) {
          const u = JSON.stringify([...new Set([...JSON.parse(r.v), ...JSON.parse(l)])]);
          if (u !== r.v) pend[id] = { v: u, at };
          applyOne(id, u, touched); continue;
        }
      }
      if (l !== (r.v == null ? undefined : r.v)) applyOne(id, r.v, touched);
    }
    // 伝票番号の頭文字：まだ伝票を出していない端末なら、ほかの端末と重ならない文字にする
    const used = Object.keys(devs).filter(k => k !== DEV).map(k => devs[k].prefix);
    if (used.includes(CO.prefix) && (Number(CO.nextNo) || 1) <= 1) { CO.prefix = PREFIXES.find(p => !used.includes(p)) || CO.prefix; touched.add('nh.company'); }
    const ok = persist(touched);
    for (const id in shadow) if (!(id in remote) || id === `dev~${DEV}`) pend[id] = { v: shadow[id], at };
    const hd = hiddenDiff(at); for (const id in hd) if (!(id in remote)) pend[id] = hd[id];
    if (!want && DB) pend.data = { at };
    if (!ok) return;
    mut(s => { s.joined = true; s.cursor = cur; s.pending = pend; s.want = want; s.devs = devs; });
    renderSoon();
  }
  // 弥生から読み込んだデータ（大きいので分けて置いてある）を受け取る
  async function fetchData() {
    const w = load().want; if (!w || fetching || !user) return;
    fetching = true; paint();
    try {
      const parts = []; for (let i = 0; i < w.n; i++) { const c = await FB.getChunk(w.ver, i); if (c == null) throw new Error('missing'); parts.push(c); }
      const next = JSON.parse(parts.join(''));
      const s = load();
      if (s.want && s.want.ver === w.ver) {
        if (!rawSet('nh.data', next)) err = 'この端末の保存領域がいっぱいです。古い納品記録を削除してください。';
        else { DB = next; mut(x => { x.want = null; x.dataVer = w.ver; x.dataN = w.n; }); renderSoon(); }
      }
    } catch (e) { if (e && e.code === 'permission-denied') fail(e); }
    fetching = false; paint();
  }

  /* ---- 送る ---- */
  let flushT = 0;
  function flushSoon() { clearTimeout(flushT); flushT = setTimeout(flush, 400); paint(); }
  async function flush() {
    const s = load(); const ids = Object.keys(s.pending).slice(0, 150);
    if (busy || !user || !ready || !s.joined || !ids.length) return;
    busy = true; paint(); let done = false;
    try {
      const list = []; let data = null;
      for (const id of ids) {
        const p = s.pending[id];
        if (id !== 'data') { list.push({ id, v: p.v, at: p.at }); continue; }
        const txt = JSON.stringify(DB), parts = [];
        for (let i = 0; i < txt.length;) { let e = Math.min(txt.length, i + CHUNK); const c = txt.charCodeAt(e - 1); if (e < txt.length && c >= 0xD800 && c <= 0xDBFF) e--; parts.push(txt.slice(i, e)); i = e; }
        data = { ver: Date.now().toString(36) + DEV, n: parts.length };
        for (let i = 0; i < parts.length; i++) await FB.putChunk(data.ver, i, parts[i]);
        list.push({ id, v: JSON.stringify(data), at: p.at });
      }
      await FB.write(list);
      const old = load();
      mut(x => {
        ids.forEach(id => { if (x.pending[id] && x.pending[id].at === s.pending[id].at) delete x.pending[id]; });
        if (data) { x.dataVer = data.ver; x.dataN = data.n; if (x.want && x.want.ver === data.ver) x.want = null; }
        x.lastOk = now();
      });
      if (data && old.dataVer && old.dataVer !== data.ver) for (let i = 0; i < old.dataN; i++) FB.delChunk(old.dataVer, i).catch(() => {});
      done = true;
    } catch (e) { fail(e); }
    busy = false; paint();
    if (done && Object.keys(load().pending).length) flushSoon();
  }

  /* ---- つなぐ ---- */
  function fail(e) {
    const c = (e && e.code) || '';
    err = c.includes('permission-denied') ? 'このアカウントでは使えません。カネヨのアカウントでログインしてください。' :
      c.includes('resource-exhausted') ? '今日の無料枠を使い切りました。明日また自動で同期します。' : '同期できませんでした。自動でもう一度試します。';
    stop(); paint();   // 1分ごと・ネットにつながったときに、つなぎ直す
  }
  function start() {
    if (!user || unsub) return;
    const s = load(); wait = [];
    unsub = FB.listen(s.joined && s.cursor ? Math.max(0, s.cursor - OVERLAP) : 0,
      (d, ok) => { if (ok) err = ''; try { onDocs(d, ok); } catch (e) { console.error(e); fail(e); } }, e => { unsub = null; fail(e); });
    paint();
  }
  function stop() { if (unsub) unsub(); unsub = null; ready = false; }
  const kick = () => { start(); fetchData(); flushSoon(); };
  if (window.FB) FB.onUser(u => { user = u; if (!u) stop(); else { err = ''; start(); } paint(); });
  addEventListener('online', kick); addEventListener('offline', paint);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) kick(); });
  setInterval(kick, 60000);

  /* ---- 画面 ---- */
  function renderSoon() {
    clearTimeout(renderT);
    renderT = setTimeout(() => {   // 入力中・小さい画面を開いている間は、描き直しを待つ
      const a = document.activeElement;
      if ((UI.overlay && UI.overlay.type !== 'sync') || (a && /^(INPUT|TEXTAREA)$/.test(a.tagName) && a.id !== 'q')) return renderSoon();
      render();
    }, 300);
  }
  function status() {
    const s = load(), n = Object.keys(s.pending).length;
    if (!window.FB || user === undefined) return { t: '同期 …', c: '' };
    if (!user) return { t: 'ログイン', c: 'warn', d: 'ログインすると、ほかの端末と同じデータになります。' };
    if (err) return { t: '同期 ！', c: 'warn', d: err };
    if (!navigator.onLine || (!ready && s.joined)) return { t: n ? `送信待ち ${n}` : '圏外', c: n ? 'warn' : '', d: n ? `この端末で変えた ${n}件が、まだほかの端末に届いていません。ネットにつながると自動で送ります。` : 'ネットにつながっていません。つながると自動で同期します。' };
    if (!ready || busy || fetching || n || s.want) return { t: '同期中…', c: '', d: '同期しています。このまま少しお待ちください。' };
    return { t: '同期済み', c: 'ok', d: 'すべて同期できています。' };
  }
  function paint() {
    const b = $('#syncBtn'); if (!b) return; const st = status();
    b.textContent = st.t; b.dataset.s = st.c;
    if (UI.overlay && UI.overlay.type === 'sync') { const h = overlayHTML(); if ($('#ov').innerHTML !== h) $('#ov').innerHTML = h; }
  }
  const when = iso => iso ? new Date(iso).toLocaleString('ja-JP', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' }) : 'まだ';
  function overlay() {
    const s = load(), st = status(), dup = Object.keys(s.devs).some(k => k !== DEV && s.devs[k].prefix === CO.prefix);
    return `<div class="overlay" data-act="close"><div class="sheet" role="dialog" aria-modal="true" aria-label="同期">
      <h2>ほかの端末との同期</h2>
      <div class="msg ${st.c === 'warn' ? 'err' : ''}">${esc(st.d || '確認しています。')}</div>
      ${user ? `<div>ログイン中：<b>${esc(user.email)}</b></div><div class="small">最後に同期した時刻：${when(s.lastOk)}　／　弥生データの読み込み：${when(DB && DB.importedAt)}</div>
        <div>この端末の伝票番号の頭文字：<b>${esc(CO.prefix || 'なし')}</b></div>
        ${dup ? '<div class="msg err">ほかの端末と伝票番号の頭文字が同じです。「データ更新」→「伝票の会社情報」で、端末ごとに違う文字にしてください。</div>' : ''}` :
        '<div>カネヨのGoogleアカウントでログインしてください。最初の1回だけです。</div>'}
      <div class="small">同期するもの：弥生のデータ、仮の価格、店ごとの商品、得意先の追加・外す、納品記録、会社情報、終売商品、配達先、直した地域、カテゴリの順番、直したメモ、上に固定した店。<br>端末ごとのもの：入力途中の数量、角印、伝票番号。</div>
      <div class="btns">${user ? '<button class="btn" data-act="sync-logout">ログアウト</button>' : ''}<button class="btn" data-act="close">閉じる</button>
        ${user && !err ? '' : `<button class="btn pri" data-act="sync-login">${user ? '別のアカウントでログイン' : 'Googleでログイン'}</button>`}</div>
    </div></div>`;
  }
  async function action(a) {
    try {
      if (a === 'sync-login') { if (!window.FB) return; err = ''; stop(); await FB.login(); start(); }
      if (a === 'sync-logout') { stop(); await FB.logout(); }
    } catch (e) {
      const c = (e && e.code) || '';
      if (!/popup-closed|cancelled-popup/.test(c)) err = c.includes('popup-blocked') ? 'ログインの画面が開けませんでした。Chromeのポップアップを許可してください。' : c.includes('network') ? 'ネットにつながっていないため、ログインできません。' : 'ログインできませんでした。もう一度お試しください。（' + c + '）';
      if (user) start();
    }
    paint();
  }
  $('#syncBtn').addEventListener('click', () => { UI.overlay = { type: 'sync' }; UI.confirm = null; UI.msg = null; render(); });
  paint();
  return { overlay, action };
})();
