'use strict';
/* Bipador v3 – contagem e localização de estoque, com nuvem (Planilha Google) */
(() => {
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const col = new Intl.Collator('pt-BR', {sensitivity:'base', numeric:true});
const strip = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '');
const letter = n => { const c = strip(n || '#').charAt(0).toUpperCase(); return /[A-Z]/.test(c) ? c : '#'; };
const clean = c => String(c || '').trim().replace(/[^0-9A-Za-z\-_.]/g, '').slice(0, 64);
const LS = {
  get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} }
};
const GN = {gen:'Genéricos', az:'AZ', '':'Sem grupo'}, G1 = {gen:'Genérico', az:'AZ', '':'Sem grupo'}, GORD = {gen:0, az:1, '':2};
const gOf = p => p && (p.g === 'gen' || p.g === 'az') ? p.g : '';
const fmt = n => Number(n || 0).toLocaleString('pt-BR');

/* ---------- ordem: nome, depois dosagem, depois quantidade na caixa ---------- */
const keyCache = new Map();
function num(t) { t = t.replace(/\s/g, ''); if (/^\d{1,3}(\.\d{3})+$/.test(t)) t = t.replace(/\./g, ''); return parseFloat(t.replace(',', '.')); }
const DOSE = /(\d+(?:[.,]\d+)*)\s*(mcg|µg|ug|mg|g|u\.?\s?i\.?|ui|iu|%)(?![a-zà-ú])/i;
const COUNT = /(?:\b(?:c\/|cx\.?|caixa|com)\s*)?(\d+)\s*(comprimidos?|comp\.?|cpr?s?\.?|cps\.?|c[aá]psulas?|caps?\.?|c[aá]ps\.?|dr[aá]geas?|drg\.?|unidades?|und?\.?|sach[eê]s?|envelopes?|ampolas?|amp\.?|ml|gotas|tabletes?|pastilhas?)(?![a-zà-ú])/i;
function sortKey(name) {
  let k = keyCache.get(name); if (k) return k;
  const n = String(name || ''); let base = n, dose = -1, unit = 0, count = -1, rest = n;
  const d = DOSE.exec(n);
  if (d) {
    base = n.slice(0, d.index); rest = n.slice(d.index + d[0].length);
    const u = d[2].toLowerCase().replace(/[.\s]/g, ''), v = num(d[1]);
    if (u === 'mcg' || u === 'µg' || u === 'ug') dose = v / 1000; else if (u === 'mg') dose = v; else if (u === 'g') dose = v * 1000; else if (u === '%') { unit = 2; dose = v; } else { unit = 1; dose = v; }
    rest = rest.replace(/^\s*\/\s*(\d+(?:[.,]\d+)?\s*)?(ml|g|gotas?)\b/i, '');
  }
  const c = COUNT.exec(rest) || (!d && COUNT.exec(n)) || /\b(?:c\/|cx\.?|com)\s*(\d+)\b/i.exec(rest);
  if (c) { count = +c[1]; if (!d) base = n.slice(0, c.index); }
  base = base.replace(/[\s\-–,:;(]+$/, '').trim() || n;
  k = {base, unit, dose, count}; keyCache.set(name, k); return k;
}
function cmpNome(x, y) {
  const a = sortKey(x), b = sortKey(y);
  return col.compare(a.base, b.base) || (a.unit - b.unit) || (a.dose - b.dose) || (a.count - b.count) || col.compare(x, y);
}

/* ---------- estado ---------- */
// item: {n: nome, g: 'gen'|'az'|'', q: quantidade, t: atualizado, web?: nome da internet, cat?: veio do catálogo}
let items = new Map(Object.entries(LS.get('bp3.items', {})));
let queue = LS.get('bp3.queue', []);
let logLocal = LS.get('bp3.log', []);
let inflight = LS.get('bp3.inflight', null); // lote em envio: {id, n}; o mesmo id é reenviado se a resposta se perder
const ui = {tab:'scan', mode:'count', grp:LS.get('bp3.grp', 'gen'), show:'B'};
let last = '', undoInfo = null, sheetCode = null, askG = 'gen';

// migração da versão anterior (mantém o que já foi contado e cadastrado)
if (localStorage.getItem('bp3.items') == null) {
  const old = LS.get('bipador.live.v1', null);
  if (old) {
    const now = Date.now();
    for (const [c, p] of Object.entries(old)) {
      const it = {n:p.nome || '', g:gOf(p), q:p.qtd | 0, t:p.t || now};
      if (p.web) it.web = 1; if (p.cat) it.cat = 1;
      items.set(c, it);
      if (!p.cat && it.n) queue.push({op:'upsert', c, n:it.n, g:it.g || undefined, at:now});
      if (it.q) queue.push({op:'setq', c, q:it.q, n:it.n || undefined, at:now});
    }
    saveNow();
  }
}
let sT = 0, rT = 0;
function saveNow() { LS.set('bp3.items', Object.fromEntries(items)); LS.set('bp3.queue', queue); LS.set('bp3.log', logLocal.slice(0, 300)); }
function save() { clearTimeout(sT); sT = setTimeout(saveNow, 250); }
addEventListener('pagehide', saveNow);
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') saveNow(); });
try { navigator.storage?.persist?.(); } catch (e) {}
function changed() { save(); if (!rT) rT = requestAnimationFrame(() => { rT = 0; renderKpis(); if (ui.tab === 'list') renderList(); }); }

function addLog(a, c, n, q) { logLocal.unshift({at:Date.now(), a, c, n:n || '', q, by:byName()}); if (logLocal.length > 300) logLocal.length = 300; }
function byName() { return LS.get('bp3.by', ''); }

/* ---------- nuvem (Planilha Google via Apps Script) ---------- */
const cfg = {url:'', sheet:''};
let key = LS.get('bp3.key', '');
async function call(body) {
  const r = await fetch(cfg.url, {method:'POST', body:JSON.stringify({chave:key, ...body}), headers:{'Content-Type':'text/plain;charset=utf-8'}, redirect:'follow'});
  const j = await r.json();
  if (j && j.senha && body.action !== 'login') { key = ''; LS.set('bp3.key', ''); lock(); }
  return j;
}
function lock() { if (running) stopCam(); closeSheet(); $('lock').hidden = false; document.body.classList.add('locked'); setTimeout(() => $('pin').focus(), 60); }
$('lock').addEventListener('submit', async e => {
  e.preventDefault(); const v = $('pin').value.trim(); if (!v) return;
  $('pinGo').disabled = true; $('pinMsg').textContent = 'Conferindo…';
  try {
    const j = await call({action:'login', senha:v});
    if (j.ok && j.chave) { key = j.chave; LS.set('bp3.key', key); $('lock').hidden = true; document.body.classList.remove('locked'); $('pinMsg').textContent = ''; $('pin').blur(); await flush(); await pull(true); }
    else $('pinMsg').textContent = j.error || 'Senha incorreta.';
  } catch (err) { $('pinMsg').textContent = 'Sem conexão. Confira a internet e tente de novo.'; }
  $('pin').value = ''; $('pinGo').disabled = false;
});
let syncState = 'local', lastPull = 0, flushing = false, fT = 0, pullT = 0;
function setSync(s) {
  syncState = s;
  const el = $('sync'); el.dataset.s = s;
  const pend = queue.length;
  $('syncTxt').textContent = !cfg.url ? 'Só neste aparelho' : s === 'ok' ? 'Salvo na nuvem' : s === 'saving' ? 'Salvando…' : 'Sem conexão' + (pend ? ' · ' + pend + ' pendente' + (pend > 1 ? 's' : '') : '');
  $('cloudInfo').textContent = !cfg.url ? 'A nuvem ainda não está ligada: os dados ficam só neste aparelho.'
    : s === 'offline' ? 'Sem conexão com a planilha. O que você bipar fica guardado aqui e é enviado assim que a internet voltar.'
    : 'Tudo o que é bipado ou cadastrado vai para a planilha Google e aparece para todos que usam este link.';
}
function queueOp(op) { op.at = Date.now(); queue.push(op); save(); if (cfg.url) { setSync('saving'); clearTimeout(fT); fT = setTimeout(flush, 500); } }
async function flush() {
  if (!cfg.url || !key || flushing || !queue.length) return;
  flushing = true; setSync('saving');
  if (!inflight || inflight.n > queue.length) inflight = {id:Date.now().toString(36) + Math.random().toString(36).slice(2, 10), n:Math.min(200, queue.length)};
  LS.set('bp3.queue', queue); LS.set('bp3.inflight', inflight);
  const batch = queue.slice(0, inflight.n);
  try {
    const j = await call({id:inflight.id, by:byName(), ops:batch});
    if (!j || !j.ok) throw new Error(j && j.error || 'erro');
    queue.splice(0, batch.length); inflight = null; LS.set('bp3.inflight', null); LS.set('bp3.queue', queue);
    applyServer(j.items || []);
    if (j.repetido) pull(true);
    setSync('ok');
    if (queue.length) { flushing = false; return flush(); }
  } catch (e) {
    setSync('offline'); clearTimeout(fT); fT = setTimeout(flush, 15000);
  } finally { flushing = false; }
}
async function pull(full) {
  if (!cfg.url || !key) return;
  try {
    const since = full ? 0 : Math.max(0, lastPull - 5000);
    const j = await call({action:'list', since});
    if (!j || !j.ok) throw new Error('erro');
    applyServer(j.items || []);
    lastPull = j.now || Date.now();
    if (!queue.length && syncState !== 'saving') setSync('ok');
  } catch (e) { if (!queue.length) setSync('offline'); }
}
function applyServer(rows) {
  if (!rows.length) return;
  const pend = new Set(queue.map(o => o.c)), zeroPend = queue.some(o => o.op === 'zero');
  for (const r of rows) {
    const c = clean(r.c); if (!c) continue;
    const p = items.get(c) || {n:'', g:'', q:0};
    const it = {...p, t:r.t || p.t};
    if (r.n) { if (r.n !== p.n) { it.n = r.n; delete it.web; delete it.cat; keyCache.delete(p.n); } }
    if (r.g === 'gen' || r.g === 'az') it.g = r.g;
    if (!pend.has(c) && !zeroPend) it.q = r.q | 0;
    items.set(c, it);
  }
  changed();
  if (last && rows.some(r => r.c === last) && ui.mode === 'count' && $('cN').dataset.code === last) {
    const p = items.get(last); if (p && p.n && $('card').classList.contains('new')) showCount(last, false);
  }
}
async function loadConfig() {
  try { const r = await fetch('config.json', {cache:'no-cache'}); if (r.ok) { const j = await r.json(); cfg.url = j.syncUrl || ''; cfg.sheet = j.sheetUrl || ''; } } catch (e) {}
  if (cfg.sheet && /^https:\/\//.test(cfg.sheet)) { $('sheetLink').href = cfg.sheet; $('sheetLink').hidden = false; }
  setSync(cfg.url ? (queue.length ? 'saving' : 'ok') : 'local');
  if (cfg.url) {
    if (!key) lock();
    await pull(true); flush();
    setInterval(() => { if (document.visibilityState === 'visible') pull(false); }, 20000);
    setInterval(() => { if (document.visibilityState === 'visible') pull(true); }, 300000);
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') { pull(false); flush(); } });
    addEventListener('online', () => { flush(); pull(false); });
  }
}

/* ---------- som e vibração ---------- */
let ac = null;
const unlock = () => { try { ac = ac || new (window.AudioContext || window.webkitAudioContext)(); ac.resume(); } catch (e) {} };
addEventListener('pointerdown', unlock, true); addEventListener('keydown', unlock, true);
function beep(kind = 'ok') {
  try { if (ac) { const o = ac.createOscillator(), g = ac.createGain(); o.type = 'square'; o.frequency.value = kind === 'ok' ? 1850 : kind === 'find' ? 1320 : 420; g.gain.value = .07; o.connect(g).connect(ac.destination); o.start(); o.stop(ac.currentTime + (kind === 'bad' ? .25 : .09)); } } catch (e) {}
  try { navigator.vibrate?.(kind === 'bad' ? [60, 40, 60] : 45); } catch (e) {}
}
let tT = 0;
function toast(t) { const el = $('toast'); el.textContent = t; el.classList.add('on'); clearTimeout(tT); tT = setTimeout(() => el.classList.remove('on'), 2600); }

/* ---------- código válido ---------- */
function validGTIN(c) {
  if (!/^\d+$/.test(c) || ![8, 12, 13, 14].includes(c.length)) return true;
  const d = c.split('').map(Number), chk = d.pop();
  return (10 - d.reverse().reduce((a, n, i) => a + n * (i % 2 ? 1 : 3), 0) % 10) % 10 === chk;
}

/* ---------- câmera ao vivo ---------- */
let qr = null, running = false, lastCode = '', lastAt = 0, cool = 0, wl = null, torchOn = false;
async function startCam() {
  unlock();
  if (!window.isSecureContext) return show('err', 'Câmera bloqueada', 'Abra o app pelo link https.', '');
  if (!window.Html5Qrcode) return show('err', 'Erro', 'O leitor não carregou. Recarregue a página.', '');
  const F = Html5QrcodeSupportedFormats;
  qr = qr || new Html5Qrcode('reader', {verbose:false, formatsToSupport:[F.EAN_13, F.EAN_8, F.UPC_A, F.UPC_E, F.CODE_128, F.CODE_39, F.ITF, F.CODABAR, F.QR_CODE, F.DATA_MATRIX], experimentalFeatures:{useBarCodeDetectorIfSupported:true}});
  const b = $('start'); b.disabled = true; b.lastChild.textContent = 'Abrindo…';
  try {
    await qr.start({facingMode:'environment'}, {fps:15, qrbox:(w, h) => ({width:Math.floor(w * .86), height:Math.max(80, Math.floor(h * .42))}), disableFlip:true,
      videoConstraints:{facingMode:'environment', width:{ideal:1920}, height:{ideal:1080}, focusMode:'continuous'}}, onRead, () => {});
    running = true; $('idle').hidden = true; $('camtools').hidden = false;
    try { const t = qr.getRunningTrackCameraCapabilities().torchFeature(); $('torch').hidden = !t.isSupported(); } catch (e) { $('torch').hidden = true; }
    try { wl = await navigator.wakeLock?.request('screen'); } catch (e) {}
  } catch (err) {
    const m = String(err?.message || err || ''), perm = /Permission|NotAllowed/i.test(m);
    show('err', perm ? 'Permissão da câmera negada' : 'Câmera indisponível', perm ? 'Libere a câmera para este site (cadeado ao lado do endereço) e tente de novo.' : 'Feche outros apps que usam a câmera e tente de novo.', '');
  } finally { b.disabled = false; b.lastChild.textContent = 'Abrir câmera'; }
}
async function stopCam() {
  try { if (running) await qr.stop(); } catch (e) {}
  running = false; torchOn = false; $('torch').setAttribute('aria-pressed', 'false');
  $('idle').hidden = false; $('camtools').hidden = true;
  try { wl?.release(); } catch (e) {}
}
$('start').addEventListener('click', startCam);
$('stop').addEventListener('click', stopCam);
$('torch').addEventListener('click', async () => { try { torchOn = !torchOn; await qr.getRunningTrackCameraCapabilities().torchFeature().apply(torchOn); $('torch').setAttribute('aria-pressed', torchOn); } catch (e) {} });
document.addEventListener('visibilitychange', async () => { if (document.visibilityState === 'visible' && running) { try { wl = await navigator.wakeLock?.request('screen'); } catch (e) {} } });
function onRead(text) {
  const code = clean(text), now = Date.now();
  if (!code || now < cool) return;
  if (code === lastCode && now - lastAt < 2500) { lastAt = now; return; } // mesma caixa parada na frente
  if (!validGTIN(code)) return;
  lastCode = code; lastAt = now; cool = now + 900;
  const c = $('cam'); c.classList.add('hit'); setTimeout(() => c.classList.remove('hit'), 450);
  scan(code);
}

/* leitor USB/Bluetooth: funciona como teclado */
let kb = '', kt = 0;
addEventListener('keydown', e => {
  const tag = document.activeElement?.tagName;
  if (tag === 'INPUT' || tag === 'TEXTAREA' || e.ctrlKey || e.metaKey || e.altKey || !$('sheet').hidden || !$('lock').hidden) return;
  const now = Date.now(); if (now - kt > 120) kb = ''; kt = now;
  if (e.key === 'Enter') { if (kb.length >= 6) { e.preventDefault(); if (ui.tab !== 'scan') go('scan'); scan(kb); } kb = ''; return; }
  if (e.key.length === 1) kb += e.key;
});

/* ---------- cartão de resultado ---------- */
function show(kind, title, sub, badge, opts = {}) {
  const c = $('card');
  c.className = 'card ' + ({ok:'', new:'new', find:'find', err:'err', idle:'idle-card'}[kind] ?? '');
  $('cBadge').textContent = badge || ({ok:'Contado', new:'Produto novo', find:'Localizar', err:'Atenção', idle:'Pronto'}[kind] || '');
  $('cN').textContent = title; $('cN').dataset.code = opts.code || '';
  $('cQ').textContent = sub;
  $('near').hidden = !opts.near;
  $('acts').hidden = !opts.acts;
  if (opts.acts) { $('nameBtn').textContent = opts.named ? 'Corrigir nome' : 'Cadastrar nome'; $('nameBtn').className = opts.named ? '' : 'primary'; $('undo').hidden = !opts.undo; }
  void c.offsetWidth; c.classList.add('pop');
}
function showCount(code, fresh) {
  const p = items.get(code) || {n:'', q:0};
  const q = p.q | 0, un = q + (q === 1 ? ' unidade' : ' unidades');
  if (p.n) show('ok', p.n, `${G1[gOf(p)]} · ${un} · ${code}`, 'Contado', {code, acts:true, named:true, undo:fresh !== false});
  else show('new', 'Produto sem nome', `${un} · ${code}. Cadastre o nome agora ou depois, pela lista.`, 'Produto novo', {code, acts:true, named:false, undo:fresh !== false});
}

/* ---------- contar ---------- */
function bump(code, d) {
  const p = items.get(code) || {n:'', g:'', q:0};
  const q = Math.max(0, (p.q | 0) + d);
  if (q === (p.q | 0) && d < 0) return q;
  items.set(code, {...p, q, t:Date.now()});
  queueOp({op:'inc', c:code, d, n:p.n || undefined, g:gOf(p) || undefined});
  addLog(d > 0 ? 'Bipou (+' + d + ')' : 'Retirou (' + d + ')', code, p.n, q);
  changed(); return q;
}
function scan(raw) {
  const code = clean(raw); if (!code) return;
  if (ui.mode === 'find') return locate(code);
  const existed = items.has(code), p = items.get(code);
  undoInfo = {code, existed, prevName:p?.n || ''};
  last = code; bump(code, 1); beep('ok');
  showCount(code, true);
  if (!p?.n) lookup(code);
}
$('codeForm').addEventListener('submit', e => { e.preventDefault(); const v = $('code').value; $('code').value = ''; $('code').blur(); scan(v); });
$('undo').addEventListener('click', () => {
  if (!undoInfo) return; const {code, existed} = undoInfo; undoInfo = null;
  bump(code, -1);
  const p = items.get(code);
  if (!existed && p && !p.n && !p.q) { items.delete(code); changed(); }
  show('idle', 'Leitura desfeita', p && items.has(code) ? `${p.n || code}: ${p.q} ${p.q === 1 ? 'unidade' : 'unidades'}` : 'O produto saiu da contagem.', 'Desfeito');
});
$('nameBtn').addEventListener('click', () => { const c = $('cN').dataset.code || last; if (c) openSheet(c); });

/* nome pela internet (Open Food Facts / Open Beauty Facts: higiene, cosméticos, alimentos) */
async function lookup(code) {
  if (!/^\d{8,14}$/.test(code) || !navigator.onLine) return;
  const ctl = new AbortController(), t = setTimeout(() => ctl.abort(), 5000);
  try {
    for (const u of ['https://world.openfoodfacts.org', 'https://world.openbeautyfacts.org']) {
      const r = await fetch(`${u}/api/v2/product/${code}.json?fields=product_name,product_name_pt,brands,quantity`, {signal:ctl.signal});
      if (!r.ok) continue;
      const j = await r.json(), pr = j?.product;
      const n = [pr?.product_name_pt || pr?.product_name, pr?.brands?.split(',')[0], pr?.quantity].filter(Boolean).join(' ').replace(/\s+/g, ' ').trim().slice(0, 160);
      if (n) {
        const cur = items.get(code);
        if (cur && !cur.n) { items.set(code, {...cur, n, web:1}); queueOp({op:'name', c:code, n}); changed(); if (last === code && ui.mode === 'count' && $('sheet').hidden) show('ok', n, 'Nome achado na internet. Confira e corrija se precisar.', 'Contado', {code, acts:true, named:true, undo:true}); }
        break;
      }
    }
  } catch (e) {} finally { clearTimeout(t); }
}

/* ---------- localizar ---------- */
function locate(code) {
  last = code; const p = items.get(code), g = gOf(p);
  const a = [...items].filter(([, x]) => x.n && gOf(x) === g).map(([c, x]) => ({c, n:x.n})).sort((x, y) => cmpNome(x.n, y.n) || col.compare(x.c, y.c));
  const i = a.findIndex(r => r.c === code);
  if (i < 0) { beep('bad'); return show('err', p ? 'Produto sem nome' : 'Não está na lista', p ? 'Cadastre o nome para saber onde ele fica.' : `O código ${code} ainda não foi bipado nem importado.`, 'Localizar', {code, acts:!!p, named:false, undo:false}); }
  beep('find');
  const pv = a[i - 1]?.n, nx = a[i + 1]?.n;
  show('find', a[i].n, pv && nx ? `Fica entre ${pv} e ${nx}.` : pv ? `É o último da lista, depois de ${pv}.` : nx ? `É o primeiro da lista, antes de ${nx}.` : 'É o único produto com nome nesta lista.', `${GN[g]} · ${i + 1} de ${a.length}`, {code, near:true});
  const near = []; for (let j = i - 2; j <= i + 2; j++) near.push(j < 0 || j >= a.length ? null : {...a[j], me:j === i});
  $('near').innerHTML = near.map(r => r ? `<li class="${r.me ? 'me' : ''}"><b>${esc(r.n)}</b><span>${esc(r.c)}</span></li>` : '<li class="gap">—</li>').join('');
}
function setMode(m) {
  ui.mode = m; $('mCount').setAttribute('aria-pressed', m === 'count'); $('mFind').setAttribute('aria-pressed', m === 'find');
  document.body.classList.toggle('finding', m === 'find');
  if (m === 'find') show('idle', 'Bipe um produto para ver onde ele fica', 'Mostra os 2 produtos antes e os 2 depois na lista dele (Genéricos ou AZ). Não altera a contagem.', 'Modo localizar');
  else show('idle', 'Aponte para um código de barras', 'Cada leitura soma 1 unidade. Produto novo: você cadastra o nome uma vez só.', 'Modo contar');
}
$('mCount').addEventListener('click', () => setMode('count'));
$('mFind').addEventListener('click', () => setMode('find'));

/* ---------- folha: cadastrar / corrigir nome ---------- */
function setAskG(g) { askG = g === 'az' ? 'az' : 'gen'; for (const b of $('gsel').querySelectorAll('button')) b.setAttribute('aria-pressed', b.dataset.g === askG); }
function openSheet(code) {
  sheetCode = code; const p = items.get(code);
  $('sCode').textContent = 'Código ' + code;
  $('sTitle').textContent = p?.n ? 'Corrigir produto' : 'Cadastrar produto';
  $('sName').value = p?.n || '';
  setAskG(gOf(p) || (ui.grp === 'az' ? 'az' : 'gen'));
  $('sGoogle').href = 'https://www.google.com/search?q=' + encodeURIComponent(code);
  $('scrim').hidden = false; $('sheet').hidden = false;
  setTimeout(() => $('sName').focus(), 60);
}
function closeSheet() { sheetCode = null; $('scrim').hidden = true; $('sheet').hidden = true; $('sName').blur(); }
$('gsel').addEventListener('click', e => { const b = e.target.closest('button'); if (b) setAskG(b.dataset.g); });
$('sCancel').addEventListener('click', closeSheet);
$('scrim').addEventListener('click', closeSheet);
$('sheet').addEventListener('submit', e => {
  e.preventDefault(); if (!sheetCode) return;
  const n = $('sName').value.trim().replace(/\s+/g, ' ').slice(0, 160);
  if (!n) { $('sName').focus(); return; }
  const code = sheetCode, p = items.get(code) || {q:0};
  const it = {...p, n, g:askG, t:Date.now()}; delete it.web; delete it.cat;
  items.set(code, it); queueOp({op:'upsert', c:code, n, g:askG}); addLog('Cadastro / nome', code, n, it.q | 0);
  closeSheet(); changed(); last = code;
  if (ui.tab === 'scan') { if (ui.mode === 'count') showCount(code, false); else locate(code); }
  toast('Salvo: ' + n);
});

/* ---------- lista ---------- */
function setGrp(g) { ui.grp = g; LS.set('bp3.grp', g); renderList(); }
function rows() {
  const q = strip($('q').value.trim().toLowerCase());
  let a = [...items].map(([c, p]) => ({c, n:p.n || '', q:p.q | 0, g:gOf(p), web:p.web})).filter(r => r.g === ui.grp);
  if (ui.show === 'B') a = a.filter(r => r.q > 0);
  if (q) a = a.filter(r => r.c.includes(q) || strip(r.n.toLowerCase()).includes(q));
  return a.sort((x, y) => (!!x.n - !!y.n) || cmpNome(x.n, y.n) || col.compare(x.c, y.c));
}
function renderKpis() {
  let it = 0, un = 0; for (const p of items.values()) if ((p.q | 0) > 0) { it++; un += p.q | 0; }
  $('kItens').textContent = fmt(it); $('kUn').textContent = fmt(un);
}
function renderList() {
  const cnt = {gen:0, az:0, '':0};
  for (const p of items.values()) if (ui.show === 'T' || (p.q | 0) > 0) cnt[gOf(p)]++;
  if (ui.grp === '' && !cnt['']) ui.grp = 'gen';
  $('gtabs').innerHTML = ['gen', 'az', ''].filter(g => g || cnt['']).map(g => `<button type="button" data-g="${g}" aria-pressed="${g === ui.grp}">${GN[g]}<small>${fmt(cnt[g])} ${ui.show === 'B' ? (cnt[g] === 1 ? 'contado' : 'contados') : (cnt[g] === 1 ? 'produto' : 'produtos')}</small></button>`).join('');
  const a = rows(), LIM = 600, has = new Set(a.filter(r => r.n).map(r => letter(r.n)));
  $('az').innerHTML = (a.some(r => !r.n) ? '<a href="#" data-l="sem">?</a>' : '') + [...'ABCDEFGHIJKLMNOPQRSTUVWXYZ#'].map(l => `<a href="#" data-l="${l}" class="${has.has(l) ? '' : 'off'}">${l}</a>`).join('');
  if (!a.length) { $('items').innerHTML = `<p class="empty">${ui.show === 'B' ? 'Nada contado nesta lista ainda. Toque em "Todos" para ver o catálogo.' : 'Nenhum produto nesta lista.'}</p>`; return; }
  let h = '', cur = null;
  for (const r of a.slice(0, LIM)) {
    const l = r.n ? letter(r.n) : 'sem';
    if (l !== cur) { cur = l; h += `<h3 id="L-${l}">${l === 'sem' ? 'SEM NOME' : l}</h3>`; }
    h += `<div class="it${r.q ? '' : ' zero'}${r.n ? '' : ' noname'}${r.c === last ? ' flash' : ''}" data-c="${esc(r.c)}"><div><button type="button" class="nm" data-a="ed">${esc(r.n || 'Toque para cadastrar o nome')}</button><span class="cd">${esc(r.c)}${r.web ? ' · nome da internet' : ''}</span></div><div class="qty"><button type="button" data-a="dec" aria-label="Menos um">−</button><b>${r.q}</b><button type="button" data-a="inc" aria-label="Mais um">+</button></div></div>`;
  }
  if (a.length > LIM) h += `<p class="more">Mostrando ${LIM} de ${fmt(a.length)}. Use a busca para achar os outros.</p>`;
  $('items').innerHTML = h;
}
$('items').addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return;
  const code = b.closest('.it').dataset.c; if (!items.has(code)) return; last = code;
  if (b.dataset.a === 'ed') return openSheet(code);
  bump(code, b.dataset.a === 'inc' ? 1 : -1);
});
$('gtabs').addEventListener('click', e => { const b = e.target.closest('button'); if (b) setGrp(b.dataset.g); });
$('az').addEventListener('click', e => { const a = e.target.closest('a'); if (!a) return; e.preventDefault(); $('L-' + a.dataset.l)?.scrollIntoView({block:'start', behavior:'smooth'}); });
$('q').addEventListener('input', renderList);
for (const [id, v] of [['vB', 'B'], ['vT', 'T']]) $(id).addEventListener('click', () => { ui.show = v; $('vB').setAttribute('aria-pressed', v === 'B'); $('vT').setAttribute('aria-pressed', v === 'T'); renderList(); });

/* ---------- histórico ---------- */
const dtf = new Intl.DateTimeFormat('pt-BR', {day:'2-digit', month:'2-digit', hour:'2-digit', minute:'2-digit'});
function histHtml(list) {
  if (!list.length) return '<p class="empty">Nada registrado ainda.</p>';
  return list.map(h => {
    const a = h.a || '', cls = /Retirou/.test(a) ? 'minus' : /nome|Cadastro/i.test(a) ? 'name' : /Zerou|Ajustou/.test(a) ? 'sys' : '';
    const ico = cls === 'minus' ? '−' : cls === 'name' ? 'A' : cls === 'sys' ? '0' : '+';
    const meta = [h.at ? dtf.format(new Date(h.at)) : '', h.by, h.c, h.q != null && h.q !== '' ? 'total ' + h.q : ''].filter(Boolean).map(esc).join(' · ');
    return `<div class="hi ${cls}"><span class="dot">${ico}</span><div><div class="t">${esc(a)}${h.n ? ' — ' + esc(h.n) : ''}</div><div class="m">${meta}</div></div></div>`;
  }).join('');
}
async function renderHist() {
  if (!cfg.url) { $('histNote').textContent = 'Mostrando o que foi feito neste aparelho. Com a nuvem ligada, aparece o histórico de todos.'; $('hist').innerHTML = histHtml(logLocal.slice(0, 150)); return; }
  $('histNote').textContent = 'Carregando o histórico da planilha…';
  if (!$('hist').innerHTML) $('hist').innerHTML = histHtml(logLocal.slice(0, 30));
  try {
    const j = await call({action:'history', limit:150});
    if (!j.ok) throw 0;
    $('histNote').textContent = 'Últimas ações de todos os aparelhos' + (queue.length ? ` (${queue.length} deste aparelho ainda enviando)` : '') + '.';
    $('hist').innerHTML = histHtml(j.items || []);
  } catch (e) { $('histNote').textContent = 'Sem conexão com a planilha. Mostrando o que foi feito neste aparelho.'; $('hist').innerHTML = histHtml(logLocal.slice(0, 150)); }
}
$('histRefresh').addEventListener('click', renderHist);

/* ---------- abas ---------- */
function go(tab) {
  ui.tab = tab;
  for (const v of document.querySelectorAll('.view')) v.classList.toggle('on', v.id === 'v-' + tab);
  for (const b of document.querySelectorAll('.tabbar button')) { if (b.dataset.tab === tab) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current'); }
  if (tab !== 'scan' && running) stopCam();
  if (tab === 'list') renderList();
  if (tab === 'hist') renderHist();
  scrollTo(0, 0);
}
for (const b of document.querySelectorAll('.tabbar button')) b.addEventListener('click', () => go(b.dataset.tab));

/* ---------- planilha: baixar / enviar / copiar / zerar ---------- */
function today() { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; }
function exportRows() {
  return [...items].map(([c, p]) => ({c, n:p.n || '', q:p.q | 0, g:gOf(p)})).filter(r => r.q > 0)
    .sort((x, y) => (GORD[x.g] - GORD[y.g]) || (!!y.n - !!x.n) || cmpNome(x.n, y.n));
}
function csvFile() {
  const a = exportRows(), q = s => '"' + String(s).replace(/"/g, '""') + '"';
  const text = '\ufeffGrupo;Nome;Código;Quantidade\r\n' + a.map(r => [q(G1[r.g]), q(r.n), '"=""' + r.c + '"""', r.q].join(';')).join('\r\n');
  return {n:a.length, file:new File([text], `contagem-${today()}.csv`, {type:'text/csv'})};
}
$('dl').addEventListener('click', () => {
  const {n, file} = csvFile(); if (!n) return toast('Nada contado ainda.');
  const u = URL.createObjectURL(file), a = document.createElement('a'); a.href = u; a.download = file.name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 4000);
  toast(`Planilha com ${n} produtos baixada.`);
});
try { if (navigator.canShare?.({files:[new File(['x'], 'x.csv', {type:'text/csv'})]})) $('share').hidden = false; } catch (e) {}
$('share').addEventListener('click', async () => { const {n, file} = csvFile(); if (!n) return toast('Nada contado ainda.'); try { await navigator.share({files:[file], title:'Contagem ' + today()}); } catch (e) {} });
$('cp').addEventListener('click', async () => {
  const a = exportRows(); if (!a.length) return toast('Nada contado ainda.');
  const t = 'Grupo\tNome\tCódigo\tQuantidade\n' + a.map(r => [G1[r.g], r.n, r.c, r.q].join('\t')).join('\n');
  try { await navigator.clipboard.writeText(t); toast(`${a.length} produtos copiados.`); } catch (e) { toast('Não consegui copiar neste aparelho.'); }
});
let zArm = 0;
$('zero').addEventListener('click', () => {
  if (Date.now() - zArm > 4000) { zArm = Date.now(); $('zero').textContent = 'Tocar de novo zera'; setTimeout(() => $('zero').textContent = 'Zerar contagem', 4000); return toast(cfg.url ? 'Toque de novo para zerar a contagem de TODOS os aparelhos. Os nomes ficam.' : 'Toque de novo para zerar. Os nomes ficam guardados.'); }
  zArm = 0; $('zero').textContent = 'Zerar contagem';
  let n = 0; for (const [c, p] of items) if ((p.q | 0) > 0) { items.set(c, {...p, q:0}); n++; }
  queueOp({op:'zero'}); addLog('Zerou a contagem', '', '', '');
  changed(); toast(`Contagem zerada (${n} produtos).`);
});

/* ---------- importar ---------- */
function parseG(v) { const t = strip(String(v || '').toLowerCase()).trim(); if (!t || t.length > 14) return ''; if (/^gen/.test(t) || t === 'g') return 'gen'; if (/^(az|a-z|a z|a.z|ref|referencia|marca|similar|etico|etica)$/.test(t)) return 'az'; return ''; }
function parse(txt) {
  const out = [];
  for (const line of txt.split(/\r?\n/)) {
    const cells = line.split(/[;\t]/.test(line) ? /[;\t]/ : /,(?=(?:[^"]*"[^"]*")*[^"]*$)/).map(s => s.trim().replace(/^=?"+|"+$/g, '').replace(/""/g, '"').replace(/^'/, ''));
    if (cells.length < 2) continue;
    const k = cells.map(s => s.replace(/[="'\s]/g, ''));
    const i = k.findIndex(s => /^\d{6,14}$/.test(s)); if (i < 0) continue;
    const gi = cells.findIndex((s, j) => j !== i && parseG(s)), g = gi < 0 ? '' : parseG(cells[gi]);
    const n = cells.filter((s, j) => j !== i && j !== gi && /[A-Za-zÀ-ú]/.test(s)).sort((a, b) => b.length - a.length)[0];
    if (n) out.push([clean(k[i]), n.replace(/\s+/g, ' ').slice(0, 160), g]);
  }
  return out;
}
function importar(txt) {
  const a = parse(txt); if (!a.length) return toast('Não achei linhas com código e nome.');
  for (const [c, n, g] of a) {
    const p = items.get(c) || {q:0};
    const it = {...p, n, g:g || gOf(p), t:Date.now()}; delete it.web; delete it.cat;
    items.set(c, it); queueOp({op:'upsert', c, n, g:it.g || undefined});
  }
  addLog(`Importou ${a.length} nomes`, '', '', '');
  $('imp').value = ''; changed(); toast(`${fmt(a.length)} nomes importados.`);
}
$('impGo').addEventListener('click', () => importar($('imp').value));
$('impFile').addEventListener('change', async e => { const f = e.target.files[0]; e.target.value = ''; if (!f) return; const buf = await f.arrayBuffer(); let t = new TextDecoder('utf-8').decode(buf); if (t.includes('\ufffd')) t = new TextDecoder('windows-1252').decode(buf); importar(t); });

/* catálogo publicado junto com o app (catalogo.csv) — só preenche, não sobrescreve */
async function loadCatalog() {
  try {
    const r = await fetch('catalogo.csv', {cache:'no-cache'}); if (!r.ok) return;
    const buf = await r.arrayBuffer(); let t = new TextDecoder('utf-8').decode(buf); if (t.includes('\ufffd')) t = new TextDecoder('windows-1252').decode(buf);
    let n = 0;
    for (const [c, nome, g] of parse(t)) {
      const p = items.get(c);
      if (!p) { items.set(c, {n:nome, g, q:0, cat:1}); n++; continue; }
      const u = {...p}; let ch = false;
      if (!p.n || (p.cat && p.n !== nome)) { u.n = nome; u.cat = 1; delete u.web; ch = true; }
      if (g && (!gOf(p) || p.cat) && p.g !== g) { u.g = g; ch = true; }
      if (ch) { items.set(c, u); n++; }
    }
    if (n) changed();
  } catch (e) {}
}

/* ---------- configurações ---------- */
$('by').value = byName();
$('by').addEventListener('change', () => { LS.set('bp3.by', $('by').value.trim().slice(0, 40)); toast('Nome salvo.'); });
$('syncNow').addEventListener('click', async () => { if (!cfg.url) return toast('A nuvem ainda não está ligada.'); await flush(); await pull(true); toast(queue.length ? 'Ainda há envios pendentes.' : 'Sincronizado.'); });
$('sync').addEventListener('click', () => go('more'));

renderKpis();
loadCatalog().then(loadConfig);
})();
