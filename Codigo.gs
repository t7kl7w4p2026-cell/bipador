/**
 * Bipador – planilha compartilhada
 * Cole este código em: Extensões > Apps Script (na planilha), salve e implante como "App da Web".
 * Abas criadas automaticamente: "Produtos" e "Histórico".
 *
 * O script só pode acessar ESTA planilha:
 * @OnlyCurrentDoc
 */
const ABA_PRODUTOS = 'Produtos';
const ABA_HISTORICO = 'Histórico';
const ABA_CONFIG = 'Config';
const CAB_P = ['Código', 'Nome', 'Grupo', 'Quantidade', 'Atualizado em', 'Por', 'ts'];
const CAB_H = ['Data e hora', 'Código', 'Nome', 'Grupo', 'Ação', 'Quantidade', 'Por'];
const GRUPO_TXT = { gen: 'Genérico', az: 'AZ' };

function abas_() {
  const ss = SpreadsheetApp.getActive();
  let p = ss.getSheetByName(ABA_PRODUTOS);
  if (!p) {
    p = ss.insertSheet(ABA_PRODUTOS);
    p.getRange(1, 1, 1, CAB_P.length).setValues([CAB_P]).setFontWeight('bold');
    p.setFrozenRows(1);
    p.getRange('A:A').setNumberFormat('@');
    p.hideColumns(7);
  }
  let h = ss.getSheetByName(ABA_HISTORICO);
  if (!h) {
    h = ss.insertSheet(ABA_HISTORICO);
    h.getRange(1, 1, 1, CAB_H.length).setValues([CAB_H]).setFontWeight('bold');
    h.setFrozenRows(1);
    h.getRange('B:B').setNumberFormat('@');
  }
  let k = ss.getSheetByName(ABA_CONFIG);
  if (!k) {
    k = ss.insertSheet(ABA_CONFIG);
    k.getRange('B1').setNumberFormat('@');
    k.getRange(1, 1, 3, 1).setValues([['Senha do app'], ['Digite a senha na célula B1. O app só funciona depois disso.'], ['Trocar a senha desconecta todos os aparelhos.']]);
  }
  return { p: p, h: h, k: k };
}

/* ---------- senha ---------- */
function senha_(k) { return String(k.getRange('B1').getDisplayValue() || '').trim(); }
function chave_(senha) {
  const props = PropertiesService.getScriptProperties();
  let seg = props.getProperty('segredo');
  if (!seg) { seg = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('segredo', seg); }
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature('bipador|' + senha, seg));
}
/** Troca a senha por uma chave de acesso. Muitas tentativas erradas bloqueiam novas entradas por 10 minutos. */
function entrar_(k, tentativa) {
  const senha = senha_(k);
  if (!senha) return { ok: false, senha: true, error: 'A senha ainda não foi definida na aba Config da planilha.' };
  const cache = CacheService.getScriptCache();
  const falhas = Number(cache.get('falhas')) || 0;
  if (falhas >= 10) return { ok: false, senha: true, error: 'Muitas tentativas erradas. Aguarde 10 minutos.' };
  if (String(tentativa || '').trim() !== senha) {
    cache.put('falhas', String(falhas + 1), 600);
    return { ok: false, senha: true, error: 'Senha incorreta.' };
  }
  return { ok: true, chave: chave_(senha) };
}
function autorizado_(k, chave) {
  const senha = senha_(k);
  return !!senha && !!chave && String(chave) === chave_(senha);
}

function grupo_(v) {
  const s = String(v || '').toLowerCase();
  if (s.indexOf('gen') === 0) return 'gen';
  if (s.indexOf('az') === 0 || s.indexOf('a-z') === 0) return 'az';
  return '';
}

function lerProdutos_(p) {
  const n = p.getLastRow();
  if (n < 2) return [];
  const v = p.getRange(2, 1, n - 1, CAB_P.length).getValues();
  const out = [];
  for (let i = 0; i < v.length; i++) {
    const r = v[i];
    const c = String(r[0] || '').trim();
    if (!c) continue;
    out.push({ c: c, n: String(r[1] || ''), g: grupo_(r[2]), q: Number(r[3]) || 0, by: String(r[5] || ''), t: Number(r[6]) || 0 });
  }
  return out;
}

/** Texto vindo do app: sem espaços sobrando e nunca interpretado como fórmula. */
function texto_(v, max) {
  return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().replace(/^[=+\-@']+\s*/, '').slice(0, max);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: false, senha: true, error: 'Use o app Bipador.' });
}

function historico_(h, limite) {
  const lim = Math.min(500, Number(limite) || 150);
  const last = h.getLastRow();
  if (last < 2) return { ok: true, items: [] };
  const ini = Math.max(2, last - lim + 1);
  const v = h.getRange(ini, 1, last - ini + 1, CAB_H.length).getValues().reverse();
  return { ok: true, items: v.map(function (r) {
    return { at: r[0] instanceof Date ? r[0].getTime() : 0, c: String(r[1] || ''), n: String(r[2] || ''), g: grupo_(r[3]), a: String(r[4] || ''), q: r[5] === '' ? null : Number(r[5]), by: String(r[6] || '') };
  }) };
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const a = abas_();
    if (body.action === 'login') return json_(entrar_(a.k, body.senha));
    if (!autorizado_(a.k, body.chave)) return json_({ ok: false, senha: true, error: 'Digite a senha.' });
    if (body.action === 'history') return json_(historico_(a.h, body.limit));
    if (body.action === 'list') {
      const since = Number(body.since) || 0;
      return json_({ ok: true, now: Date.now(), items: lerProdutos_(a.p).filter(function (r) { return r.t > since; }) });
    }
    const ops = Array.isArray(body.ops) ? body.ops.slice(0, 500) : [];
    const por = texto_(body.by, 40);
    // Reenvio do mesmo lote (a internet caiu antes da resposta): não conta de novo.
    const lote = String(body.id || '').replace(/[^0-9A-Za-z]/g, '').slice(0, 40);
    const cache = CacheService.getScriptCache();
    if (lote && cache.get('lote_' + lote)) return json_({ ok: true, repetido: true, now: Date.now(), items: [] });
    const lista = lerProdutos_(a.p);
    const idx = {};
    lista.forEach(function (r) { idx[r.c] = r; });
    const agora = Date.now();
    const hist = [];
    const mudou = {};

    ops.forEach(function (o) {
      const quando = o.at ? new Date(Number(o.at)) : new Date();
      if (o.op === 'zero') {
        lista.forEach(function (r) { if (r.q) { r.q = 0; r.t = agora; r.by = por; mudou[r.c] = r; } });
        hist.push([quando, '', '', '', 'Zerou a contagem', '', por]);
        return;
      }
      const c = String(o.c || '').replace(/[^0-9A-Za-z\-_.]/g, '').slice(0, 64);
      if (!c) return;
      let r = idx[c];
      if (!r) { r = { c: c, n: '', g: '', q: 0, by: por, t: agora }; idx[c] = r; lista.push(r); }
      const nome = texto_(o.n, 160);
      const g = o.g === 'gen' || o.g === 'az' ? o.g : '';
      let acao = '';
      if (o.op === 'upsert') {
        if (nome) r.n = nome;
        if (g) r.g = g;
        acao = 'Cadastro / nome';
      } else if (o.op === 'name') {
        if (r.n) return;           // não sobrescreve nome já cadastrado
        r.n = nome; acao = 'Nome achado na internet';
      } else if (o.op === 'inc') {
        const d = Math.round(Number(o.d) || 0);
        if (!d) return;
        if (nome && !r.n) r.n = nome;
        if (g && !r.g) r.g = g;
        r.q = Math.max(0, r.q + d);
        acao = d > 0 ? 'Bipou (+' + d + ')' : 'Retirou (' + d + ')';
      } else if (o.op === 'setq') {
        r.q = Math.max(0, Math.round(Number(o.q) || 0));
        acao = 'Ajustou quantidade';
      } else {
        return;
      }
      r.t = agora; r.by = por; mudou[c] = r;
      hist.push([quando, c, r.n, GRUPO_TXT[r.g] || '', acao, r.q, por]);
    });

    if (Object.keys(mudou).length) {
      const linhas = lista.map(function (r) {
        return [r.c, r.n, GRUPO_TXT[r.g] || '', r.q, r.t ? new Date(r.t) : '', r.by, r.t];
      });
      a.p.getRange(2, 1, linhas.length, CAB_P.length).setValues(linhas);
    }
    if (hist.length) {
      a.h.getRange(a.h.getLastRow() + 1, 1, hist.length, CAB_H.length).setValues(hist);
    }
    SpreadsheetApp.flush();
    if (lote) cache.put('lote_' + lote, '1', 21600);
    return json_({ ok: true, now: agora, items: Object.keys(mudou).map(function (k) {
      const r = mudou[k]; return { c: r.c, n: r.n, g: r.g, q: r.q, by: r.by, t: r.t };
    }) });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/** Quando alguém edita a aba Produtos direto na planilha, o app recebe a mudança. */
function onEdit(e) {
  try {
    const sh = e.range.getSheet();
    if (sh.getName() !== ABA_PRODUTOS) return;
    const r0 = e.range.getRow(), n = e.range.getNumRows();
    if (r0 + n - 1 < 2 || e.range.getColumn() > 4) return;
    const ini = Math.max(2, r0), qtd = r0 + n - ini, agora = Date.now();
    const quando = [], ts = [];
    for (let i = 0; i < qtd; i++) { quando.push([new Date(agora), 'Planilha']); ts.push([agora]); }
    sh.getRange(ini, 5, qtd, 2).setValues(quando);
    sh.getRange(ini, 7, qtd, 1).setValues(ts);
  } catch (err) {}
}

/** Rode uma vez pelo editor (botão Executar) para criar as abas e autorizar. */
function configurar() {
  abas_();
  SpreadsheetApp.getActive().toast('Bipador pronto. Agora implante como App da Web.');
}
