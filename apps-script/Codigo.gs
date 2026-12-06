/**
 * Onde comer no Recife – sincronização entre aparelhos.
 * Cole este código em Extensões > Apps Script da planilha
 * "Onde comer no Recife – Sincronização" e implante como App da Web.
 */
const PLANILHA_ID = '17xOhJ6PzL3p4JDoklto_T0BgRq35CSqGdAqAx0K4mEk';
// Escolha uma palavra secreta. Só aparelhos que conhecerem essa chave conseguem ler e gravar.
const CHAVE = 'troque-esta-chave';

function aba_() {
  const ss = SpreadsheetApp.openById(PLANILHA_ID);
  const sh = ss.getSheets()[0];
  if (sh.getLastRow() === 0) sh.appendRow(['id', 'dados', 'atualizado']);
  return sh;
}

function ler_(sh) {
  const out = {};
  const n = sh.getLastRow();
  if (n < 2) return out;
  sh.getRange(2, 1, n - 1, 3).getValues().forEach(function (r, i) {
    if (!r[0]) return;
    let d = {};
    try { d = JSON.parse(r[1] || '{}'); } catch (e) {}
    out[r[0]] = { d: d, t: Number(r[2]) || 0, row: i + 2 };
  });
  return out;
}

function resposta_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function limpo_(todos) {
  const o = {};
  Object.keys(todos).forEach(function (k) { o[k] = { d: todos[k].d, t: todos[k].t }; });
  return o;
}

function doGet(e) {
  if ((e.parameter.k || '') !== CHAVE) return resposta_({ ok: false, erro: 'chave' });
  return resposta_({ ok: true, dados: limpo_(ler_(aba_())) });
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { return resposta_({ ok: false, erro: 'json' }); }
  if ((body.k || '') !== CHAVE) return resposta_({ ok: false, erro: 'chave' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = aba_();
    const todos = ler_(sh);
    (body.itens || []).forEach(function (it) {
      if (!it || typeof it.id !== 'string' || it.id.length > 120) return;
      const t = Number(it.t) || 0;
      const atual = todos[it.id];
      if (atual && atual.t >= t) return;
      const json = JSON.stringify(it.d || {}).slice(0, 5000);
      if (atual) sh.getRange(atual.row, 2, 1, 2).setValues([[json, t]]);
      else { sh.appendRow([it.id, json, t]); }
      todos[it.id] = { d: JSON.parse(json), t: t, row: atual ? atual.row : sh.getLastRow() };
    });
    return resposta_({ ok: true, dados: limpo_(todos) });
  } finally {
    lock.releaseLock();
  }
}
