// =====================================================
// NOSSA CASA: servidor dos dados (Google Planilhas)
// =====================================================
// Implantar > Nova implantação > App da Web | Executar como: Eu | Quem pode acessar: Qualquer pessoa.
// A senha da casa NÃO fica neste código: ela é criada no primeiro acesso pelo app
// e guardada (só o resumo criptográfico) nas propriedades do script.
// Para trocar a senha: Configurações do projeto > Propriedades do script > apague "HASH_SENHA"
// e crie uma nova pelo app.
// =====================================================
const PLANILHA_ID = '108bNI448uichX4SZVU3X-VXDRVUFXMq16DKfmhxEm5w'; // preencha só se o script não foi criado pela própria planilha

function doGet(e) {
  return saida({ ok: true, app: 'Nossa Casa', v: 2, configurado: !!props().getProperty('HASH_SENHA') });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return saida({ ok: false, erro: 'json' }); }
  const p = props(), h = p.getProperty('HASH_SENHA');
  if (d.a === 'setup') {
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      if (p.getProperty('HASH_SENHA')) return saida({ ok: false, erro: 'ja' });
      if (!d.k || String(d.k).length < 6) return saida({ ok: false, erro: 'curta' });
      const sal = Utilities.getUuid();
      p.setProperty('SAL', sal); p.setProperty('HASH_SENHA', resumo(d.k, sal));
      return saida({ ok: true });
    } finally { lock.releaseLock(); }
  }
  const valida = !!h && resumo(d.k || '', p.getProperty('SAL')) === h;
  if (d.a === 'check') return saida({ ok: valida, semSenha: !h });
  if (!valida) return saida({ ok: false, erro: 'chave' });
  if (d.a === 'desde') return saida(desde(Number(d.t) || 0));
  if (d.a === 'ops') return saida(gravar(d.ops || []));
  return saida({ ok: false, erro: 'acao' });
}

function desde(t) {
  const agora = Date.now(), docs = [];
  lerLinhas().forEach(l => {
    if (l.atualizado > t) {
      if (l.apagado) { if (t) docs.push({ p: l.caminho, del: true }); }
      else docs.push({ p: l.caminho, d: JSON.parse(l.json || 'null') });
    }
  });
  return { ok: true, docs: docs, t: agora - 3000 };
}

function gravar(ops) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const s = aba(), n = s.getLastRow();
    const caminhos = n > 1 ? s.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0])) : [];
    const idx = {}; caminhos.forEach((c, i) => idx[c] = i + 2);
    let agora = Date.now(); const novas = [];
    ops.forEach(o => {
      if (!o || !o.p || String(o.p).length > 200) return;
      agora++;
      const linha = [String(o.p), o.op === 'set' ? JSON.stringify(o.d) : '', agora, o.op === 'del' ? 1 : 0];
      if (linha[1].length > 45000) return;
      if (idx[o.p]) s.getRange(idx[o.p], 1, 1, 4).setValues([linha]);
      else { const ja = novas.findIndex(x => x[0] === o.p); if (ja >= 0) novas[ja] = linha; else novas.push(linha); }
    });
    if (novas.length) s.getRange(s.getLastRow() + 1, 1, novas.length, 4).setValues(novas);
    return { ok: true, n: ops.length };
  } catch (err) { return { ok: false, erro: String(err) }; }
  finally { lock.releaseLock(); }
}

function props() { return PropertiesService.getScriptProperties(); }
function resumo(k, sal) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(sal) + '|' + String(k), Utilities.Charset.UTF_8);
  return b.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
}
function planilha() { return PLANILHA_ID ? SpreadsheetApp.openById(PLANILHA_ID) : SpreadsheetApp.getActiveSpreadsheet(); }
function aba() {
  const ss = planilha(); let s = ss.getSheetByName('Dados');
  if (!s) { s = ss.insertSheet('Dados'); s.appendRow(['caminho', 'conteudo', 'atualizado', 'apagado']); s.setFrozenRows(1); }
  return s;
}
function lerLinhas() {
  const s = aba(), n = s.getLastRow(); if (n < 2) return [];
  return s.getRange(2, 1, n - 1, 4).getValues().map(r => ({ caminho: String(r[0]), json: String(r[1]), atualizado: Number(r[2]) || 0, apagado: Number(r[3]) === 1 }));
}
function saida(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
