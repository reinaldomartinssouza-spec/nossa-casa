// =====================================================
// NOSSA CASA: servidor dos dados (Google Planilhas) · versão 3
// =====================================================
// Implantar > Gerenciar implantações > editar > Nova versão | Executar como: Eu | Qualquer pessoa.
// Cada pessoa tem a própria senha. As senhas NÃO ficam neste código: só um resumo
// criptográfico é guardado nas propriedades do script (USUARIOS).
// A primeira senha é criada pelo app; as outras pessoas entram com um convite
// gerado no app por quem já tem acesso.
// =====================================================
const PLANILHA_ID = '108bNI448uichX4SZVU3X-VXDRVUFXMq16DKfmhxEm5w';
const PRIMEIRO_USUARIO = 'Reinaldo';

function doGet(e) {
  return saida({ ok: true, app: 'Nossa Casa', v: 3, configurado: Object.keys(usuarios()).length > 0 });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return saida({ ok: false, erro: 'json' }); }
  const p = props();
  if (d.a === 'setup') {
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      if (Object.keys(usuarios()).length) return saida({ ok: false, erro: 'ja' });
      if (!d.k || String(d.k).length < 6) return saida({ ok: false, erro: 'curta' });
      const u = {}; u[PRIMEIRO_USUARIO] = novoHash(d.k); salvarUsuarios(u);
      return saida({ ok: true, nome: PRIMEIRO_USUARIO });
    } finally { lock.releaseLock(); }
  }
  if (d.a === 'aceitar') {
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      const c = JSON.parse(p.getProperty('CONVITE') || 'null');
      if (!c || Date.now() > c.exp || String(d.codigo || '').trim() !== c.codigo) return saida({ ok: false, erro: 'convite' });
      if (!d.novaSenha || String(d.novaSenha).length < 6) return saida({ ok: false, erro: 'curta' });
      const u = usuarios(); u[c.nome] = novoHash(d.novaSenha); salvarUsuarios(u);
      p.deleteProperty('CONVITE');
      return saida({ ok: true, nome: c.nome });
    } finally { lock.releaseLock(); }
  }
  const quem = quemE(d.k);
  if (d.a === 'check') return saida({ ok: !!quem, nome: quem || null });
  if (!quem) return saida({ ok: false, erro: 'chave' });
  if (d.a === 'desde') return saida(desde(Number(d.t) || 0));
  if (d.a === 'ops') return saida(gravar(d.ops || []));
  if (d.a === 'usuarios') return saida({ ok: true, nomes: Object.keys(usuarios()), voce: quem });
  if (d.a === 'convite') {
    const nome = String(d.nome || '').trim().slice(0, 40);
    if (!nome) return saida({ ok: false, erro: 'nome' });
    const codigo = String(Math.floor(100000 + Math.random() * 900000));
    p.setProperty('CONVITE', JSON.stringify({ codigo: codigo, nome: nome, exp: Date.now() + 24 * 3600 * 1000, por: quem }));
    return saida({ ok: true, codigo: codigo, nome: nome });
  }
  if (d.a === 'trocar') {
    if (!d.novaSenha || String(d.novaSenha).length < 6) return saida({ ok: false, erro: 'curta' });
    const u = usuarios(); u[quem] = novoHash(d.novaSenha); salvarUsuarios(u);
    return saida({ ok: true });
  }
  if (d.a === 'remover') {
    const u = usuarios(); if (!u[d.nome] || d.nome === quem) return saida({ ok: false, erro: 'nome' });
    delete u[d.nome]; salvarUsuarios(u); return saida({ ok: true });
  }
  return saida({ ok: false, erro: 'acao' });
}

function usuarios() {
  const p = props(); let u = JSON.parse(p.getProperty('USUARIOS') || 'null');
  if (!u) { // migra a senha única da versão 2
    u = {}; const h = p.getProperty('HASH_SENHA'), s = p.getProperty('SAL');
    if (h) { u[PRIMEIRO_USUARIO] = { sal: s, hash: h }; salvarUsuarios(u); }
  }
  return u;
}
function salvarUsuarios(u) { props().setProperty('USUARIOS', JSON.stringify(u)); }
function novoHash(k) { const sal = Utilities.getUuid(); return { sal: sal, hash: resumo(k, sal) }; }
function quemE(k) {
  if (!k) return null; const u = usuarios();
  for (const nome in u) if (resumo(k, u[nome].sal) === u[nome].hash) return nome;
  return null;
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
