// Apps Script da planilha OSINT Shino — versão planilha 0002
// Única função visível em EXECUTAR: executar
// doGet/doPost são obrigatórias para o app da web (o site chama aqui).

const VERSAO_PLANILHA = '0002';
const LINHA_USERS = 21; // usuários criados pelo site entram a partir da linha 21

function executar() {
  const ss = SpreadsheetApp.getActive();
  let key = ss.getSheetByName('KEY');
  if (!key) {
    key = ss.insertSheet('KEY');
    key.getRange(1, 1, 1, 6).setValues([['Usuário', 'Senha', 'Nível', 'Celular', 'Status', 'Criado em']]);
    key.getRange(2, 1, 2, 6).setValues([
      ['TÉCNICA', '', 'SUPREME', '', 'ATIVO', new Date()],
      ['shino', '', 'ADMIN', '', 'ATIVO', new Date()]
    ]);
    key.getRange(LINHA_USERS - 1, 1).setValue('USUÁRIOS DO SITE (abaixo)');
  }
  ['LOG', 'MANUAL', 'NOMES', 'KEY'].forEach(n => formatar_(ss.getSheetByName(n)));
}

function formatar_(aba) {
  if (!aba) return;
  const r = aba.getDataRange();
  const tam = 10;
  r.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID)
   .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(tam);
  aba.getRange(1, 1, 1, r.getNumColumns()).setFontSize(tam + 3).setFontWeight('bold');
  aba.setFrozenRows(1);
  aba.autoResizeColumns(1, r.getNumColumns());
}

// ---------- App da web ----------
function doGet() {
  return json_({ ok: true, versaoPlanilha: VERSAO_PLANILHA });
}

function doPost(e) {
  let d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, erro: 'Pedido inválido' }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    switch (d.acao) {
      case 'login': return json_(login_(d.usuario, d.senha));
      case 'cadastro': return json_(cadastro_(d));
      case 'usuarios': return json_(usuarios_(d));
      case 'status': return json_(mudarStatus_(d));
      default: return json_({ ok: false, erro: 'Ação desconhecida' });
    }
  } finally { lock.releaseLock(); }
}

function json_(o) {
  o.versaoPlanilha = VERSAO_PLANILHA;
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function linhas_() {
  const aba = SpreadsheetApp.getActive().getSheetByName('KEY');
  const v = aba.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    if (!v[i][0] || !v[i][2]) continue;
    out.push({ linha: i + 1, usuario: String(v[i][0]), senha: String(v[i][1]), nivel: String(v[i][2]).toUpperCase(),
               celular: String(v[i][3]), status: String(v[i][4] || 'ATIVO').toUpperCase() });
  }
  return { aba, out };
}

function acha_(usuario) {
  const u = String(usuario || '').trim().toLowerCase();
  return linhas_().out.find(x => x.usuario.toLowerCase() === u);
}

function login_(usuario, senha) {
  const x = acha_(usuario);
  if (!x || x.senha === '' || x.senha !== String(senha)) return { ok: false, erro: 'Usuário ou senha errados' };
  if (x.status !== 'ATIVO') return { ok: false, erro: 'Acesso bloqueado' };
  return { ok: true, usuario: x.usuario, nivel: x.nivel };
}

function autoriza_(d, niveis) {
  const r = login_(d.usuario, d.senha);
  return r.ok && niveis.indexOf(r.nivel) >= 0 ? r : null;
}

function cadastro_(d) {
  const u = String(d.novoUsuario || '').trim(), s = String(d.novaSenha || ''), c = String(d.celular || '').trim();
  if (u.length < 3 || s.length < 4) return { ok: false, erro: 'Usuário (3+) e senha (4+) obrigatórios' };
  if (acha_(u)) return { ok: false, erro: 'Usuário já existe' };
  const aba = SpreadsheetApp.getActive().getSheetByName('KEY');
  const linha = Math.max(aba.getLastRow() + 1, LINHA_USERS);
  aba.getRange(linha, 1, 1, 6).setValues([[u, s, 'USER', c, 'ATIVO', new Date()]]);
  return { ok: true };
}

function usuarios_(d) {
  if (!autoriza_(d, ['SUPREME', 'ADMIN'])) return { ok: false, erro: 'Sem permissão' };
  return { ok: true, lista: linhas_().out.filter(x => x.nivel === 'USER')
    .map(x => ({ usuario: x.usuario, celular: x.celular, status: x.status })) };
}

function mudarStatus_(d) {
  if (!autoriza_(d, ['SUPREME', 'ADMIN'])) return { ok: false, erro: 'Sem permissão' };
  const x = acha_(d.alvo);
  if (!x || x.nivel !== 'USER') return { ok: false, erro: 'Usuário não encontrado' };
  const novo = d.novoStatus === 'BLOQUEADO' ? 'BLOQUEADO' : 'ATIVO';
  SpreadsheetApp.getActive().getSheetByName('KEY').getRange(x.linha, 5).setValue(novo);
  return { ok: true };
}
