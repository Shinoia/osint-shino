// Apps Script da planilha OSINT Shino — versão planilha 0003
// Única função visível em EXECUTAR: executar
// doGet/doPost são obrigatórias para o app da web (o site chama aqui).
// KEY: A Usuário/Nome | B Senha | C Nível | D Celular | E Status | F Criado em | G E-mail
// LINKS: A Categoria | B ID | C Nome | D URL  (lista completa, só vai pro site após login)

const VERSAO_PLANILHA = '0003';
const LINHA_USERS = 21; // usuários criados pelo site entram a partir da linha 21

function executar() {
  const ss = SpreadsheetApp.getActive();
  let key = ss.getSheetByName('KEY');
  if (!key) {
    key = ss.insertSheet('KEY');
    key.getRange(1, 1, 1, 7).setValues([['Usuário', 'Senha', 'Nível', 'Celular', 'Status', 'Criado em', 'E-mail']]);
    key.getRange(2, 1, 2, 6).setValues([
      ['TÉCNICA', '', 'SUPREME', '', 'ATIVO', new Date()],
      ['shino', '', 'ADMIN', '', 'ATIVO', new Date()]
    ]);
    key.getRange(LINHA_USERS - 1, 1).setValue('USUÁRIOS DO SITE (abaixo)');
  }
  ['LOG', 'MANUAL', 'NOMES', 'KEY', 'LINKS'].forEach(n => formatar_(ss.getSheetByName(n)));
}

function formatar_(aba) {
  if (!aba) return;
  const r = aba.getDataRange();
  const tam = 10;
  r.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID)
   .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(tam);
  aba.getRange(1, 1, 1, r.getNumColumns()).setFontSize(tam + 3).setFontWeight('bold');
  aba.setFrozenRows(1);
}

// ---------- App da web ----------
function doGet() {
  return json_({ ok: true });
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
      case 'ferramentas': return json_(ferramentas_(d));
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
  const v = SpreadsheetApp.getActive().getSheetByName('KEY').getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    if (!v[i][0] || !v[i][2]) continue;
    out.push({ linha: i + 1, usuario: String(v[i][0]), senha: String(v[i][1]), nivel: String(v[i][2]).toUpperCase(),
               celular: String(v[i][3]), status: String(v[i][4] || 'ATIVO').toUpperCase(), email: String(v[i][6] || '') });
  }
  return out;
}

// acha pelo e-mail ou, se não tiver e-mail (admins), pelo nome de usuário
function acha_(id) {
  const u = String(id || '').trim().toLowerCase();
  if (!u) return null;
  const l = linhas_();
  return l.find(x => x.email && x.email.toLowerCase() === u) || l.find(x => x.usuario.toLowerCase() === u && !x.email) || null;
}

function login_(usuario, senha) {
  const x = acha_(usuario);
  if (!x || x.senha === '' || x.senha !== String(senha)) return { ok: false, erro: 'E-mail ou senha errados' };
  if (x.status !== 'ATIVO') return { ok: false, erro: 'Acesso bloqueado' };
  return { ok: true, usuario: x.usuario, nivel: x.nivel };
}

function autoriza_(d, niveis) {
  const r = login_(d.usuario, d.senha);
  return r.ok && niveis.indexOf(r.nivel) >= 0 ? r : null;
}

function cadastro_(d) {
  const nome = String(d.nome || '').trim(), email = String(d.email || '').trim().toLowerCase();
  const cel = String(d.celular || '').replace(/\D/g, ''), senha = String(d.senha || '');
  if (nome.length < 2) return { ok: false, erro: 'Digite seu nome' };
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { ok: false, erro: 'E-mail inválido' };
  if (cel.length < 10) return { ok: false, erro: 'Celular com DDD obrigatório' };
  if (senha.length < 4) return { ok: false, erro: 'Senha com 4 ou mais caracteres' };
  if (linhas_().some(x => x.email.toLowerCase() === email)) return { ok: false, erro: 'E-mail já cadastrado' };
  const aba = SpreadsheetApp.getActive().getSheetByName('KEY');
  const linha = Math.max(aba.getLastRow() + 1, LINHA_USERS);
  aba.getRange(linha, 1, 1, 7).setValues([[nome, senha, 'USER', cel, 'ATIVO', new Date(), email]]); // sempre USER
  return { ok: true };
}

function ferramentas_(d) {
  if (!autoriza_(d, ['SUPREME', 'ADMIN', 'USER'])) return { ok: false, erro: 'Faça login' };
  const v = SpreadsheetApp.getActive().getSheetByName('LINKS').getDataRange().getValues();
  const cats = [], idx = {};
  for (let i = 1; i < v.length; i++) {
    const [nome, id, n, u] = v[i];
    if (!id || !u) continue;
    if (!(id in idx)) { idx[id] = cats.length; cats.push({ nome: String(nome), id: String(id), links: [] }); }
    cats[idx[id]].links.push([String(n), String(u)]);
  }
  cats.forEach(c => c.total = c.links.length);
  return { ok: true, categorias: cats };
}

function usuarios_(d) {
  if (!autoriza_(d, ['SUPREME', 'ADMIN'])) return { ok: false, erro: 'Sem permissão' };
  return { ok: true, lista: linhas_().filter(x => x.nivel === 'USER')
    .map(x => ({ usuario: x.usuario, email: x.email, celular: x.celular, status: x.status })) };
}

function mudarStatus_(d) {
  if (!autoriza_(d, ['SUPREME', 'ADMIN'])) return { ok: false, erro: 'Sem permissão' };
  const x = acha_(d.alvo);
  if (!x || x.nivel !== 'USER') return { ok: false, erro: 'Usuário não encontrado' };
  const novo = d.novoStatus === 'BLOQUEADO' ? 'BLOQUEADO' : 'ATIVO';
  SpreadsheetApp.getActive().getSheetByName('KEY').getRange(x.linha, 5).setValue(novo);
  return { ok: true };
}
