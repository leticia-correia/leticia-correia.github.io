// Google Apps Script — recebe as confirmações do site, grava na planilha
// e entrega a lista para a página de admin (login por senha, sessão de 6 horas).
const PLANILHA_ID = '168mDcju2Ww8dVZ6AawAKXreKmaMs3XuVXCarVGCxdCg'; // sua planilha
const ABA = 'Confirmações';
const CAB = ['Data/hora', 'Nome', 'Idade', 'Vai?'];

// Segredos ficam em: Apps Script > Configurações do projeto > Propriedades do script.
// Nunca escreva o valor aqui: este arquivo é público.
const prop = nome => PropertiesService.getScriptProperties().getProperty(nome) || '';

// Compara em tempo constante (pelo hash), sem revelar quantos caracteres batem.
const hash = t => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t), Utilities.Charset.UTF_8);
function senhaCorreta(tentativa) {
  const certa = prop('SENHA_ADMIN');
  if (certa.length < 12) return false;   // sem senha, ou senha curta: ninguém entra
  const a = hash(tentativa || ''), b = hash(certa);
  let dif = 0;
  for (let i = 0; i < b.length; i++) dif |= a[i] ^ b[i];
  return dif === 0;
}

const json = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

// Conta usos por janela de tempo. O Apps Script não informa o IP de quem chama,
// então o limite vale para todos juntos.
const chaveJanela = (nome, seg) => nome + '_' + Math.floor(Date.now() / (seg * 1000));
const usos = (nome, seg) => Number(CacheService.getScriptCache().get(chaveJanela(nome, seg)) || 0);
const somaUso = (nome, seg) => CacheService.getScriptCache().put(chaveJanela(nome, seg), String(usos(nome, seg) + 1), seg);

const LOGIN_ERROS = 10, LOGIN_JANELA = 600;   // 10 senhas erradas a cada 10 minutos
const SESSAO_SEG = 21600;                     // 6 horas

// A sessão guarda o hash da senha: trocar a senha derruba quem estava dentro.
const marcaSenha = () => Utilities.base64Encode(hash(prop('SENHA_ADMIN')));

function entrar(senha) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (usos('erros', LOGIN_JANELA) >= LOGIN_ERROS) return { ok: false, erro: 'bloqueado' };
    if (!senhaCorreta(senha)) { somaUso('erros', LOGIN_JANELA); return { ok: false, erro: 'senha' }; }
    const token = Utilities.getUuid() + Utilities.getUuid();
    CacheService.getScriptCache().put('sessao_' + token, marcaSenha(), SESSAO_SEG);
    return { ok: true, token };
  } finally {
    lock.releaseLock();
  }
}

function sessaoValida(token) {
  if (!/^[0-9a-f-]{72}$/.test(String(token || ''))) return false;
  return CacheService.getScriptCache().get('sessao_' + token) === marcaSenha();
}

// Ações do painel. Só por POST: senha, sessão e nomes nunca passam pela URL.
function admin(p) {
  if (p.acao === 'entrar') return entrar(p.senha);
  if (!sessaoValida(p.token)) return { ok: false, erro: 'sessao' };
  if (p.acao === 'sair') { CacheService.getScriptCache().remove('sessao_' + p.token); return { ok: true }; }
  const sh = SpreadsheetApp.openById(PLANILHA_ID).getSheetByName(ABA);
  if (p.acao === 'listar') return listar(sh);
  if (p.acao === 'excluir') return excluir(sh, p.data, p.nome);
  if (p.acao === 'editar') return editar(sh, p);
  return { ok: false, erro: 'acao' };
}

const CONF_LIMITE = 60, CONF_JANELA = 600;   // 60 confirmações a cada 10 minutos
const MAX_LINHAS = 1000;

// Limpa o nome: sem caracteres de controle, sem < >, sem começar como fórmula (= + - @).
function limpaNome(t) {
  const n = String(t || '').replace(/[\u0000-\u001f\u007f<>]/g, ' ').replace(/\s+/g, ' ').replace(/^[=+\-@'\s]+/, '').trim();
  return n.length >= 2 && n.length <= 80 && /\p{L}/u.test(n) ? n : '';
}
function limpaIdade(t) {
  const s = String(t === undefined ? '' : t).trim();
  return /^\d{1,3}$/.test(s) && Number(s) <= 120 ? Number(s) : null;
}
const chaveNome = t => String(t).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();

function doPost(e) {
  const p = (e && e.parameter) || {};
  return json(p.acao ? admin(p) : confirmar(p));
}

function confirmar(p) {
  const nome = limpaNome(p.nome), idade = limpaIdade(p.idade), vai = p.presenca;
  if (!nome) return { ok: false, erro: 'nome' };
  if (idade === null) return { ok: false, erro: 'idade' };
  if (vai !== 'Sim' && vai !== 'Não') return { ok: false, erro: 'presenca' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (usos('conf', CONF_JANELA) >= CONF_LIMITE) return { ok: false, erro: 'limite' };
    somaUso('conf', CONF_JANELA);
    const ss = SpreadsheetApp.openById(PLANILHA_ID);
    let sh = ss.getSheetByName(ABA);
    if (!sh) sh = ss.insertSheet(ABA);
    if (sh.getLastRow() === 0) {
      sh.appendRow(CAB);
      sh.getRange(1, 1, 1, CAB.length).setFontWeight('bold').setBackground('#1d43a6').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    montarResumo(ss);
    const n = sh.getLastRow() - 1;
    if (n >= MAX_LINHAS) return { ok: false, erro: 'limite' };
    // Resposta idêntica não vira linha nova. O retorno é igual ao normal,
    // para ninguém descobrir por aqui quem já confirmou.
    const repetida = n > 0 && sh.getRange(2, 2, n, 3).getValues()
      .some(r => chaveNome(r[0]) === chaveNome(nome) && Number(r[1]) === idade && r[2] === vai);
    if (!repetida) sh.appendRow([new Date(), nome, idade, vai]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// O endereço aberto no navegador não entrega nada.
function doGet() {
  return json({ ok: false, erro: 'use_post' });
}

function listar(sh) {
  if (!sh || sh.getLastRow() < 2) return { ok: true, rows: [] };
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, CAB.length).getValues().map(r => ({
    data: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
    nome: r[1], idade: r[2], vai: r[3]
  }));
  return { ok: true, rows };
}

// Exclui uma resposta (ex.: nome repetido). Acha a linha pela data/hora + nome.
function excluir(sh, data, nome) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!sh || sh.getLastRow() < 2) return { ok: false, excluido: false, erro: 'nao_encontrado' };
    const alvo = new Date(data).getTime();
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      const d = vals[i][0], n = String(vals[i][1]).trim();
      const mesmaData = d instanceof Date ? Math.abs(d.getTime() - alvo) < 1000 : String(d) === String(data);
      if (mesmaData && n === String(nome).trim()) {
        sh.deleteRow(i + 2);
        return { ok: true, excluido: true };
      }
    }
    return { ok: false, excluido: false, erro: 'nao_encontrado' };
  } finally {
    lock.releaseLock();
  }
}

// Edita uma resposta: acha a linha pela data/hora + nome e troca nome, idade e "Vai?".
function editar(sh, p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!sh || sh.getLastRow() < 2) return { ok: false, editado: false, erro: 'nao_encontrado' };
    const vai = p.novoVai === 'Sim' ? 'Sim' : 'Não';
    const nome = limpaNome(p.novoNome), idade = limpaIdade(p.novaIdade);
    if (!nome) return { ok: false, editado: false, erro: 'nome' };
    if (idade === null) return { ok: false, editado: false, erro: 'idade' };
    const alvo = new Date(p.data).getTime();
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      const d = vals[i][0], n = String(vals[i][1]).trim();
      const mesmaData = d instanceof Date ? Math.abs(d.getTime() - alvo) < 1000 : String(d) === String(p.data);
      if (mesmaData && n === String(p.nome).trim()) {
        sh.getRange(i + 2, 2, 1, 3).setValues([[nome, idade, vai]]);
        return { ok: true, editado: true };
      }
    }
    return { ok: false, editado: false, erro: 'nao_encontrado' };
  } finally {
    lock.releaseLock();
  }
}

// Aba "Resumo": total de pessoas confirmadas, atualizado sozinho.
function montarResumo(ss) {
  if (ss.getSheetByName('Resumo')) return;
  const r = ss.insertSheet('Resumo', 0);
  r.getRange('A1:B1').setValues([['15 anos da Letícia Maria', '']]).setFontWeight('bold');
  r.getRange('A3:A5').setValues([['Pessoas confirmadas (vão)'], ['Não vão'], ['Total de respostas']]);
  r.getRange('B3:B5').setFormulas([
    ["=COUNTIF('Confirmações'!D:D;\"Sim\")"],
    ["=COUNTIF('Confirmações'!D:D;\"Não\")"],
    ["=COUNTA('Confirmações'!B:B)-1"]
  ]);
  r.getRange('B3').setFontSize(18).setFontWeight('bold').setFontColor('#1d43a6');
  r.setColumnWidth(1, 240);
}
