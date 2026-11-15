/**
 * Plataforma CCT — backend Google Apps Script
 * Banco de dados: as abas desta planilha (ATIRADORES, TREINOS, RESULTADOS, CONFIG, ADMINISTRADORES).
 *
 * Implantação:
 * 1. Abra a planilha CCT_Base no Google Planilhas.
 * 2. Extensões › Apps Script. Cole este arquivo como Code.gs.
 * 3. Arquivo › Novo › HTML, nome "Index", e cole o conteúdo de Index.html.
 * 4. Rode a função "preparar" uma vez (autoriza o acesso e cria as abas que faltarem).
 * 5. Implantar › Nova implantação › App da Web
 *    Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 * 6. Abra o link. Você (dono do script) entra como administrador automaticamente.
 *    Em Ajustes › Administradores, cadastre os demais com e-mail e PIN.
 * 7. App instalável (opcional): publique a pasta cct-app no GitHub Pages e coloque a URL
 *    deste App da Web (termina em /exec) no arquivo config.js. Pelo app, todos — inclusive
 *    o responsável — entram com e-mail e PIN (crie o seu em CCT › Definir administrador).
 *
 * Acesso:
 * - Consulta (ranking, mapa, atirador): aberta a quem tiver o link.
 * - Lançar, treinos, importar e ajustes: só administradores.
 * - Administradores entram com e-mail + PIN. Funciona com Gmail pessoal, conta institucional
 *   ou sem conta Google, porque não depende de o Google informar o e-mail do visitante.
 * - Se perder o acesso: na planilha, menu CCT › Definir administrador.
 */

const TABELAS = {
  ATIRADORES: ['id', 'nome', 'serie', 'arma', 'ativo', 'historico'],
  TREINOS: ['id', 'mes', 'serie', 'tipo', 'alvo', 'distancia', 'tempo', 'angulo', 'empunhadura', 'disparos', 'max', 'fundamentos', 'obs', 'zonas'],
  RESULTADOS: ['treino', 'atirador', 'arma', 'x', 'z10', 'z9', 'z8', 'z7', 'z6', 'pts', 'atualizado_em', 'atualizado_por'],
  CONFIG: ['chave', 'valor'],
  COPAS: ['id', 'nome', 'inicio', 'participantes', 'ranking', 'decisoes', 'status', 'criado_em', 'criado_por'],
  ADMINISTRADORES: ['email', 'nome', 'pin_hash', 'ativo', 'criado_em']
};
const CHAVES = {
  ATIRADORES: r => r.id,
  TREINOS: r => r.id,
  RESULTADOS: r => r.treino + '|' + r.atirador,
  CONFIG: r => r.chave,
  COPAS: r => r.id,
  ADMINISTRADORES: r => limpo_(r.email)
};
const SESSAO_SEG = 6 * 60 * 60;   // sessão de administrador: 6 horas
const TENTATIVAS = 5;             // erros de PIN permitidos a cada 15 minutos

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Plataforma CCT')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * API JSON para o app instalável (GitHub Pages).
 * O app envia POST com corpo {fn, arg} em text/plain e recebe {ok, data} ou {ok:false, error}.
 * As regras de acesso são as mesmas: gravação exige sessão de administrador.
 */
const API = {
  api_load, api_quem, api_login, api_logout, api_admins,
  api_admin_salvar, api_admin_remover, api_upsert, api_config
};
function doPost(e) {
  let out;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!Object.prototype.hasOwnProperty.call(API, b.fn)) throw new Error('Função inválida.');
    out = { ok: true, data: API[b.fn](b.arg) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('CCT')
    .addItem('Preparar abas', 'preparar')
    .addItem('Definir administrador…', 'definirAdminPeloMenu')
    .addToUi();
}

function preparar() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(TABELAS).forEach(nome => {
    let sh = ss.getSheetByName(nome);
    if (!sh) sh = ss.insertSheet(nome);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, TABELAS[nome].length).setValues([TABELAS[nome]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    } else {
      // versões novas acrescentam colunas no fim: cria os títulos que faltarem
      const atual = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0];
      TABELAS[nome].forEach((k, i) => {
        if (atual[i] !== k && atual.indexOf(k) < 0) sh.getRange(1, i + 1).setValue(k).setFontWeight('bold');
      });
    }
  });
  ss.getSheetByName('TREINOS').getRange('B:B').setNumberFormat('@');
  ss.getSheetByName('COPAS').getRange('C:C').setNumberFormat('@');
  segredo_();
}

/* ---------------- leitura ---------------- */

function ler_(nome) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nome);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getDisplayValues();
  const h = v.shift();
  return v.filter(r => r.some(c => c !== '')).map(r => {
    const o = {};
    h.forEach((k, i) => o[k] = r[i]);
    return o;
  });
}

/** Dados públicos da plataforma (sem a aba de administradores). */
function api_load() {
  return {
    atiradores: ler_('ATIRADORES'),
    treinos: ler_('TREINOS'),
    resultados: ler_('RESULTADOS'),
    config: ler_('CONFIG'),
    copas: ler_('COPAS').filter(c => c.status !== 'excluida')
  };
}

/* ---------------- acesso de administrador ---------------- */

function limpo_(s) { return String(s || '').trim().toLowerCase(); }

function segredo_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('CCT_SEGREDO');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('CCT_SEGREDO', s); }
  return s;
}

function hashPin_(email, pin) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    segredo_() + '|' + limpo_(email) + '|' + String(pin).trim(), Utilities.Charset.UTF_8);
  return b.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
}

function dono_() { return limpo_(Session.getEffectiveUser().getEmail()); }

function admins_() {
  if (!SpreadsheetApp.getActive().getSheetByName('ADMINISTRADORES')) preparar();
  return ler_('ADMINISTRADORES').map(a => ({ ...a, email: limpo_(a.email), ativo: String(a.ativo).toUpperCase() !== 'FALSE' }));
}

function adminAtivo_(email) {
  email = limpo_(email);
  if (!email) return null;
  if (email === dono_()) return { email, nome: 'Responsável pela planilha', dono: true };
  const a = admins_().find(x => x.email === email && x.ativo);
  return a ? { email: a.email, nome: a.nome, dono: false } : null;
}

function novaSessao_(adm) {
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('s:' + token, adm.email, SESSAO_SEG);
  return { admin: true, token, email: adm.email, nome: adm.nome, dono: adm.dono };
}

/** Exige uma sessão válida de administrador ativo. Devolve o e-mail. */
function exigirAdmin_(token) {
  const email = token ? CacheService.getScriptCache().get('s:' + token) : null;
  const adm = email ? adminAtivo_(email) : null;
  if (!adm) throw new Error('Acesso restrito a administradores. Entre novamente com e-mail e PIN.');
  return adm.email;
}

/** Quem está usando: sessão salva no aparelho ou o próprio dono do script. */
function api_quem(token) {
  if (token) {
    const email = CacheService.getScriptCache().get('s:' + token);
    const adm = email && adminAtivo_(email);
    if (adm) return { admin: true, token, email: adm.email, nome: adm.nome, dono: adm.dono };
  }
  const ativo = limpo_(Session.getActiveUser().getEmail());
  if (ativo && ativo === dono_()) return novaSessao_(adminAtivo_(ativo));
  return { admin: false };
}

function api_login(dados) {
  const email = limpo_(dados && dados.email);
  const pin = String((dados && dados.pin) || '').trim();
  const cache = CacheService.getScriptCache();
  const chaveErro = 'e:' + email;
  const erros = +(cache.get(chaveErro) || 0);
  if (erros >= TENTATIVAS) throw new Error('Muitas tentativas. Aguarde 15 minutos e tente de novo.');
  const a = admins_().find(x => x.email === email && x.ativo);
  if (!a || !a.pin_hash || a.pin_hash !== hashPin_(email, pin)) {
    cache.put(chaveErro, String(erros + 1), 15 * 60);
    throw new Error('E-mail ou PIN não conferem.');
  }
  cache.remove(chaveErro);
  return novaSessao_({ email: a.email, nome: a.nome, dono: false });
}

function api_logout(token) {
  if (token) CacheService.getScriptCache().remove('s:' + token);
  return true;
}

/** Lista de administradores (sem o PIN). */
function api_admins(token) {
  exigirAdmin_(token);
  return { dono: dono_(), lista: admins_().map(a => ({ email: a.email, nome: a.nome, ativo: a.ativo, criado_em: a.criado_em })) };
}

/** Cadastra, atualiza PIN/nome ou ativa/desativa um administrador. */
function api_admin_salvar(p) {
  const quem = exigirAdmin_(p.token);
  const email = limpo_(p.email);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('E-mail inválido.');
  const atual = admins_().find(a => a.email === email);
  if (p.pin != null && p.pin !== '' && !/^\d{6,12}$/.test(String(p.pin))) throw new Error('O PIN deve ter de 6 a 12 números.');
  if (!atual && !p.pin) throw new Error('Defina um PIN para o novo administrador.');
  if (p.ativo === false && email === quem) throw new Error('Você não pode desativar o próprio acesso.');
  const linha = {
    email,
    nome: p.nome != null ? String(p.nome).trim() : (atual ? atual.nome : ''),
    pin_hash: p.pin ? hashPin_(email, p.pin) : atual.pin_hash,
    ativo: p.ativo === false ? 'FALSE' : 'TRUE',
    criado_em: atual ? atual.criado_em : new Date().toISOString()
  };
  comTrava_(() => gravar_('ADMINISTRADORES', [linha]));
  return true;
}

/** Remove de vez um administrador da aba. */
function api_admin_remover(p) {
  const quem = exigirAdmin_(p.token);
  const email = limpo_(p.email);
  if (email === quem) throw new Error('Você não pode remover o próprio acesso.');
  comTrava_(() => removerLinhas_('ADMINISTRADORES', r => limpo_(r[0]) === email));
  return true;
}

/** Menu da planilha: cadastra/redefine um administrador sem precisar do app. */
function definirAdminPeloMenu() {
  const ui = SpreadsheetApp.getUi();
  const r1 = ui.prompt('Definir administrador', 'E-mail do administrador:', ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  const r2 = ui.prompt('Definir administrador', 'Nome:', ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  const r3 = ui.prompt('Definir administrador', 'PIN (6 a 12 números):', ui.ButtonSet.OK_CANCEL);
  if (r3.getSelectedButton() !== ui.Button.OK) return;
  const email = limpo_(r1.getResponseText()), pin = r3.getResponseText().trim();
  if (!/^\d{6,12}$/.test(pin)) { ui.alert('O PIN deve ter de 6 a 12 números.'); return; }
  const atual = admins_().find(a => a.email === email);
  comTrava_(() => gravar_('ADMINISTRADORES', [{
    email, nome: r2.getResponseText().trim(), pin_hash: hashPin_(email, pin), ativo: 'TRUE',
    criado_em: atual ? atual.criado_em : new Date().toISOString()
  }]));
  ui.alert('Administrador ' + email + ' salvo. Ele já pode entrar no app com e-mail e PIN.');
}

/* ---------------- gravação (só administradores) ---------------- */

/** payload = {token, tabela: 'atiradores'|'treinos'|'resultados', rows: [...]} */
function api_upsert(payload) {
  const quem = exigirAdmin_(payload.token);
  const nome = String(payload.tabela).toUpperCase();
  if (!['ATIRADORES', 'TREINOS', 'RESULTADOS', 'COPAS'].includes(nome)) throw new Error('Tabela inválida: ' + payload.tabela);
  comTrava_(() => gravar_(nome, payload.rows.map(r => {
    if (nome === 'RESULTADOS') { r.atualizado_em = new Date().toISOString(); r.atualizado_por = quem; }
    if (nome === 'COPAS' && !r.criado_por) r.criado_por = quem;
    return r;
  })));
  return true;
}

/** payload = {token, rows: [{chave, valor}]}. A logomarca chega fatiada em logo#0, logo#1... */
function api_config(payload) {
  exigirAdmin_(payload.token);
  const rows = payload.rows;
  comTrava_(() => {
    if (rows.some(r => /^logo#/.test(r.chave))) removerLinhas_('CONFIG', r => /^logo#/.test(r[0]));
    gravar_('CONFIG', rows);
  });
  return true;
}

function comTrava_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function removerLinhas_(nome, teste) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nome);
  if (!sh || sh.getLastRow() < 2) return;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (teste(v[i])) sh.deleteRow(i + 2);
}

function gravar_(nome, rows) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nome);
  const h = TABELAS[nome];
  const chave = CHAVES[nome];
  const n = sh.getLastRow() - 1;
  const atuais = n > 0 ? sh.getRange(2, 1, n, h.length).getValues() : [];
  const idx = {};
  atuais.forEach((r, i) => {
    const o = {};
    h.forEach((k, j) => o[k] = r[j]);
    idx[chave(o)] = i;
  });
  const novas = [], idxNovas = {};
  rows.forEach(r => {
    const linha = h.map(k => r[k] === null || r[k] === undefined ? '' : r[k]);
    const k = chave(r);
    if (k in idx) sh.getRange(idx[k] + 2, 1, 1, h.length).setValues([linha]);
    else if (k in idxNovas) novas[idxNovas[k]] = linha;
    else { idxNovas[k] = novas.length; novas.push(linha); }
  });
  if (novas.length) sh.getRange(sh.getLastRow() + 1, 1, novas.length, h.length).setValues(novas);
}
