/**
 * Backend Google Apps Script – CRUD da planilha de Receitas/Despesas com MÚLTIPLOS USUÁRIOS (e-mail + senha).
 * Cole este arquivo em Extensões > Apps Script da sua planilha e publique uma NOVA versão da implantação.
 *
 * Propriedades do script:
 *   API_TOKEN       (obrigatória) segredo entre a Vercel e este script.
 *   ALLOWED_EMAILS  (opcional) e-mails autorizados a criar conta, separados por vírgula. Vazio = qualquer e-mail
 *                   que confirme o código recebido pode se cadastrar.
 *   ADMIN_EMAIL     (opcional) dono dos lançamentos antigos, usado pela função atribuirLancamentosAntigos.
 *
 * NOVIDADES desta versão:
 *   - Coluna Previsao (a coluna Data passa a ser a OCORRÊNCIA). Linhas antigas sem previsão assumem a própria Data.
 *   - Colunas Categoria, Modulo (F = fluxo de caixa, I = investimentos) e Natureza nos lançamentos.
 *   - Aba "Config": cadastros personalizados (naturezas, classificações, categorias, formas de pagto.) por usuário.
 *   - Coluna Quitado nos lançamentos (Sim/Não; despesas do fluxo de caixa), com Quitado em / Quitado por.
 *   - Preferência por usuário "Quitação automática" (aba Config, chave prefs): com a opção ativa, a rotina
 *     diária quitarVencidasAuto marca como quitadas as despesas em aberto cujo vencimento (Previsão) chegou.
 *     Instale o gatilho executando UMA vez a função instalarGatilhoQuitacao no editor do Apps Script.
 *   Lançamentos antigos (sem Modulo) continuam funcionando: são tratados como fluxo de caixa (F).
 *
 * Usuários ficam na aba "Usuarios" (senha guardada só como hash + salt).
 * Cada lançamento grava o e-mail do dono na coluna "Usuario"; cada usuário só vê/edita/exclui os seus.
 */
const SHEET_NAME = 'Lancamentos';
const USERS_SHEET = 'Usuarios';
const HEADERS = ['Data', 'Descrição', 'Valor', 'Tipo Despesa', 'Qt Parcelas', 'Forma Pagto', 'Tipo Receita', 'ID', 'Usuario', 'Categoria', 'Modulo', 'Natureza', 'Previsao', 'Quitado', 'Quitado em', 'Quitado por'];
const PREV_COL = 13; // Previsão (DD/MM/AAAA). Coluna Data = Ocorrência
const QUIT_COL = 14; // Quitado: Sim/Não (despesas do Fluxo de caixa); 15 = Quitado em (data); 16 = Quitado por (origem)
const CFG_SHEET = 'Config';
const CFG_HEADERS = ['Email', 'Chave', 'Valor', 'Atualizado em'];
const CFG_MAX = 45000; // limite de caracteres por célula do Sheets é 50.000
const USER_HEADERS = ['Email', 'Nome', 'Hash', 'Salt', 'Epoch', 'Criado em', 'Ativo'];
const NCOL = HEADERS.length;
const U_COL = 9; // coluna "Usuario"
// ---- Parâmetros de segurança ----
const SESSION_TTL = 21600;   // 6 h (máximo permitido pelo CacheService)
const CODE_TTL    = 900;     // código de e-mail vale 15 min
const HASH_ROUNDS = 2000;
const MAX_FAILS   = 5;       // tentativas de senha erradas...
const LOCK_SECS   = 900;     // ...bloqueiam o login por 15 min
const MIN_PW      = 8;

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#0f3d3e').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');        // Data como texto DD/MM/AAAA
    sh.getRange('C:C').setNumberFormat('#,##0.00');
  }
  // Planilhas antigas: garante que existam as colunas novas (Usuario, Categoria, Modulo, Natureza)
  if (sh.getMaxColumns() < NCOL) sh.insertColumnsAfter(sh.getMaxColumns(), NCOL - sh.getMaxColumns());
  const head = sh.getRange(1, 1, 1, NCOL).getValues()[0];
  for (let c = U_COL; c <= NCOL; c++) {
    if (head[c - 1] !== HEADERS[c - 1]) {
      sh.getRange(1, c).setValue(HEADERS[c - 1]).setFontWeight('bold').setBackground('#0f3d3e').setFontColor('#ffffff');
      if (c >= PREV_COL) sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@');   // datas e status como texto, como a coluna A
    }
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function err_(msg, code) { const o = { ok: false, error: msg }; if (code) o.code = code; return json_(o); }

function authorized_(token) {
  const t = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  return t && token === t;
}

function fmtDate_(d) {
  if (d instanceof Date) return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  return String(d || '');
}

function list_(email) {
  const sh = getSheet_();
  if (sh.getLastRow() < 2) return [];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, NCOL).getValues();
  return values.filter(r => r[7] !== '' && r[7] != null && normEmail_(r[8]) === email).map(r => ({
    data: fmtDate_(r[0]), descricao: String(r[1] || ''), valor: Number(r[2]) || 0,
    tipoDespesa: String(r[3] || ''), parcelas: r[4] === '' ? '' : Number(r[4]),
    formaPagto: String(r[5] || ''), tipoReceita: String(r[6] || ''), id: String(r[7]),
    categoria: String(r[9] || ''), modulo: String(r[10]) === 'I' ? 'I' : 'F', natureza: String(r[11] || ''),
    previsao: r[12] === '' || r[12] == null ? fmtDate_(r[0]) : fmtDate_(r[12]),   // sem previsão = igual à ocorrência
    quitado: String(r[13] || '').trim(), quitadoEm: fmtDate_(r[14]), quitadoPor: String(r[15] || '').trim()
  }));
}

// O dono (coluna Usuario) vem SEMPRE da sessão, nunca do navegador.
function toRow_(o, email) {
  return [String(o.data || ''), o.descricao || '', Number(o.valor) || 0, o.tipoDespesa || '',
    o.parcelas === '' || o.parcelas == null ? '' : Number(o.parcelas), o.formaPagto || '', o.tipoReceita || '',
    o.id || Utilities.getUuid(), email,
    String(o.categoria || '').slice(0, 80), o.modulo === 'I' ? 'I' : 'F', String(o.natureza || '').slice(0, 80), String(o.previsao || o.data || ''),
    String(o.quitado || '').trim().slice(0, 5), String(o.quitadoEm || '').trim().slice(0, 40), String(o.quitadoPor || '').trim().slice(0, 60)];
}

/* ===================== CADASTROS PERSONALIZADOS (por usuário) ===================== */
function cfgSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CFG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CFG_SHEET);
    sh.getRange(1, 1, 1, CFG_HEADERS.length).setValues([CFG_HEADERS])
      .setFontWeight('bold').setBackground('#0f3d3e').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:D').setNumberFormat('@');
  }
  return sh;
}
function cfgRow_(sh, email, key) {
  if (sh.getLastRow() < 2) return -1;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (let i = 0; i < v.length; i++) if (normEmail_(v[i][0]) === email && String(v[i][1]) === key) return i + 2;
  return -1;
}
function cfgGet_(email) {
  const sh = cfgSheet_(), r = cfgRow_(sh, email, 'cadastros');
  if (r < 0) return null;
  try { return JSON.parse(String(sh.getRange(r, 3).getValue() || 'null')); } catch (e) { return null; }
}
function cfgSet_(email, cfg) {
  const sh = cfgSheet_(), r = cfgRow_(sh, email, 'cadastros');
  const row = [email, 'cadastros', JSON.stringify(cfg), Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm')];
  if (r < 0) { const n = sh.getLastRow() + 1; sh.getRange(n, 1, 1, 4).setNumberFormat('@').setValues([row]); }
  else sh.getRange(r, 1, 1, 4).setValues([row]);
}

/* ===================== PREFERÊNCIAS DO USUÁRIO (aba "Config", chave "prefs") =====================
   Cada usuário decide no aplicativo se quer a QUITAÇÃO AUTOMÁTICA das despesas em aberto na data do vencimento.
   Fica gravado na aba "Config" (uma linha por e-mail) e NÃO em UserProperties, porque propriedades de usuário
   não ficam disponíveis para gatilhos executados pela conta do dono da planilha. */
const PREFS_KEY = 'prefs';
function getPrefs_(email) {
  const sh = cfgSheet_(), r = cfgRow_(sh, email, PREFS_KEY);
  if (r < 0) return { autoQuit: false };
  try { const p = JSON.parse(String(sh.getRange(r, 3).getValue() || 'null')); return p && typeof p === 'object' ? { autoQuit: !!p.autoQuit } : { autoQuit: false }; }
  catch (e) { return { autoQuit: false }; }
}
function setPrefs_(email, prefs) {
  const sh = cfgSheet_(), r = cfgRow_(sh, email, PREFS_KEY);
  const row = [email, PREFS_KEY, JSON.stringify({ autoQuit: !!(prefs && prefs.autoQuit) }), Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm')];
  if (r < 0) { const n = sh.getLastRow() + 1; sh.getRange(n, 1, 1, 4).setNumberFormat('@').setValues([row]); }
  else sh.getRange(r, 1, 1, 4).setValues([row]);
}

/* ===================== QUITAÇÃO AUTOMÁTICA (rotina diária) =====================
   Marca como quitadas ('Sim') as despesas do Fluxo de caixa que estão EM ABERTO e cujo vencimento
   (Previsão; sem previsão vale a própria Ocorrência) chegou — hoje ou antes — pertencentes a usuários
   que optaram pela quitação automática. Idempotente: linhas já quitadas, receitas, investimentos
   (módulo I) e usuários não-optantes nunca são alterados. Usa o fuso horário da planilha/script. */
function hojeBR_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy'); }
function parseBR_(s) {   // aceita texto DD/MM/AAAA (as colunas de data são texto) ou Date
  if (s instanceof Date) return isNaN(s) ? null : s;
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(String(s || '').trim());
  if (!m) return null;
  const d = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  return isNaN(d) ? null : d;
}
function quitarVencidasAuto() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const hoje = parseBR_(hojeBR_());
    const sh = getSheet_();
    if (sh.getLastRow() < 2) return { ok: true, quitadas: 0 };
    // quem optou pela quitação automática (aba "Config", chave "prefs")
    const optantes = {};
    const ush = usersSheet_();
    if (ush.getLastRow() >= 2) ush.getRange(2, 1, ush.getLastRow() - 1, 1).getValues()
      .forEach(l => { const e = normEmail_(l[0]); if (e && getPrefs_(e).autoQuit) optantes[e] = true; });
    const last = sh.getLastRow(), rng = sh.getRange(2, 1, last - 1, NCOL), v = rng.getValues();
    let n = 0;
    for (let i = 0; i < v.length; i++) {
      const r = v[i];
      if (r[7] === '' || r[7] == null) continue;                       // linha sem ID = vazia
      if (!optantes[normEmail_(r[8])]) continue;                        // usuário não optou
      if (String(r[10]) === 'I') continue;                              // só Fluxo de caixa
      if (String(r[6] || '').trim() !== '' || String(r[11] || '').trim() === 'Receita') continue;   // só despesas
      if (String(r[13] || '').trim().toLowerCase() === 'sim') continue; // já quitada: não mexe
      const venc = parseBR_(r[12] !== '' && r[12] != null ? r[12] : r[0]);   // sem previsão = ocorrência
      if (!venc || venc > hoje) continue;                               // vence hoje ou já venceu
      r[13] = 'Sim'; r[14] = hojeBR_(); r[15] = 'Automático (vencimento)'; n++;
    }
    if (n) rng.setValues(v);
    Logger.log('quitarVencidasAuto: ' + n + ' despesa(s) quitada(s) automaticamente em ' + hojeBR_() + '.');
    return { ok: true, quitadas: n };
  } finally { lock.releaseLock(); }
}

/* ===================== GATILHO DIÁRIO =====================
   Execute UMA VEZ no editor do Apps Script (Selecionar função > instalarGatilhoQuitacao > Executar) e autorize
   as permissões. É idempotente: remove gatilhos antigos da mesma rotina antes de criar o novo, nunca duplica. */
function instalarGatilhoQuitacao() {
  removerGatilhosQuitacao_();
  ScriptApp.newTrigger('quitarVencidasAuto').timeBased().everyDays(1).atHour(6).create();
  Logger.log('Gatilho diário criado: quitarVencidasAuto rodará todo dia às 06h (fuso do script).');
}
function removerGatilhoQuitacao() {
  removerGatilhosQuitacao_();
  Logger.log('Gatilho da quitação automática removido. A rotina ainda pode ser executada manualmente no editor.');
}
function removerGatilhosQuitacao_() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'quitarVencidasAuto')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

/* ===== Uso dos cadastros em TODA a planilha (todos os usuários) =====
   Um item só pode ser removido quando nenhum lançamento, de qualquer usuário, está vinculado a ele.
   A comparação ignora maiúsculas, acentos e espaços nas pontas. Retorna { F:{nat,cls,cat,pay}, I:{...} } com contagens por nome normalizado. */
function normKey_(s) { return String(s == null ? '' : s).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''); }
function usageMap_() {
  const u = { F: { nat: {}, cls: {}, cat: {}, pay: {} }, I: { nat: {}, cls: {}, cat: {}, pay: {} } };
  const sh = getSheet_();
  if (sh.getLastRow() < 2) return u;
  const bump = (o, v) => { const k = normKey_(v); if (k) o[k] = (o[k] || 0) + 1; };
  sh.getRange(2, 1, sh.getLastRow() - 1, NCOL).getValues().forEach(r => {
    if (r[7] === '' || r[7] == null) return;                       // linha sem ID = vazia
    const t = u[String(r[10]) === 'I' ? 'I' : 'F'];
    bump(t.nat, String(r[11] || '') || (String(r[6] || '') ? 'Receita' : 'Despesa'));
    bump(t.cls, r[3] || r[6]);                                      // Tipo Despesa ou Tipo Receita
    bump(t.cat, r[9]);
    bump(t.pay, r[5]);
  });
  return u;
}

// Só encontra a linha se ela pertencer ao usuário logado.
function findRow_(sh, id, email) {
  if (sh.getLastRow() < 2) return -1;
  const vals = sh.getRange(2, 8, sh.getLastRow() - 1, 2).getValues();
  for (let i = 0; i < vals.length; i++)
    if (String(vals[i][0]) === String(id) && normEmail_(vals[i][1]) === email) return i + 2;
  return -1;
}

/* ===================== USUÁRIOS ===================== */
function props_() { return PropertiesService.getScriptProperties(); }
function cache_() { return CacheService.getScriptCache(); }
function sha_(s) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s)); }
function normEmail_(e) { return String(e || '').trim().toLowerCase(); }
function validEmail_(e) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e) && e.length <= 254; }

function hashPw_(pw, salt) {
  const saltB = Utilities.newBlob(salt).getBytes();
  let h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.newBlob(pw).getBytes().concat(saltB));
  for (let i = 0; i < HASH_ROUNDS; i++) h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h.concat(saltB));
  return Utilities.base64Encode(h);
}

function usersSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(USERS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(USERS_SHEET);
    sh.getRange(1, 1, 1, USER_HEADERS.length).setValues([USER_HEADERS])
      .setFontWeight('bold').setBackground('#0f3d3e').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:G').setNumberFormat('@');
  }
  return sh;
}

// Retorna { row, email, nome, hash, salt, epoch, ativo } ou null
function getUser_(email) {
  const sh = usersSheet_();
  if (sh.getLastRow() < 2) return null;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, USER_HEADERS.length).getValues();
  for (let i = 0; i < v.length; i++) if (normEmail_(v[i][0]) === email) {
    return { row: i + 2, email, nome: String(v[i][1] || ''), hash: String(v[i][2]), salt: String(v[i][3]),
      epoch: String(v[i][4] || '0'), ativo: String(v[i][6]).toUpperCase() !== 'NAO' && String(v[i][6]).toUpperCase() !== 'NÃO' };
  }
  return null;
}

// Cria o usuário ou troca a senha (trocar a senha invalida todas as sessões daquele usuário).
function setPassword_(email, pw, nome) {
  const sh = usersSheet_(), u = getUser_(email), salt = Utilities.getUuid(), hash = hashPw_(pw, salt);
  if (u) {
    sh.getRange(u.row, 3, 1, 3).setValues([[hash, salt, String(Number(u.epoch) + 1)]]);
    if (nome && !u.nome) sh.getRange(u.row, 2).setValue(nome);
  } else {
    sh.appendRow([email, nome || '', hash, salt, '1', Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'), 'SIM']);
  }
  return getUser_(email);
}
function pwOk_(pw) { return typeof pw === 'string' && pw.length >= MIN_PW && pw.length <= 128; }
function checkPw_(u, pw) { return !!u && hashPw_(String(pw || ''), u.salt) === u.hash; }

function allowedToRegister_(email) {
  const raw = props_().getProperty('ALLOWED_EMAILS') || '';
  const list = raw.split(/[,;\s]+/).map(normEmail_).filter(Boolean);
  return !list.length || list.indexOf(email) >= 0;
}

/* ===================== SESSÕES ===================== */
function newSession_(u) {
  const t = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  cache_().put('s:' + sha_(t), u.email + '|' + u.epoch, SESSION_TTL);
  return t;
}
// Retorna o e-mail do usuário da sessão, ou '' se inválida
function sessionUser_(t) {
  if (!t) return '';
  const v = cache_().get('s:' + sha_(String(t)));
  if (!v) return '';
  const p = v.split('|'), u = getUser_(p[0]);
  return u && u.ativo && u.epoch === p[1] ? u.email : '';
}

/* ===================== LIMITES (por e-mail) ===================== */
function failCount_(email) { return Number(cache_().get('fails:' + email) || 0); }
function addFail_(email) { const n = failCount_(email) + 1; cache_().put('fails:' + email, String(n), LOCK_SECS); return n; }
function lockedMsg_() { return 'Muitas tentativas incorretas. Aguarde 15 minutos ou use "Esqueci minha senha".'; }
function maskEmail_(e) { const p = String(e).split('@'); return p[0].slice(0, 1) + '***@' + (p[1] || ''); }
function randCode_() { return String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 1000000).padStart(6, '0'); }

function handleAuth_(action, body) {
  const c = cache_();
  const email = normEmail_(body.email);
  switch (action) {
    case 'auth_status':
      return json_({ ok: true, multiUser: true });

    case 'auth_login': {
      if (!validEmail_(email)) return err_('Informe um e-mail válido.');
      if (failCount_(email) >= MAX_FAILS) return err_(lockedMsg_());
      const u = getUser_(email);
      if (!u || !checkPw_(u, body.password)) {
        const n = addFail_(email);
        return err_(n >= MAX_FAILS ? lockedMsg_() : 'E-mail ou senha incorretos (' + n + '/' + MAX_FAILS + ').');
      }
      if (!u.ativo) return err_('Usuário desativado. Fale com o administrador.');
      c.remove('fails:' + email);
      return json_({ ok: true, session: newSession_(u), email: u.email, nome: u.nome });
    }

    // Usado para CRIAR CONTA e para RECUPERAR SENHA: o código vai para o próprio e-mail informado.
    case 'auth_code_request': {
      if (!validEmail_(email)) return err_('Informe um e-mail válido.');
      const exists = !!getUser_(email);
      if (!exists && !allowedToRegister_(email)) return err_('Este e-mail não está autorizado a criar conta. Fale com o administrador.');
      if (c.get('codeCool:' + email)) return err_('Aguarde 1 minuto para pedir um novo código.');
      const n = Number(c.get('codeCount:' + email) || 0);
      if (n >= 5) return err_('Limite de pedidos de código atingido. Tente novamente em 1 hora.');
      const code = randCode_(), salt = Utilities.getUuid();
      try {
        MailApp.sendEmail({
          to: email, name: 'FinançaPro',
          subject: 'FinançaPro – código de verificação: ' + code,
          body: 'Seu código de verificação é: ' + code + '\n\nEle vale por 15 minutos.\n' +
                (exists ? 'Se você não solicitou, ignore este e-mail: sua senha continua a mesma.'
                        : 'Use-o para concluir a criação da sua conta. Se não foi você, ignore este e-mail.')
        });
      } catch (e) {
        return err_('Não foi possível enviar o e-mail. No editor do Apps Script, execute a função autorizarEmail e publique uma nova versão da implantação.');
      }
      c.put('code:' + email, salt + ':' + sha_(salt + code), CODE_TTL);
      c.put('codeTries:' + email, '0', CODE_TTL);
      c.put('codeCool:' + email, '1', 60);
      c.put('codeCount:' + email, String(n + 1), 3600);
      return json_({ ok: true, email: maskEmail_(email), exists });
    }

    case 'auth_code_confirm': {
      if (!validEmail_(email)) return err_('Informe um e-mail válido.');
      const stored = c.get('code:' + email);
      if (!stored) return err_('Código expirado. Volte e peça um novo.');
      const tries = Number(c.get('codeTries:' + email) || 0) + 1;
      if (tries > 5) { c.remove('code:' + email); return err_('Muitas tentativas com código errado. Peça um novo código.'); }
      c.put('codeTries:' + email, String(tries), CODE_TTL);
      const parts = stored.split(':');
      if (sha_(parts[0] + String(body.code || '').trim()) !== parts[1]) return err_('Código incorreto.');
      if (!pwOk_(body.password)) return err_('A senha deve ter entre ' + MIN_PW + ' e 128 caracteres.');
      if (!getUser_(email) && !allowedToRegister_(email)) return err_('Este e-mail não está autorizado a criar conta.');
      const u = setPassword_(email, body.password, String(body.nome || '').trim().slice(0, 80));
      if (!u.ativo) return err_('Usuário desativado. Fale com o administrador.');
      c.remove('code:' + email); c.remove('fails:' + email);
      return json_({ ok: true, session: newSession_(u), email: u.email, nome: u.nome });
    }

    case 'auth_change': {
      const me = sessionUser_(body.session);
      if (!me) return err_('Sessão expirada. Saia e entre novamente.', 'AUTH_REQUIRED');
      if (failCount_(me) >= MAX_FAILS) return err_(lockedMsg_());
      if (!checkPw_(getUser_(me), body.oldPassword)) { addFail_(me); return err_('Senha atual incorreta.'); }
      if (!pwOk_(body.password)) return err_('A senha deve ter entre ' + MIN_PW + ' e 128 caracteres.');
      const u = setPassword_(me, body.password);
      c.remove('fails:' + me);
      return json_({ ok: true, session: newSession_(u), email: u.email, nome: u.nome });
    }

    case 'auth_logout':
      if (body.session) c.remove('s:' + sha_(String(body.session)));
      return json_({ ok: true });
  }
  return err_('Ação desconhecida');
}

/**
 * Execute UMA vez no editor, depois que o primeiro usuário criar a conta, para atribuir a ele
 * os lançamentos antigos (sem dono). Usa a propriedade ADMIN_EMAIL ou o e-mail do dono do script.
 */
function atribuirLancamentosAntigos() {
  const email = normEmail_(props_().getProperty('ADMIN_EMAIL') || Session.getEffectiveUser().getEmail());
  if (!validEmail_(email)) throw new Error('Defina a propriedade ADMIN_EMAIL.');
  const sh = getSheet_(), last = sh.getLastRow();
  if (last < 2) return;
  const rng = sh.getRange(2, 8, last - 1, 2), v = rng.getValues();
  let n = 0;
  v.forEach(r => { if (r[0] !== '' && !String(r[1]).trim()) { r[1] = email; n++; } });
  rng.setValues(v);
  Logger.log(n + ' lançamento(s) atribuídos a ' + email);
}

/**
 * Execute UMA vez no editor (selecione a função e clique em Executar) para conceder a
 * permissão de envio de e-mail, necessária à criação/recuperação de senha.
 */
function autorizarEmail() {
  Logger.log('Permissão concedida. E-mails restantes hoje: ' + MailApp.getRemainingDailyQuota());
}

/* ===================== ENDPOINTS ===================== */
// GET não devolve mais dados: serve só para testar a implantação (exige o token do proxy).
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!authorized_(p.token)) return err_('Não autorizado');
  return json_({ ok: true, status: 'online', multiUsuario: true });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return err_('JSON inválido'); }
  if (!authorized_(body.token)) return err_('Não autorizado');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const action = String(body.action || '');
    if (action.indexOf('auth_') === 0) return handleAuth_(action, body);

    // Tudo abaixo exige sessão válida (login com senha)
    const me = sessionUser_(body.session);
    if (!me) return err_('Sessão expirada. Faça login novamente.', 'AUTH_REQUIRED');

    const sh = getSheet_();
    switch (action) {
      case 'list':
        return json_({ ok: true, data: list_(me) });
      case 'cfg_get':
        return json_({ ok: true, cfg: cfgGet_(me) });
      case 'cfg_set': {
        if (!body.cfg || typeof body.cfg !== 'object') return err_('Cadastros inválidos');
        if (JSON.stringify(body.cfg).length > CFG_MAX) return err_('Cadastros grandes demais. Remova itens que não usa.');
        // Remoções: o servidor confere de novo (planilha inteira) e recusa se houver lançamento vinculado.
        if (Array.isArray(body.removed) && body.removed.length) {
          const u = usageMap_(), blocked = [];
          body.removed.forEach(x => {
            const m = x && x.m === 'I' ? 'I' : 'F', k = x && x.k, map = u[m] && Object.prototype.hasOwnProperty.call(u[m], k) ? u[m][k] : null;
            const n = map ? (map[normKey_(x.n)] || 0) : 0;
            if (n > 0) blocked.push(String(x.n).slice(0, 60) + ' (' + n + ')');
          });
          if (blocked.length) return err_('Há lançamentos vinculados a: ' + blocked.join(', ') + '. Nada foi removido.', 'IN_USE');
        }
        cfgSet_(me, body.cfg);
        return json_({ ok: true });
      }
      case 'cfg_usage':
        return json_({ ok: true, usage: usageMap_() });
      case 'prefs_get':
        return json_({ ok: true, prefs: getPrefs_(me) });
      case 'prefs_set': {
        if (!body.prefs || typeof body.prefs !== 'object') return err_('Preferências inválidas');
        setPrefs_(me, body.prefs);
        return json_({ ok: true, prefs: getPrefs_(me) });
      }
      case 'create': {
        const rows = (body.rows || []).map(o => toRow_(o, me));
        if (!rows.length) return err_('Nada a inserir');
        const start = sh.getLastRow() + 1;
        sh.getRange(start, 1, rows.length, NCOL).setNumberFormat('@').setValues(rows);
        sh.getRange(start, 3, rows.length, 1).setNumberFormat('#,##0.00');
        sh.getRange(start, 5, rows.length, 1).setNumberFormat('0');
        return json_({ ok: true, inserted: rows.length });
      }
      case 'update': {
        const r = findRow_(sh, body.row && body.row.id, me);
        if (r < 0) return err_('Registro não encontrado');
        sh.getRange(r, PREV_COL).setNumberFormat('@');
        sh.getRange(r, 1, 1, NCOL).setValues([toRow_(body.row, me)]);
        return json_({ ok: true });
      }
      case 'delete': {
        const ids = [].concat(body.ids || body.id || []);
        let n = 0;
        ids.forEach(id => { const r = findRow_(sh, id, me); if (r > 0) { sh.deleteRow(r); n++; } });
        return json_({ ok: true, deleted: n });
      }
      default:
        return err_('Ação desconhecida');
    }
  } finally {
    lock.releaseLock();
  }
}
