/**
 * Painel de aplicativos (Google Apps Script)
 *
 * Mostra o painel e guarda os dados numa planilha do seu Google Drive.
 * Só o dono da conta entra: o acesso pede um código de 6 dígitos enviado
 * para o seu e-mail. Não há senha nem chave guardada neste código.
 *
 * Publicar: Implantar > Nova implantação > App da Web
 *   Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 * (o login por código protege os dados; o link sozinho não mostra nada).
 */

var CAMPOS = ['nome', 'link', 'script', 'cliente', 'uso', 'status', 'entrega', 'valor', 'cobranca', 'tec', 'acesso', 'notas'];
var STATUS = ['Ativo', 'Em desenvolvimento', 'Pausado', 'Encerrado', 'A confirmar'];
var USO = ['Sim', 'Não', '?'];
var COBRANCA = ['Mensal', 'Única'];
var ABA = 'apps';
var DIAS_SESSAO = 30;

function doGet(e) {
  var t = String((e && e.parameter && e.parameter.t) || '');
  var tpl = HtmlService.createTemplateFromFile('Index');
  tpl.tokenInicial = /^[0-9a-f-]{72}$/.test(t) ? t : '';
  return tpl.evaluate()
    .setTitle('Painel de aplicativos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- Planilha ---------- */

function planilha_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('PLANILHA_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { /* apagada: cria outra */ }
  }
  var ss = SpreadsheetApp.create('Painel de aplicativos - dados');
  var sh = ss.getSheets()[0];
  sh.setName(ABA);
  sh.getRange(1, 1, 1, CAMPOS.length + 1).setValues([['id'].concat(CAMPOS)]).setFontWeight('bold');
  sh.getRange(1, 1, sh.getMaxRows(), CAMPOS.length + 1).setNumberFormat('@');
  sh.setFrozenRows(1);
  props.setProperty('PLANILHA_ID', ss.getId());
  if (typeof DADOS_INICIAIS !== 'undefined') {
    var linhas = DADOS_INICIAIS.map(function (a) { return linha_(a.id, limpar_(a)); });
    if (linhas.length) sh.getRange(2, 1, linhas.length, CAMPOS.length + 1).setValues(linhas);
  }
  return ss;
}

function aba_() { return planilha_().getSheetByName(ABA); }

function linha_(id, d) {
  return [id].concat(CAMPOS.map(function (k) { return d[k]; }));
}

function texto_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v == null ? '' : String(v);
}

function lerTudo_() {
  var sh = aba_();
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, CAMPOS.length + 1).getValues()
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) {
      var a = { id: String(r[0]) };
      CAMPOS.forEach(function (k, i) { a[k] = k === 'valor' ? Number(r[i + 1]) || 0 : texto_(r[i + 1]); });
      return a;
    });
}

/* Valida e limpa no servidor tudo o que chega da tela. */
function limpar_(a) {
  a = a || {};
  var d = {};
  function t(k, max) { d[k] = String(a[k] == null ? '' : a[k]).trim().slice(0, max); }
  t('nome', 120); t('link', 2000); t('script', 2000); t('cliente', 120);
  t('tec', 120); t('notas', 1000);
  d.uso = USO.indexOf(a.uso) >= 0 ? a.uso : '?';
  d.status = STATUS.indexOf(a.status) >= 0 ? a.status : 'A confirmar';
  d.cobranca = COBRANCA.indexOf(a.cobranca) >= 0 ? a.cobranca : 'Mensal';
  ['entrega', 'acesso'].forEach(function (k) {
    var v = String(a[k] || '');
    d[k] = /^\d{4}-\d{2}-\d{2}$/.test(v) ? v : '';
  });
  var valor = Number(a.valor);
  d.valor = isFinite(valor) && valor >= 0 ? Math.round(valor * 100) / 100 : 0;
  ['link', 'script'].forEach(function (k) { if (d[k] && !/^https:\/\//.test(d[k])) d[k] = ''; });
  if (!d.nome) throw new Error('Informe o nome do app.');
  // Evita que a planilha trate o texto como fórmula.
  ['nome', 'cliente', 'tec', 'notas'].forEach(function (k) { if (/^[=+\-@]/.test(d[k])) d[k] = "'" + d[k]; });
  return d;
}

/* ---------- Login por código no e-mail ---------- */

function hash_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s));
}

// Contadores e códigos ficam nas Propriedades do script (mais confiável que o cache).
function ler_(k) { return JSON.parse(PropertiesService.getScriptProperties().getProperty(k) || 'null'); }
function gravar_(k, v) { PropertiesService.getScriptProperties().setProperty(k, JSON.stringify(v)); }
function apagar_(k) { PropertiesService.getScriptProperties().deleteProperty(k); }

/* Soma 1 no contador e diz se passou do limite na janela de tempo. */
function contar_(chave, max, segundos) {
  var agora = Date.now();
  var c = ler_(chave);
  if (!c || c.ate < agora) c = { n: 0, ate: agora + segundos * 1000 };
  c.n++;
  gravar_(chave, c);
  return c.n > max;
}

function bloqueado_(chave, max) {
  var c = ler_(chave);
  return !!(c && c.ate > Date.now() && c.n >= max);
}

function pedirCodigo() {
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (contar_('PEDIDOS', 5, 600)) throw new Error('Muitos pedidos de código. Espere 10 minutos.');
    var codigo = String(Math.floor(100000 + Math.random() * 900000));
    var agora = Date.now();
    // Guarda os 3 últimos códigos, cada um vale 10 minutos: se chegarem dois e-mails, qualquer um serve.
    var lista = (ler_('CODIGOS') || []).filter(function (x) { return x.ate > agora; });
    lista.unshift({ h: hash_(codigo), ate: agora + 600000 });
    gravar_('CODIGOS', lista.slice(0, 3));
    apagar_('ERROS');
    var email = Session.getEffectiveUser().getEmail();
    MailApp.sendEmail(email, 'Código do Painel de aplicativos: ' + codigo,
      'Seu código de acesso ao Painel de aplicativos é ' + codigo + '.\n\nEle vale por 10 minutos. Se não foi você, ignore este e-mail.');
    var p = email.split('@');
    return p[0].slice(0, 2) + '•••@' + p[1];
  } finally { lock.releaseLock(); }
}

function entrar(codigo) {
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (bloqueado_('ERROS', 5)) throw new Error('Muitas tentativas erradas. Espere 10 minutos e peça um código novo.');
    var agora = Date.now();
    var lista = (ler_('CODIGOS') || []).filter(function (x) { return x.ate > agora; });
    var digitado = String(codigo == null ? '' : codigo).replace(/\D/g, '');
    if (!lista.length) {
      console.log('entrar: nenhum código válido guardado');
      throw new Error('Este código já venceu. Toque em "Enviar outro código".');
    }
    var h = hash_(digitado);
    if (!lista.some(function (x) { return x.h === h; })) {
      contar_('ERROS', 5, 600);
      console.log('entrar: código não confere (' + digitado.length + ' dígitos, ' + lista.length + ' códigos válidos)');
      throw new Error('Código não confere. Use o número do e-mail mais recente.');
    }
    // O código continua valendo até vencer: se a tela mandar duas vezes, a segunda também entra.
    apagar_('ERROS');
    var token = Utilities.getUuid() + Utilities.getUuid();
    var props = PropertiesService.getScriptProperties();
    var sessoes = JSON.parse(props.getProperty('SESSOES') || '{}');
    var agora = Date.now();
    Object.keys(sessoes).forEach(function (k) { if (sessoes[k] < agora) delete sessoes[k]; });
    sessoes[hash_(token)] = agora + DIAS_SESSAO * 864e5;
    // Guarda no máximo 10 aparelhos conectados.
    var ks = Object.keys(sessoes).sort(function (a, b) { return sessoes[b] - sessoes[a]; });
    ks.slice(10).forEach(function (k) { delete sessoes[k]; });
    props.setProperty('SESSOES', JSON.stringify(sessoes));
    return token;
  } finally { lock.releaseLock(); }
}

function sair(token) {
  var props = PropertiesService.getScriptProperties();
  var sessoes = JSON.parse(props.getProperty('SESSOES') || '{}');
  delete sessoes[hash_(String(token || ''))];
  props.setProperty('SESSOES', JSON.stringify(sessoes));
}

/** Rode esta função no editor para desconectar todos os aparelhos. */
function sairDeTodos() {
  PropertiesService.getScriptProperties().deleteProperty('SESSOES');
}

function exigirLogin_(token) {
  var sessoes = JSON.parse(PropertiesService.getScriptProperties().getProperty('SESSOES') || '{}');
  var ate = sessoes[hash_(String(token || ''))];
  if (!ate || ate < Date.now()) throw new Error('LOGIN');
}

/* ---------- Funções usadas pela tela ---------- */

function listar(token) {
  exigirLogin_(token);
  return lerTudo_();
}

function salvar(token, id, dados) {
  exigirLogin_(token);
  var d = limpar_(dados);
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var sh = aba_();
    id = /^[\w-]{1,60}$/.test(String(id || '')) ? String(id) : 'a' + Date.now().toString(36);
    var ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    var i = ids.indexOf(id);
    var linha = linha_(id, d);
    if (i >= 0) sh.getRange(i + 2, 1, 1, linha.length).setValues([linha]);
    else sh.appendRow(linha);
  } finally { lock.releaseLock(); }
  return lerTudo_();
}

function excluir(token, id) {
  exigirLogin_(token);
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var sh = aba_();
    var n = sh.getLastRow() - 1;
    if (n > 0) {
      var ids = sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); });
      var i = ids.indexOf(String(id));
      if (i >= 0) sh.deleteRow(i + 2);
    }
  } finally { lock.releaseLock(); }
  return lerTudo_();
}

/** Rode uma vez no editor para autorizar e criar a planilha. */
function configurar() {
  var ss = planilha_();
  Logger.log('Planilha pronta: ' + ss.getUrl());
  Logger.log('E-mail que recebe o código: ' + Session.getEffectiveUser().getEmail());
}
