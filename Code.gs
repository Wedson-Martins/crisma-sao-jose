/**
 * Inscrição de Crisma — Paróquia São José (Mauá/SP)
 * Google Apps Script: recebe a inscrição da página, grava na planilha,
 * gera a ficha em PDF, salva no Drive (uma pasta por comunidade) e avisa por e-mail.
 *
 * Arquivos deste projeto no Apps Script:
 *   Code.gs  -> este arquivo
 *   Ficha.gs -> cole aqui o conteúdo de ficha.js
 */

var CONFIG = {
  // Quem recebe o aviso de cada inscrição nova (vários: separados por vírgula).
  // Deixe vazio nos testes. Depois coloque o e-mail de quem cuida das inscrições.
  EMAIL_SECRETARIA: '',
  // Endereço do site no GitHub Pages (usado para buscar os logos da ficha).
  SITE_URL: 'https://wedson-martins.github.io/crisma-sao-jose',
  NOME_PASTA: 'Inscrições Crisma — Paróquia São José',
  NOME_PLANILHA: 'Inscrições Crisma — Paróquia São José'
};

// Campos aceitos (qualquer outra coisa enviada é ignorada).
var CAMPOS = [
  ['protocolo', 'Protocolo'], ['enviado_em', 'Enviado em'], ['comunidade', 'Comunidade'],
  ['nome', 'Nome'], ['sexo', 'Sexo'], ['nascimento', 'Nascimento'],
  ['naturalidade', 'Naturalidade'], ['naturalidade_uf', 'UF nat.'],
  ['telefone', 'Telefone'],
  ['cep', 'CEP'], ['endereco', 'Endereço'], ['numero', 'Nº'], ['bairro', 'Bairro'], ['cidade', 'Cidade'], ['uf', 'UF'],
  ['batizado', 'Batizado'], ['batismo_diocese', 'Batismo - diocese'], ['batismo_paroquia', 'Batismo - paróquia'],
  ['comunhao', '1ª Comunhão'], ['comunhao_diocese', 'Comunhão - diocese'], ['comunhao_paroquia', 'Comunhão - paróquia'],
  ['pai_nome', 'Pai'], ['pai_estado_civil', 'Pai - estado civil'], ['pai_naturalidade', 'Pai - naturalidade'], ['pai_uf', 'Pai - UF'], ['pai_crismado', 'Pai crismado'],
  ['mae_nome', 'Mãe'], ['mae_estado_civil', 'Mãe - estado civil'], ['mae_naturalidade', 'Mãe - naturalidade'], ['mae_uf', 'Mãe - UF'], ['mae_crismado', 'Mãe crismada'],
  ['consentimento', 'Autorizou uso dos dados']
];

/** Rode UMA vez pelo editor: cria a pasta e a planilha no seu Drive. */
function setup() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PASTA_ID')) {
    props.setProperty('PASTA_ID', DriveApp.createFolder(CONFIG.NOME_PASTA).getId());
  }
  if (!props.getProperty('PLANILHA_ID')) {
    var ss = SpreadsheetApp.create(CONFIG.NOME_PLANILHA);
    var sh = ss.getSheets()[0];
    sh.setName('Inscrições');
    sh.appendRow(CAMPOS.map(function (c) { return c[1]; }).concat(['Ficha (PDF)']));
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, CAMPOS.length + 1).setFontWeight('bold').setBackground('#f3e3c3');
    DriveApp.getFileById(ss.getId()).moveTo(DriveApp.getFolderById(props.getProperty('PASTA_ID')));
    props.setProperty('PLANILHA_ID', ss.getId());
  }
  abaComunidades();
  Logger.log('Pasta: ' + DriveApp.getFolderById(props.getProperty('PASTA_ID')).getUrl());
  Logger.log('Planilha: ' + SpreadsheetApp.openById(props.getProperty('PLANILHA_ID')).getUrl());
}

/**
 * Lista de comunidades: fica na aba "Comunidades" da planilha, uma por linha.
 * Para incluir uma comunidade nova, é só escrever o nome numa linha nova dessa aba.
 */
function abaComunidades() {
  var ss = SpreadsheetApp.openById(prop('PLANILHA_ID'));
  var sh = ss.getSheetByName('Comunidades');
  if (!sh) {
    sh = ss.insertSheet('Comunidades');
    sh.appendRow(['Comunidades (uma por linha; o site lê esta lista)']);
    sh.appendRow(['Matriz São José']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1).setFontWeight('bold').setBackground('#f3e3c3');
    sh.setColumnWidth(1, 380);
  }
  return sh;
}

function listaComunidades() {
  var sh = abaComunidades(), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 1).getValues()
    .map(function (l) { return String(l[0]).trim(); })
    .filter(function (v) { return v; });
}

/** O site chama isto para saber quais comunidades mostrar. */
function doGet() {
  return json({ ok: true, comunidades: listaComunidades() });
}

/** Recebe a inscrição enviada pela página. */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var bruto = JSON.parse(e.postData.contents);
    var d = {};
    CAMPOS.forEach(function (c) { d[c[0]] = String(bruto[c[0]] == null ? '' : bruto[c[0]]).slice(0, 300).trim(); });
    if (!d.nome || !d.telefone || d.consentimento !== 'sim') throw new Error('Campos obrigatórios ausentes');
    if (!d.protocolo) d.protocolo = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyyMMdd-HHmmss');
    d.enviado_em = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm');

    var pdf = gerarPdf(d);
    var arquivo = pastaDaComunidade(d.comunidade).createFile(pdf);

    var sh = SpreadsheetApp.openById(prop('PLANILHA_ID')).getSheetByName('Inscrições');
    sh.appendRow(CAMPOS.map(function (c) { return seguro(d[c[0]]); }).concat([arquivo.getUrl()]));

    enviarEmails(d, pdf);
    return json({ ok: true, protocolo: d.protocolo });
  } catch (err) {
    console.error(err);
    return json({ ok: false, erro: 'Não foi possível registrar a inscrição.' });
  } finally {
    lock.releaseLock();
  }
}

function gerarPdf(d) {
  var html = '<html><head><meta charset="utf-8"></head><body>' + renderFicha(d, logos()) + '</body></html>';
  var nomeArq = 'Crisma - ' + d.nome.replace(/[\\/:*?"<>|]/g, '') + ' - ' + d.protocolo + '.pdf';
  return Utilities.newBlob(html, 'text/html', 'ficha.html').getAs('application/pdf').setName(nomeArq);
}

function pastaDaComunidade(nome) {
  var raiz = DriveApp.getFolderById(prop('PASTA_ID'));
  nome = (nome || 'Sem comunidade').replace(/[\\/]/g, '-');
  var it = raiz.getFoldersByName(nome);
  return it.hasNext() ? it.next() : raiz.createFolder(nome);
}

function enviarEmails(d, pdf) {
  var assunto = 'Inscrição de Crisma — ' + d.nome + ' (' + (d.comunidade || 'sem comunidade') + ')';
  if (CONFIG.EMAIL_SECRETARIA) {
    MailApp.sendEmail({
      to: CONFIG.EMAIL_SECRETARIA,
      subject: assunto,
      body: 'Nova inscrição recebida.\n\nNome: ' + d.nome + '\nComunidade: ' + d.comunidade +
            '\nTelefone: ' + d.telefone + '\nProtocolo: ' + d.protocolo + '\n\nA ficha está em anexo.',
      attachments: [pdf]
    });
  }
}

/** Busca os logos do site e guarda em cache (vão embutidos no PDF). */
function logos() {
  var cache = CacheService.getScriptCache();
  var out = {};
  ['paroquia', 'diocese'].forEach(function (n) {
    var v = cache.get('logo_' + n);
    if (!v) {
      try {
        var b = UrlFetchApp.fetch(CONFIG.SITE_URL + '/img/' + n + '.jpg').getBlob();
        v = 'data:image/jpeg;base64,' + Utilities.base64Encode(b.getBytes());
        cache.put('logo_' + n, v, 21600);
      } catch (e) { v = ''; }
    }
    out[n] = v;
  });
  return out;
}

/** Evita que um texto digitado vire fórmula na planilha. */
function seguro(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }
function prop(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** Teste pelo editor: gera uma ficha de exemplo na pasta do Drive. */
function testar() {
  var d = { protocolo: 'TESTE', nome: 'Maria de Teste', telefone: '(11) 90000-0000', comunidade: 'Matriz São José',
            nascimento: '2011-03-19', sexo: 'F', batizado: 'sim', batismo_diocese: 'Santo André', batismo_paroquia: 'São José',
            consentimento: 'sim' };
  var r = doPost({ postData: { contents: JSON.stringify(d) } });
  Logger.log(r.getContent());
}
