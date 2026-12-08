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


/* ======================= FICHA ======================= */

/*
 * Ficha de Inscrição de Crisma — Paróquia São José (Mauá/SP)
 * Gera o HTML da ficha (A4, 2 páginas). Usado pelo Google Apps Script para gerar o PDF.
 * JavaScript simples (ES5) e layout em tabelas, porque o conversor de PDF do Google é limitado.
 * Cores de fundo vão também como atributo bgcolor: o conversor ignora background em CSS.
 */

var PAROQUIA = {
  diocese: 'DIOCESE DE SANTO ANDRÉ',
  nome: 'PARÓQUIA SÃO JOSÉ',
  cnpj: '57.591.349/0089-02',
  rodape1: 'RUA LAZAR SEGALL, 333 - VILA ASSIS BRASIL - MAUÁ - SP - CEP 09370-700',
  rodape2: 'Fone: (11) 4513-4564 | E-mail: saojose.ma@diocesesa.org.br'
};

var FICHA_COR = { secao: '#e9dfcc', paroquia: '#eeeeee' };

function fichaEsc(v) {
  return String(v == null ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function fichaData(iso) {
  if (!iso) return '';
  var p = String(iso).split('-');
  return p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : String(iso);
}

function fichaIdade(iso) {
  var p = String(iso || '').split('-');
  if (p.length !== 3) return '';
  var h = new Date(), a = h.getFullYear() - (+p[0]);
  if (h.getMonth() + 1 < +p[1] || (h.getMonth() + 1 === +p[1] && h.getDate() < +p[2])) a--;
  return a >= 0 && a < 120 ? a + ' anos' : '';
}

function fichaSimNao(v) {
  return v === 'sim' ? 'SIM' : v === 'nao' ? 'NÃO' : '';
}

function fichaSexo(v) {
  return v === 'M' ? 'Masculino' : v === 'F' ? 'Feminino' : '';
}

/* Uma caixa: rótulo pequeno em cima, resposta embaixo. */
function fichaCx(rotulo, valor, largura) {
  return '<td class="cx" style="width:' + largura + '%">' +
         '<div class="l">' + rotulo + '</div>' +
         '<div class="v">' + (valor ? fichaEsc(valor) : '&nbsp;') + '</div></td>';
}

function fichaLinha(caixas) {
  return '<table class="g"><tr>' + caixas.join('') + '</tr></table>';
}

function fichaSecao(num, titulo, cor, nota) {
  return '<table class="sec"><tr><td bgcolor="' + cor + '" style="background:' + cor + '">' +
         (num ? '<span class="n">' + num + '</span>' : '') + titulo + '</td>' +
         (nota ? '<td bgcolor="' + cor + '" class="nota" style="background:' + cor + '">' + nota + '</td>' : '') +
         '</tr></table>';
}

function fichaCabecalho(logos) {
  return '' +
    '<table class="cab"><tr>' +
      '<td style="width:26mm">' + (logos.paroquia ? '<img src="' + logos.paroquia + '" style="width:22mm;height:22mm">' : '') + '</td>' +
      '<td><div class="dio">' + PAROQUIA.diocese + '</div>' +
          '<div class="par">' + PAROQUIA.nome + '</div>' +
          '<div class="cnpj">CNPJ: ' + PAROQUIA.cnpj + '</div></td>' +
      '<td style="width:26mm;text-align:right">' + (logos.diocese ? '<img src="' + logos.diocese + '" style="width:21mm;height:21mm">' : '') + '</td>' +
    '</tr></table>';
}

function renderFicha(d, logos) {
  d = d || {};
  logos = logos || {};
  var css = '' +
    '@page{size:A4;margin:9mm 12mm}' +
    '.ficha{font-family:Arial,Helvetica,sans-serif;color:#111;width:182mm;margin:0 auto}' +
    '.ficha table{width:100%;border-collapse:collapse}' +
    '.ficha .cab td{padding:0;vertical-align:middle}' +
    '.ficha .dio{font-size:12pt}' +
    '.ficha .par{font-size:14pt;font-weight:bold;margin-top:1.5mm}' +
    '.ficha .cnpj{font-size:8.5pt}' +
    '.ficha .tit td{vertical-align:bottom;padding:3mm 0 1.5mm;border-bottom:1.5px solid #000}' +
    '.ficha .tit h1{font-size:16pt;margin:0}' +
    '.ficha .tit .info{text-align:right;font-size:8pt;color:#555;line-height:1.35}' +
    '.ficha .tit .info b{color:#111;font-size:10.5pt}' +
    '.ficha .sec{margin-top:3.5mm}' +
    '.ficha .sec td{font-size:9.5pt;font-weight:bold;letter-spacing:.06em;text-transform:uppercase;padding:1.3mm 2mm;border-top:0.6px solid #9a8b72;border-bottom:0.6px solid #9a8b72}' +
    '.ficha .sec td:first-child{border-left:0.6px solid #9a8b72}' +
    '.ficha .sec td:last-child{border-right:0.6px solid #9a8b72}' +
    '.ficha .sec .n{display:inline-block;width:4.5mm}' +
    '.ficha .sec td.nota{text-align:right;text-transform:none;letter-spacing:0;font-style:italic;color:#c62828;font-size:8.5pt}' +
    '.ficha .g td.cx{border:0.6px solid #9a9a9a;border-top:0;padding:0.9mm 2mm 1.1mm;vertical-align:top}' +
    '.ficha .l{font-size:6.8pt;color:#666;text-transform:uppercase;letter-spacing:.04em}' +
    '.ficha .v{font-size:10.5pt;font-weight:bold;color:#0d2a6b;min-height:4.6mm;margin-top:0.4mm}' +
    '.ficha .tb td,.ficha .tb th{border:0.6px solid #9a9a9a;border-top:0;padding:1.3mm 2mm;text-align:left;vertical-align:middle}' +
    '.ficha .tb th{font-size:6.8pt;color:#666;text-transform:uppercase;letter-spacing:.04em;font-weight:normal}' +
    '.ficha .tb td.r{font-size:8.5pt;color:#333;font-weight:bold}' +
    '.ficha .tb td.v2{font-size:10.5pt;font-weight:bold;color:#0d2a6b}' +
    '.ficha .assin{margin-top:10mm;text-align:right}' +
    '.ficha .assin div{display:inline-block;width:80mm;border-top:0.8px solid #000;text-align:center;font-size:8pt;color:#333;padding-top:1mm}' +
    '.ficha .rod{margin-top:5mm;border-top:0.6px solid #000;text-align:center;font-size:8pt;color:#333;padding-top:1.2mm;line-height:1.4}' +
    '.ficha .pg2{page-break-before:always;break-before:page}' +
    '.ficha .pg2 h2{font-size:18pt;margin:18mm 0 8mm}' +
    '.ficha .pg2 p{font-size:12.5pt;margin:2.5mm 0}';

  var h = '<style>' + css + '</style><div class="ficha">';

  // ---------- Cabeçalho ----------
  h += fichaCabecalho(logos);
  h += '<table class="tit"><tr><td><h1>Inscrição de Crisma</h1></td><td class="info">' +
       (d.comunidade ? 'Comunidade: <b>' + fichaEsc(d.comunidade) + '</b><br>' : '') +
       (d.protocolo ? 'Inscrição online nº ' + fichaEsc(d.protocolo) : '') +
       (d.enviado_em ? ' · ' + fichaEsc(d.enviado_em) : '') +
       '</td></tr></table>';

  // ---------- 1. Crismando ----------
  h += fichaSecao('1', 'Crismando', FICHA_COR.secao);
  h += fichaLinha([fichaCx('Nome completo', d.nome, 78), fichaCx('Sexo', fichaSexo(d.sexo), 22)]);
  h += fichaLinha([fichaCx('Data de nascimento', fichaData(d.nascimento), 24), fichaCx('Idade', fichaIdade(d.nascimento), 14),
                   fichaCx('Naturalidade', d.naturalidade, 48), fichaCx('UF', d.naturalidade_uf, 14)]);
  h += fichaLinha([fichaCx('Telefone / WhatsApp', d.telefone, 100)]);
  h += fichaLinha([fichaCx('Endereço', d.endereco, 70), fichaCx('Nº', d.numero, 12), fichaCx('CEP', d.cep, 18)]);
  h += fichaLinha([fichaCx('Bairro', d.bairro, 48), fichaCx('Cidade', d.cidade, 38), fichaCx('UF', d.uf, 14)]);

  // ---------- 2. Sacramentos ----------
  h += fichaSecao('2', 'Sacramentos', FICHA_COR.secao);
  h += '<table class="tb"><tr><th style="width:22%">&nbsp;</th><th style="width:14%">Recebeu?</th><th style="width:32%">Diocese</th><th style="width:32%">Paróquia</th></tr>' +
       '<tr><td class="r">Batismo</td><td class="v2">' + fichaSimNao(d.batizado) + '&nbsp;</td><td class="v2">' + fichaEsc(d.batismo_diocese) + '&nbsp;</td><td class="v2">' + fichaEsc(d.batismo_paroquia) + '&nbsp;</td></tr>' +
       '<tr><td class="r">1ª Eucaristia</td><td class="v2">' + fichaSimNao(d.comunhao) + '&nbsp;</td><td class="v2">' + fichaEsc(d.comunhao_diocese) + '&nbsp;</td><td class="v2">' + fichaEsc(d.comunhao_paroquia) + '&nbsp;</td></tr></table>';

  // ---------- 3. Pais ----------
  h += fichaSecao('3', 'Pais', FICHA_COR.secao);
  var nat = function (n, uf) { return [n, uf].filter(function (x) { return x; }).join(' / '); };
  var linhaPais = function (rot, a, b) {
    return '<tr><td class="r">' + rot + '</td><td class="v2">' + fichaEsc(a) + '&nbsp;</td><td class="v2">' + fichaEsc(b) + '&nbsp;</td></tr>';
  };
  h += '<table class="tb"><tr><th style="width:22%">&nbsp;</th><th style="width:39%">Pai</th><th style="width:39%">Mãe</th></tr>' +
       linhaPais('Nome', d.pai_nome, d.mae_nome) +
       linhaPais('Estado civil', d.pai_estado_civil, d.mae_estado_civil) +
       linhaPais('Naturalidade / UF', nat(d.pai_naturalidade, d.pai_uf), nat(d.mae_naturalidade, d.mae_uf)) +
       linhaPais('É crismado(a)?', fichaSimNao(d.pai_crismado), fichaSimNao(d.mae_crismado)) +
       '</table>';

  // ---------- Uso da paróquia ----------
  h += fichaSecao('', 'Uso da paróquia', FICHA_COR.paroquia, 'Preenchimento exclusivo da paróquia / comunidades');
  h += fichaLinha([fichaCx('Padrinho / Madrinha', '', 100)]);
  h += fichaLinha([fichaCx('Celebrante', '', 50), fichaCx('Local', '', 30), fichaCx('Data', '', 20)]);
  h += fichaLinha([fichaCx('Livro', '', 34), fichaCx('Folha', '', 33), fichaCx('Número', '', 33)]);
  h += fichaLinha([fichaCx('Início da preparação', '', 25), fichaCx('Fim da preparação', '', 25), fichaCx('Catequista', '', 50)]);

  h += '<div class="assin"><div>Assinatura do responsável</div></div>';
  h += '<div class="rod">' + PAROQUIA.rodape1 + '<br>' + PAROQUIA.rodape2 + '</div>';

  // ---------- Página 2 ----------
  h += '<div class="pg2">' + fichaCabecalho(logos) +
       '<h2>Juntar cópias das documentações abaixo:</h2>' +
       '<p>(&nbsp;&nbsp;&nbsp;) RG do Responsável</p>' +
       '<p>(&nbsp;&nbsp;&nbsp;) RG ou Certidão de Nascimento do catequizando</p>' +
       '<p>(&nbsp;&nbsp;&nbsp;) Certidão de Batismo</p>' +
       '<p>(&nbsp;&nbsp;&nbsp;) Certificado da 1ª Eucaristia</p>' +
       '<p>(&nbsp;&nbsp;&nbsp;) Comprovante de Endereço</p>' +
       '<p style="margin-top:6mm">Observação: a idade para o Crisma é de 14 a 17 anos.</p>' +
       '</div>';

  h += '</div>';
  return h;
}

