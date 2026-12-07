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
 * Gera o HTML da ficha no mesmo layout do papel.
 * Usado pela página (para imprimir) e pelo Google Apps Script (para gerar o PDF).
 * Mantido em JavaScript simples (ES5) e com tabelas para funcionar nos dois lugares.
 */

var PAROQUIA = {
  diocese: 'DIOCESE DE SANTO ANDRÉ',
  nome: 'PARÓQUIA SÃO JOSÉ',
  cnpj: '57.591.349/0089-02',
  rodape1: 'RUA LAZAR SEGALL, 333 - VILA ASSIS BRASIL - MAUÁ - SP - CEP 09370-700',
  rodape2: 'Fone: (11) 4513-4564 | E-mail: saojose.ma@diocesesa.org.br'
};

function fichaEsc(v) {
  return String(v == null ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function fichaData(iso) {
  if (!iso) return '&nbsp;&nbsp;&nbsp;&nbsp;/&nbsp;&nbsp;&nbsp;&nbsp;/';
  var p = String(iso).split('-');
  return p.length === 3 ? fichaEsc(p[2] + '/' + p[1] + '/' + p[0]) : fichaEsc(iso);
}

function fichaMarca(valor, opcao) {
  return '(' + (valor === opcao ? '<b>X</b>' : '&nbsp;&nbsp;') + ')';
}

function fichaCaixa(valor) {
  return '<span class="cx">' + (valor === 'sim' ? 'X' : '&nbsp;') + '</span>';
}

// Uma linha com rótulo + valor sublinhado.
function fichaCampo(rotulo, valor, largura) {
  return '<td class="lbl">' + rotulo + '</td>' +
         '<td class="val"' + (largura ? ' style="width:' + largura + '"' : '') + '>' + fichaEsc(valor) + '&nbsp;</td>';
}

function fichaCabecalho(logos) {
  return '' +
    '<table class="cab"><tr>' +
      '<td style="width:30mm"><img src="' + logos.paroquia + '" style="width:22mm;height:22mm"></td>' +
      '<td><div class="dio">' + PAROQUIA.diocese + '</div>' +
          '<div class="par">' + PAROQUIA.nome + '</div>' +
          '<div class="cnpj">CNPJ: ' + PAROQUIA.cnpj + '</div></td>' +
      '<td style="width:30mm;text-align:right"><img src="' + logos.diocese + '" style="width:21mm;height:21mm"></td>' +
    '</tr></table>';
}

function fichaSecao(titulo) {
  return '<div class="sec">' + titulo + '</div>';
}

function renderFicha(d, logos) {
  d = d || {};
  var css = '' +
    '@page{size:A4;margin:9mm 12mm}' +
    '.ficha{font-family:Arial,Helvetica,sans-serif;font-size:9.5pt;color:#111;width:182mm;margin:0 auto}' +
    '.ficha table{width:100%;border-collapse:collapse}' +
    '.ficha td{padding:1.2mm 1mm 0.4mm;vertical-align:bottom}' +
    '.ficha .cab td{padding:0;vertical-align:middle}' +
    '.ficha .dio{font-size:13pt}' +
    '.ficha .par{font-size:14pt;font-weight:bold;margin-top:2mm}' +
    '.ficha .cnpj{font-size:9pt}' +
    '.ficha h1{font-size:14pt;text-align:center;margin:3mm 0 2mm;padding-bottom:1.5mm;border-bottom:1.5px solid #000}' +
    '.ficha .sec{background:#d9d9d9;font-weight:bold;padding:1mm 2mm;margin-top:3mm}' +
    '.ficha .lbl{white-space:nowrap;width:1%;padding-right:2mm}' +
    '.ficha .val{border-bottom:0.6px solid #444;font-weight:bold;color:#1a237e}' +
    '.ficha .cx{display:inline-block;width:3mm;height:3mm;border:0.6px solid #000;font-size:7pt;line-height:3mm;text-align:center;font-weight:bold}' +
    '.ficha .aviso{color:#d50000;font-weight:bold;font-style:italic;text-align:center;margin-top:4mm}' +
    '.ficha .assin{margin-top:7mm;text-align:right}' +
    '.ficha .assin div{display:inline-block;width:80mm;border-top:0.8px solid #000;text-align:center;font-style:italic;font-size:8.5pt;font-family:Times,serif;font-weight:bold;padding-top:1mm}' +
    '.ficha .rod{margin-top:4mm;border-top:0.6px solid #000;text-align:center;font-family:Times,serif;font-size:9.5pt;padding-top:1mm}' +
    '.ficha .meta{margin-top:2mm;text-align:center;font-size:7.5pt;color:#777}' +
    '.ficha .pg2{page-break-before:always;break-before:page;font-family:Times,serif}' +
    '.ficha .pg2 h2{font-size:20pt;margin:22mm 0 10mm}' +
    '.ficha .pg2 p{font-size:13pt;margin:2mm 0}';

  var nl = '';
  var h = '<style>' + css + '</style><div class="ficha">';

  // ---------- Página 1 ----------
  h += fichaCabecalho(logos);
  h += '<h1>Inscrição de Crisma</h1>';

  h += fichaSecao('Crismando');
  h += '<table><tr>' + fichaCampo('Nome:', d.nome) + fichaCampo('Sexo:', d.sexo, '18mm') + '</tr></table>';
  h += '<table><tr><td class="lbl">Data de Nascimento:</td><td class="val" style="width:28mm">' + fichaData(d.nascimento) + '</td>' +
       fichaCampo('Naturalidade:', d.naturalidade) + fichaCampo('UF.:', d.naturalidade_uf, '10mm') + '</tr></table>';
  h += '<table><tr>' + fichaCampo('Endereço:', d.endereco) + fichaCampo('Nº', d.numero, '20mm') + '</tr></table>';
  h += '<table><tr>' + fichaCampo('Bairro:', d.bairro) + fichaCampo('Telefone:', d.telefone, '42mm') + '</tr></table>';
  h += '<table><tr>' + fichaCampo('Cidade:', d.cidade) + fichaCampo('CEP:', d.cep, '30mm') + fichaCampo('UF.:', d.uf, '10mm') + '</tr></table>';

  h += '<table style="margin-top:2mm"><tr>' +
       '<td class="lbl">' + fichaCaixa(d.batizado) + ' Batizado(a)?</td>' + fichaCampo('Qual Diocese?', d.batismo_diocese) +
       '<td class="lbl" style="padding-left:4mm">' + fichaCaixa(d.comunhao) + ' Primeira Comunhão?</td>' + fichaCampo('Qual Diocese?', d.comunhao_diocese) +
       '</tr><tr><td></td>' + fichaCampo('Qual Paróquia?', d.batismo_paroquia) +
       '<td></td>' + fichaCampo('Qual Paróquia?', d.comunhao_paroquia) + '</tr></table>';

  h += fichaSecao('Pais');
  h += '<table><tr>' + fichaCampo('Nome do Pai:', d.pai_nome) + '</tr></table>';
  h += '<table><tr>' + fichaCampo('Estado Civil:', d.pai_estado_civil) + fichaCampo('Naturalidade:', d.pai_naturalidade) + fichaCampo('UF.:', d.pai_uf, '10mm') + '</tr></table>';
  h += '<table><tr><td>É crismado? ' + fichaMarca(d.pai_crismado, 'sim') + ' SIM &nbsp; ' + fichaMarca(d.pai_crismado, 'nao') + ' NÃO</td></tr></table>';
  h += '<table style="margin-top:2mm"><tr>' + fichaCampo('Nome da Mãe:', d.mae_nome) + '</tr></table>';
  h += '<table><tr>' + fichaCampo('Estado Civil:', d.mae_estado_civil) + fichaCampo('Naturalidade:', d.mae_naturalidade) + fichaCampo('UF.:', d.mae_uf, '10mm') + '</tr></table>';
  h += '<table><tr><td>É crismada? ' + fichaMarca(d.mae_crismado, 'sim') + ' SIM &nbsp; ' + fichaMarca(d.mae_crismado, 'nao') + ' NÃO</td></tr></table>';

  h += '<div class="aviso">Preenchimento abaixo, exclusivo da paróquia / comunidades</div>';

  h += fichaSecao('Padrinhos');
  h += '<table><tr>' + fichaCampo('Padrinho/Madrinha:', '') + '</tr><tr><td></td><td class="val">&nbsp;</td></tr></table>';

  h += fichaSecao('Celebração');
  h += '<table><tr>' + fichaCampo('Celebrante:', '') + '</tr></table>';
  h += '<table><tr>' + fichaCampo('Local:', '') + fichaCampo('Data:', '', '40mm') + '</tr></table>';
  h += '<table><tr>' + fichaCampo('Livro:', '') + fichaCampo('Folha:', '') + fichaCampo('Número:', '') + '</tr></table>';

  h += fichaSecao('Preparação');
  h += '<table><tr><td class="lbl">Início da Preparação:</td><td class="val">' + fichaData('') + '</td>' +
       '<td class="lbl" style="padding-left:6mm">Fim da Preparação:</td><td class="val">' + fichaData('') + '</td></tr></table>';
  h += '<table style="margin-top:3mm"><tr>' + fichaCampo('Catequista:', '') + '<td style="width:60mm"></td></tr></table>';

  h += '<div class="assin"><div>Assinatura do responsável</div></div>';
  h += '<div class="rod">' + PAROQUIA.rodape1 + '<br>' + PAROQUIA.rodape2 + '</div>';
  if (d.protocolo || d.comunidade) {
    h += '<div class="meta">Inscrição online' +
         (d.protocolo ? ' nº ' + fichaEsc(d.protocolo) : '') +
         (d.comunidade ? ' · Comunidade: ' + fichaEsc(d.comunidade) : '') +
         (d.enviado_em ? ' · ' + fichaEsc(d.enviado_em) : '') + '</div>';
  }

  // ---------- Página 2 ----------
  h += '<div class="pg2">' + fichaCabecalho(logos) +
       '<h2>Juntar Cópias das Documentações abaixo:</h2>' +
       '<p>(&nbsp;&nbsp;&nbsp;) RG do Responsável</p>' +
       '<p>(&nbsp;&nbsp;&nbsp;) RG ou Certidão de Nascimento do catequizando</p>' +
       '<p>(&nbsp;&nbsp;&nbsp;) Certidão de Batismo</p>' +
       '<p>(&nbsp;&nbsp;&nbsp;) Certificado da 1ª Eucaristia</p>' +
       '<p>(&nbsp;&nbsp;&nbsp;) Comprovante de Endereço</p>' +
       '<p style="margin-top:6mm">Observação a idade para o Crisma é de 14 anos a 17 anos.</p>' +
       '</div>';

  h += '</div>' + nl;
  return h;
}

