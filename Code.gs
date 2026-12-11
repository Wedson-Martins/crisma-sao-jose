/**
 * Inscrição de Crisma — Paróquia São José (Mauá/SP)
 * Google Apps Script: recebe a inscrição do site, grava na planilha e cria,
 * para cada crismando, uma pasta com a ficha em Google Docs (editável) e em PDF.
 *
 * Para corrigir uma ficha: altere a linha na planilha e marque "Refazer ficha".
 * O Docs e o PDF daquela pessoa são refeitos com os dados da planilha.
 *
 * No Apps Script, cole o arquivo google/TUDO.gs (este código + a ficha).
 */

var CONFIG = {
  // Quem recebe o aviso de cada inscrição nova (vários: separados por vírgula). Vazio = sem aviso.
  EMAIL_SECRETARIA: '',
  // Endereço do site no GitHub Pages (de onde vêm os logos da ficha).
  SITE_URL: 'https://wedson-martins.github.io/crisma-sao-jose',
  NOME_PASTA: 'Inscrições Crisma — Paróquia São José',
  NOME_PLANILHA: 'Inscrições Crisma — Paróquia São José',
  // Dentro da pasta principal (que fica só com você):
  NOME_COMPARTILHADA: 'Planilha e fichas (compartilhar esta)',
  NOME_BACKUP: 'Backup da planilha (não compartilhar)',
  BACKUPS_GUARDADOS: 30,
  FUSO: 'America/Sao_Paulo'
};

// Campos que o site envia: [chave, título da coluna na planilha].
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

// Campos preenchidos pela paróquia, direto na planilha.
var CAMPOS_PAROQUIA = [
  ['padrinho', 'Padrinho/Madrinha'], ['celebrante', 'Celebrante'], ['local', 'Local'], ['data_celebracao', 'Data da celebração'],
  ['livro', 'Livro'], ['folha', 'Folha'], ['numero_registro', 'Número (registro)'],
  ['inicio_preparacao', 'Início da preparação'], ['fim_preparacao', 'Fim da preparação'], ['catequista', 'Catequista']
];

var COL = {
  pasta: 'Pasta', doc: 'Ficha (Docs)', pdf: 'Ficha (PDF)', refazer: 'Refazer ficha', atualizada: 'Ficha atualizada em', apagar: 'Apagar ficha'
};

var SIM_NAO = ['batizado', 'comunhao', 'pai_crismado', 'mae_crismado'];

function todasColunas() {
  return CAMPOS.concat(CAMPOS_PAROQUIA).map(function (c) { return c[1]; })
    .concat([COL.pasta, COL.doc, COL.pdf, COL.refazer, COL.atualizada, COL.apagar]);
}

/* ======================= Configuração ======================= */

/** Rode pelo editor depois de colar o código. Pode rodar de novo sem problema. */
function setup() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PASTA_ID')) {
    props.setProperty('PASTA_ID', DriveApp.createFolder(CONFIG.NOME_PASTA).getId());
  }
  if (!props.getProperty('PLANILHA_ID')) {
    var nova = SpreadsheetApp.create(CONFIG.NOME_PLANILHA);
    nova.getSheets()[0].setName('Inscrições');
    DriveApp.getFileById(nova.getId()).moveTo(DriveApp.getFolderById(props.getProperty('PASTA_ID')));
    props.setProperty('PLANILHA_ID', nova.getId());
  }
  var ss = planilha();
  var sh = abaInscricoes();
  var cab = garanteCabecalho(sh);

  // Caixinhas e listas SIM/NÃO.
  var linhas = Math.max(sh.getMaxRows() - 1, 1);
  sh.getRange(2, cab.indexOf(COL.refazer) + 1, linhas, 1).insertCheckboxes();
  sh.getRange(2, cab.indexOf(COL.apagar) + 1, linhas, 1).insertCheckboxes();
  var regra = SpreadsheetApp.newDataValidation().requireValueInList(['SIM', 'NÃO'], true).setAllowInvalid(true).build();
  SIM_NAO.forEach(function (k) { sh.getRange(2, cab.indexOf(titulo(k)) + 1, linhas, 1).setDataValidation(regra); });

  abaComunidades();
  organizarPastas();

  // Gatilho: quando alguém marca "Refazer ficha".
  var existe = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'aoEditar'; });
  if (!existe) ScriptApp.newTrigger('aoEditar').forSpreadsheet(ss).onEdit().create();

  Logger.log('Pasta: ' + DriveApp.getFolderById(props.getProperty('PASTA_ID')).getUrl());
  Logger.log('Planilha: ' + ss.getUrl());
}

/**
 * Pasta principal (só sua) com duas pastas dentro:
 *  - a compartilhada, com a planilha e as pastas das comunidades e dos crismandos;
 *  - a de backup, com uma cópia da planilha por dia (não compartilhe esta).
 * PASTA_ID passa a ser a compartilhada; a principal fica em PASTA_RAIZ_ID.
 * Pode rodar de novo sem problema.
 */
function organizarPastas() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PASTA_RAIZ_ID')) {
    var raiz = DriveApp.getFolderById(props.getProperty('PASTA_ID'));
    var comp = raiz.createFolder(CONFIG.NOME_COMPARTILHADA);
    var bk = raiz.createFolder(CONFIG.NOME_BACKUP);
    var pastas = raiz.getFolders();
    while (pastas.hasNext()) {
      var f = pastas.next();
      if (f.getId() !== comp.getId() && f.getId() !== bk.getId()) f.moveTo(comp);
    }
    var arqs = raiz.getFiles();
    while (arqs.hasNext()) arqs.next().moveTo(comp);
    props.setProperties({ PASTA_RAIZ_ID: raiz.getId(), PASTA_ID: comp.getId(), BACKUP_ID: bk.getId() });
  }
  var temGatilho = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'backupPlanilha'; });
  if (!temGatilho) ScriptApp.newTrigger('backupPlanilha').timeBased().everyDays(1).atHour(3).inTimezone(CONFIG.FUSO).create();
}

/** Cópia diária da planilha na pasta de backup; guarda as últimas CONFIG.BACKUPS_GUARDADOS. */
function backupPlanilha() {
  var pasta = DriveApp.getFolderById(prop('BACKUP_ID'));
  var nome = 'Backup ' + Utilities.formatDate(new Date(), CONFIG.FUSO, 'yyyy-MM-dd HH-mm') + ' — ' + CONFIG.NOME_PLANILHA;
  DriveApp.getFileById(prop('PLANILHA_ID')).makeCopy(nome, pasta);
  var copias = [], it = pasta.getFiles();
  while (it.hasNext()) copias.push(it.next());
  copias.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  copias.slice(CONFIG.BACKUPS_GUARDADOS).forEach(function (f) { f.setTrashed(true); });
}

function planilha() { return SpreadsheetApp.openById(prop('PLANILHA_ID')); }

function abaInscricoes() {
  var ss = planilha();
  return ss.getSheetByName('Inscrições') || ss.insertSheet('Inscrições', 0);
}

/** Garante que todas as colunas existam (as que faltarem vão para o fim). Devolve a lista de títulos. */
function garanteCabecalho(sh) {
  var n = Math.max(sh.getLastColumn(), 1);
  var cab = sh.getRange(1, 1, 1, n).getValues()[0].map(String);
  if (cab.length === 1 && !cab[0]) cab = [];
  var faltam = todasColunas().filter(function (t) { return cab.indexOf(t) < 0; });
  if (faltam.length) {
    sh.getRange(1, cab.length + 1, 1, faltam.length).setValues([faltam]);
    cab = cab.concat(faltam);
  }
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, cab.length).setFontWeight('bold').setBackground('#f3e3c3');
  return cab;
}

function titulo(chave) {
  var todos = CAMPOS.concat(CAMPOS_PAROQUIA);
  for (var i = 0; i < todos.length; i++) if (todos[i][0] === chave) return todos[i][1];
  return chave;
}

/* ======================= Comunidades ======================= */

/** Aba "Comunidades": uma por linha. O site lê esta lista. */
function abaComunidades() {
  var ss = planilha();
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

/* ======================= Site ======================= */

/** O site chama isto para saber quais comunidades mostrar. */
function doGet(e) {
  // TEMPORÁRIO: cria a coluna "Apagar ficha" e testa na linha de teste 8. Sai no próximo commit.
  if (e && e.parameter && e.parameter.diag === 'apagar8') {
    try {
      setup();
      var sh = abaInscricoes();
      var cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
      if (sh.getRange(8, cab.indexOf(titulo('protocolo')) + 1).getValue() !== '20261211-X34Z') return json({ ok: false, erro: 'linha 8 não é o teste' });
      var pasta = idDaUrl(sh.getRange(8, cab.indexOf(COL.pasta) + 1).getValue());
      apagarFicha(sh, cab, 8);
      return json({ ok: true, pasta: pasta, lixeira: pasta ? DriveApp.getFolderById(pasta).isTrashed() : null,
        status: sh.getRange(8, cab.indexOf(COL.atualizada) + 1).getValue(), colApagar: cab.indexOf(COL.apagar) + 1,
        caixa: sh.getRange(2, cab.indexOf(COL.apagar) + 1).getDataValidation() ? 'sim' : 'não' });
    } catch (x) { return json({ ok: false, erro: String(x) }); }
  }
  return json({ ok: true, comunidades: listaComunidades() });
}

/** Recebe a inscrição enviada pelo site. */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    var bruto = JSON.parse(e.postData.contents);
    var d = {};
    CAMPOS.forEach(function (c) { d[c[0]] = String(bruto[c[0]] == null ? '' : bruto[c[0]]).slice(0, 300).trim(); });
    if (!d.nome || !d.telefone || d.consentimento !== 'sim') throw new Error('Campos obrigatórios ausentes');
    if (!d.protocolo) d.protocolo = Utilities.formatDate(new Date(), CONFIG.FUSO, 'yyyyMMdd-HHmmss');
    d.enviado_em = Utilities.formatDate(new Date(), CONFIG.FUSO, 'dd/MM/yyyy HH:mm');

    var arq = criarArquivos(d, null);

    var sh = abaInscricoes();
    var cab = garanteCabecalho(sh);
    var linha = cab.map(function (t) {
      if (t === COL.pasta) return arq.pasta;
      if (t === COL.doc) return arq.doc;
      if (t === COL.pdf) return arq.pdf;
      if (t === COL.refazer || t === COL.apagar) return false;
      if (t === COL.atualizada) return arq.aviso || '';
      var k = chaveDoTitulo(t);
      return k ? paraPlanilha(k, d[k]) : '';
    });
    var r = proximaLinha(sh, cab);
    sh.getRange(r, 1, 1, linha.length).setValues([linha]);
    sh.getRange(r, cab.indexOf(COL.refazer) + 1).insertCheckboxes();
    sh.getRange(r, cab.indexOf(COL.apagar) + 1).insertCheckboxes();

    avisar(d, arq);
    return json({ ok: true, protocolo: d.protocolo });
  } catch (err) {
    console.error(err);
    return json({ ok: false, erro: 'Não foi possível registrar a inscrição.' });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Primeira linha livre logo abaixo da última inscrição (olha Protocolo e Nome).
 * Não usa appendRow: as caixinhas de "Refazer ficha" vão até o fim da aba e o
 * appendRow pularia para depois delas.
 */
function proximaLinha(sh, cab) {
  var n = sh.getLastRow();
  var cols = [cab.indexOf(titulo('protocolo')), cab.indexOf(titulo('nome'))].filter(function (c) { return c >= 0; });
  if (n >= 2 && cols.length) {
    var vals = sh.getRange(2, 1, n - 1, cab.length).getValues();
    for (var i = vals.length - 1; i >= 0; i--) {
      if (cols.some(function (c) { return String(vals[i][c]).trim() !== ''; })) { n = i + 2; break; }
      if (i === 0) n = 1;
    }
  } else {
    n = 1;
  }
  if (n + 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), n + 1 - sh.getMaxRows());
  return n + 1;
}

/* ======================= Refazer ficha ======================= */

/** Gatilho da planilha: roda quando alguém edita. Só age na coluna "Refazer ficha". */
function aoEditar(e) {
  var sh = e.range.getSheet();
  if (sh.getName() !== 'Inscrições') return;
  var cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  var colRefazer = cab.indexOf(COL.refazer) + 1, colApagar = cab.indexOf(COL.apagar) + 1;
  var pega = function (c) { return c && e.range.getColumn() <= c && e.range.getLastColumn() >= c; };
  if (!pega(colRefazer) && !pega(colApagar)) return;

  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    for (var r = Math.max(e.range.getRow(), 2); r <= e.range.getLastRow(); r++) {
      var status = sh.getRange(r, cab.indexOf(COL.atualizada) + 1);
      if (pega(colApagar) && sh.getRange(r, colApagar).getValue() === true) {
        try {
          apagarFicha(sh, cab, r);
        } catch (err) {
          console.error(err);
          status.setValue('Erro ao apagar: ' + err.message);
        }
        sh.getRange(r, colApagar).setValue(false);
        continue;
      }
      if (!pega(colRefazer) || sh.getRange(r, colRefazer).getValue() !== true) continue;
      try {
        status.setValue('Refazendo…');
        SpreadsheetApp.flush();
        var aviso = refazerLinha(sh, cab, r);
        status.setValue(Utilities.formatDate(new Date(), CONFIG.FUSO, 'dd/MM/yyyy HH:mm') + (aviso ? ' · ' + aviso : ''));
      } catch (err) {
        console.error(err);
        status.setValue('Erro: ' + err.message);
      }
      sh.getRange(r, colRefazer).setValue(false);
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * "Apagar ficha": manda a pasta do crismando (com o Docs e o PDF) para a lixeira do dono do script,
 * onde fica 30 dias. Os dados da linha continuam na planilha (e no backup diário).
 */
function apagarFicha(sh, cab, r) {
  var vals = sh.getRange(r, 1, 1, cab.length).getValues()[0];
  var ids = [vals[cab.indexOf(COL.pasta)], vals[cab.indexOf(COL.doc)], vals[cab.indexOf(COL.pdf)]].map(idDaUrl);
  var apagou = false;
  if (ids[0]) {
    try { DriveApp.getFolderById(ids[0]).setTrashed(true); apagou = true; } catch (x) {}
  }
  if (!apagou) ids.slice(1).forEach(function (id) {
    if (id) try { DriveApp.getFileById(id).setTrashed(true); apagou = true; } catch (x) {}
  });
  [COL.pasta, COL.doc, COL.pdf].forEach(function (t) { sh.getRange(r, cab.indexOf(t) + 1).setValue(''); });
  sh.getRange(r, cab.indexOf(COL.atualizada) + 1).setValue(apagou
    ? 'Ficha apagada em ' + Utilities.formatDate(new Date(), CONFIG.FUSO, 'dd/MM/yyyy HH:mm') + ' (na lixeira por 30 dias)'
    : 'Nada para apagar');
}

function refazerLinha(sh, cab, r) {
  var vals = sh.getRange(r, 1, 1, cab.length).getValues()[0];
  var d = {};
  cab.forEach(function (t, i) {
    var k = chaveDoTitulo(t);
    if (k) d[k] = daPlanilha(k, vals[i]);
  });
  if (!d.nome) throw new Error('linha sem nome');
  var pastaAnt = idDaUrl(vals[cab.indexOf(COL.pasta)]);
  var antigos = [idDaUrl(vals[cab.indexOf(COL.doc)]), idDaUrl(vals[cab.indexOf(COL.pdf)])];

  var arq = criarArquivos(d, pastaAnt);
  antigos.forEach(function (id) { if (id) try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} });

  sh.getRange(r, cab.indexOf(COL.pasta) + 1).setValue(arq.pasta);
  sh.getRange(r, cab.indexOf(COL.doc) + 1).setValue(arq.doc);
  sh.getRange(r, cab.indexOf(COL.pdf) + 1).setValue(arq.pdf);
  return arq.aviso || '';
}

/* ======================= Arquivos ======================= */

/**
 * Cria (ou reaproveita) a pasta do crismando e gera o Docs e o PDF dentro dela.
 * Se a comunidade ou o nome mudaram, a pasta é movida/renomeada.
 */
function criarArquivos(d, pastaId) {
  var nomePasta = limpaNome(d.nome) + ' - ' + (d.protocolo || 'sem protocolo');
  var destino = pastaDaComunidade(d.comunidade);
  var pasta = null;
  if (pastaId) try { pasta = DriveApp.getFolderById(pastaId); } catch (e) { pasta = null; }
  if (pasta) {
    if (pasta.getName() !== nomePasta) pasta.setName(nomePasta);
    var pais = pasta.getParents();
    if (!pais.hasNext() || pais.next().getId() !== destino.getId()) pasta.moveTo(destino);
  } else {
    pasta = destino.createFolder(nomePasta);
  }

  var nomeArq = 'Ficha de Crisma - ' + limpaNome(d.nome);

  var pdf = Utilities.newBlob(fichaDocumento(d, logosEmbutidos()), 'text/html', 'ficha.html')
    .getAs('application/pdf').setName(nomeArq + '.pdf');
  var arqPdf = pasta.createFile(pdf);

  var doc = criarDocs(fichaDocumento(d, logosUrl()), nomeArq, pasta.getId());
  var aviso = ajustarDocs(idDaUrl(doc));

  return { pasta: pasta.getUrl(), doc: doc, pdf: arqPdf.getUrl(), pdfBlob: pdf, aviso: aviso };
}

/** Converte o HTML da ficha em um Google Docs (pela API do Drive, sem ativar nada extra). */
function criarDocs(html, nome, pastaId) {
  var limite = 'ficha_' + Utilities.getUuid();
  var meta = { name: nome, mimeType: 'application/vnd.google-apps.document', parents: [pastaId] };
  var corpo = '--' + limite + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify(meta) +
              '\r\n--' + limite + '\r\nContent-Type: text/html; charset=UTF-8\r\n\r\n' + html +
              '\r\n--' + limite + '--';
  var r = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id', {
    method: 'post',
    contentType: 'multipart/related; boundary=' + limite,
    payload: Utilities.newBlob(corpo).getBytes(),
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  if (r.getResponseCode() >= 300) throw new Error('Docs: ' + r.getContentText().slice(0, 200));
  return 'https://docs.google.com/document/d/' + JSON.parse(r.getContentText()).id + '/edit';
}

/**
 * Acerta o Docs para ficar igual ao PDF: folha A4, mesmas margens, tabelas na largura da folha
 * e a página 2 começando em página nova (o importador do Google ignora isso no HTML).
 * Usa a API do Google Docs com a mesma autorização do Drive. Se falhar, o Docs fica como está.
 */
function ajustarDocs(id) {
  try {
    var token = ScriptApp.getOAuthToken();
    var base = 'https://docs.googleapis.com/v1/documents/' + id;
    var r = UrlFetchApp.fetch(base, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    if (r.getResponseCode() >= 300) throw new Error(r.getContentText().slice(0, 300));
    var pedidos = pedidosAjusteDocs(JSON.parse(r.getContentText()).body);
    var w = UrlFetchApp.fetch(base + ':batchUpdate', {
      method: 'post', contentType: 'application/json', payload: JSON.stringify({ requests: pedidos }),
      headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true
    });
    if (w.getResponseCode() >= 300) throw new Error(w.getContentText().slice(0, 300));
    return '';
  } catch (err) {
    console.warn('Ajuste do Docs não aplicado: ' + err.message);
    return 'Docs sem ajuste de página: ' + String(err.message).replace(/\s+/g, ' ').slice(0, 160);
  }
}

/** Monta os pedidos de ajuste a partir do corpo do documento (separado para poder testar). */
function pedidosAjusteDocs(body) {
  var A4 = { w: 595.28, h: 841.89 }, M = { topo: 26, lado: 34 };
  var util = A4.w - 2 * M.lado;
  var pt = function (n) { return { magnitude: Math.round(n * 100) / 100, unit: 'PT' }; };
  var pedidos = [{
    updateDocumentStyle: {
      documentStyle: { pageSize: { width: pt(A4.w), height: pt(A4.h) },
                       marginTop: pt(M.topo), marginBottom: pt(M.topo), marginLeft: pt(M.lado), marginRight: pt(M.lado) },
      fields: 'pageSize,marginTop,marginBottom,marginLeft,marginRight'
    }
  }];
  var conteudo = (body && body.content) || [];
  var texto = function (el) {
    return ((el.paragraph && el.paragraph.elements) || []).map(function (e) { return e.textRun ? e.textRun.content : ''; }).join('');
  };
  var quebra = null;
  conteudo.forEach(function (el, i) {
    if (el.table) {
      var cols = (el.table.tableStyle && el.table.tableStyle.tableColumnProperties) || [];
      var soma = cols.reduce(function (s, c) { return s + ((c.width && c.width.magnitude) || 0); }, 0);
      if (soma > 0) {
        cols.forEach(function (c, j) {
          pedidos.push({ updateTableColumnProperties: {
            tableStartLocation: { index: el.startIndex }, columnIndices: [j],
            tableColumnProperties: { widthType: 'FIXED_WIDTH', width: pt(((c.width && c.width.magnitude) || 0) * util / soma) },
            fields: 'width,widthType'
          } });
        });
      }
    }
    // Página 2: começa na tabela do cabeçalho que vem logo antes de "Juntar cópias".
    if (quebra === null && /^Juntar c/.test(texto(el))) {
      for (var k = i - 1; k > 0; k--) if (conteudo[k].table) { quebra = conteudo[k].startIndex - 1; break; }
    }
  });
  if (quebra) pedidos.push({ insertPageBreak: { location: { index: quebra } } });
  return pedidos;
}

function pastaDaComunidade(nome) {
  var raiz = DriveApp.getFolderById(prop('PASTA_ID'));
  nome = (nome || 'Sem comunidade').replace(/[\\/]/g, '-');
  var it = raiz.getFoldersByName(nome);
  return it.hasNext() ? it.next() : raiz.createFolder(nome);
}

function avisar(d, arq) {
  if (!CONFIG.EMAIL_SECRETARIA) return;
  MailApp.sendEmail({
    to: CONFIG.EMAIL_SECRETARIA,
    subject: 'Inscrição de Crisma — ' + d.nome + ' (' + (d.comunidade || 'sem comunidade') + ')',
    body: 'Nova inscrição recebida.\n\nNome: ' + d.nome + '\nComunidade: ' + d.comunidade +
          '\nTelefone: ' + d.telefone + '\nProtocolo: ' + d.protocolo + '\n\nPasta: ' + arq.pasta,
    attachments: [arq.pdfBlob]
  });
}

/* ======================= Logos ======================= */

function logosUrl() {
  return { paroquia: CONFIG.SITE_URL + '/img/paroquia.jpg', diocese: CONFIG.SITE_URL + '/img/diocese.jpg' };
}

/** Para o PDF os logos vão embutidos (o conversor não busca imagens na internet). */
function logosEmbutidos() {
  var cache = CacheService.getScriptCache(), out = {}, urls = logosUrl();
  ['paroquia', 'diocese'].forEach(function (n) {
    var v = cache.get('logo_' + n);
    if (!v) {
      try {
        v = 'data:image/jpeg;base64,' + Utilities.base64Encode(UrlFetchApp.fetch(urls[n]).getBlob().getBytes());
        cache.put('logo_' + n, v, 21600);
      } catch (e) { v = ''; }
    }
    out[n] = v;
  });
  return out;
}

/* ======================= Conversões planilha <-> ficha ======================= */

function chaveDoTitulo(t) {
  var todos = CAMPOS.concat(CAMPOS_PAROQUIA);
  for (var i = 0; i < todos.length; i++) if (todos[i][1] === t) return todos[i][0];
  return null;
}

/** Valor do site -> como fica na planilha (legível e fácil de editar). */
function paraPlanilha(k, v) {
  if (SIM_NAO.indexOf(k) >= 0) return v === 'sim' ? 'SIM' : v === 'nao' ? 'NÃO' : '';
  if (k === 'sexo') return v === 'M' ? 'Masculino' : v === 'F' ? 'Feminino' : seguro(v);
  if (k === 'nascimento' && /^\d{4}-\d{2}-\d{2}$/.test(v)) return "'" + v.split('-').reverse().join('/');
  if (k === 'enviado_em' || k === 'protocolo' || k === 'cep' || k === 'telefone') return v ? "'" + v : '';
  return seguro(v);
}

/** Valor da planilha -> formato que a ficha usa. */
function daPlanilha(k, v) {
  if (v instanceof Date) {
    if (k === 'nascimento') return Utilities.formatDate(v, CONFIG.FUSO, 'yyyy-MM-dd');
    if (k === 'enviado_em') return Utilities.formatDate(v, CONFIG.FUSO, 'dd/MM/yyyy HH:mm');
    return Utilities.formatDate(v, CONFIG.FUSO, 'dd/MM/yyyy');
  }
  v = String(v == null ? '' : v).trim();
  if (SIM_NAO.indexOf(k) >= 0) {
    var s = v.toLowerCase().replace('ã', 'a');
    return s === 'sim' || s === 's' ? 'sim' : s === 'nao' || s === 'n' ? 'nao' : '';
  }
  if (k === 'nascimento') {
    var m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(v);
    if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  }
  if (k === 'sexo') return v.charAt(0).toUpperCase();
  return v;
}

function idDaUrl(u) {
  var m = /[-\w]{25,}/.exec(String(u || ''));
  return m ? m[0] : null;
}

function limpaNome(s) { return String(s || '').replace(/[\\/:*?"<>|]/g, '').trim(); }

/** Evita que um texto digitado vire fórmula na planilha. */
function seguro(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }
function prop(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** Teste pelo editor: cria uma inscrição de exemplo (pasta com Docs e PDF). */
function testar() {
  var d = { protocolo: 'TESTE', nome: 'Maria de Teste', telefone: '(11) 90000-0000', comunidade: 'Matriz São José',
            nascimento: '2011-03-19', sexo: 'F', batizado: 'sim', batismo_diocese: 'Santo André', batismo_paroquia: 'São José',
            comunhao: 'nao', consentimento: 'sim' };
  Logger.log(doPost({ postData: { contents: JSON.stringify(d) } }).getContent());
}
