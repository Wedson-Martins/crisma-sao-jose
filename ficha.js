/*
 * Ficha de Inscrição de Crisma — Paróquia São José (Mauá/SP)
 * Gera o HTML da ficha (A4, 2 páginas). O Google Apps Script usa este HTML
 * para gerar o PDF e também o Google Docs editável.
 * Tudo com estilo inline e tabelas: é o que o PDF e o Docs do Google entendem melhor.
 */

var PAROQUIA = {
  diocese: 'DIOCESE DE SANTO ANDRÉ',
  nome: 'PARÓQUIA SÃO JOSÉ',
  cnpj: '57.591.349/0089-02',
  rodape1: 'RUA LAZAR SEGALL, 333 - VILA ASSIS BRASIL - MAUÁ - SP - CEP 09370-700',
  rodape2: 'Fone: (11) 4513-4564 | E-mail: saojose.ma@diocesesa.org.br'
};

var FS = {
  fonte: 'font-family:Arial,Helvetica,sans-serif;',
  tabela: 'width:100%;border-collapse:collapse;',
  borda: '0.5pt solid #9a9a9a',
  bordaSec: '0.5pt solid #9a8b72',
  rotulo: 'font-size:6.5pt;color:#666666;letter-spacing:0.3pt;',
  valor: 'font-size:10.5pt;font-weight:bold;color:#0d2a6b;',
  corSecao: '#e9dfcc',
  corParoquia: '#eeeeee'
};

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

function fichaSimNao(v) { return v === 'sim' ? 'SIM' : v === 'nao' ? 'NÃO' : ''; }
function fichaSexo(v) { return v === 'M' ? 'Masculino' : v === 'F' ? 'Feminino' : ''; }

/* Rótulo pequeno em cima, resposta embaixo (o texto já vai em maiúsculas: o Docs ignora text-transform). */
function fichaConteudo(rotulo, valor) {
  return '<p style="margin:0;' + FS.rotulo + '">' + String(rotulo).toUpperCase() + '</p>' +
         '<p style="margin:1pt 0 0;' + FS.valor + '">' + (valor ? fichaEsc(valor) : '&nbsp;') + '</p>';
}

/* Linha invisível que fixa a largura das colunas (o Docs só respeita larguras de linhas sem células mescladas). */
function fichaRegua(larguras) {
  return '<tr>' + larguras.map(function (w) {
    return '<td style="width:' + w + '%;border:none;padding:0;height:1pt;font-size:1pt;line-height:100%">' +
           '<p style="margin:0;font-size:1pt;line-height:100%">&nbsp;</p></td>';
  }).join('') + '</tr>';
}

/* Faixa colorida com o título da seção (primeira linha da tabela da seção). */
function fichaFaixa(num, titulo, cor, nota, total, corte) {
  // print-color-adjust: sem isso o gerador de PDF do Google descarta o fundo colorido.
  var td = 'background-color:' + cor + ';-webkit-print-color-adjust:exact;print-color-adjust:exact;border:' + FS.bordaSec + ';padding:3.5pt 6pt;';
  var t = (num ? num + '&nbsp;&nbsp;' : '') + titulo.toUpperCase();
  if (!nota) {
    return '<tr><td colspan="' + total + '" bgcolor="' + cor + '" style="' + td + 'font-size:9.5pt;font-weight:bold;letter-spacing:0.5pt">' + t + '</td></tr>';
  }
  return '<tr><td colspan="' + corte + '" bgcolor="' + cor + '" style="' + td + 'font-size:9.5pt;font-weight:bold;letter-spacing:0.5pt">' + t + '</td>' +
         '<td colspan="' + (total - corte) + '" bgcolor="' + cor + '" style="' + td + 'text-align:right;font-size:8.5pt;font-style:italic;color:#c62828">' + nota + '</td></tr>';
}

/* Espaço antes de cada seção (um parágrafo só, para o Docs não criar outro). */
function fichaEspaco(pt) {
  return '<p style="margin:' + pt + 'pt 0 0;font-size:1pt;line-height:100%">&nbsp;</p>';
}

/*
 * Seção em caixas, numa tabela só: faixa do título + linhas de caixas.
 * linhas = [[[rótulo, valor, largura%], ...], ...]; cada linha soma 100.
 */
function fichaGrade(num, titulo, cor, nota, linhas) {
  var cortes = {};
  linhas.forEach(function (l) {
    var s = 0;
    l.forEach(function (c) { s += c[2]; cortes[Math.round(s)] = true; });
  });
  var pos = Object.keys(cortes).map(Number).sort(function (a, b) { return a - b; });
  var larguras = pos.map(function (p, i) { return p - (i ? pos[i - 1] : 0); });
  var col = function (p) { return pos.indexOf(Math.round(p)); };

  var corte = 0;
  if (nota) {
    var melhor = 100;
    pos.forEach(function (p, i) { if (i < pos.length - 1 && Math.abs(p - 50) < melhor) { melhor = Math.abs(p - 50); corte = i + 1; } });
  }

  var h = fichaEspaco(9) + '<table style="' + FS.tabela + '">' + fichaRegua(larguras) +
          fichaFaixa(num, titulo, cor, nota, pos.length, corte);
  linhas.forEach(function (l) {
    var s = 0, ini = -1;
    h += '<tr>';
    l.forEach(function (c) {
      s += c[2];
      var fim = col(s), span = fim - ini;
      h += '<td colspan="' + span + '" style="border:' + FS.borda + ';padding:2.5pt 5pt 3pt;vertical-align:top">' +
           fichaConteudo(c[0], c[1]) + '</td>';
      ini = fim;
    });
    h += '</tr>';
  });
  return h + '</table>';
}

/* Seção em quadro com cabeçalho de colunas (Sacramentos, Pais). */
function fichaTabela(num, titulo, colunas, larguras, linhas) {
  var th = 'border:' + FS.borda + ';padding:2.5pt 5pt;text-align:left;font-weight:normal;' + FS.rotulo;
  var h = fichaEspaco(9) + '<table style="' + FS.tabela + '">' + fichaRegua(larguras) +
          fichaFaixa(num, titulo, FS.corSecao, '', colunas.length) + '<tr>';
  colunas.forEach(function (c) { h += '<td style="' + th + '">' + (c ? String(c).toUpperCase() : '&nbsp;') + '</td>'; });
  h += '</tr>';
  linhas.forEach(function (l) {
    h += '<tr><td style="border:' + FS.borda + ';padding:3.5pt 5pt;font-size:8.5pt;font-weight:bold;color:#333333">' + l[0] + '</td>';
    for (var i = 1; i < l.length; i++) {
      h += '<td style="border:' + FS.borda + ';padding:3.5pt 5pt;' + FS.valor + '">' + (l[i] ? fichaEsc(l[i]) : '&nbsp;') + '</td>';
    }
    h += '</tr>';
  });
  return h + '</table>';
}

var SEM_BORDA = 'border:none;';

function fichaCabecalho(logos) {
  var img = function (src, t) { return src ? '<img src="' + src + '" width="' + t + '" height="' + t + '" style="width:' + t + 'pt;height:' + t + 'pt">' : '&nbsp;'; };
  return '<table style="' + FS.tabela + '"><tr>' +
    '<td style="width:20%;' + SEM_BORDA + 'padding:0;vertical-align:middle"><p style="margin:0">' + img(logos.paroquia, 62) + '</p></td>' +
    '<td style="width:60%;' + SEM_BORDA + 'padding:0;vertical-align:middle">' +
      '<p style="margin:0;font-size:12pt">' + PAROQUIA.diocese + '</p>' +
      '<p style="margin:3pt 0 0;font-size:14pt;font-weight:bold">' + PAROQUIA.nome + '</p>' +
      '<p style="margin:0;font-size:8.5pt">CNPJ: ' + PAROQUIA.cnpj + '</p></td>' +
    '<td style="width:20%;' + SEM_BORDA + 'padding:0;vertical-align:middle;text-align:right"><p style="margin:0;text-align:right">' + img(logos.diocese, 58) + '</p></td>' +
    '</tr></table>';
}

function renderFicha(d, logos) {
  d = d || {};
  logos = logos || {};
  var nat = function (n, uf) { return [n, uf].filter(function (x) { return x; }).join(' / '); };

  var h = '<div style="' + FS.fonte + 'color:#111111">';

  // ---------- Cabeçalho ----------
  h += fichaCabecalho(logos);
  var sob = 'border-top:none;border-left:none;border-right:none;border-bottom:1.2pt solid #000000;padding:0 0 4pt;vertical-align:bottom;';
  h += fichaEspaco(6);
  h += '<table style="' + FS.tabela + '"><tr>' +
       '<td style="width:50%;' + sob + '">' +
         '<p style="margin:0;font-size:16pt;font-weight:bold">Inscrição de Crisma</p></td>' +
       '<td style="width:50%;' + sob + 'text-align:right">' +
         (d.comunidade ? '<p style="margin:0;text-align:right;font-size:8pt;color:#555555">Comunidade: <b style="font-size:10.5pt;color:#111111">' + fichaEsc(d.comunidade) + '</b></p>' : '') +
         '<p style="margin:0;text-align:right;font-size:8pt;color:#555555">' +
           (d.protocolo ? 'Inscrição online nº ' + fichaEsc(d.protocolo) : '') +
           (d.enviado_em ? ' · ' + fichaEsc(d.enviado_em) : '') + (d.protocolo || d.enviado_em ? '' : '&nbsp;') + '</p>' +
       '</td></tr></table>';

  // ---------- 1. Crismando ----------
  h += fichaGrade('1', 'Crismando', FS.corSecao, '', [
    [['Nome completo', d.nome, 78], ['Sexo', fichaSexo(d.sexo), 22]],
    [['Data de nascimento', fichaData(d.nascimento), 24], ['Idade', fichaIdade(d.nascimento), 14],
     ['Naturalidade', d.naturalidade, 48], ['UF', d.naturalidade_uf, 14]],
    [['Telefone / WhatsApp', d.telefone, 100]],
    [['Endereço', d.endereco, 70], ['Nº', d.numero, 12], ['CEP', d.cep, 18]],
    [['Bairro', d.bairro, 48], ['Cidade', d.cidade, 38], ['UF', d.uf, 14]]
  ]);

  // ---------- 2. Sacramentos ----------
  h += fichaTabela('2', 'Sacramentos', ['', 'Recebeu?', 'Diocese', 'Paróquia'], [22, 14, 32, 32], [
    ['Batismo', fichaSimNao(d.batizado), d.batismo_diocese, d.batismo_paroquia],
    ['1ª Eucaristia', fichaSimNao(d.comunhao), d.comunhao_diocese, d.comunhao_paroquia]
  ]);

  // ---------- 3. Pais ----------
  h += fichaTabela('3', 'Pais', ['', 'Pai', 'Mãe'], [22, 39, 39], [
    ['Nome', d.pai_nome, d.mae_nome],
    ['Estado civil', d.pai_estado_civil, d.mae_estado_civil],
    ['Naturalidade / UF', nat(d.pai_naturalidade, d.pai_uf), nat(d.mae_naturalidade, d.mae_uf)],
    ['É crismado(a)?', fichaSimNao(d.pai_crismado), fichaSimNao(d.mae_crismado)]
  ]);

  // ---------- Uso da paróquia ----------
  h += fichaGrade('', 'Uso da paróquia', FS.corParoquia, 'Preenchimento exclusivo da paróquia / comunidades', [
    [['Padrinho / Madrinha', d.padrinho, 100]],
    [['Celebrante', d.celebrante, 50], ['Local', d.local, 30], ['Data', d.data_celebracao, 20]],
    [['Livro', d.livro, 34], ['Folha', d.folha, 33], ['Número', d.numero_registro, 33]],
    [['Início da preparação', d.inicio_preparacao, 25], ['Fim da preparação', d.fim_preparacao, 25], ['Catequista', d.catequista, 50]]
  ]);

  h += '<p style="margin:30pt 0 0;text-align:right;font-size:8pt;color:#333333">' +
       '_______________________________________________<br>Assinatura do responsável&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</p>';
  h += '<p style="margin:12pt 0 0;padding-top:4pt;border-top:0.5pt solid #000000;text-align:center;font-size:8pt;color:#333333">' +
       PAROQUIA.rodape1 + '<br>' + PAROQUIA.rodape2 + '</p>';

  // ---------- Página 2 ----------
  h += '<div style="page-break-before:always">' + fichaCabecalho(logos) +
       '<p style="margin:44pt 0 20pt;font-size:18pt;font-weight:bold">Juntar cópias das documentações abaixo:</p>' +
       ['RG do Responsável', 'RG ou Certidão de Nascimento do catequizando', 'Certidão de Batismo',
        'Certificado da 1ª Eucaristia', 'Comprovante de Endereço'].map(function (t) {
         return '<p style="margin:6pt 0;font-size:12.5pt">(&nbsp;&nbsp;&nbsp;) ' + t + '</p>';
       }).join('') +
       '<p style="margin:16pt 0 0;font-size:12.5pt">Observação: a idade para o Crisma é de 14 a 17 anos.</p>' +
       '</div>';

  return h + '</div>';
}

/* Documento HTML completo (com margens de página para o PDF). */
function fichaDocumento(d, logos) {
  return '<html><head><meta charset="utf-8"><style>@page{size:A4;margin:26pt 34pt}body{margin:0}*{-webkit-print-color-adjust:exact;print-color-adjust:exact}</style></head><body>' +
         renderFicha(d, logos) + '</body></html>';
}

if (typeof module !== 'undefined') module.exports = { renderFicha: renderFicha, fichaDocumento: fichaDocumento };
