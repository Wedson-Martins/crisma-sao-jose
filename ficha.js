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
  rotulo: 'font-size:6.5pt;color:#666666;text-transform:uppercase;letter-spacing:0.3pt;',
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

/* Caixa: rótulo pequeno em cima, resposta embaixo. */
function fichaCx(rotulo, valor, largura) {
  return '<td style="width:' + largura + '%;border:' + FS.borda + ';padding:2.5pt 5pt 3pt;vertical-align:top">' +
         '<p style="margin:0;' + FS.rotulo + '">' + rotulo + '</p>' +
         '<p style="margin:1pt 0 0;' + FS.valor + '">' + (valor ? fichaEsc(valor) : '&nbsp;') + '</p></td>';
}

function fichaLinha(caixas) {
  return '<table style="' + FS.tabela + '"><tr>' + caixas.join('') + '</tr></table>';
}

function fichaSecao(num, titulo, cor, nota) {
  var td = 'background-color:' + cor + ';border:' + FS.bordaSec + ';padding:3.5pt 6pt;';
  return '<p style="margin:9pt 0 0;font-size:2pt">&nbsp;</p>' +
    '<table style="' + FS.tabela + '"><tr>' +
    '<td bgcolor="' + cor + '" style="' + td + 'font-size:9.5pt;font-weight:bold;letter-spacing:0.5pt">' +
      (num ? num + '&nbsp;&nbsp;' : '') + titulo.toUpperCase() + '</td>' +
    (nota ? '<td bgcolor="' + cor + '" style="' + td + 'text-align:right;font-size:8.5pt;font-style:italic;color:#c62828">' + nota + '</td>' : '') +
    '</tr></table>';
}

/* Tabela com cabeçalho de colunas (Sacramentos, Pais). */
function fichaTabela(colunas, larguras, linhas) {
  var th = 'border:' + FS.borda + ';padding:2.5pt 5pt;text-align:left;font-weight:normal;' + FS.rotulo;
  var h = '<table style="' + FS.tabela + '"><tr>';
  colunas.forEach(function (c, i) { h += '<td style="width:' + larguras[i] + '%;' + th + '">' + (c || '&nbsp;') + '</td>'; });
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

function fichaCabecalho(logos) {
  var img = function (src, t) { return src ? '<img src="' + src + '" width="' + t + '" height="' + t + '" style="width:' + t + 'pt;height:' + t + 'pt">' : ''; };
  return '<table style="' + FS.tabela + '"><tr>' +
    '<td style="width:20%;vertical-align:middle">' + img(logos.paroquia, 62) + '</td>' +
    '<td style="vertical-align:middle">' +
      '<p style="margin:0;font-size:12pt">' + PAROQUIA.diocese + '</p>' +
      '<p style="margin:3pt 0 0;font-size:14pt;font-weight:bold">' + PAROQUIA.nome + '</p>' +
      '<p style="margin:0;font-size:8.5pt">CNPJ: ' + PAROQUIA.cnpj + '</p></td>' +
    '<td style="width:20%;vertical-align:middle;text-align:right">' + img(logos.diocese, 58) + '</td>' +
    '</tr></table>';
}

function renderFicha(d, logos) {
  d = d || {};
  logos = logos || {};
  var nat = function (n, uf) { return [n, uf].filter(function (x) { return x; }).join(' / '); };

  var h = '<div style="' + FS.fonte + 'color:#111111">';

  // ---------- Cabeçalho ----------
  h += fichaCabecalho(logos);
  h += '<table style="' + FS.tabela + 'margin-top:6pt"><tr>' +
       '<td style="border-bottom:1.2pt solid #000000;padding:0 0 4pt;vertical-align:bottom">' +
         '<p style="margin:0;font-size:16pt;font-weight:bold">Inscrição de Crisma</p></td>' +
       '<td style="border-bottom:1.2pt solid #000000;padding:0 0 4pt;vertical-align:bottom;text-align:right;font-size:8pt;color:#555555">' +
         (d.comunidade ? 'Comunidade: <b style="font-size:10.5pt;color:#111111">' + fichaEsc(d.comunidade) + '</b><br>' : '') +
         (d.protocolo ? 'Inscrição online nº ' + fichaEsc(d.protocolo) : '') +
         (d.enviado_em ? ' · ' + fichaEsc(d.enviado_em) : '') +
       '</td></tr></table>';

  // ---------- 1. Crismando ----------
  h += fichaSecao('1', 'Crismando', FS.corSecao);
  h += fichaLinha([fichaCx('Nome completo', d.nome, 78), fichaCx('Sexo', fichaSexo(d.sexo), 22)]);
  h += fichaLinha([fichaCx('Data de nascimento', fichaData(d.nascimento), 24), fichaCx('Idade', fichaIdade(d.nascimento), 14),
                   fichaCx('Naturalidade', d.naturalidade, 48), fichaCx('UF', d.naturalidade_uf, 14)]);
  h += fichaLinha([fichaCx('Telefone / WhatsApp', d.telefone, 100)]);
  h += fichaLinha([fichaCx('Endereço', d.endereco, 70), fichaCx('Nº', d.numero, 12), fichaCx('CEP', d.cep, 18)]);
  h += fichaLinha([fichaCx('Bairro', d.bairro, 48), fichaCx('Cidade', d.cidade, 38), fichaCx('UF', d.uf, 14)]);

  // ---------- 2. Sacramentos ----------
  h += fichaSecao('2', 'Sacramentos', FS.corSecao);
  h += fichaTabela(['', 'Recebeu?', 'Diocese', 'Paróquia'], [22, 14, 32, 32], [
    ['Batismo', fichaSimNao(d.batizado), d.batismo_diocese, d.batismo_paroquia],
    ['1ª Eucaristia', fichaSimNao(d.comunhao), d.comunhao_diocese, d.comunhao_paroquia]
  ]);

  // ---------- 3. Pais ----------
  h += fichaSecao('3', 'Pais', FS.corSecao);
  h += fichaTabela(['', 'Pai', 'Mãe'], [22, 39, 39], [
    ['Nome', d.pai_nome, d.mae_nome],
    ['Estado civil', d.pai_estado_civil, d.mae_estado_civil],
    ['Naturalidade / UF', nat(d.pai_naturalidade, d.pai_uf), nat(d.mae_naturalidade, d.mae_uf)],
    ['É crismado(a)?', fichaSimNao(d.pai_crismado), fichaSimNao(d.mae_crismado)]
  ]);

  // ---------- Uso da paróquia ----------
  h += fichaSecao('', 'Uso da paróquia', FS.corParoquia, 'Preenchimento exclusivo da paróquia / comunidades');
  h += fichaLinha([fichaCx('Padrinho / Madrinha', d.padrinho, 100)]);
  h += fichaLinha([fichaCx('Celebrante', d.celebrante, 50), fichaCx('Local', d.local, 30), fichaCx('Data', d.data_celebracao, 20)]);
  h += fichaLinha([fichaCx('Livro', d.livro, 34), fichaCx('Folha', d.folha, 33), fichaCx('Número', d.numero_registro, 33)]);
  h += fichaLinha([fichaCx('Início da preparação', d.inicio_preparacao, 25), fichaCx('Fim da preparação', d.fim_preparacao, 25),
                   fichaCx('Catequista', d.catequista, 50)]);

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
  return '<html><head><meta charset="utf-8"><style>@page{size:A4;margin:26pt 34pt}body{margin:0}</style></head><body>' +
         renderFicha(d, logos) + '</body></html>';
}

if (typeof module !== 'undefined') module.exports = { renderFicha: renderFicha, fichaDocumento: fichaDocumento };
