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

if (typeof module !== 'undefined') module.exports = { renderFicha: renderFicha };
