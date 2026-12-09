/**
 * Precificação Sanbox — gravação compartilhada para a versão no GitHub Pages.
 *
 * Faz duas coisas: lê as planilhas de origem (sem precisar abri-las por link) e
 * guarda tudo o que os usuários alteram no sistema (ações, ajustes por SKU, parâmetros,
 * categorias, histórico) em uma planilha criada automaticamente na primeira execução.
 *
 * Como publicar: Implantar > Nova implantação > Aplicativo da web,
 * "Executar como: eu" e "Quem pode acessar: qualquer pessoa". Copie o endereço que termina
 * em /exec e cole em CFG.backend no index.html.
 *
 * Atenção: quem tiver esse endereço consegue ler as abas listadas em PLANILHAS e gravar os dados do sistema.
 */
function aba_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('PLANILHA');
  var ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('Precificação Sanbox — dados do sistema');
    props.setProperty('PLANILHA', ss.getId());
    var primeira = ss.getSheets()[0];
    primeira.setName('dados');
    primeira.appendRow(['caminho', 'json', 'atualizado']);
  }
  return ss.getSheetByName('dados');
}

function saida_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Planilhas e abas que o sistema pode ler por aqui. Nenhuma outra planilha ou aba é aceita.
var PLANILHAS = {
  '1Rnd_ls19XaPbZSqlnSChHApkX1jxiNvN7Cx3VHFeTfY': ['Preços de Vendas', 'Meli ME1', 'Comissões'],   // Planilha de Preços - SANBOX
  '1q4DQm2Z0hJGr_FcA5Z7tuMdwkHQUjXUNftH0LyNy5hA': ['Histórico'],                                    // Montagem Negociações Via Varejo
  '1Yyrf-Si0KBe5vNJ0w0NuecEinODww74QulpZ6d4q9ZE': ['Histórico'],                                    // Comissões Negociadas Amazon
  '1sVXUbmE0vAPzSqfFEBoftqWEKT0oD2fOoxz9NHZQ-gI': ['Todos os Produtos'],                            // Peso cubico Com Formula 2.0
  '1d4ORz_TloSJPBq8LZMrbD7YoPZSUFONExKg1heEBFrU': ['tinyerp_produtos', 'tinyerp_estoque_produto'],  // KONDADO - Google Sheets
  '1qXc13_1Om1doX5exy6TCvAJxoRgELjxoTyd-mi_Hf8I': ['Aplicações de Verba']                           // Verbas
};

// Leitura.
//   ?a=all                      -> tudo o que foi gravado no sistema
//   ?a=ler&doc=ID&range=A1      -> valores (como aparecem na tela) de um intervalo de uma das planilhas acima
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.a === 'ler') {
    try {
      var abas = PLANILHAS[p.doc];
      if (!abas) return saida_({ erro: 'planilha não permitida' });
      var m = /^'?([^'!]+)'?!([A-Z]{1,3}\d*:[A-Z]{1,3}\d*)$/.exec(String(p.range || ''));
      if (!m || abas.indexOf(m[1]) < 0) return saida_({ erro: 'aba ou intervalo não permitido' });
      var valores = SpreadsheetApp.openById(p.doc).getRange(String(p.range)).getDisplayValues();
      return saida_({ values: valores });
    } catch (erro) {
      return saida_({ erro: String(erro) });
    }
  }
  var linhas = aba_().getDataRange().getValues();
  linhas.shift();
  return saida_({ rows: linhas.filter(function (r) { return r[0]; }) });
}

// Gravação: { a: "set", p: caminho, v: objeto } substitui (ou cria) a linha daquele caminho.
function doPost(e) {
  var trava = LockService.getScriptLock();
  try {
    trava.waitLock(20000);
    var corpo = JSON.parse(e.postData.contents);
    if (corpo.a !== 'set' || typeof corpo.p !== 'string' || !corpo.p) return saida_({ ok: false, erro: 'pedido inválido' });
    var texto = JSON.stringify(corpo.v);
    if (texto.length > 45000) return saida_({ ok: false, erro: 'registro grande demais' });
    var aba = aba_();
    var caminhos = aba.getRange(1, 1, Math.max(aba.getLastRow(), 1), 1).getValues();
    var linha = -1;
    for (var i = 1; i < caminhos.length; i++) {
      if (caminhos[i][0] === corpo.p) { linha = i + 1; break; }
    }
    var registro = [corpo.p, texto, new Date()];
    if (linha < 0) aba.appendRow(registro);
    else aba.getRange(linha, 1, 1, 3).setValues([registro]);
    return saida_({ ok: true });
  } catch (erro) {
    return saida_({ ok: false, erro: String(erro) });
  } finally {
    try { trava.releaseLock(); } catch (x) {}
  }
}
