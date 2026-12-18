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

// Cópia rápida da última leitura de cada lote, guardada na aba "copia" da planilha de dados.
// A página abre por ela (1 a 2 segundos) e depois pede a leitura direta em segundo plano.
function abaCopia_() {
  var ss = aba_().getParent();
  return ss.getSheetByName('copia') || ss.insertSheet('copia');
}
function linhaCopia_(aba, chave) {
  var achado = aba.getRange('A:A').createTextFinder(chave).matchEntireCell(true).matchCase(true).findNext();
  return achado ? achado.getRow() : 0;
}
function copiaLer_(chave) {
  try {
    var aba = abaCopia_(), linha = linhaCopia_(aba, chave);
    if (!linha) return null;
    var cab = aba.getRange(linha, 2, 1, 3).getValues()[0], partes = Number(cab[1]), tamanho = Number(cab[2]);
    if (!partes || partes + 4 > aba.getMaxColumns()) return null;
    var texto = aba.getRange(linha, 5, 1, partes).getValues()[0].map(function (x) { return String(x).slice(1); }).join('');
    return texto.length === tamanho ? { quando: Number(cab[0]), texto: texto } : null;
  } catch (e) {}
  return null;
}
function copiaGravar_(chave, texto) {
  var trava = LockService.getScriptLock();
  try {
    if (!trava.tryLock(20000)) return;
    SpreadsheetApp.flush();
    var aba = abaCopia_(), pedacos = [];
    for (var c = 0; c < texto.length; c += 45000) pedacos.push('~' + texto.substr(c, 45000));
    if (aba.getMaxColumns() < pedacos.length + 4) aba.insertColumnsAfter(aba.getMaxColumns(), pedacos.length + 4 - aba.getMaxColumns());
    var linha = linhaCopia_(aba, chave);
    if (linha) aba.deleteRow(linha);
    aba.appendRow([chave, Date.now(), pedacos.length, texto.length].concat(pedacos));
    SpreadsheetApp.flush();
  } catch (e) {
  } finally {
    try { trava.releaseLock(); } catch (x) {}
  }
}

// Refaz todas as cópias rápidas lendo direto das planilhas (preço de compra do Kondado incluído).
// Roda sozinha por acionadores de tempo, às 07:00 e às 18:00.
function atualizaCopias() {
  var aba = abaCopia_(), n = aba.getLastRow();
  if (!n) return;
  var chaves = aba.getRange(1, 1, n, 1).getValues().map(function (r) { return String(r[0]); }).filter(function (x) { return x; });
  var abertas = {};
  chaves.forEach(function (chave) {
    try {
      var corte = chave.indexOf('|'), doc = chave.slice(0, corte), pedidos = chave.slice(corte + 1).split('|');
      if (!planilhas_()[doc]) return;
      var planilha = abertas[doc] || (abertas[doc] = SpreadsheetApp.openById(doc));
      copiaGravar_(chave, JSON.stringify(pedidos.map(function (r) { return planilha.getRange(r).getDisplayValues(); })));
    } catch (e) {}
  });
}

function saida_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Base própria do sistema: cópia congelada (só valores) das abas da antiga planilha de preços, guardada na planilha de dados.
// Depois de congelada, o sistema não lê mais a planilha de preços: produtos, preços e comissões vêm daqui e do que é gravado no sistema.
var ORIGEM_BASE = '1Rnd_ls19XaPbZSqlnSChHApkX1jxiNvN7Cx3VHFeTfY';   // usada uma única vez, por congelaBase_
var ABAS_BASE = { 'Preços de Vendas': 'base_pv', 'Meli ME1': 'base_me', 'Comissões': 'base_cm' };

// Copia as três abas para a planilha de dados, como texto. Aba que já existe nunca é sobrescrita.
function congelaBase_() {
  var ss = aba_().getParent(), origem = null, feitas = [];
  Object.keys(ABAS_BASE).forEach(function (nome) {
    var destino = ABAS_BASE[nome];
    if (ss.getSheetByName(destino)) return;
    origem = origem || SpreadsheetApp.openById(ORIGEM_BASE);
    var valores = origem.getSheetByName(nome).getDataRange().getDisplayValues();
    var velha = ss.getSheetByName(destino + '_tmp');
    if (velha) ss.deleteSheet(velha);
    var aba = ss.insertSheet(destino + '_tmp'), lin = valores.length, col = valores[0].length;
    if (aba.getMaxRows() < lin) aba.insertRowsAfter(aba.getMaxRows(), lin - aba.getMaxRows());
    if (aba.getMaxColumns() < col) aba.insertColumnsAfter(aba.getMaxColumns(), col - aba.getMaxColumns());
    if (aba.getMaxRows() > lin) aba.deleteRows(lin + 1, aba.getMaxRows() - lin);
    aba.getRange(1, 1, lin, aba.getMaxColumns()).setNumberFormat('@');
    aba.getRange(1, 1, lin, col).setValues(valores);
    SpreadsheetApp.flush();
    aba.setName(destino);
    feitas.push(destino + ' (' + lin + ' linhas)');
  });
  return { id: ss.getId(), congeladas: feitas, abas: ss.getSheets().map(function (s) { return s.getName(); }) };
}

// Lista de leitura em uso: as planilhas abaixo mais a base própria (na planilha de dados do sistema).
function planilhas_() {
  var p = {}, k;
  for (k in PLANILHAS) p[k] = PLANILHAS[k];
  var id = PropertiesService.getScriptProperties().getProperty('PLANILHA');
  if (id) p[id] = ['base_pv', 'base_me', 'base_cm'];
  return p;
}

// Planilhas e abas que o sistema pode ler por aqui. Nenhuma outra planilha ou aba é aceita.
var PLANILHAS = {
  '1q4DQm2Z0hJGr_FcA5Z7tuMdwkHQUjXUNftH0LyNy5hA': ['Histórico'],                                    // Montagem Negociações Via Varejo
  '1Yyrf-Si0KBe5vNJ0w0NuecEinODww74QulpZ6d4q9ZE': ['Histórico'],                                    // Comissões Negociadas Amazon
  '1sVXUbmE0vAPzSqfFEBoftqWEKT0oD2fOoxz9NHZQ-gI': ['Todos os Produtos'],                            // Peso cubico Com Formula 2.0
  '1d4ORz_TloSJPBq8LZMrbD7YoPZSUFONExKg1heEBFrU': ['tinyerp_produtos', 'tinyerp_estoque_produto'],  // KONDADO - Google Sheets
  '1qXc13_1Om1doX5exy6TCvAJxoRgELjxoTyd-mi_Hf8I': ['Aplicações de Verba'],                          // Verbas
  '1lWzSUhvUaBSs_R23bvPyCICjUuoAc73mUkSzprTGDi4': ['Margem por SKU'],                               // Monitor de Margem GE - Sanbox (SKUs em queima)
  '1b5x0y9dGNyxcn04QHuBr62LrMlbYBl74WKTrAF-0Q08': ['Histórico de Ajustes'],                        // Agente Shopee - Conferência de Preços (promoções)
  '1FmqySohhKUhZhOyPpVa3nfMroAF1NbSDeMSI9bcWWsg': ['🤝 Negociações'],                               // Agente Magalu - Conferência de Preços (negociações)
  '1K5K202hEHvFnVQKDy4TxpODCxEc8eUAajb9wUFAIjUQ': ['Histórico', 'Guide *']                                   // DASH SANBOX & CENTRAL MELIPRO (campanhas e guide do mês do Meli)
};

// Uma aba é aceita se está na lista; "Guide *" aceita as abas de guide de cada mês (Guide Dezembro, Guide Janeiro...).
function abaPermitida_(abas, nome) {
  return abas.some(function (a) { return a === nome || (a.slice(-1) === '*' && nome.indexOf(a.slice(0, -1)) === 0); });
}

// Leitura.
//   ?a=all                      -> tudo o que foi gravado no sistema
//   ?a=ler&doc=ID&range=A1      -> valores (como aparecem na tela) de um intervalo de uma das planilhas acima
//   ?a=lote&doc=ID&ranges=A1|B1 -> vários intervalos da mesma planilha em um pedido só
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.a === 'congelar') {
    try { return saida_(congelaBase_()); } catch (erroC) { return saida_({ erro: String(erroC) }); }
  }
  if (p.a === 'ler') {
    try {
      var abas = planilhas_()[p.doc];
      if (!abas) return saida_({ erro: 'planilha não permitida' });
      var m = /^'?([^'!]+)'?!([A-Z]{1,3}\d*:[A-Z]{1,3}\d*)$/.exec(String(p.range || ''));
      if (!m || !abaPermitida_(abas, m[1])) return saida_({ erro: 'aba ou intervalo não permitido' });
      var valores = SpreadsheetApp.openById(p.doc).getRange(String(p.range)).getDisplayValues();
      return saida_({ values: valores });
    } catch (erro) {
      return saida_({ erro: String(erro) });
    }
  }
  if (p.a === 'lote') {
    try {
      var abasL = planilhas_()[p.doc];
      if (!abasL) return saida_({ erro: 'planilha não permitida' });
      var pedidos = String(p.ranges || '').split('|');
      if (!pedidos.length || pedidos.length > 12) return saida_({ erro: 'lote inválido' });
      for (var i = 0; i < pedidos.length; i++) {
        var mm = /^'?([^'!]+)'?!([A-Z]{1,3}\d*:[A-Z]{1,3}\d*)$/.exec(pedidos[i]);
        if (!mm || !abaPermitida_(abasL, mm[1])) return saida_({ erro: 'aba ou intervalo não permitido' });
      }
      var chave = p.doc + '|' + p.ranges;
      if (!p.fresco) {
        var guardado = copiaLer_(chave);
        if (guardado) return ContentService.createTextOutput('{"copia":true,"quando":' + guardado.quando + ',"values":' + guardado.texto + '}').setMimeType(ContentService.MimeType.JSON);
      }
      var planilha = SpreadsheetApp.openById(p.doc), respostas = [];
      for (var k = 0; k < pedidos.length; k++) respostas.push(planilha.getRange(pedidos[k]).getDisplayValues());
      var texto = JSON.stringify(respostas);
      copiaGravar_(chave, texto);
      return ContentService.createTextOutput('{"quando":' + Date.now() + ',"values":' + texto + '}').setMimeType(ContentService.MimeType.JSON);
    } catch (erroL) {
      return saida_({ erro: String(erroL) });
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
