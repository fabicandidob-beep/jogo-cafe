/**
 * Backend do jogo "Destino: Cliente · O resgate da bagagem" (Kickoff DSC 2027) — Google Planilhas + Apps Script.
 *
 * O que faz:
 *  - Sorteio controlado: distribui as pessoas em blocos de 10 (2 de cada jornada),
 *    garantindo 14 por jornada quando entram 70 pessoas.
 *  - Registra cada participante e as respostas da pesquisa na aba "Participantes".
 *  - Entrega um número da sorte único e sequencial (001, 002, ...) para cada pessoa.
 *  - Entrega o resumo por jornada para o painel do facilitador.
 *
 * Como instalar (10 minutos):
 *  1. Crie uma planilha nova no Google Planilhas.
 *  2. Menu Extensões > Apps Script. Apague o conteúdo e cole este arquivo inteiro. Salve.
 *  3. Clique em Implantar > Nova implantação > tipo "App da Web".
 *     Executar como: "Eu". Quem pode acessar: "Qualquer pessoa". Implantar e autorizar.
 *  4. Copie o endereço que termina em /exec e cole em backendUrl, no início do arquivo do jogo.
 *  5. Antes do evento (depois dos testes), selecione a função zerarEvento e clique em Executar.
 *     Isso apaga os testes e reinicia a numeração da sorte em 001.
 *  Atualizando de uma versão anterior? Cole o arquivo, salve e use Implantar > Gerenciar implantações >
 *  editar > Nova versão. A coluna numero_sorte é criada sozinha.
 */

var JORNADAS = ['A', 'B', 'C', 'D', 'E'];
var POR_BLOCO = 2; // vagas de cada jornada em cada bloco de 10
var CAB = ['id', 'nome', 'jornada', 'teste', 'entrada', 'conclusao', 'segundos', 'etapa_max', 'concluiu',
  'tentativas', 'ajuda', 'satisfacao', 'esforco', 'sabe_proximo', 'tentaria', 'palavra', 'frase', 'numero_sorte'];
var COL_NUMERO = CAB.length; // coluna (1-based) do número da sorte

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var d = JSON.parse(e.postData.contents || '{}');
    if (d.acao === 'entrar') return saida(entrar(d));
    if (d.acao === 'concluir') return saida(concluir(d));
    if (d.acao === 'resumo') return saida(resumo());
    return saida({ erro: 'acao desconhecida' });
  } catch (err) {
    return saida({ erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return saida(resumo()); }

function saida(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function aba() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('Participantes');
  if (!sh) { sh = ss.insertSheet('Participantes'); sh.appendRow(CAB); sh.setFrozenRows(1); }
  if (sh.getRange(1, COL_NUMERO).getValue() !== 'numero_sorte') sh.getRange(1, COL_NUMERO).setValue('numero_sorte');
  return sh;
}

function embaralhar(a) {
  for (var i = a.length - 1; i > 0; i--) { var j = Math.floor(Math.random() * (i + 1)); var t = a[i]; a[i] = a[j]; a[j] = t; }
  return a;
}

function proximaJornada() {
  var props = PropertiesService.getScriptProperties();
  var fila = JSON.parse(props.getProperty('fila') || '[]');
  if (!fila.length) {
    for (var b = 0; b < 7; b++) {
      var bloco = [];
      JORNADAS.forEach(function (j) { for (var i = 0; i < POR_BLOCO; i++) bloco.push(j); });
      fila = fila.concat(embaralhar(bloco));
    }
  }
  var j = fila.shift();
  props.setProperty('fila', JSON.stringify(fila));
  return j;
}

function entrar(d) {
  var teste = !!d.teste;
  var jornada = (teste && JORNADAS.indexOf(d.jornada) >= 0) ? d.jornada : proximaJornada();
  var id = Utilities.getUuid().slice(0, 8);
  var props = PropertiesService.getScriptProperties();
  var numero = Number(props.getProperty('sorte') || 0) + 1;
  props.setProperty('sorte', String(numero));
  var linha = CAB.map(function () { return ''; });
  linha[0] = id; linha[1] = String(d.nome || '').slice(0, 60); linha[2] = jornada; linha[3] = teste; linha[4] = new Date();
  linha[COL_NUMERO - 1] = numero;
  aba().appendRow(linha);
  return { ok: true, id: id, jornada: jornada, numero: numero };
}

function concluir(d) {
  var sh = aba();
  var r = d.respostas || {};
  var valores = [d.id, String(d.nome || '').slice(0, 60), d.jornada, !!d.teste, d.inicio ? new Date(d.inicio) : '', new Date(),
    d.segundos, d.etapa_max, !!d.concluiu, d.tentativas, d.ajuda,
    r.satisfacao, r.esforco, r.sabe_proximo, r.tentaria, String(r.palavra || '').slice(0, 30), String(d.frase || '').slice(0, 200)];
  var achou = d.id ? sh.getRange('A:A').createTextFinder(String(d.id)).matchEntireCell(true).findNext() : null;
  if (achou) sh.getRange(achou.getRow(), 1, 1, valores.length).setValues([valores]);
  else { valores.push(d.numero || ''); sh.appendRow(valores); }
  return { ok: true };
}

function resumo() {
  var dados = aba().getDataRange().getValues();
  var col = {}; CAB.forEach(function (c, i) { col[c] = i; });
  var acc = {}, sorteio = [];
  JORNADAS.forEach(function (j) { acc[j] = { entraram: 0, responderam: 0, sat: 0, esf: 0, prox: 0, tent: 0, conc: 0, tents: 0, pal: {} }; });
  for (var i = 1; i < dados.length; i++) {
    var l = dados[i], j = l[col.jornada];
    if (!acc[j] || l[col.teste] === true || l[col.teste] === 'TRUE') continue;
    var a = acc[j];
    a.entraram++;
    if (l[col.numero_sorte] !== '' && l[col.numero_sorte] !== null && l[col.numero_sorte] !== undefined)
      sorteio.push({ numero: Number(l[col.numero_sorte]), nome: String(l[col.nome] || '').trim().split(/\s+/)[0] });
    if (l[col.satisfacao] === '' || l[col.satisfacao] === null) continue;
    a.responderam++;
    a.sat += Number(l[col.satisfacao]); a.esf += Number(l[col.esforco]);
    if (l[col.sabe_proximo] === 'Sim') a.prox++;
    if (l[col.tentaria] === 'Tentaria de novo' || l[col.tentaria] === 'Voaria de novo') a.tent++;
    if (l[col.concluiu] === true || l[col.concluiu] === 'TRUE') a.conc++;
    a.tents += Number(l[col.tentativas]) || 0;
    var p = String(l[col.palavra] || '').trim().toLowerCase();
    if (p) a.pal[p] = (a.pal[p] || 0) + 1;
  }
  var out = {};
  JORNADAS.forEach(function (j) {
    var a = acc[j], n = a.responderam;
    out[j] = {
      entraram: a.entraram, responderam: n,
      satisfacao: n ? a.sat / n : null, esforco: n ? a.esf / n : null,
      sabe_proximo: n ? a.prox / n : null, tentaria: n ? a.tent / n : null,
      concluiu: n ? a.conc / n : null, tentativas: n ? a.tents / n : null,
      palavras: Object.keys(a.pal).sort(function (x, y) { return a.pal[y] - a.pal[x]; }).slice(0, 3)
    };
  });
  return { ok: true, jornadas: out, sorteio: sorteio };
}

/** Rode antes do evento: apaga participantes, reinicia o sorteio de jornadas e a numeração da sorte. */
function zerarEvento() {
  PropertiesService.getScriptProperties().deleteProperty('fila');
  PropertiesService.getScriptProperties().deleteProperty('sorte');
  var sh = aba();
  if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
}
