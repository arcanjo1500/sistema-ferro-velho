/**
 * Sistema Ferro-Velho — backend Google Apps Script
 * Recebe romaneios do app e grava nas abas Romaneios, Itens e Caixa.
 * Veja o README.md desta pasta para o passo a passo de instalação.
 *
 * Token (opcional): defina em Configurações do projeto > Propriedades do script
 * uma propriedade SYNC_TOKEN e cole o mesmo valor nas configurações do app.
 * Se não definir, qualquer pessoa com a URL consegue enviar dados.
 */

var ABA_ROMANEIOS = 'Romaneios';
var ABA_ITENS = 'Itens';
var ABA_CAIXA = 'Caixa';

var CAB_ROMANEIOS = ['UID', 'Ticket', 'Data/Hora', 'Tipo', 'Cliente/Fornecedor', 'Veículo/Placa',
  'Peso total (kg)', 'Valor total (R$)', 'Pagamento', 'Recebido (R$)', 'Troco (R$)', 'Recebido em'];
var CAB_ITENS = ['UID', 'Ticket', 'Data/Hora', 'Tipo', 'Material', 'Peso (kg)', 'Impureza (%)',
  'Preço (R$/kg)', 'Subtotal (R$)'];
var CAB_CAIXA = ['Data/Hora', 'Ticket', 'Tipo', 'Descrição', 'Entrada (R$)', 'Saída (R$)', 'Saldo (R$)', 'UID'];

function doGet(e) {
  return responder({ ok: true, servico: 'ferro-velho', mensagem: 'Backend ativo. Envie romaneios via POST.' });
}

function doPost(e) {
  try {
    var dados = JSON.parse(e.postData.contents);
    var tokenEsperado = PropertiesService.getScriptProperties().getProperty('SYNC_TOKEN');
    if (tokenEsperado && dados.token !== tokenEsperado) {
      return responder({ ok: false, error: 'Token inválido' });
    }
    if (dados.action === 'ping') return responder({ ok: true, pong: true });
    if (dados.action !== 'romaneio' || !dados.ticket) {
      return responder({ ok: false, error: 'Ação desconhecida' });
    }
    var resultado = gravarRomaneio(dados.ticket);
    return responder({ ok: true, duplicate: resultado.duplicate });
  } catch (err) {
    return responder({ ok: false, error: String(err) });
  }
}

/** Rode uma vez no editor para criar as abas com cabeçalho formatado. */
function setup() {
  garantirAba(ABA_ROMANEIOS, CAB_ROMANEIOS);
  garantirAba(ABA_ITENS, CAB_ITENS);
  garantirAba(ABA_CAIXA, CAB_CAIXA);
  setupPainel();
  SpreadsheetApp.getActiveSpreadsheet().toast('Abas Romaneios, Itens, Caixa e Painel prontas!');
}

function gravarRomaneio(t) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var abaR = garantirAba(ABA_ROMANEIOS, CAB_ROMANEIOS);
    var abaI = garantirAba(ABA_ITENS, CAB_ITENS);
    var abaC = garantirAba(ABA_CAIXA, CAB_CAIXA);

    // Deduplica pelo UID (reenvios da fila offline não duplicam)
    if (t.uid && abaR.getLastRow() > 1) {
      var uids = abaR.getRange(2, 1, abaR.getLastRow() - 1, 1).getValues();
      for (var i = 0; i < uids.length; i++) {
        if (String(uids[i][0]) === String(t.uid)) return { duplicate: true };
      }
    }

    var data = t.dateISO ? new Date(t.dateISO) : new Date();
    var total = Number(t.totalPrice) || 0;
    var peso = Number(t.totalWeight) || 0;

    abaR.appendRow([t.uid || '', t.id || '', data, t.type || '', t.client || '', t.vehicle || '',
      peso, total, t.paymentMethod || '', Number(t.paymentReceived) || 0, Number(t.change) || 0, new Date()]);

    (t.items || []).forEach(function (item) {
      abaI.appendRow([t.uid || '', t.id || '', data, t.type || '', item.materialName || '',
        Number(item.weight) || 0, Number(item.impurityPct) || 0,
        Number(item.pricePerKg) || 0, Number(item.subtotal) || 0]);
    });

    // Caixa: VENDA entra dinheiro, COMPRA sai dinheiro
    var entrada = t.type === 'VENDA' ? total : 0;
    var saida = t.type === 'COMPRA' ? total : 0;
    var saldoAnterior = 0;
    if (abaC.getLastRow() > 1) {
      saldoAnterior = Number(abaC.getRange(abaC.getLastRow(), 7).getValue()) || 0;
    }
    var descricao = (t.type === 'VENDA' ? 'Venda' : 'Compra') + ' ticket #' + (t.id || '') +
      (t.client ? ' — ' + t.client : '') + (t.paymentMethod ? ' (' + t.paymentMethod + ')' : '');
    abaC.appendRow([data, t.id || '', t.type || '', descricao, entrada, saida,
      saldoAnterior + entrada - saida, t.uid || '']);

    return { duplicate: false };
  } finally {
    lock.releaseLock();
  }
}

function garantirAba(nome, cabecalho) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var aba = ss.getSheetByName(nome);
  if (!aba) aba = ss.insertSheet(nome);
  if (aba.getLastRow() === 0) {
    aba.appendRow(cabecalho);
    aba.getRange(1, 1, 1, cabecalho.length)
      .setFontWeight('bold').setBackground('#14532d').setFontColor('#ffffff');
    aba.setFrozenRows(1);
    aba.autoResizeColumns(1, cabecalho.length);
  }
  return aba;
}

function responder(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ============================ PAINEL ============================ */

var ABA_PAINEL = 'Painel';
var MATERIAIS_PAINEL = ['Cobre Mel (Nº 1)', 'Cobre Misto', 'Alumínio Geral', 'Metal / Latão',
  'Bateria Usada', 'Sucata / Ferro Misto', 'Inox 304', 'Motor Elétrico', 'Placa Eletrônica',
  'Papelão', 'PET', 'Plástico Duro'];

/**
 * Rode uma vez no editor (função setupPainel) para criar/atualizar a aba
 * Painel. Tudo é fórmula sobre Romaneios/Itens/Caixa: atualiza sozinho a
 * cada romaneio novo, sem precisar rodar de novo. Rodar de novo só
 * reconstrói o layout (não apaga dados das outras abas).
 */
function setupPainel() {
  garantirAba(ABA_ROMANEIOS, CAB_ROMANEIOS);
  garantirAba(ABA_ITENS, CAB_ITENS);
  garantirAba(ABA_CAIXA, CAB_CAIXA);

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var p = ss.getSheetByName(ABA_PAINEL);
  if (!p) p = ss.insertSheet(ABA_PAINEL, 0);
  p.getCharts().forEach(function (g) { p.removeChart(g); });
  p.clear();
  p.setFrozenRows(2);

  var verde = '#14532d', verdeClaro = '#dcfce7', cinza = '#f1f5f9';
  var moeda = '"R$" #,##0.00', kg = '#,##0.000" kg"', inteiro = '#,##0';

  function titulo(celula, texto) {
    p.getRange(celula).setValue(texto).setFontWeight('bold').setFontSize(13)
      .setBackground(verde).setFontColor('#ffffff');
  }
  function cabecalho(intervalo) {
    p.getRange(intervalo).setFontWeight('bold').setBackground(verdeClaro)
      .setHorizontalAlignment('center');
  }

  // ---- Título ----
  p.getRange('A1:H1').merge().setValue('PAINEL — FERRO-VELHO')
    .setFontWeight('bold').setFontSize(16).setBackground(verde).setFontColor('#ffffff')
    .setHorizontalAlignment('center');
  p.getRange('A2').setValue('Atualizado em:').setFontStyle('italic');
  p.getRange('B2').setFormula('=NOW()').setNumberFormat('dd/mm/yyyy hh:mm');
  p.getRange('C2').setValue('Último romaneio:').setFontStyle('italic');
  p.getRange('D2').setFormula('=IFERROR(MAX(Romaneios!C2:C),"—")')
    .setNumberFormat('dd/mm/yyyy hh:mm');
  p.getRange('E2').setValue('Saldo atual do caixa:').setFontWeight('bold');
  p.getRange('F2').setFormula('=IFERROR(LOOKUP(2,1/(Caixa!G2:G<>""),Caixa!G2:G),0)')
    .setNumberFormat(moeda).setFontWeight('bold').setFontSize(13)
    .setBackground(verdeClaro);

  // ---- KPIs hoje / mês ----
  // Romaneios: C=Data, D=Tipo, G=Peso, H=Valor, I=Pagamento
  var hoje = 'Romaneios!$C:$C,">="&TODAY(),Romaneios!$C:$C,"<"&TODAY()+1';
  var mes = 'Romaneios!$C:$C,">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),' +
            'Romaneios!$C:$C,"<"&EDATE(DATE(YEAR(TODAY()),MONTH(TODAY()),1),1)';
  titulo('A4', 'RESUMO');
  p.getRange('B4').setValue('Hoje'); p.getRange('C4').setValue('Este mês');
  cabecalho('A4:C4');
  var kpis = [
    ['Compras (R$)', 'SUMIFS(Romaneios!$H:$H,Romaneios!$D:$D,"COMPRA",', moeda],
    ['Vendas (R$)', 'SUMIFS(Romaneios!$H:$H,Romaneios!$D:$D,"VENDA",', moeda],
    ['Resultado vendas − compras (R$)', null, moeda],
    ['Romaneios (qtd)', 'COUNTIFS(Romaneios!$D:$D,"<>",', inteiro],
    ['Kg comprado', 'SUMIFS(Romaneios!$G:$G,Romaneios!$D:$D,"COMPRA",', kg],
    ['Kg vendido', 'SUMIFS(Romaneios!$G:$G,Romaneios!$D:$D,"VENDA",', kg],
    ['Ticket médio de compra (R$)', null, moeda],
    ['Ticket médio de venda (R$)', null, moeda]
  ];
  kpis.forEach(function (k, i) {
    var linha = 5 + i;
    p.getRange(linha, 1).setValue(k[0]);
    if (k[1]) {
      p.getRange(linha, 2).setFormula('=' + k[1] + hoje + ')').setNumberFormat(k[2]);
      p.getRange(linha, 3).setFormula('=' + k[1] + mes + ')').setNumberFormat(k[2]);
    }
    if (i % 2 === 0) p.getRange(linha, 1, 1, 3).setBackground(cinza);
  });
  // Resultado = vendas − compras; ticket médio = valor ÷ qtd do tipo
  ['B', 'C'].forEach(function (col) {
    p.getRange(col + '7').setFormula('=' + col + '6-' + col + '5').setNumberFormat(moeda)
      .setFontWeight('bold');
  });
  p.getRange('B11').setFormula('=IFERROR(B5/COUNTIFS(Romaneios!$D:$D,"COMPRA",' + hoje + '),0)')
    .setNumberFormat(moeda);
  p.getRange('C11').setFormula('=IFERROR(C5/COUNTIFS(Romaneios!$D:$D,"COMPRA",' + mes + '),0)')
    .setNumberFormat(moeda);
  p.getRange('B12').setFormula('=IFERROR(B6/COUNTIFS(Romaneios!$D:$D,"VENDA",' + hoje + '),0)')
    .setNumberFormat(moeda);
  p.getRange('C12').setFormula('=IFERROR(C6/COUNTIFS(Romaneios!$D:$D,"VENDA",' + mes + '),0)')
    .setNumberFormat(moeda);

  // ---- Pagamento no mês (Pix x Dinheiro) ----
  titulo('E4', 'PAGAMENTO NO MÊS');
  p.getRange('F4').setValue('Compras'); p.getRange('G4').setValue('Vendas');
  cabecalho('E4:G4');
  ['Pix', 'Dinheiro'].forEach(function (forma, i) {
    var linha = 5 + i;
    p.getRange(linha, 5).setValue(forma);
    p.getRange(linha, 6).setFormula('=SUMIFS(Romaneios!$H:$H,Romaneios!$D:$D,"COMPRA",' +
      'Romaneios!$I:$I,"' + forma + '",' + mes + ')').setNumberFormat(moeda);
    p.getRange(linha, 7).setFormula('=SUMIFS(Romaneios!$H:$H,Romaneios!$D:$D,"VENDA",' +
      'Romaneios!$I:$I,"' + forma + '",' + mes + ')').setNumberFormat(moeda);
  });
  p.getRange('E8').setValue('Caixa hoje — entradas').setFontWeight('bold');
  p.getRange('F8').setFormula('=SUMIFS(Caixa!$E:$E,Caixa!$A:$A,">="&TODAY(),Caixa!$A:$A,"<"&TODAY()+1)')
    .setNumberFormat(moeda);
  p.getRange('E9').setValue('Caixa hoje — saídas').setFontWeight('bold');
  p.getRange('F9').setFormula('=SUMIFS(Caixa!$F:$F,Caixa!$A:$A,">="&TODAY(),Caixa!$A:$A,"<"&TODAY()+1)')
    .setNumberFormat(moeda);

  // ---- Últimos 7 dias (tabela + gráfico) ----
  titulo('A14', 'ÚLTIMOS 7 DIAS');
  p.getRange('A15').setValue('Dia'); p.getRange('B15').setValue('Compras (R$)');
  p.getRange('C15').setValue('Vendas (R$)'); p.getRange('D15').setValue('Resultado (R$)');
  cabecalho('A15:D15');
  for (var d = 0; d < 7; d++) {
    var l = 16 + d, desloc = 6 - d;
    p.getRange(l, 1).setFormula('=TODAY()-' + desloc).setNumberFormat('ddd dd/mm');
    var dia = 'Romaneios!$C:$C,">="&$A' + l + ',Romaneios!$C:$C,"<"&$A' + l + '+1';
    p.getRange(l, 2).setFormula('=SUMIFS(Romaneios!$H:$H,Romaneios!$D:$D,"COMPRA",' + dia + ')')
      .setNumberFormat(moeda);
    p.getRange(l, 3).setFormula('=SUMIFS(Romaneios!$H:$H,Romaneios!$D:$D,"VENDA",' + dia + ')')
      .setNumberFormat(moeda);
    p.getRange(l, 4).setFormula('=C' + l + '-B' + l).setNumberFormat(moeda);
  }

  // ---- Kg e valor por material (mês e total) ----
  // Itens: C=Data, D=Tipo, E=Material, F=Peso, I=Subtotal
  var iniMat = 24;
  titulo('A' + iniMat, 'POR MATERIAL');
  var cabMat = ['Material', 'Kg compra (mês)', 'Kg venda (mês)', 'Valor compra (mês)',
    'Valor venda (mês)', 'Kg compra (total)', 'Kg venda (total)', '_ordem'];
  cabMat.forEach(function (c, i) { p.getRange(iniMat + 1, 1 + i).setValue(c); });
  cabecalho('A' + (iniMat + 1) + ':G' + (iniMat + 1));
  var mesItens = 'Itens!$C:$C,">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),' +
                 'Itens!$C:$C,"<"&EDATE(DATE(YEAR(TODAY()),MONTH(TODAY()),1),1)';
  MATERIAIS_PAINEL.forEach(function (mat, i) {
    var l = iniMat + 2 + i;
    p.getRange(l, 1).setValue(mat);
    function soma(coluna, tipo, periodo) {
      return '=SUMIFS(Itens!$' + coluna + ':$' + coluna + ',Itens!$E:$E,$A' + l +
        ',Itens!$D:$D,"' + tipo + '"' + (periodo ? ',' + periodo : '') + ')';
    }
    p.getRange(l, 2).setFormula(soma('F', 'COMPRA', mesItens)).setNumberFormat(kg);
    p.getRange(l, 3).setFormula(soma('F', 'VENDA', mesItens)).setNumberFormat(kg);
    p.getRange(l, 4).setFormula(soma('I', 'COMPRA', mesItens)).setNumberFormat(moeda);
    p.getRange(l, 5).setFormula(soma('I', 'VENDA', mesItens)).setNumberFormat(moeda);
    p.getRange(l, 6).setFormula(soma('F', 'COMPRA', '')).setNumberFormat(kg);
    p.getRange(l, 7).setFormula(soma('F', 'VENDA', '')).setNumberFormat(kg);
    // Chave de ordenação do ranking (kg do mês + desempate pela linha)
    p.getRange(l, 8).setFormula('=B' + l + '+C' + l + '+ROW()/1000000000');
    if (i % 2 === 0) p.getRange(l, 1, 1, 7).setBackground(cinza);
  });
  var fimMat = iniMat + 1 + MATERIAIS_PAINEL.length;
  p.hideColumns(8); // coluna auxiliar do ranking

  // ---- Top 5 materiais do mês (por kg) ----
  var iniTop = fimMat + 2;
  titulo('A' + iniTop, 'TOP 5 MATERIAIS DO MÊS (KG)');
  p.getRange('A' + (iniTop + 1)).setValue('#');
  p.getRange('B' + (iniTop + 1)).setValue('Material');
  p.getRange('C' + (iniTop + 1)).setValue('Kg no mês');
  p.getRange('D' + (iniTop + 1)).setValue('Valor no mês (R$)');
  cabecalho('A' + (iniTop + 1) + ':D' + (iniTop + 1));
  for (var t = 1; t <= 5; t++) {
    var lt = iniTop + 1 + t;
    var faixaOrd = '$H$' + (iniMat + 2) + ':$H$' + fimMat;
    var pos = 'MATCH(LARGE(' + faixaOrd + ',' + t + '),' + faixaOrd + ',0)';
    p.getRange(lt, 1).setValue(t);
    p.getRange(lt, 2).setFormula('=IFERROR(INDEX($A$' + (iniMat + 2) + ':$A$' + fimMat + ',' + pos + '),"—")');
    p.getRange(lt, 3).setFormula('=IFERROR(INDEX($B$' + (iniMat + 2) + ':$B$' + fimMat + ',' + pos +
      ')+INDEX($C$' + (iniMat + 2) + ':$C$' + fimMat + ',' + pos + '),0)').setNumberFormat(kg);
    p.getRange(lt, 4).setFormula('=IFERROR(INDEX($D$' + (iniMat + 2) + ':$D$' + fimMat + ',' + pos +
      ')+INDEX($E$' + (iniMat + 2) + ':$E$' + fimMat + ',' + pos + '),0)').setNumberFormat(moeda);
  }

  // ---- Gráficos nativos ----
  var grafDias = p.newChart().setChartType(Charts.ChartType.COLUMN)
    .addRange(p.getRange('A15:C22')).setNumHeaders(1)
    .setOption('title', 'Compras x Vendas — últimos 7 dias (R$)')
    .setOption('colors', ['#b91c1c', '#15803d'])
    .setPosition(14, 5, 0, 0).build();
  p.insertChart(grafDias);

  var grafMat = p.newChart().setChartType(Charts.ChartType.BAR)
    .addRange(p.getRange('A' + (iniMat + 1) + ':C' + fimMat)).setNumHeaders(1)
    .setOption('title', 'Kg por material no mês — compra x venda')
    .setOption('colors', ['#b91c1c', '#15803d'])
    .setPosition(iniMat, 9, 0, 0).build();
  p.insertChart(grafMat);

  var grafTop = p.newChart().setChartType(Charts.ChartType.PIE)
    .addRange(p.getRange('B' + (iniTop + 1) + ':C' + (iniTop + 6))).setNumHeaders(1)
    .setOption('title', 'Top 5 materiais do mês (kg)')
    .setPosition(iniTop, 6, 0, 0).build();
  p.insertChart(grafTop);

  // ---- Larguras e acabamento ----
  var larguras = [34, 18, 18, 20, 22, 18, 18, 2];
  larguras.forEach(function (w, i) { p.setColumnWidth(i + 1, w * 7); });
  p.setTabColor(verde);
  ss.setActiveSheet(p);
  ss.toast('Painel pronto! Ele atualiza sozinho a cada romaneio.');
}
