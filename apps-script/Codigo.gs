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
  SpreadsheetApp.getActiveSpreadsheet().toast('Abas Romaneios, Itens e Caixa prontas!');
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
