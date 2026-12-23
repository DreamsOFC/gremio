/**
 * @OnlyCurrentDoc
 */

/* Recebe os cadastros da página do Grêmio e grava na aba "Leads".
   Cole em: planilha do Google > Extensões > Apps Script. */
var ABA = 'Leads';
var CABECALHO = ['Data', 'Nome', 'WhatsApp', 'Status', 'Origem', 'Mídia', 'Campanha', 'Anúncio', 'Termo', 'fbclid', 'gclid', 'Possível robô'];

function doPost(e) {
  var trava = LockService.getScriptLock();
  try {
    trava.waitLock(10000);
    var d = JSON.parse(e.postData.contents);
    var nome = texto(d.nome, 100);
    var telefone = String(d.telefone || '').replace(/\D/g, '');
    if (nome.length < 2 || !/^55\d{11}$/.test(telefone)) return resposta({ ok: false, erro: 'dados invalidos' });

    abaLeads().appendRow([
      new Date(), nome, telefone, 'Novo',
      texto(d.utm_source), texto(d.utm_medium), texto(d.utm_campaign), texto(d.utm_content), texto(d.utm_term),
      texto(d.fbclid), texto(d.gclid), d.campo_extra ? 'Sim' : ''
    ]);
    SpreadsheetApp.flush();
    return resposta({ ok: true });
  } catch (err) {
    console.error(err);
    return resposta({ ok: false, erro: 'falha ao salvar' });
  } finally {
    trava.releaseLock();
  }
}

function doGet() {
  return resposta({ servico: 'cadastro Gremio', ativo: true });
}

function abaLeads() {
  var planilha = SpreadsheetApp.getActiveSpreadsheet();
  var aba = planilha.getSheetByName(ABA) || planilha.insertSheet(ABA);
  if (aba.getLastRow() === 0) {
    aba.appendRow(CABECALHO);
    aba.setFrozenRows(1);
    aba.getRange(1, 1, 1, CABECALHO.length).setFontWeight('bold');
  }
  return aba;
}

// O apóstrofo impede que um texto como "=IMPORTXML(...)" vire fórmula na planilha.
function texto(v, max) {
  var s = String(v || '').trim().slice(0, max || 500);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function resposta(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
