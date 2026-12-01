/**
 * Recebe as confirmações do formulário e grava na planilha.
 * Se o mesmo CPF confirmar de novo, a linha é atualizada (não duplica).
 */
const PLANILHA_ID = '1EH1iIl_3tZDwyTtkgUNHtTHqnaPPuJ4o8Ostwpg68MU';
const ABA = 'Confirmações';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = (e && e.parameter) || {};
    const nome = limpar(p.nome, 120);
    const cpf = limpar(p.cpf, 14);
    const whatsapp = limpar(p.whatsapp, 15);
    if (!nome || cpf.replace(/\D/g, '').length !== 11 || whatsapp.replace(/\D/g, '').length < 10) {
      return json({ ok: false });
    }

    const aba = pegarAba();
    const agora = new Date();
    const linhas = aba.getLastRow() > 1 ? aba.getRange(2, 3, aba.getLastRow() - 1, 1).getValues() : [];
    const i = linhas.findIndex(r => String(r[0]) === cpf);

    if (i >= 0) {
      aba.getRange(i + 2, 1, 1, 4).setValues([[agora, nome, cpf, whatsapp]]);
    } else {
      aba.appendRow([agora, nome, cpf, whatsapp]);
    }
    return json({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function pegarAba() {
  const ss = SpreadsheetApp.openById(PLANILHA_ID);
  let aba = ss.getSheetByName(ABA);
  if (!aba) {
    aba = ss.insertSheet(ABA);
    aba.appendRow(['Data/hora', 'Nome completo', 'CPF', 'WhatsApp']);
    aba.setFrozenRows(1);
    aba.getRange('C:D').setNumberFormat('@');
  }
  return aba;
}

// Evita fórmulas injetadas (=, +, -, @) e corta tamanho.
function limpar(v, max) {
  let s = String(v || '').trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Rode uma vez no editor para criar a aba e autorizar o acesso à planilha.
function configurar() {
  pegarAba();
}
