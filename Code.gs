/**
 * Recebe as confirmações do formulário e grava na planilha.
 * Cada pessoa (convidado e acompanhantes) vira uma linha.
 * Se o mesmo CPF confirmar de novo, a linha é atualizada (não duplica).
 */
const PLANILHA_ID = '1EH1iIl_3tZDwyTtkgUNHtTHqnaPPuJ4o8Ostwpg68MU';
const ABA = 'Confirmações';
const CABECALHO = ['Data/hora', 'Nome completo', 'CPF', 'WhatsApp', 'Acompanhantes', 'Acompanhante de'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = (e && e.parameter) || {};
    const nome = limpar(p.nome, 120);
    const cpf = limpar(p.cpf, 14);
    const whatsapp = limpar(p.whatsapp, 15);
    if (!nome || so(cpf).length !== 11 || so(whatsapp).length < 10) {
      return json({ ok: false });
    }
    const acomp = Math.max(0, Math.min(5, parseInt(p.acompanhantes, 10) || 0));
    const agora = new Date();
    const aba = pegarAba();

    gravar(aba, [agora, nome, cpf, whatsapp, acomp, '']);
    for (let i = 1; i <= acomp; i++) {
      const n = limpar(p['a' + i + '_nome'], 120);
      const c = limpar(p['a' + i + '_cpf'], 14);
      if (n && so(c).length === 11) gravar(aba, [agora, n, c, '', '', nome]);
    }
    return json({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function gravar(aba, linha) {
  const cpfs = aba.getLastRow() > 1 ? aba.getRange(2, 3, aba.getLastRow() - 1, 1).getValues() : [];
  const i = cpfs.findIndex(r => so(String(r[0])) === so(linha[2]));
  if (i >= 0) {
    aba.getRange(i + 2, 1, 1, linha.length).setValues([linha]);
  } else {
    aba.appendRow(linha);
  }
}

function pegarAba() {
  const ss = SpreadsheetApp.openById(PLANILHA_ID);
  let aba = ss.getSheetByName(ABA);
  if (!aba) {
    aba = ss.insertSheet(ABA);
    aba.setFrozenRows(1);
  }
  aba.getRange(1, 1, 1, CABECALHO.length).setValues([CABECALHO]);
  aba.getRange('C:D').setNumberFormat('@');
  return aba;
}

const so = v => String(v || '').replace(/\D/g, '');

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
