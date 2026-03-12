/**
 * Confirma ABA — Google Apps Script Backend
 * ===========================================
 * Cola este código em: Google Sheets > Extensões > Apps Script
 * Publica como Web App (Executar como: Eu | Acesso: Qualquer pessoa)
 * Depois cole a URL no content.js em CFG.SHEETS_URL
 */

const SHEET_NAME = 'Confirmacoes';

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    // Headers
    sheet.getRange(1, 1, 1, 10).setValues([[
      'cargaId', 'cdIntermediario', 'filial',
      'statusRecebimento', 'dataRecebimento', 'usuarioRecebimento',
      'statusEnvio', 'dataEnvio', 'usuarioEnvio',
      'criadoEm'
    ]]);
    sheet.getRange(1, 1, 1, 10).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const acao = data.acao;

    if (acao === 'registrarCarga') {
      return resposta(registrarCarga(data));
    }
    if (acao === 'confirmarRecebimento') {
      return resposta(confirmarRecebimento(data));
    }
    if (acao === 'confirmarEnvioFilial') {
      return resposta(confirmarEnvioFilial(data));
    }
    if (acao === 'listarStatus') {
      return resposta(listarStatus(data));
    }

    return resposta({ ok: false, erro: 'Ação desconhecida: ' + acao });
  } catch (err) {
    return resposta({ ok: false, erro: err.message });
  }
}

function doGet(e) {
  try {
    const acao = (e.parameter || {}).acao || 'listarStatus';
    if (acao === 'listarStatus') {
      return resposta(listarStatus(e.parameter || {}));
    }
    return resposta({ ok: true, msg: 'Confirma ABA backend ativo' });
  } catch (err) {
    return resposta({ ok: false, erro: err.message });
  }
}

/**
 * Registra linhas de uma carga ABA no sheet
 * Recebe: { cargaId, cds: [{ cd, filiais: [123, 456] }] }
 */
function registrarCarga(data) {
  const sheet = getOrCreateSheet();
  const cargaId = String(data.cargaId);
  const agora = new Date().toLocaleString('pt-BR');
  let count = 0;

  // Checa se já existe
  const existing = getAllRows(sheet);
  const existIds = new Set(existing.filter(r => r[0] === cargaId).map(r => r[0] + '-' + r[1] + '-' + r[2]));

  for (const cdInfo of (data.cds || [])) {
    for (const filial of (cdInfo.filiais || [])) {
      const key = cargaId + '-' + cdInfo.cd + '-' + filial;
      if (existIds.has(key)) continue;
      sheet.appendRow([
        cargaId, String(cdInfo.cd), String(filial),
        'PENDENTE', '', '',
        'PENDENTE', '', '',
        agora
      ]);
      count++;
    }
  }

  return { ok: true, registrados: count };
}

/**
 * Confirma recebimento de TODAS as filiais de um CD numa carga
 * Recebe: { cargaId, cd, usuario }
 */
function confirmarRecebimento(data) {
  const sheet = getOrCreateSheet();
  const rows = getAllRows(sheet);
  const agora = new Date().toLocaleString('pt-BR');
  let count = 0;

  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(data.cargaId) &&
        String(rows[i][1]) === String(data.cd) &&
        rows[i][3] === 'PENDENTE') {
      const rowNum = i + 2; // +1 header, +1 zero-index
      sheet.getRange(rowNum, 4).setValue('RECEBIDO');
      sheet.getRange(rowNum, 5).setValue(agora);
      sheet.getRange(rowNum, 6).setValue(data.usuario || '');
      count++;
    }
  }

  // Se não tinha registros, cria e confirma
  if (count === 0 && data.cargaId && data.cd) {
    sheet.appendRow([
      String(data.cargaId), String(data.cd), '—',
      'RECEBIDO', agora, data.usuario || '',
      'PENDENTE', '', '',
      agora
    ]);
    count = 1;
  }

  return { ok: true, confirmados: count };
}

/**
 * Confirma envio de UMA filial específica
 * Recebe: { cargaId, cd, filial, usuario }
 */
function confirmarEnvioFilial(data) {
  const sheet = getOrCreateSheet();
  const rows = getAllRows(sheet);
  const agora = new Date().toLocaleString('pt-BR');
  let found = false;

  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(data.cargaId) &&
        String(rows[i][1]) === String(data.cd) &&
        String(rows[i][2]) === String(data.filial)) {
      const rowNum = i + 2;
      sheet.getRange(rowNum, 7).setValue('ENVIADO');
      sheet.getRange(rowNum, 8).setValue(agora);
      sheet.getRange(rowNum, 9).setValue(data.usuario || '');
      found = true;
      break;
    }
  }

  if (!found) {
    // Cria registro e marca como enviado
    sheet.appendRow([
      String(data.cargaId), String(data.cd), String(data.filial),
      'RECEBIDO', agora, data.usuario || '',
      'ENVIADO', agora, data.usuario || '',
      agora
    ]);
  }

  return { ok: true, filial: data.filial };
}

/**
 * Lista status de confirmações
 * Recebe opcionalmente: { cargaId, cd }
 */
function listarStatus(data) {
  const sheet = getOrCreateSheet();
  const rows = getAllRows(sheet);
  const results = [];

  for (const r of rows) {
    if (data.cargaId && String(r[0]) !== String(data.cargaId)) continue;
    if (data.cd && String(r[1]) !== String(data.cd)) continue;
    results.push({
      cargaId: r[0],
      cd: r[1],
      filial: r[2],
      statusRecebimento: r[3],
      dataRecebimento: r[4],
      usuarioRecebimento: r[5],
      statusEnvio: r[6],
      dataEnvio: r[7],
      usuarioEnvio: r[8],
      criadoEm: r[9]
    });
  }

  return { ok: true, dados: results };
}

function getAllRows(sheet) {
  const last = sheet.getLastRow();
  if (last <= 1) return [];
  return sheet.getRange(2, 1, last - 1, 10).getValues();
}

function resposta(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
