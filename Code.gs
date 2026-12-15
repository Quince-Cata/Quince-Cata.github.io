// Vincula este script a la hoja, ejecuta setup() una vez y luego despliega doPost como aplicación web.
const RESPONSE_SHEET_NAME = 'Respuestas';
const RESPONSE_HEADERS = [
  'Fecha de recepción',
  'Nombre',
  'Asistencia',
  'Cantidad de personas',
  'Restricción alimentaria',
  'Canción sugerida',
  'Mensaje'
];

function setup() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) {
    throw new Error('Vincula este proyecto de Apps Script a una hoja de cálculo antes de ejecutar setup().');
  }

  let sheet = spreadsheet.getSheetByName(RESPONSE_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(RESPONSE_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(RESPONSE_HEADERS);
  }

  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', spreadsheet.getId());
}

function doPost(e) {
  const params = e && e.parameter ? e.parameter : {};
  const requestId = String(params.requestId || '');

  try {
    if (!/^[a-zA-Z0-9-]{1,80}$/.test(requestId)) {
      throw new Error('Identificador de envío inválido.');
    }
    if (String(params.website || '').trim()) {
      throw new Error('Envío rechazado.');
    }

    const name = readText_(params, 'guestName', 120, true);
    const attendance = readText_(params, 'attendance', 3, true);
    if (attendance !== 'yes' && attendance !== 'no') {
      throw new Error('Opción de asistencia inválida.');
    }

    let count = '';
    let dietary = '';
    let song = '';
    if (attendance === 'yes') {
      count = readText_(params, 'guestCount', 1, true);
      if (!['1', '2', '3', '4', '5'].includes(count)) {
        throw new Error('Cantidad de asistentes inválida.');
      }
      dietary = readText_(params, 'dietary', 300, false);
      song = readText_(params, 'songRequest', 200, false);
    }
    const message = readText_(params, 'guestMessage', 1000, false);

    const spreadsheetId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    if (!spreadsheetId) {
      throw new Error('La hoja de respuestas todavía no está configurada.');
    }
    const sheet = SpreadsheetApp.openById(spreadsheetId).getSheetByName(RESPONSE_SHEET_NAME);
    if (!sheet) {
      throw new Error(`No se encontró la pestaña "${RESPONSE_SHEET_NAME}".`);
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      sheet.appendRow([
        new Date(),
        asPlainText_(name),
        attendance === 'yes' ? 'Sí' : 'No',
        asPlainText_(count),
        asPlainText_(dietary),
        asPlainText_(song),
        asPlainText_(message)
      ]);
    } finally {
      lock.releaseLock();
    }

    return createResponsePage_({ type: 'rsvp-response', requestId: requestId, ok: true });
  } catch (error) {
    console.error(error && error.stack ? error.stack : error);
    return createResponsePage_({
      type: 'rsvp-response',
      requestId: requestId,
      ok: false,
      message: 'No se pudo guardar la respuesta. Por favor, intenta nuevamente o avisa a la organización.'
    });
  }
}

function readText_(params, key, maxLength, required) {
  const value = String(params[key] || '').trim();
  if (required && !value) {
    throw new Error(`Falta el campo obligatorio "${key}".`);
  }
  if (value.length > maxLength) {
    throw new Error(`El campo "${key}" supera el largo permitido.`);
  }
  return value;
}

function asPlainText_(value) {
  return /^[=+\-@]/.test(value) ? `'${value}` : value;
}

function createResponsePage_(response) {
  const message = JSON.stringify(response).replace(/</g, '\\u003c');
  const html = `<!doctype html><html><body><script>window.top.postMessage(${message}, '*');</script></body></html>`;
  return HtmlService.createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
