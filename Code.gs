// Vincula este script a la hoja, ejecuta setup() para prepararla o migrarla y luego despliega doPost.
const RESPONSE_SHEET_NAME = 'Respuestas';
const RESPONSE_HEADERS = [
  'Fecha de recepción',
  'Nombre',
  'Cédula de identidad',
  'Asistencia',
  '¿Va en bus?',
  'Restricción alimentaria',
  'Canción sugerida',
  'Mensaje'
];
const PREVIOUS_RESPONSE_HEADERS = [
  'Fecha de recepción',
  'Nombre',
  'Cédula de identidad',
  'Asistencia',
  'Restricción alimentaria',
  'Canción sugerida',
  'Mensaje'
];
const LEGACY_RESPONSE_HEADERS = [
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
  } else {
    const lastColumn = sheet.getLastColumn();
    const currentHeaders = sheet.getRange(1, 1, 1, lastColumn)
      .getDisplayValues()[0]
      .map(value => value.trim());

    if (sameHeaders_(currentHeaders, LEGACY_RESPONSE_HEADERS)) {
      const lastRow = sheet.getLastRow();
      const legacyRows = lastRow > 1
        ? sheet.getRange(2, 1, lastRow - 1, lastColumn).getValues()
        : [];
      const updatedRows = legacyRows.map(row => [
        row[0],
        row[1],
        '',
        row[2],
        '',
        row[4],
        row[5],
        row[6]
      ]);

      sheet.getRange(1, 1, 1, RESPONSE_HEADERS.length).setValues([RESPONSE_HEADERS]);
      if (updatedRows.length > 0) {
        sheet.getRange(2, 1, updatedRows.length, RESPONSE_HEADERS.length).setValues(updatedRows);
      }
    } else if (sameHeaders_(currentHeaders, PREVIOUS_RESPONSE_HEADERS)) {
      const lastRow = sheet.getLastRow();
      const previousRows = lastRow > 1
        ? sheet.getRange(2, 1, lastRow - 1, lastColumn).getValues()
        : [];
      const updatedRows = previousRows.map(row => [
        row[0],
        row[1],
        row[2],
        row[3],
        '',
        row[4],
        row[5],
        row[6]
      ]);

      sheet.getRange(1, 1, 1, RESPONSE_HEADERS.length).setValues([RESPONSE_HEADERS]);
      if (updatedRows.length > 0) {
        sheet.getRange(2, 1, updatedRows.length, RESPONSE_HEADERS.length).setValues(updatedRows);
      }
    } else if (!sameHeaders_(currentHeaders, RESPONSE_HEADERS)) {
      throw new Error('Los encabezados de la pestaña Respuestas no coinciden con el formato esperado. No se modificaron los datos.');
    }
  }

  sheet.getRange('C:C').setNumberFormat('@');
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
    const guestId = readText_(params, 'guestId', 20, true);
    const attendance = readText_(params, 'attendance', 3, true);
    if (attendance !== 'yes' && attendance !== 'no') {
      throw new Error('Opción de asistencia inválida.');
    }

    let bus = '';
    let dietary = '';
    let song = '';
    if (attendance === 'yes') {
      bus = readText_(params, 'bus', 3, true);
      if (bus !== 'yes' && bus !== 'no') {
        throw new Error('Opción de transporte inválida.');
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
        asPlainText_(guestId),
        attendance === 'yes' ? 'Sí' : 'No',
        bus === 'yes' ? 'Sí' : bus === 'no' ? 'No' : '',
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

function sameHeaders_(current, expected) {
  return current.length === expected.length &&
    expected.every((header, index) => current[index] === header);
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
