// Vincula este script a la hoja, ejecuta setup() y configurePhotoUploadFolder_(), y despliega doGet/doPost.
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
const PHOTO_UPLOAD_FOLDER_PROPERTY = 'PHOTO_UPLOAD_FOLDER_ID';
const PHOTO_UPLOAD_MAX_FILES = 5;
const PHOTO_UPLOAD_MAX_BYTES = 20 * 1024 * 1024;
const PHOTO_UPLOAD_TOKEN_TTL_SECONDS = 21600;
const PHOTO_UPLOAD_MIME_TYPES = [
  'image/jpeg',
  'image/png',
  'image/webp',
  'image/gif',
  'image/heic',
  'image/heif'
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

function doGet(e) {
  if (!e || !e.parameter || e.parameter.page !== 'photos') {
    return HtmlService.createHtmlOutput('Esta página de Apps Script se usa para recibir fotos desde la invitación.');
  }

  const template = HtmlService.createTemplateFromFile('PhotoUpload');
  const folderId = PropertiesService.getScriptProperties().getProperty(PHOTO_UPLOAD_FOLDER_PROPERTY);
  template.uploadReady = Boolean(folderId);
  template.maxPhotos = PHOTO_UPLOAD_MAX_FILES;
  template.maxPhotoBytes = PHOTO_UPLOAD_MAX_BYTES;
  template.maxPhotoSizeMb = PHOTO_UPLOAD_MAX_BYTES / (1024 * 1024);
  template.uploadToken = '';

  if (template.uploadReady) {
    const uploadToken = Utilities.getUuid();
    CacheService.getScriptCache().put(
      photoUploadCacheKey_(uploadToken),
      '0',
      PHOTO_UPLOAD_TOKEN_TTL_SECONDS
    );
    template.uploadToken = uploadToken;
  }

  return template.evaluate().setTitle('Compartí tus fotos');
}

function configurePhotoUploadFolder_() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'Configurar álbum privado de fotos',
    'Pegá la URL o el ID de una carpeta privada de Google Drive. No la compartas públicamente.',
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const folderId = extractDriveFolderId_(response.getResponseText());
  if (!folderId) {
    throw new Error('No se pudo encontrar el ID de una carpeta en la URL ingresada.');
  }

  const folder = DriveApp.getFolderById(folderId);
  if (folder.getSharingAccess() !== DriveApp.Access.PRIVATE) {
    throw new Error('La carpeta debe estar restringida. Quitá el acceso público o por enlace antes de configurarla.');
  }

  PropertiesService.getScriptProperties().setProperty(PHOTO_UPLOAD_FOLDER_PROPERTY, folderId);
  ui.alert(`La carpeta privada "${folder.getName()}" quedó configurada para recibir fotos.`);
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

function uploadPhoto(photo, uploadToken, website) {
  if (String(website || '').trim()) {
    throw new Error('Envío rechazado.');
  }

  const folderId = PropertiesService.getScriptProperties().getProperty(PHOTO_UPLOAD_FOLDER_PROPERTY);
  if (!folderId) {
    throw new Error('La organización todavía no configuró la carpeta privada para recibir fotos.');
  }
  if (!photo || typeof photo !== 'object') {
    throw new Error('No se recibió una foto válida.');
  }

  const name = readText_(photo, 'name', 180, true);
  const mimeType = readText_(photo, 'mimeType', 40, true).toLowerCase();
  const maxBase64Length = Math.ceil(PHOTO_UPLOAD_MAX_BYTES / 3) * 4;
  const base64 = readText_(photo, 'base64', maxBase64Length, true);
  if (PHOTO_UPLOAD_MIME_TYPES.indexOf(mimeType) === -1) {
    throw new Error('El formato de imagen no está permitido. Usá JPG, PNG, WEBP, GIF o HEIC.');
  }
  if (!/^[A-Za-z0-9+/]+={0,2}$/.test(base64) || base64.length % 4 !== 0) {
    throw new Error('El archivo recibido no tiene un formato válido.');
  }

  const bytes = Utilities.base64Decode(base64);
  if (bytes.length === 0 || bytes.length > PHOTO_UPLOAD_MAX_BYTES) {
    throw new Error('La foto está vacía o supera el máximo de 20 MB.');
  }
  if (!hasValidPhotoSignature_(bytes, mimeType)) {
    throw new Error('El contenido del archivo no coincide con un formato de imagen permitido.');
  }

  const token = String(uploadToken || '');
  if (!/^[a-f0-9-]{36}$/i.test(token)) {
    throw new Error('La sesión de subida venció. Volvé a abrir el formulario desde la invitación.');
  }

  const cacheKey = photoUploadCacheKey_(token);
  reservePhotoUploadSlot_(cacheKey);

  try {
    const folder = DriveApp.getFolderById(folderId);
    if (folder.getSharingAccess() !== DriveApp.Access.PRIVATE) {
      throw new Error('La carpeta dejó de ser privada. Avisale a la organización.');
    }

    const safeName = name
      .replace(/[\x00-\x1f\\/:*?"<>|]/g, '_')
      .trim()
      .slice(0, 140) || 'foto';
    const storedName = `${Utilities.getUuid().slice(0, 8)}_${safeName}`;
    const blob = Utilities.newBlob(bytes, mimeType, storedName);
    folder.createFile(blob);
    return { name: storedName };
  } catch (error) {
    releasePhotoUploadSlot_(cacheKey);
    throw error;
  }
}

function extractDriveFolderId_(value) {
  const text = String(value || '').trim();
  const urlMatch = text.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (urlMatch) {
    return urlMatch[1];
  }
  return /^[a-zA-Z0-9_-]{10,}$/.test(text) ? text : '';
}

function photoUploadCacheKey_(token) {
  return `photo-upload-${token}`;
}

function reservePhotoUploadSlot_(cacheKey) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const uploadedCountValue = cache.get(cacheKey);
    if (uploadedCountValue === null) {
      throw new Error('La sesión de subida venció. Volvé a abrir el formulario desde la invitación.');
    }

    const uploadedCount = Number(uploadedCountValue);
    if (!Number.isInteger(uploadedCount) || uploadedCount >= PHOTO_UPLOAD_MAX_FILES) {
      throw new Error(`Podés subir como máximo ${PHOTO_UPLOAD_MAX_FILES} fotos por formulario.`);
    }

    cache.put(cacheKey, String(uploadedCount + 1), PHOTO_UPLOAD_TOKEN_TTL_SECONDS);
  } finally {
    lock.releaseLock();
  }
}

function releasePhotoUploadSlot_(cacheKey) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const uploadedCountValue = cache.get(cacheKey);
    if (uploadedCountValue === null) return;
    const uploadedCount = Number(uploadedCountValue);
    if (Number.isInteger(uploadedCount) && uploadedCount > 0) {
      cache.put(cacheKey, String(uploadedCount - 1), PHOTO_UPLOAD_TOKEN_TTL_SECONDS);
    }
  } finally {
    lock.releaseLock();
  }
}

function hasValidPhotoSignature_(bytes, mimeType) {
  const byteAt = index => (bytes[index] + 256) % 256;
  const startsWithBytes = expected =>
    bytes.length >= expected.length &&
    expected.every((value, index) => byteAt(index) === value);
  const matchesAscii = (offset, value) =>
    value.split('').every((character, index) =>
      byteAt(offset + index) === character.charCodeAt(0)
    );

  if (mimeType === 'image/jpeg') {
    return startsWithBytes([0xff, 0xd8, 0xff]);
  }
  if (mimeType === 'image/png') {
    return startsWithBytes([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  }
  if (mimeType === 'image/gif') {
    return matchesAscii(0, 'GIF87a') || matchesAscii(0, 'GIF89a');
  }
  if (mimeType === 'image/webp') {
    return matchesAscii(0, 'RIFF') && matchesAscii(8, 'WEBP');
  }
  if (mimeType === 'image/heic' || mimeType === 'image/heif') {
    return matchesAscii(4, 'ftyp') &&
      ['heic', 'heix', 'hevc', 'hevx', 'mif1', 'msf1']
        .some(brand => matchesAscii(8, brand));
  }
  return false;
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
