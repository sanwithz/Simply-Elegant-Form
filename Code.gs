// [ACTION_REQUIRED]: Update with your Google Drive folder ID
const FOLDER_ID = '1x3qWczcxIHN86r9IgC8cLrRy4nWcn4bh';
const SHEET_NAME = 'Submissions';
const MAX_BYTES = 10 * 1024 * 1024;
const ALLOWED_TYPES = ['image/jpeg', 'image/png', 'image/webp', 'application/pdf'];
const ALLOWED_CATEGORIES = ['tuition', 'membership', 'other'];
const ALLOWED_METHODS = ['bank_transfer', 'promptpay'];
const ALLOWED_OPTIONS = ['receipt', 'urgent'];
const SHEET_HEADERS = [
  'Submitted at',
  'Name',
  'Email',
  'File name',
  'File URL',
  'Drive file ID',
  'Category',
  'Payment method',
  'Options',
  'Confirmed'
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Slip Upload')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Run this once in the Apps Script editor to authorize access and create headers.
function setup() {
  getSubmissionSheet_();
  DriveApp.getFolderById(FOLDER_ID).getName();
}

function getSubmissionSheet_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = book.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = book.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(SHEET_HEADERS);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastColumn() < SHEET_HEADERS.length) {
    const startCol = 7;
    const extraHeaders = SHEET_HEADERS.slice(startCol - 1);
    if (sheet.getRange(1, startCol).isBlank()) {
      sheet.getRange(1, startCol, 1, extraHeaders.length).setValues([extraHeaders]);
    }
  }
  return sheet;
}

// Equivalent submission endpoint for Apps Script HTML Service.
// google.script.run calls this server function directly from Index.html.
function submitSlip(payload) {
  const name = String(payload && payload.name || '').trim();
  const email = String(payload && payload.email || '').trim();
  const category = String(payload && payload.category || '').trim();
  const method = String(payload && payload.method || '').trim();
  const rawOptions = Array.isArray(payload && payload.options) ? payload.options : [];
  const options = rawOptions
    .map(function (item) { return String(item || '').trim(); })
    .filter(function (item) { return ALLOWED_OPTIONS.includes(item); });
  const agreed = Boolean(payload && payload.agree);
  const mimeType = String(payload && payload.mimeType || '');
  const originalName = String(payload && payload.fileName || '');
  const base64 = String(payload && payload.base64 || '');

  if (!name || name.length > 100) throw new Error('Enter a valid name.');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || email.length > 254) {
    throw new Error('Enter a valid email address.');
  }
  if (!ALLOWED_CATEGORIES.includes(category)) throw new Error('Select a valid payment category.');
  if (!ALLOWED_METHODS.includes(method)) throw new Error('Choose a valid payment method.');
  if (!agreed) throw new Error('Please confirm the slip details.');
  if (!ALLOWED_TYPES.includes(mimeType)) throw new Error('Unsupported file type.');
  if (!base64) throw new Error('No file was received.');

  let bytes;
  try {
    bytes = Utilities.base64Decode(base64);
  } catch (e) {
    throw new Error('The uploaded file could not be decoded.');
  }
  if (!bytes.length || bytes.length > MAX_BYTES) throw new Error('File must be 10 MB or smaller.');

  const extension = {
    'image/jpeg': '.jpg', 'image/png': '.png',
    'image/webp': '.webp', 'application/pdf': '.pdf'
  }[mimeType];
  const safeBase = originalName.replace(/\.[^.]*$/, '')
    .replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 70) || 'slip';
  const fileName = Date.now() + '_' + safeBase + extension;
  const blob = Utilities.newBlob(bytes, mimeType, fileName);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let file;
  try {
    const sheet = getSubmissionSheet_();
    const folder = DriveApp.getFolderById(FOLDER_ID);
    file = folder.createFile(blob);
    try {
      sheet.appendRow([
        new Date(),
        name,
        email,
        fileName,
        file.getUrl(),
        file.getId(),
        category,
        method,
        options.join(', '),
        'Yes'
      ]);
    } catch (sheetError) {
      file.setTrashed(true); // Avoid an orphaned upload if the Sheet write fails.
      throw sheetError;
    }
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/**
 * Returns saved slip submissions from the sheet, newest first.
 * @returns {Array<Object>} List of submission metadata objects.
 */
function getSubmissions() {
  const sheet = getSubmissionSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const timeZone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const rows = sheet.getRange(2, 1, lastRow - 1, SHEET_HEADERS.length).getValues();
  const items = [];

  for (let i = rows.length - 1; i >= 0; i--) {
    const row = rows[i];
    const fileId = String(row[5] || '').trim();
    if (!fileId) continue;

    const rawDate = row[0];
    const submittedAt = rawDate instanceof Date
      ? Utilities.formatDate(rawDate, timeZone, 'yyyy-MM-dd HH:mm')
      : String(rawDate || '');
    const fileName = String(row[3] || '');

    items.push({
      submittedAt: submittedAt,
      name: String(row[1] || ''),
      email: String(row[2] || ''),
      fileName: fileName,
      fileUrl: String(row[4] || ''),
      fileId: fileId,
      category: String(row[6] || ''),
      method: String(row[7] || ''),
      options: String(row[8] || ''),
      isPdf: /\.pdf$/i.test(fileName)
    });
  }
  return items;
}

/**
 * Returns a base64 data URI preview for a Drive file.
 * @param {string} fileId Drive file ID from the Submissions sheet.
 * @returns {string|null} Base64 data URI or null if unavailable.
 */
function getSlipThumbnail(fileId) {
  const cleanId = String(fileId || '').trim();
  if (!/^[a-zA-Z0-9_-]+$/.test(cleanId)) return null;

  try {
    const file = DriveApp.getFileById(cleanId);
    let blob = file.getThumbnail();
    if (!blob && file.getMimeType().indexOf('image/') === 0 && file.getSize() <= 2 * 1024 * 1024) {
      blob = file.getBlob();
    }
    if (!blob) return null;

    return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
  } catch (e) {
    console.warn('Thumbnail unavailable for file ' + cleanId + ': ' + e.message);
    return null;
  }
}
