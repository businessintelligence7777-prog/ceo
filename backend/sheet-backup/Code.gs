/**
 * Second copy of every registration, in a Google Sheet.
 * The landing page sends each registration here as well as to the main database,
 * so the list survives even if the main database is unavailable.
 *
 * Setup: open a Google Sheet > Extensions > Apps Script > paste this file > Run "setup" once >
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone) >
 * copy the URL ending in /exec into BACKUP_ENDPOINT in index.html.
 */
var SHEET_NAME = 'Registrations';
var HEADERS = ['التاريخ', 'الاسم', 'الجوال', 'utm_source', 'utm_medium', 'utm_campaign', 'utm_content',
  'utm_term', 'click_id', 'referrer', 'الصفحة', 'lead_id', 'الإيميل'];
var LEAD_ID_COL = 12;

function doPost(e) {
  var p = (e && e.parameter) || {};
  var name = clean_(p.name, 120);
  var phone = clean_(p.phone, 20).replace(/[^\d+]/g, '');
  var leadId = clean_(p.lead_id, 64);
  var email = clean_(p.email, 160).toLowerCase();
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) email = '';
  if (name.length < 3 || !/^\+\d{8,15}$/.test(phone)) return json_({ ok: false, error: 'invalid' });

  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var sheet = getSheet_();
    // The page re-sends until it gets through; the same lead_id is written only once.
    if (leadId && columnHas_(sheet, LEAD_ID_COL, leadId)) return json_({ ok: true, duplicate: true });
    sheet.appendRow([new Date(), safe_(name), "'" + phone,
      safe_(clean_(p.utm_source, 100)), safe_(clean_(p.utm_medium, 100)), safe_(clean_(p.utm_campaign, 100)),
      safe_(clean_(p.utm_content, 100)), safe_(clean_(p.utm_term, 100)), safe_(clean_(p.click_id, 200)),
      safe_(clean_(p.referrer, 200)), safe_(clean_(p.page, 200)), safe_(leadId), safe_(email)]);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}

function doGet() { return json_({ ok: true, service: 'masterclass-backup' }); }

/** Run once from the editor to grant permission and create the header row. */
function setup() { getSheet_(); }

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setRightToLeft(true);
  }
  // Sheets created before the email column existed: add the missing header cells (new columns go last).
  if (sheet.getLastColumn() < HEADERS.length) {
    for (var c = sheet.getLastColumn() + 1; c <= HEADERS.length; c++) sheet.getRange(1, c).setValue(HEADERS[c - 1]).setFontWeight('bold');
  }
  return sheet;
}

function columnHas_(sheet, col, value) {
  var last = sheet.getLastRow();
  if (last < 2) return false;
  var values = sheet.getRange(2, col, last - 1, 1).getValues();
  for (var i = 0; i < values.length; i++) if (String(values[i][0]).trim() === value) return true;
  return false;
}

function clean_(v, max) { return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max); }
/** Stops a value being interpreted as a spreadsheet formula. */
function safe_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
