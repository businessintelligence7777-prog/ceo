/**
 * Second copy of every registration, in a Google Sheet.
 * The landing page sends each registration here as well as to the main database,
 * so the list survives even if the main database is unavailable.
 *
 * This script lives in one spreadsheet (Extensions > Apps Script) and writes into TARGET_ID.
 * Deployed as a Web app (Execute as: Me, Who has access: Anyone); the /exec URL is
 * BACKUP_ENDPOINT in index.html. After editing: Deploy > Manage deployments > edit > New version.
 */
var TARGET_ID = '12tkcedMWVVAyVlqfiA72F3VC1nLNbjKaO-DqMcZt4IE';
var HEADERS = ['التاريخ', 'الاسم', 'الجوال', 'الإيميل', 'utm_source', 'utm_medium', 'utm_campaign', 'utm_content',
  'utm_term', 'click_id', 'referrer', 'الصفحة', 'lead_id'];
var LEAD_ID_COL = 13;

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
    sheet.appendRow([new Date(), safe_(name), "'" + phone, safe_(email),
      safe_(clean_(p.utm_source, 100)), safe_(clean_(p.utm_medium, 100)), safe_(clean_(p.utm_campaign, 100)),
      safe_(clean_(p.utm_content, 100)), safe_(clean_(p.utm_term, 100)), safe_(clean_(p.click_id, 200)),
      safe_(clean_(p.referrer, 200)), safe_(clean_(p.page, 200)), safe_(leadId)]);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}

function doGet() {
  var s = getSheet_();
  return json_({ ok: true, service: 'masterclass-backup', rows: Math.max(0, s.getLastRow() - 1) });
}

/** One-off: copies rows already collected in this spreadsheet's "Registrations" tab into the target sheet. */
function migrate() {
  var old = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Registrations');
  if (!old || old.getLastRow() < 2) return;
  var rows = old.getRange(2, 1, old.getLastRow() - 1, 13).getValues();
  var sheet = getSheet_();
  rows.forEach(function (r) {
    var leadId = String(r[11]).trim();
    if (!r[1] || (leadId && columnHas_(sheet, LEAD_ID_COL, leadId))) return;
    sheet.appendRow([r[0], r[1], "'" + r[2], r[12], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], leadId]);
  });
}

function getSheet_() {
  var sheet = SpreadsheetApp.openById(TARGET_ID).getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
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
