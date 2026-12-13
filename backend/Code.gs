/**
 * CEO Business School — Leadership Masterclass registrations
 * Google Apps Script bound to a Google Sheet.
 *
 * What it does on every registration from the landing page:
 *   1. Saves a row in the sheet (name, phone, email, and which ad the person came from).
 *   2. Sends a confirmation email with the date and time to the registrant.
 *
 * Nothing is dropped: the row is saved even when the email cannot be sent, and the last
 * columns say what happened. Run resendFailedEmails() to retry the ones that did not go out.
 *
 * Keep DATE_TEXT / TIME_TEXT identical to CONFIG in index.html.
 */
var SETTINGS = {
  DATE_TEXT: 'الاثنين 14 ديسمبر 2026',
  TIME_TEXT: '7:00 مساءً بتوقيت السعودية · 6:00 مساءً بتوقيت مصر',
  SENDER_NAME: 'CEO Business School',
  EMAIL_SUBJECT: 'تم حجز مقعدك في ماستر كلاس القيادة المجاني',
  SHEET_NAME: 'Registrations'
};

var HEADERS = ['التاريخ', 'الاسم', 'الجوال', 'البريد الإلكتروني',
  'utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'utm_term',
  'click_id', 'referrer', 'الصفحة', 'إيميل التأكيد', 'lead_id'];
var COL = { EMAIL: 4, STATUS: 13, LEAD_ID: 14 };
var STATUS = { SENT: 'تم الإرسال', DUP: 'مكرر - لم يُرسل', QUOTA: 'لم يُرسل - انتهى الحد اليومي', FAIL: 'فشل: ' };

function doPost(e) {
  var p = (e && e.parameter) || {};
  var name = clean_(p.name, 120);
  var phone = clean_(p.phone, 20).replace(/[^\d+]/g, '');
  var email = clean_(p.email, 160).toLowerCase();
  var leadId = clean_(p.lead_id, 64);

  if (name.length < 3 || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email) || !/^\+\d{8,15}$/.test(phone)) {
    return json_({ ok: false, error: 'invalid' });
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var sheet = getSheet_();

    // The page re-sends a registration until it gets through; the same lead_id is saved only once.
    if (leadId && columnHas_(sheet, COL.LEAD_ID, leadId)) return json_({ ok: true, duplicate: true });

    // Save the row first so the data is safe whatever happens to the email.
    var status = columnHas_(sheet, COL.EMAIL, email) ? STATUS.DUP : '';
    sheet.appendRow([new Date(), safe_(name), "'" + phone, safe_(email),
      safe_(clean_(p.utm_source, 100)), safe_(clean_(p.utm_medium, 100)), safe_(clean_(p.utm_campaign, 100)),
      safe_(clean_(p.utm_content, 100)), safe_(clean_(p.utm_term, 100)),
      safe_(clean_(p.click_id, 200)), safe_(clean_(p.referrer, 200)), safe_(clean_(p.page, 200)),
      status || 'جارٍ الإرسال', safe_(leadId)]);
    var row = sheet.getLastRow();

    if (!status) sheet.getRange(row, COL.STATUS).setValue(trySend_(name, email));
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}

function doGet() {
  return json_({ ok: true, service: 'masterclass-registrations' });
}

/** Run this once from the editor (Run ▸ setup) to grant permissions and create the sheet header. */
function setup() {
  getSheet_();
  MailApp.getRemainingDailyQuota();
}

/** Optional: run from the editor to send yourself a sample of the confirmation email. */
function sendTestEmail() {
  sendConfirmation_('اسم تجريبي', Session.getActiveUser().getEmail());
}

/** Run from the editor to retry every confirmation email that did not go out (daily limit or error). */
function resendFailedEmails() {
  var sheet = getSheet_(), last = sheet.getLastRow();
  if (last < 2) return;
  var rows = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  for (var i = 0; i < rows.length; i++) {
    var st = String(rows[i][COL.STATUS - 1]);
    if (st === STATUS.SENT || st === STATUS.DUP) continue;
    var result = trySend_(String(rows[i][1]), String(rows[i][COL.EMAIL - 1]).trim());
    sheet.getRange(i + 2, COL.STATUS).setValue(result);
    if (result === STATUS.QUOTA) return;
  }
}

function trySend_(name, email) {
  if (MailApp.getRemainingDailyQuota() < 1) return STATUS.QUOTA;
  try { sendConfirmation_(name, email); return STATUS.SENT; }
  catch (err) { return STATUS.FAIL + String(err).slice(0, 120); }
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SETTINGS.SHEET_NAME) || ss.insertSheet(SETTINGS.SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setRightToLeft(true);
  }
  return sheet;
}

function columnHas_(sheet, col, value) {
  var last = sheet.getLastRow();
  if (last < 2) return false;
  var values = sheet.getRange(2, col, last - 1, 1).getValues();
  var v = String(value).toLowerCase();
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][0]).toLowerCase().trim() === v) return true;
  }
  return false;
}

function sendConfirmation_(name, email) {
  var n = esc_(name);
  var html =
    '<div dir="rtl" lang="ar" style="margin:0;padding:24px 12px;background:#0b1730;font-family:Tahoma,Arial,sans-serif;line-height:1.8;color:#ffffff">' +
      '<div style="max-width:520px;margin:0 auto;background:#13294b;border-radius:16px;padding:28px 24px;text-align:right">' +
        '<p style="margin:0 0 6px;color:#c9a24a;font-size:14px;font-weight:bold">CEO Business School</p>' +
        '<h1 style="margin:0 0 14px;font-size:24px;line-height:1.5;color:#ffffff">تم حجز مقعدك</h1>' +
        '<p style="margin:0 0 16px;font-size:16px;color:#c8d2e0">أهلًا ' + n + '، تم تسجيلك في ماستر كلاس القيادة المجاني مع د. هاني عيد عبد المجيد.</p>' +
        '<div style="border:1px solid #c9a24a;border-radius:14px;padding:14px 16px;margin:0 0 16px;font-size:16px;font-weight:bold;color:#ffffff">' +
          '<div>' + esc_(SETTINGS.DATE_TEXT) + '</div>' +
          '<div>' + esc_(SETTINGS.TIME_TEXT) + '</div>' +
          '<div>أونلاين</div>' +
        '</div>' +
        '<p style="margin:0;font-size:15px;color:#c8d2e0">انتظر لينك المحاضرة على الإيميل أو الواتساب.</p>' +
      '</div>' +
      '<p style="max-width:520px;margin:14px auto 0;font-size:12px;color:#c8d2e0;text-align:center">وصلتك هذه الرسالة لأنك سجلت في ماستر كلاس القيادة المجاني.</p>' +
    '</div>';

  var text =
    'أهلًا ' + name + '،\n\n' +
    'تم حجز مقعدك في ماستر كلاس القيادة المجاني مع د. هاني عيد عبد المجيد.\n\n' +
    SETTINGS.DATE_TEXT + '\n' + SETTINGS.TIME_TEXT + '\nأونلاين\n\n' +
    'انتظر لينك المحاضرة على الإيميل أو الواتساب.\n\n' +
    'CEO Business School';

  MailApp.sendEmail({ to: email, subject: SETTINGS.EMAIL_SUBJECT, body: text, htmlBody: html, name: SETTINGS.SENDER_NAME });
}

function clean_(v, max) { return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max); }
/** Stops a value being interpreted as a spreadsheet formula. */
function safe_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }
function esc_(v) { return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
