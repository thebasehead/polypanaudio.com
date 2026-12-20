/**
 * Polypan Audio: signup form backend (Google Apps Script)
 *
 * Paste this whole file into Extensions → Apps Script of your signup Google Sheet,
 * then Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone).
 *
 * Each signup from polypanaudio.com:
 *   1. is added as a row to the "Signups" tab of the Sheet
 *   2. is emailed to you (NOTIFY_EMAIL)
 */

// Where to send the notification. Empty = the Gmail address that owns this script.
const NOTIFY_EMAIL = '';
const SHEET_NAME = 'Signups';

function doPost(e) {
  const p = (e && e.parameter) || {};

  // Spam trap: real visitors never fill this hidden field.
  if (p._honey) return json_({ success: true });

  const email = String(p.email || '').trim().toLowerCase();
  const beta = p.beta === 'Yes' ? 'Yes' : 'No';
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || email.length > 254) {
    return json_({ success: false, message: 'Invalid email' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_();
    const emails = sheet.getLastRow() > 1
      ? sheet.getRange(2, 2, sheet.getLastRow() - 1, 1).getValues().map(r => String(r[0]).toLowerCase())
      : [];
    const existing = emails.indexOf(email);

    if (existing >= 0) {
      // Already signed up: just update the beta answer, no new email.
      sheet.getRange(existing + 2, 3).setValue(beta);
      return json_({ success: true, duplicate: true });
    }

    sheet.appendRow([new Date(), email, beta, String(p.page || '')]);
  } finally {
    lock.releaseLock();
  }

  MailApp.sendEmail({
    to: NOTIFY_EMAIL || Session.getEffectiveUser().getEmail(),
    replyTo: email,
    subject: 'New signup: ' + email + ' (beta: ' + beta + ')',
    body: 'New signup on polypanaudio.com\n\n'
        + 'Email: ' + email + '\n'
        + 'Interested in the beta: ' + beta + '\n\n'
        + 'All signups: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl()
  });

  return json_({ success: true });
}

// Opening the web app URL in a browser shows this, so you can check it is deployed.
function doGet() {
  return json_({ success: true, message: 'Polypan signup endpoint is running' });
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Date', 'Email', 'Beta', 'Page']);
    sheet.setFrozenRows(1);
    sheet.getRange('A1:D1').setFontWeight('bold');
  }
  return sheet;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
