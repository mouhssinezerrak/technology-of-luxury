/**
 * The Technology of Luxury: registrations and confirmation emails.
 *
 * Paste this into the Google Sheet's Apps Script editor
 * (Extensions > Apps Script), fill in the two settings below,
 * then Deploy > New deployment > Web app.
 */

// ---- Settings -------------------------------------------------------------

// The Zoom link attendees should use. Replace before going live.
const ZOOM_LINK = 'https://zoom.us/j/REPLACE_WITH_THE_REAL_LINK';

// The email design, hosted on GitHub. No need to change this.
const TEMPLATE_URL = 'https://mouhssinezerrak.github.io/technology-of-luxury/email/attendee-confirmation.html';

// Name shown as the sender in the attendee's inbox.
const SENDER_NAME = 'The Technology of Luxury';

// ---------------------------------------------------------------------------

const SHEET_NAME = 'Registrations';
const HEADERS = ['Registered at', 'Full name', 'First name', 'Email', 'Role', 'Organization', 'Confirmation sent'];

/** Receives a registration from the website. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = (e && e.parameter) || {};
    const name = clean_(p.name, 120);
    const email = clean_(p.email, 200).toLowerCase();
    const role = clean_(p.role, 120);
    const org = clean_(p.org, 160);

    if (!name || !/^\S+@\S+\.\S+$/.test(email)) {
      return json_({ ok: false, error: 'missing name or email' });
    }

    const sheet = sheet_();
    const first = cap_(name.split(/\s+/)[0]);
    const already = sheet.getRange(2, 4, Math.max(sheet.getLastRow() - 1, 1), 1)
      .getValues().some(function (r) { return String(r[0]).toLowerCase() === email; });

    sheet.appendRow([new Date(), name, first, email, role, org, '']);
    const row = sheet.getLastRow();

    if (!already) {
      sendConfirmation_(email, first);
      sheet.getRange(row, 7).setValue(new Date());
    } else {
      sheet.getRange(row, 7).setValue('Duplicate, not re-sent');
    }
    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/** Sends the designed confirmation email. */
function sendConfirmation_(email, first) {
  const html = UrlFetchApp.fetch(TEMPLATE_URL).getContentText()
    .split('{{FIRST_NAME}}').join(escape_(first))
    .split('{{ZOOM_LINK}}').join(ZOOM_LINK)
    .split(encodeURIComponent('{{ZOOM_LINK}}')).join(encodeURIComponent(ZOOM_LINK));

  const text = 'Your Seat Is Reserved, ' + first + '.\n\n'
    + 'The Technology of Luxury\nThursday, April 15, 2027, 2:00-2:50 PM ET, live on Zoom.\n\n'
    + 'Join on Zoom: ' + ZOOM_LINK + '\n\n'
    + 'With warm regards,\nDr. James Gillespie, Host\nSaint Mary\'s College, Notre Dame, Indiana';

  MailApp.sendEmail({
    to: email,
    subject: 'Your Seat Is Reserved: The Technology of Luxury',
    body: text,
    htmlBody: html,
    name: SENDER_NAME
  });
}

/** Run this once from the editor to send yourself a test email. */
function testEmail() {
  sendConfirmation_(Session.getActiveUser().getEmail(), 'Test');
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sh;
}

function cap_(w) { return w ? w.charAt(0).toUpperCase() + w.slice(1) : w; }
function clean_(v, max) { return String(v || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, max); }
function escape_(s) { return String(s).replace(/[&<>"']/g, function (c) { return '&#' + c.charCodeAt(0) + ';'; }); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
