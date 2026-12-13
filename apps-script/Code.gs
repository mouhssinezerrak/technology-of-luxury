/**
 * THE TECHNOLOGY OF LUXURY: registrations and confirmation email.
 *
 * Works with the "Technology of Luxury - Registrations" spreadsheet
 * (tabs DASHBOARD, REGISTRATIONS, SETTINGS).
 *
 * 1. In the spreadsheet: Extensions > Apps Script. Paste this file. Save.
 * 2. Choose "testEmail" and click Run, then authorize it.
 * 3. Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 *    Already deployed? Deploy > Manage deployments > pencil > Version: New version > Deploy.
 *    The web app address stays the same, so the site keeps working.
 *
 * For now this sends the confirmation only. The reminder columns
 * (1 week, 1 day, 1 hour before) stay empty until the next step.
 */

const TEMPLATE_URL = 'https://mouhssinezerrak.github.io/technology-of-luxury/email/attendee-confirmation.html';
const SENDER_NAME = 'The Technology of Luxury';
const ZOOM_LINK_DEFAULT = 'https://zoom.us/j/REPLACE_WITH_THE_REAL_LINK';
// Gets a hidden copy of every email, always. The SETTINGS BCC row can add one more address.
const ALWAYS_BCC = 'mouhssinezerrak@gmail.com';

const REG = 'REGISTRATIONS';
const HEAD_ROW = 4;      // the navy header row
const FIRST_ROW = 5;     // first attendee row
// Columns: A ID, B Full name, C First name, D Email, E Role, F Organization,
//          G Registered at, H Notes, I Confirmation sent, J 1 week, K 1 day, L 1 hour, M Status
// Confirmation and reminder cells hold the date and time each email went out.
const COL = { email: 4, notes: 8, confirmation: 9, week: 10, day: 11, hour: 12, status: 13 };

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Technology of Luxury')
    .addItem('Send me a test email', 'testEmail')
    .addToUi();
}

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
    if (!name || !/^\S+@\S+\.\S+$/.test(email)) return json_({ ok: false, error: 'missing name or email' });

    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(REG);
    const row = nextRow_(sh);
    const used = row - FIRST_ROW;
    const emails = used > 0
      ? sh.getRange(FIRST_ROW, COL.email, used, 1).getValues().map(function (r) { return String(r[0]).toLowerCase(); })
      : [];
    const already = emails.indexOf(email) !== -1;

    const first = cap_(name.split(/\s+/)[0]);
    const id = 'REG-2027-' + ('00' + (used + 1)).slice(-3);
    sh.getRange(row, 1, 1, 7).setValues([[id, name, first, email, role, org, new Date()]]);
    sh.getRange(row, COL.status).setValue('REGISTERED');

    if (!already) {
      sendConfirmation_(email, first);
      sh.getRange(row, COL.confirmation).setValue(new Date());
    } else {
      sh.getRange(row, COL.confirmation).setValue('DUPLICATE');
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
  const zoom = zoomLink_();
  // The time stamp asks GitHub for a fresh copy, so edits to the design apply at once.
  const html = UrlFetchApp.fetch(TEMPLATE_URL + '?t=' + Date.now()).getContentText()
    .split('{{FIRST_NAME}}').join(escape_(first))
    .split('{{ZOOM_LINK}}').join(zoom)
    .split(encodeURIComponent('{{ZOOM_LINK}}')).join(encodeURIComponent(zoom));
  const text = 'Your Seat Is Reserved, ' + first + '.\n\n'
    + 'The Technology of Luxury\nThursday, April 15, 2027, 2:00-2:50 PM ET, live on Zoom.\n\n'
    + 'Join on Zoom: ' + zoom + '\n\n'
    + 'With warm regards,\nDr. James Gillespie, Host\nSaint Mary\'s College, Notre Dame, Indiana';
  const msg = {
    to: email,
    subject: 'Your Seat Is Reserved: The Technology of Luxury',
    body: text,
    htmlBody: html,
    name: SENDER_NAME
  };
  const bcc = bcc_();
  if (bcc) msg.bcc = bcc;
  MailApp.sendEmail(msg);
}

/** Sends the confirmation email to you, to check how it looks. */
function testEmail() {
  const me = Session.getActiveUser().getEmail();
  sendConfirmation_(me, 'Test');
  try { SpreadsheetApp.getUi().alert('Test email sent to ' + me); } catch (e) {}
}

/** First empty row after the header, judged by the EMAIL column. */
function nextRow_(sh) {
  const vals = sh.getRange(FIRST_ROW, COL.email, Math.max(sh.getMaxRows() - HEAD_ROW, 1), 1).getValues();
  for (let i = 0; i < vals.length; i++) if (!String(vals[i][0]).trim()) return FIRST_ROW + i;
  sh.insertRowAfter(sh.getMaxRows());
  return sh.getMaxRows();
}

/** The Zoom link from SETTINGS (cell B5), so it can change without editing code. */
function zoomLink_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('SETTINGS');
  const v = s ? String(s.getRange('B5').getValue()).trim() : '';
  return v || ZOOM_LINK_DEFAULT;
}

/** Hidden copies: ALWAYS_BCC, plus the SETTINGS row whose label starts with "BCC" if it holds another address. */
function bcc_() {
  const list = [ALWAYS_BCC];
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('SETTINGS');
  if (s) {
    const rows = s.getRange(1, 1, s.getLastRow(), 2).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (/^BCC/i.test(String(rows[i][0]).trim())) {
        const v = String(rows[i][1]).trim().toLowerCase();
        if (/^\S+@\S+\.\S+$/.test(v) && list.indexOf(v) < 0) list.push(v);
        break;
      }
    }
  }
  return list.join(',');
}

function cap_(w) { return w ? w.charAt(0).toUpperCase() + w.slice(1) : w; }
function clean_(v, max) { return String(v || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, max); }
function escape_(s) { return String(s).replace(/[&<>"']/g, function (c) { return '&#' + c.charCodeAt(0) + ';'; }); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
