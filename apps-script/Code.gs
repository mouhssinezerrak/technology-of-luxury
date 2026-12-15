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
 * 4. To switch the reminders on: menu Technology of Luxury > Turn on reminders.
 *    It checks every 10 minutes and sends each email once, at the times below.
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
const COL = { email: 4, notes: 8, confirmation: 9, week: 10, day: 11, hour: 12, status: 13, thanks: 14 };
const BASE = 'https://mouhssinezerrak.github.io/technology-of-luxury/email/';

// The sequence. Times are UTC (Eastern Daylight Time is UTC-4 in April).
// window: how long after its time an email may still go out, so a late run never sends a stale reminder.
const SEQUENCE = [
  { key: 'week',   col: 10, at: '2027-04-08T14:00:00Z', windowH: 12,  file: 'reminder-1-week.html', subject: 'ONE WEEK UNTIL THE TECHNOLOGY OF LUXURY' },       // Apr 8, 10:00 AM ET
  { key: 'day',    col: 11, at: '2027-04-14T13:00:00Z', windowH: 10,  file: 'reminder-1-day.html',  subject: 'TOMORROW AT 2:00 PM ET: THE TECHNOLOGY OF LUXURY' }, // Apr 14, 9:00 AM ET
  { key: 'hour',   col: 12, at: '2027-04-15T17:00:00Z', windowH: 0.8, file: 'reminder-1-hour.html', subject: 'STARTING IN ONE HOUR: THE TECHNOLOGY OF LUXURY' },   // Apr 15, 1:00 PM ET
  { key: 'thanks', col: 14, at: '2027-04-16T14:00:00Z', windowH: 24,  file: 'thank-you.html',       subject: 'THANK YOU FOR JOINING US: THE TECHNOLOGY OF LUXURY' } // Apr 16, 10:00 AM ET, the day after
];
// Google Drive folder with one star image per person, named by registration ID (REG-2027-001.jpg).
// The website makes each picture at sign-up; the script saves it here (the folder is created on first use).
// Anyone without an image gets the regular blue header.
const STARS_FOLDER = 'Technology of Luxury stars';

// Test sign-ups: any address that starts with "mouhssinezerrak" (mouhssinezerrak@gmail.com,
// mouhssinezerrak+test1@protonmail.com, and so on) receives all five emails at once, even if it signed up before.
// Set to false before the link goes out, or keep it: it only ever affects your own addresses.
const TEST_SIGNUPS = true;
function isTest_(email) {
  if (!TEST_SIGNUPS) return false;
  if (/^mouhssinezerrak[+@]/i.test(email)) return true;
  // SETTINGS row whose label starts with "TEST": more addresses, separated by commas (for example James's, for a demo).
  try {
    const rows = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('SETTINGS').getRange('A1:B40').getValues();
    for (let i = 0; i < rows.length; i++) {
      if (/^TEST/i.test(String(rows[i][0]).trim())) {
        return String(rows[i][1]).toLowerCase().split(/[\s,;]+/).indexOf(String(email).trim().toLowerCase()) !== -1;
      }
    }
  } catch (e) {}
  return false;
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Technology of Luxury')
    .addItem('Send me a test email', 'testEmail')
    .addItem('Send me all the emails', 'testAllEmails')
    .addSeparator()
    .addItem('Turn on reminders', 'turnOnReminders')
    .addItem('Turn off reminders', 'turnOffReminders')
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
    // Next number after the highest ID in the sheet, so deleting rows never causes a repeat.
    let top = 0;
    if (used > 0) sh.getRange(FIRST_ROW, 1, used, 1).getValues().forEach(function (r) {
      const m = /REG-2027-(\d+)/.exec(String(r[0])); if (m) top = Math.max(top, parseInt(m[1], 10));
    });
    const id = 'REG-2027-' + ('00' + (top + 1)).slice(-3);
    const stars = starsFromSite_(p.stars, id);
    sh.getRange(row, 1, 1, 7).setValues([[id, name, first, email, role, org, new Date()]]);
    sh.getRange(row, COL.status).setValue('REGISTERED');

    if (isTest_(email)) {
      sendAll_(email, first, stars);
      sh.getRange(row, COL.confirmation).setValue(new Date());
      sh.getRange(row, COL.notes).setValue('Test: all 5 emails sent');
    } else if (!already) {
      sendConfirmation_(email, first, stars);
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

/** Fills a template from GitHub and sends it. */
function sendTemplate_(email, first, file, subject, text, opts) {
  opts = opts || {};
  const zoom = zoomLink_();
  // The time stamp asks GitHub for a fresh copy, so edits to the design apply at once.
  let html = UrlFetchApp.fetch(BASE + file + '?t=' + Date.now()).getContentText()
    .split('{{FIRST_NAME}}').join(escape_(first))
    .split('{{ZOOM_LINK}}').join(zoom)
    .split(encodeURIComponent('{{ZOOM_LINK}}')).join(encodeURIComponent(zoom));
  const msg = { to: email, subject: subject, body: text, name: SENDER_NAME };
  if (html.indexOf('{{STARS_IMAGE}}') !== -1) {
    if (opts.stars) { html = html.split('{{STARS_IMAGE}}').join('cid:stars'); msg.inlineImages = { stars: opts.stars.copyBlob().setName('The Technology of Luxury.jpg') }; }
    else html = html.split('{{STARS_IMAGE}}').join(BASE + 'header-blue.png');
  }
  msg.htmlBody = html;
  if (!opts.noBcc) { const bcc = bcc_(); if (bcc) msg.bcc = bcc; }
  MailApp.sendEmail(msg);
}

/** Sends the designed confirmation email. */
function sendConfirmation_(email, first, stars) {
  const zoom = zoomLink_();
  sendTemplate_(email, first, 'attendee-confirmation.html', 'YOUR SEAT IS RESERVED: THE TECHNOLOGY OF LUXURY',
    'Your Seat Is Reserved, ' + first + '.\n\nThe Technology of Luxury\nThursday, April 15, 2027, 2:00-2:50 PM ET, live on Zoom.\n\n'
    + 'Join on Zoom: ' + zoom + '\n\nWith warm regards,\nDr. James Gillespie, Host\nSaint Mary\'s College, Notre Dame, Indiana',
    { stars: stars });
}

/**
 * The name-in-stars picture the website drew at sign-up. Only a small JPEG is accepted.
 * It is saved to the Drive folder (named by registration ID) so the thank-you can use it too.
 */
function starsFromSite_(data, id) {
  try {
    const m = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(String(data || ''));
    if (!m || m[1].length > 400000) return null;
    const bytes = Utilities.base64Decode(m[1]);
    if (bytes.length < 2000 || (bytes[0] & 255) !== 0xFF || (bytes[1] & 255) !== 0xD8) return null;
    const blob = Utilities.newBlob(bytes, 'image/jpeg', id + '.jpg');
    const it = DriveApp.getFoldersByName(STARS_FOLDER);
    const folder = it.hasNext() ? it.next() : DriveApp.createFolder(STARS_FOLDER);
    folder.createFile(blob.copyBlob());
    return blob;
  } catch (e) { console.error(e); return null; }
}

/** Plain-text version of each sequence email, for mail apps that do not show designs. */
function plain_(key, first) {
  const zoom = zoomLink_();
  const sign = '\n\nDr. James Gillespie, Host\nSaint Mary\'s College, Notre Dame, Indiana';
  if (key === 'week') return 'One week until we meet, ' + first + '.\n\nThe Technology of Luxury\nThursday, April 15, 2027, 2:00-2:50 PM ET, live on Zoom.\n\nJoin on Zoom: ' + zoom + '\n\nWarmly,' + sign;
  if (key === 'day') return 'See you tomorrow, ' + first + '.\n\nWe begin tomorrow, Thursday, April 15, at 2:00 PM ET.\n\nJoin on Zoom: ' + zoom + '\n\nUntil tomorrow,' + sign;
  if (key === 'hour') return 'We begin in one hour, ' + first + '.\n\nThe Technology of Luxury starts today at 2:00 PM ET.\n\nJoin on Zoom: ' + zoom + '\n\nSee you shortly,' + sign;
  return 'Thank you for joining us, ' + first + '.\n\nIt was a pleasure to have you with us for The Technology of Luxury.\n\nWith gratitude,' + sign;
}

/** The star image for one person, from the Drive folder, or null. */
function starsFor_(id) {
  try {
    const folders = DriveApp.getFoldersByName(STARS_FOLDER);
    if (!folders.hasNext()) return null;
    const f = folders.next();
    const files = [id + '.jpg', id + '.png'];
    for (let i = 0; i < files.length; i++) { const it = f.getFilesByName(files[i]); if (it.hasNext()) return it.next().getBlob(); }
    return null;
  } catch (e) { return null; }
}

/** Runs at each email's exact time (one trigger per email). Sends each email once, only inside its window.
 *  If anything is left over (daily email limit, time limit, or an error), it tries again 10 minutes later. */
function checkReminders(e) {
  // The trigger that started this run has done its job; remove it so the list stays clean.
  if (e && e.triggerUid) ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getUniqueId() === e.triggerUid) ScriptApp.deleteTrigger(t); });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) { retryReminders_(); return; }
  const t0 = Date.now(); let finished = false;
  try {
    const now = new Date();
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(REG);
    const last = sh.getLastRow(); if (last < FIRST_ROW) return;
    const rows = sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, COL.thanks).getValues();
    const report = [];
    SEQUENCE.forEach(function (step) {
      const at = new Date(step.at), end = new Date(at.getTime() + step.windowH * 3600000);
      if (now < at || now > end) return;
      let sent = 0, left = 0;
      rows.forEach(function (r, i) {
        const email = String(r[COL.email - 1]).trim(), conf = r[COL.confirmation - 1], done = r[step.col - 1], reg = r[6];
        if (!email || conf === 'DUPLICATE' || !(conf instanceof Date) || done) return;   // no email, duplicate, never confirmed, or already sent
        if (/^(Test|Sample)/i.test(String(r[COL.notes - 1]))) return;                   // test sign-ups already got everything; sample rows are not real people
        if (reg instanceof Date && reg > at) return;                                     // signed up after this email's time
        if (MailApp.getRemainingDailyQuota() < 2 || Date.now() - t0 > 270000) { left++; return; } // daily or run-time limit; the retry continues
        const first = String(r[2]).trim() || 'there';
        // You get a hidden copy of the first email of each batch only, so 50 attendees cost 51 sends, not 100.
        const props = PropertiesService.getScriptProperties(), copied = props.getProperty('copied_' + step.key) === '1';
        sendTemplate_(email, first, step.file, step.subject, plain_(step.key, first),
          { noBcc: copied, stars: step.key === 'thanks' ? starsFor_(String(r[0])) : null });
        if (!copied) props.setProperty('copied_' + step.key, '1');
        sh.getRange(FIRST_ROW + i, step.col).setValue(new Date());
        rows[i][step.col - 1] = new Date(); sent++;
      });
      if (sent || left) report.push(step.subject + ': ' + sent + ' sent' + (left ? ', ' + left + ' waiting (daily email limit)' : ''));
    });
    if (report.length) MailApp.sendEmail(ALWAYS_BCC, 'Technology of Luxury: emails sent', report.join('\n') + '\n\nYou received a copy of the first one. Each person\'s send time is in the REGISTRATIONS sheet.');
    finished = !report.some(function (r) { return / waiting /.test(r); });
  } finally {
    lock.releaseLock();
    if (!finished) retryReminders_();
  }
}

/** One more run in 10 minutes, but only while an email is still inside its window. */
function retryReminders_() {
  const now = Date.now();
  const open = SEQUENCE.some(function (s) { const at = new Date(s.at).getTime(); return now >= at && now <= at + s.windowH * 3600000; });
  if (open) ScriptApp.newTrigger('checkReminders').timeBased().after(10 * 60 * 1000).create();
}

function turnOnReminders() {
  turnOffReminders(true);
  // One trigger per email, at its exact time. Nothing runs in between.
  const now = new Date(), tz = 'America/New_York', lines = [];
  SEQUENCE.forEach(function (step) {
    const at = new Date(step.at);
    if (at > now) { ScriptApp.newTrigger('checkReminders').timeBased().at(at).create(); lines.push(Utilities.formatDate(at, tz, "EEEE, MMMM d, h:mm a") + ' ET'); }
  });
  try { SpreadsheetApp.getUi().alert('Reminders are on. Each email is scheduled for its exact time:\n\n' + lines.join('\n')); } catch (e) {}
}

function turnOffReminders(quiet) {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'checkReminders') ScriptApp.deleteTrigger(t); });
  if (quiet !== true) { try { SpreadsheetApp.getUi().alert('Reminders are off.'); } catch (e) {} }
}

/** The confirmation, then the three reminders and the thank-you, all at once. Only for tests. */
function sendAll_(email, first, stars) {
  const pic = stars || UrlFetchApp.fetch(BASE + 'stars-sample.png').getBlob();
  sendConfirmation_(email, first, pic);
  SEQUENCE.forEach(function (step) {
    sendTemplate_(email, first, step.file, step.subject, plain_(step.key, first), { stars: step.key === 'thanks' ? pic : null }); // tests copy you on all five
  });
}

/** Demo for James: all five emails to him now, with JAMES in the stars. Run it from the editor (no deploy needed). */
function sendDemoToJames() {
  const pic = UrlFetchApp.fetch(BASE + 'stars-james.jpg').getBlob();
  sendAll_('jjgillesp@gmail.com', 'James', pic);
}

/** Sends you all five emails now, with your name, so you can see each one. Nothing is written to the sheet. */
function testAllEmails() {
  const me = Session.getActiveUser().getEmail();
  sendAll_(me, 'Mouhssine');
  try { SpreadsheetApp.getUi().alert('Five test emails sent to ' + me + '.'); } catch (e) {}
}

/** Sends the confirmation email to you, to check how it looks. */
function testEmail() {
  const me = Session.getActiveUser().getEmail();
  sendConfirmation_(me, 'Test');
  try { SpreadsheetApp.getUi().alert('Test email sent to ' + me); } catch (e) {}
}

/** The row right after the last row that has anything in it (data, a separator line, anything), so a
 *  sign-up is never written into a gap or a merged row above. It gets the same look as the first data row. */
function nextRow_(sh) {
  const width = COL.thanks;
  const vals = sh.getRange(1, 1, sh.getMaxRows(), width).getDisplayValues();
  let last = HEAD_ROW;
  for (let i = vals.length - 1; i >= HEAD_ROW; i--) if (vals[i].some(function (v) { return String(v).trim(); })) { last = i + 1; break; }
  const row = last + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 1);
  const target = sh.getRange(row, 1, 1, width);
  try { target.breakApart(); } catch (e) {}
  sh.getRange(FIRST_ROW, 1, 1, width).copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  return row;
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
