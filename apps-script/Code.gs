/**
 * THE TECHNOLOGY OF LUXURY: registrations, design and confirmation emails.
 *
 * 1. Create a blank Google Sheet, then Extensions > Apps Script.
 * 2. Paste this whole file, save, choose "setupSheet" and click Run.
 *    It builds the DASHBOARD, REGISTRATIONS and SETTINGS tabs in the
 *    pipeline design (navy headers, lime status chips, grey bands).
 * 3. Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).
 */

// ---- Design ---------------------------------------------------------------
const NAVY = '#000058';
const LIME = '#C8FF0F';
const BAND = '#F0F0F0';
const STARS = '#513A99';
const RULE = '#BBBBBB';
const SERIF = 'Instrument Serif';
const SANS = 'Instrument Sans';

// ---- Settings (the Zoom link can also be changed in the SETTINGS tab) -----
const ZOOM_LINK_DEFAULT = 'https://zoom.us/j/REPLACE_WITH_THE_REAL_LINK';
const TEMPLATE_URL = 'https://mouhssinezerrak.github.io/technology-of-luxury/email/attendee-confirmation.html';
const SENDER_NAME = 'The Technology of Luxury';

const REG = 'REGISTRATIONS';
const HEAD_ROW = 4;
const FIRST_ROW = 5;
const HEADERS = ['REGISTRATION ID', 'FULL NAME', 'FIRST NAME', 'EMAIL', 'ROLE', 'ORGANIZATION', 'REGISTERED AT', 'CONFIRMATION', 'STATUS'];
const WIDTHS = [170, 230, 140, 270, 220, 250, 190, 170, 170];
const STATUSES = ['REGISTERED', 'ATTENDED', 'NO-SHOW', 'CANCELLED'];

/** Adds a small menu to the sheet. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Technology of Luxury')
    .addItem('Set up the design', 'setupSheet')
    .addItem('Send me a test email', 'testEmail')
    .addToUi();
}

// ---- Website -> sheet -> email ---------------------------------------------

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

    const sh = regSheet_();
    const first = cap_(name.split(/\s+/)[0]);
    const last = Math.max(sh.getLastRow(), HEAD_ROW);
    const emails = last >= FIRST_ROW
      ? sh.getRange(FIRST_ROW, 4, last - HEAD_ROW, 1).getValues().map(function (r) { return String(r[0]).toLowerCase(); })
      : [];
    const already = emails.indexOf(email) !== -1;

    const row = last + 1;
    const id = 'REG-2027-' + ('00' + (row - HEAD_ROW)).slice(-3);
    sh.getRange(row, 1, 1, 9).setValues([[id, name, first, email, role, org, new Date(), '', 'REGISTERED']]);

    if (!already) {
      sendConfirmation_(email, first);
      sh.getRange(row, 8).setValue('SENT');
    } else {
      sh.getRange(row, 8).setValue('DUPLICATE');
    }
    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function sendConfirmation_(email, first) {
  const zoom = zoomLink_();
  const html = UrlFetchApp.fetch(TEMPLATE_URL).getContentText()
    .split('{{FIRST_NAME}}').join(escape_(first))
    .split('{{ZOOM_LINK}}').join(zoom)
    .split(encodeURIComponent('{{ZOOM_LINK}}')).join(encodeURIComponent(zoom));
  const text = 'Your Seat Is Reserved, ' + first + '.\n\n'
    + 'The Technology of Luxury\nThursday, April 15, 2027, 2:00-2:50 PM ET, live on Zoom.\n\n'
    + 'Join on Zoom: ' + zoom + '\n\n'
    + 'With warm regards,\nDr. James Gillespie, Host\nSaint Mary\'s College, Notre Dame, Indiana';
  MailApp.sendEmail({
    to: email,
    subject: 'Your Seat Is Reserved: The Technology of Luxury',
    body: text,
    htmlBody: html,
    name: SENDER_NAME
  });
}

/** Sends the confirmation email to you, to check how it looks. */
function testEmail() {
  sendConfirmation_(Session.getActiveUser().getEmail(), 'Test');
  try { SpreadsheetApp.getUi().alert('Test email sent to ' + Session.getActiveUser().getEmail()); } catch (e) {}
}

// ---- Design ----------------------------------------------------------------

/** Builds the three tabs in the pipeline design. Safe to run again. */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.rename('REGISTRATIONS.  THE TECHNOLOGY OF LUXURY.  ***');
  const dash = tab_(ss, 'DASHBOARD', 0);
  const reg = tab_(ss, REG, 1);
  const set = tab_(ss, 'SETTINGS', 2);
  ss.getSheets().forEach(function (s) {
    if ([dash.getName(), reg.getName(), set.getName()].indexOf(s.getName()) === -1 && s.getLastRow() === 0) ss.deleteSheet(s);
  });
  buildRegistrations_(reg);
  buildSettings_(set);
  buildDashboard_(dash);
  ss.setActiveSheet(reg);
}

function buildRegistrations_(sh) {
  const cols = HEADERS.length, rows = 300;
  sh.setHiddenGridlines(true);
  if (sh.getMaxColumns() > cols) sh.deleteColumns(cols + 1, sh.getMaxColumns() - cols);
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
  sh.getRange(1, 1, rows, cols).setFontFamily(SANS).setFontSize(11).setFontColor('#000000').setVerticalAlignment('middle');
  WIDTHS.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });

  // Rows 1-2: breathing room. Row 3: the repeating banner.
  sh.setRowHeight(1, 18); sh.setRowHeight(2, 14); sh.setRowHeight(3, 54);
  const phrase = 'REGISTRATIONS.  THE TECHNOLOGY OF LUXURY.';
  sh.getRange(3, 1, 1, cols).setValues([HEADERS.map(function (_, i) { return i % 3 === 0 ? phrase + '     ' + phrase : ''; })])
    .setFontFamily(SERIF).setFontSize(22).setFontColor(NAVY).setWrap(false).setHorizontalAlignment('left');

  // Row 4: the navy header.
  sh.setRowHeight(HEAD_ROW, 30);
  sh.getRange(HEAD_ROW, 1, 1, cols).setValues([HEADERS]).setBackground(NAVY).setFontColor('#FFFFFF')
    .setFontFamily(SERIF).setFontSize(13).setHorizontalAlignment('center');

  // Data rows: alternating white and grey bands.
  const n = rows - HEAD_ROW;
  sh.getBandings().forEach(function (b) { b.remove(); });
  sh.getRange(FIRST_ROW, 1, n, cols).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false)
    .setFirstRowColor('#FFFFFF').setSecondRowColor(BAND);
  sh.setRowHeights(FIRST_ROW, n, 27);
  sh.getRange(FIRST_ROW, 1, n, 1).setHorizontalAlignment('center');
  sh.getRange(FIRST_ROW, 6, n, 1).setFontWeight('bold');
  sh.getRange(FIRST_ROW, 7, n, 1).setNumberFormat('mmm d, yyyy  h:mm am/pm').setHorizontalAlignment('center');
  sh.getRange(FIRST_ROW, 8, n, 1).setHorizontalAlignment('center');

  // STATUS: lime dropdown chips.
  const status = sh.getRange(FIRST_ROW, 9, n, 1);
  status.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build())
    .setHorizontalAlignment('center');
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenCellNotEmpty().setBackground(LIME).setFontColor('#000000').setRanges([status]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('DUPLICATE').setFontColor('#B90000').setRanges([sh.getRange(FIRST_ROW, 8, n, 1)]).build()
  ]);

  // The grey divider after the name, and frozen panes.
  sh.getRange(1, 2, rows, 1).setBorder(null, null, null, true, null, null, RULE, SpreadsheetApp.BorderStyle.SOLID_THICK);
  sh.setFrozenRows(HEAD_ROW);
  sh.setFrozenColumns(2);
}

function buildSettings_(sh) {
  sh.clear(); sh.getBandings().forEach(function (b) { b.remove(); });
  sh.setHiddenGridlines(true);
  sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 560);
  sh.getRange(1, 1, 20, 2).setFontFamily(SANS).setFontSize(11).setVerticalAlignment('middle');
  sh.setRowHeight(3, 54);
  sh.getRange(3, 1).setValue('SETTINGS.  THE TECHNOLOGY OF LUXURY.').setFontFamily(SERIF).setFontSize(22).setFontColor(NAVY);
  sh.setRowHeight(4, 30);
  sh.getRange(4, 1, 1, 2).setValues([['SETTING', 'VALUE']]).setBackground(NAVY).setFontColor('#FFFFFF')
    .setFontFamily(SERIF).setFontSize(13).setHorizontalAlignment('center');
  sh.getRange(5, 1, 4, 2).setValues([
    ['ZOOM LINK', ZOOM_LINK_DEFAULT],
    ['EVENT DATE', 'Thursday, April 15, 2027'],
    ['EVENT TIME', '2:00–2:50 PM ET'],
    ['EMAIL DESIGN', TEMPLATE_URL]
  ]);
  sh.setRowHeights(5, 4, 27);
  sh.getRange(5, 1, 4, 1).setFontWeight('bold');
  sh.getRange(5, 1, 4, 2).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false)
    .setFirstRowColor('#FFFFFF').setSecondRowColor(BAND);
  sh.getRange(5, 2).setBackground(LIME);
}

function buildDashboard_(sh) {
  sh.clear(); sh.setHiddenGridlines(true);
  [260, 260, 260, 260].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange(1, 1, 20, 4).setFontFamily(SANS).setVerticalAlignment('middle');
  sh.setRowHeight(3, 54);
  sh.getRange(3, 1).setValue('DASHBOARD.  THE TECHNOLOGY OF LUXURY.').setFontFamily(SERIF).setFontSize(22).setFontColor(NAVY);
  sh.setRowHeight(4, 30); sh.setRowHeight(5, 90);
  sh.getRange(4, 1, 1, 4).setValues([['TOTAL REGISTRATIONS', 'LAST 7 DAYS', 'CONFIRMATIONS SENT', 'DAYS UNTIL THE PANEL']])
    .setBackground(NAVY).setFontColor('#FFFFFF').setFontFamily(SERIF).setFontSize(13).setHorizontalAlignment('center');
  sh.getRange(5, 1, 1, 4).setFormulas([[
    '=COUNTA(' + REG + '!D' + FIRST_ROW + ':D)',
    '=COUNTIF(' + REG + '!G' + FIRST_ROW + ':G,">="&(NOW()-7))',
    '=COUNTIF(' + REG + '!H' + FIRST_ROW + ':H,"SENT")',
    '=MAX(0,DATE(2027,4,15)-TODAY())'
  ]]).setFontFamily(SERIF).setFontSize(44).setFontColor(NAVY).setHorizontalAlignment('center').setBackground(BAND);
  sh.setRowHeight(7, 26);
  sh.getRange(7, 1, 1, 4).setValues([['***   ***   ***', '***   ***   ***', '***   ***   ***', '***   ***   ***']])
    .setFontColor(STARS).setFontSize(16).setFontWeight('bold').setHorizontalAlignment('center');
}

// ---- Helpers ---------------------------------------------------------------

function regSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(REG);
  if (!sh) { setupSheet(); sh = ss.getSheetByName(REG); }
  return sh;
}

function zoomLink_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('SETTINGS');
  const v = s ? String(s.getRange(5, 2).getValue()).trim() : '';
  return v || ZOOM_LINK_DEFAULT;
}

function tab_(ss, name, index) {
  return ss.getSheetByName(name) || ss.insertSheet(name, index);
}

function cap_(w) { return w ? w.charAt(0).toUpperCase() + w.slice(1) : w; }
function clean_(v, max) { return String(v || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, max); }
function escape_(s) { return String(s).replace(/[&<>"']/g, function (c) { return '&#' + c.charCodeAt(0) + ';'; }); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
