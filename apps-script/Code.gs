/*
  HSI job application backend (Google Apps Script, bound to the "HSI Job Applications" Sheet).
  Based on github.com/jamiewilson/form-to-google-sheets (Apache-2.0), plus resume upload to Drive.

  This file is a copy for version history. The live code is in the Sheet: Extensions > Apps Script.
  After editing it there: Deploy > Manage deployments > pencil > Version: New version > Deploy.

  Anyone can POST to the web app URL without using the form, so everything is checked here too.
  Junk is dropped silently: the reply never says why, so it gives nothing away.
*/

const HEADERS = ['timestamp', 'name', 'email', 'phone', 'github', 'resume', 'highlights', 'links'];
const MAX_FILE_BYTES = 5 * 1024 * 1024;
const MAX_TEXT = 5000;
const FILE_TYPES = {
  pdf: 'application/pdf',
  doc: 'application/msword',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
};
const props = PropertiesService.getScriptProperties();

function setup() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  props.setProperty('sheetId', SpreadsheetApp.getActiveSpreadsheet().getId());
  if (!props.getProperty('folderId')) {
    props.setProperty('folderId', DriveApp.createFolder('HSI Applications - Resumes').getId());
  }
}

// Plain text only: trimmed, capped, and a leading = + - @ can never become a formula.
function clean(value, max) {
  value = String(value || '').trim().slice(0, max || MAX_TEXT);
  return /^[=+\-@\t\r]/.test(value) ? "'" + value : value;
}

function reply(ok) {
  return ContentService.createTextOutput(JSON.stringify({ result: ok ? 'success' : 'error' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const p = (e && e.parameter) || {};

  // Silently drop junk.
  if (p.website) return reply(true);                                   // bot filled the hidden field
  if (!p.name || !/^\S+@\S+\.\S+$/.test(p.email || '')) return reply(true);

  let blob = null;
  if (p.resume_data) {
    const ext = String(p.resume_name || '').split('.').pop().toLowerCase();
    if (!FILE_TYPES[ext]) return reply(true);
    if (p.resume_data.length > Math.ceil(MAX_FILE_BYTES / 3) * 4) return reply(true);  // base64 size
    let bytes;
    try { bytes = Utilities.base64Decode(p.resume_data); } catch (err) { return reply(true); }
    if (bytes.length > MAX_FILE_BYTES) return reply(true);
    const safeName = clean(p.name, 100).replace(/[\\/:*?"<>|']/g, '') + ' - resume.' + ext;
    blob = Utilities.newBlob(bytes, FILE_TYPES[ext], safeName);
  }

  try {
    const resumeUrl = blob ? DriveApp.getFolderById(props.getProperty('folderId')).createFile(blob).getUrl() : '';
    const values = {
      timestamp: new Date(), name: clean(p.name, 200), email: clean(p.email, 200), phone: clean(p.phone, 50),
      github: clean(p.github, 300), resume: resumeUrl, highlights: clean(p.highlights), links: clean(p.links),
    };

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) return reply(false);  // busy: the form retries
    try {
      const sheet = SpreadsheetApp.openById(props.getProperty('sheetId')).getSheets()[0];
      const row = sheet.getLastRow() + 1;
      const range = sheet.getRange(row, 1, 1, HEADERS.length);
      range.setNumberFormat('@');                                       // store everything as text
      range.setValues([HEADERS.map(h => h === 'timestamp' ? Utilities.formatDate(values.timestamp, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : values[h])]);
    } finally {
      lock.releaseLock();
    }

    notify(values);
    return reply(true);
  } catch (err) {
    console.error(err);                                                 // visible in Executions, not to the caller
    return reply(false);
  }
}

// Emails the sheet owner about each new application.
function notify(v) {
  try {
    const sheetUrl = SpreadsheetApp.openById(props.getProperty('sheetId')).getUrl();
    MailApp.sendEmail({
      to: Session.getEffectiveUser().getEmail(),
      replyTo: v.email.replace(/^'/, ''),
      subject: 'New application: ' + v.name.replace(/^'/, ''),
      body: [
        'Name: ' + v.name, 'Email: ' + v.email, 'Phone: ' + v.phone, 'GitHub: ' + v.github,
        'Resume: ' + (v.resume || '-'), '', 'Highlights:', v.highlights, '', 'Links:', v.links,
        '', 'All applications: ' + sheetUrl,
      ].join('\n'),
    });
  } catch (err) {} // never fail a submission because of email
}
