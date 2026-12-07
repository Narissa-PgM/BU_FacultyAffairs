/**
 * Faculty checklist receiver (Google Apps Script)
 * Work sample by Narissara Khomkhai. For demo use with synthetic data only.
 *
 * What it does
 *  - Every time someone selects Submit on faculty-form.html, one row is added.
 *  - "All submissions" tab: one row per submission, nothing is ever overwritten.
 *  - One extra tab per checklist type, with one column per checklist item.
 *  - Sends you an email for each submission.
 *  - The tracker can pull all rows with ?action=list&key=YOUR_KEY.
 *
 * Setup: see SETUP_Google_Sheet.md
 */

// 1) Change this to any private word. The tracker needs it to read the rows.
const LIST_KEY = 'change-me-to-a-private-word';

// 2) Email notices go to the account that deploys the script. Set to false to turn them off.
const SEND_EMAIL = true;

const TZ = 'America/New_York';
const ALL = 'All submissions';
const ALL_HEAD = ['SubmissionID', 'Received', 'FormType', 'FacultyID', 'Name', 'Email', 'Section', 'ItemsDone', 'ItemsTotal', 'Details', 'Data'];
const NOT_ITEMS = ['ExternalEffortPct', 'PreApprovalPending', 'Note', 'TargetFAPMeeting', 'ProposedRank', 'Publications', 'PubsAtRank', 'ORCID'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const f = (d && d.faculty) || {};
    if (!/^F-\d{4}$/.test(f.id || '')) return out_({ ok: false, error: 'Missing or invalid Faculty ID' });
    const ss = SpreadsheetApp.getActive();
    const all = sheet_(ss, ALL, ALL_HEAD);
    const received = new Date();
    const id = 'S-' + Utilities.formatDate(received, TZ, 'yyMMdd') + '-' + String(all.getLastRow()).padStart(4, '0');
    const items = d.items || {};
    const checks = Object.keys(items).filter(k => NOT_ITEMS.indexOf(k) < 0);
    const done = checks.filter(k => items[k]).length;
    const name = (f.first || '') + ' ' + (f.last || '');
    const details = Object.keys(items).filter(k => items[k] !== '' && items[k] != null).map(k => k + '=' + items[k]).join('; ');
    d.sheetId = id;
    all.appendRow([id, received, d.typeLabel, f.id, name, f.email, f.dept, done, checks.length, details, JSON.stringify(d)].map(safe_));

    // one tab per checklist type, one column per item
    const tabName = String(d.typeLabel || 'Other').slice(0, 90);
    const keys = Object.keys(items);
    const ts = sheet_(ss, tabName, ['SubmissionID', 'Received', 'FacultyID', 'Name', 'Email', 'Section'].concat(keys));
    let head = ts.getRange(1, 1, 1, ts.getLastColumn()).getValues()[0];
    const missing = keys.filter(k => head.indexOf(k) < 0);
    if (missing.length) { ts.getRange(1, head.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold'); head = head.concat(missing); }
    const rowMap = { SubmissionID: id, Received: received, FacultyID: f.id, Name: name, Email: f.email, Section: f.dept };
    keys.forEach(k => rowMap[k] = items[k]);
    ts.appendRow(head.map(h => safe_(rowMap[h] === undefined ? '' : rowMap[h])));

    if (SEND_EMAIL) {
      MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
        'Faculty checklist: ' + d.typeLabel + ' - ' + name + ' (' + f.id + ')',
        'A new checklist was submitted.\n\nSubmission: ' + id + '\nForm: ' + d.typeLabel + '\nFaculty: ' + name + ' (' + f.id + ')\nSection: ' + f.dept +
        '\nItems done: ' + done + ' of ' + checks.length + '\n\nDetails: ' + details + '\n\nOpen the sheet: ' + ss.getUrl());
    }
    return out_({ ok: true, id: id, received: received.toISOString() });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'list') {
    if (p.key !== LIST_KEY) return out_({ ok: false, error: 'Wrong key' });
    const all = SpreadsheetApp.getActive().getSheetByName(ALL);
    if (!all || all.getLastRow() < 2) return out_({ ok: true, rows: [] });
    const v = all.getDataRange().getValues(), h = v.shift();
    const rows = v.map(r => { const o = {}; h.forEach((k, i) => o[k] = r[i] instanceof Date ? r[i].toISOString() : r[i]); return o; });
    return out_({ ok: true, rows: rows });
  }
  return out_({ ok: true, message: 'Faculty checklist receiver is running.' });
}

function sheet_(ss, name, head) {
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.getRange(1, 1, 1, head.length).setFontWeight('bold'); s.setFrozenRows(1); }
  return s;
}

// Stops text that starts with = + - @ from being read as a formula
function safe_(v) {
  return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
