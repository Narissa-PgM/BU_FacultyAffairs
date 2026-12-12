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
 *  - Files attached to a checklist item are saved to a Drive folder (one subfolder per
 *    faculty member, then per checklist), logged on the "Files" tab, and you get an email
 *    with a link to each file.
 *
 * Setup: see SETUP_Google_Sheet.md
 */

// 1) Change this to any private word. The tracker needs it to read the rows.
const LIST_KEY = 'change-me-to-a-private-word';

// 2) Email notices go to the account that deploys the script. Set to false to turn them off.
const SEND_EMAIL = true;

// 3) Where attached files go. Leave blank to use (or create) a folder named "Faculty dossier files"
//    in your Drive. Or paste the ID of a shared folder: the part of its address after /folders/
const FILES_FOLDER_ID = '';
const MAX_FILE_MB = 10;
const OK_TYPES = /\.(pdf|docx?|jpe?g|png|csv)$/i;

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
    if (d.action === 'file') return saveFiles_(d, f);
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

// Saves the files attached to one checklist item
function saveFiles_(d, f) {
  const files = d.files || [];
  if (!files.length) return out_({ ok: false, error: 'No file attached' });
  const root = FILES_FOLDER_ID ? DriveApp.getFolderById(FILES_FOLDER_ID) : folder_(DriveApp.getRootFolder(), 'Faculty dossier files');
  const person = folder_(root, f.id + ' ' + (f.last || '') + ', ' + (f.first || ''));
  const form = folder_(person, String(d.typeLabel || 'Checklist'));
  const received = new Date(), day = Utilities.formatDate(received, TZ, 'yyyy-MM-dd');
  const log = sheet_(SpreadsheetApp.getActive(), 'Files', ['FileID', 'Received', 'FacultyID', 'Name', 'Section', 'Checklist', 'Item', 'FileName', 'Link']);
  const id = 'F-' + Utilities.formatDate(received, TZ, 'yyMMdd') + '-' + String(log.getLastRow()).padStart(4, '0');
  const name = (f.first || '') + ' ' + (f.last || ''), links = [];
  files.forEach(x => {
    if (!OK_TYPES.test(x.name || '')) throw new Error('Only PDF, Word, JPG, PNG or CSV files');
    const bytes = Utilities.base64Decode(x.data);
    if (bytes.length > MAX_FILE_MB * 1024 * 1024) throw new Error('Each file must be under ' + MAX_FILE_MB + ' MB');
    const file = form.createFile(Utilities.newBlob(bytes, x.mime, day + ' ' + d.item + ' - ' + x.name));
    links.push(file.getName() + '\n' + file.getUrl());
    log.appendRow([id, received, f.id, name, f.dept, d.typeLabel, d.item, file.getName(), file.getUrl()].map(safe_));
  });
  if (SEND_EMAIL) {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
      'Dossier file: ' + d.item + ' - ' + name + ' (' + f.id + ')',
      'A file was saved to the department folder.\n\nReference: ' + id + '\nFaculty: ' + name + ' (' + f.id + ')\nSection: ' + (f.dept || '') +
      '\nChecklist: ' + d.typeLabel + '\nItem: ' + d.item + '\n\n' + links.join('\n\n') + '\n\nFolder: ' + form.getUrl());
  }
  return out_({ ok: true, id: id, folder: form.getUrl() });
}

function folder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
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
