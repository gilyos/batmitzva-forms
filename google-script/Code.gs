/**
 * Saves the answers of the bat mitzvah forms in this Google Sheet.
 * Run "setup" one time, then deploy as a Web app (Execute as: Me, Access: Anyone).
 * @OnlyCurrentDoc
 */
var SITE = 'https://gilyos.github.io/batmitzva-forms/';
var FAMILY_LINKS = 25;
var LINK_HEAD = ['Tab', 'Form', 'Who is it for (you fill)', 'Personal link', 'Name they wrote', 'Answered', 'Last saved', 'Code'];
var CHUNK = 45000, CHUNKS = 10; // a cell can hold up to 50,000 characters

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName('Links')) return; // never replace links that were already sent
  var rows = [newLink_('Girl', 'girl')];
  for (var i = 1; i <= FAMILY_LINKS; i++) rows.push(newLink_('Family ' + (i < 10 ? '0' : '') + i, 'others'));
  var data = ss.insertSheet('Data');
  data.getRange(1, 1, 1, 2).setValues([['Code', 'Saved answers - do not edit']]);
  data.hideSheet();
  var links = ss.insertSheet('Links', 0);
  links.getRange(1, 1, 1, LINK_HEAD.length).setValues([LINK_HEAD]).setFontWeight('bold');
  links.getRange(2, 1, rows.length, LINK_HEAD.length).setValues(rows);
  links.setFrozenRows(1);
  links.setColumnWidth(3, 180);
  links.setColumnWidth(4, 560);
  links.hideColumns(8);
}

function newLink_(tab, form) {
  var code = Utilities.getUuid().replace(/-/g, '');
  return [tab, form, '', SITE + (form === 'girl' ? 'girl/' : '') + '#k=' + code, '', '', '', code];
}

function doGet() {
  return ContentService.createTextOutput('The form server is working.');
}

function doPost(e) {
  var res;
  try { res = handle_(JSON.parse(e.postData.contents)); }
  catch (err) { console.error(err); res = { ok: false, error: 'server' }; }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), links = ss.getSheetByName('Links');
  if (!/^[a-f0-9]{32}$/.test(String(req.code))) return { ok: false, error: 'code' };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: 'busy' };
  try {
    var all = links.getDataRange().getValues(), row = 0;
    for (var i = 1; i < all.length; i++) if (all[i][7] === req.code) row = i + 1;
    if (!row || all[row - 1][1] !== req.form) return { ok: false, error: 'code' };
    var data = ss.getSheetByName('Data'), found = readData_(data, req.code), answers = found.answers;
    if (req.action === 'load') return { ok: true, answers: answers };
    if (req.action !== 'save') return { ok: false, error: 'action' };

    // Only changed answers are sent, so two devices do not erase each other.
    Object.keys(req.changes || {}).forEach(function (k) {
      if (!/^s\d+q\d+(_o)?$/.test(k)) return;
      if (req.changes[k] === null) delete answers[k]; else answers[k] = req.changes[k];
    });
    var json = JSON.stringify(answers);
    if (json.length > CHUNK * CHUNKS) return { ok: false, error: 'big' };
    var cells = [req.code];
    // "~" keeps Sheets from reading a piece as a number or a formula
    for (var c = 0; c < CHUNKS; c++) { var p = json.substr(c * CHUNK, CHUNK); cells.push(p ? '~' + p : ''); }
    data.getRange(found.row, 1, 1, cells.length).setValues([cells]);

    var rows = (req.rows || []).slice(0, 300).map(function (r) { return [safe_(r[0]), safe_(r[1]), safe_(r[2])]; });
    var tab = String(all[row - 1][0]), sh = ss.getSheetByName(tab);
    if (!sh) {
      sh = ss.insertSheet(tab, ss.getSheets().length);
      sh.setRightToLeft(true);
      sh.setColumnWidth(1, 130); sh.setColumnWidth(2, 300); sh.setColumnWidth(3, 560);
      sh.setFrozenRows(1);
    }
    sh.clearContents();
    rows.unshift(['חלק', 'שאלה', 'תשובה']);
    sh.getRange(1, 1, rows.length, 3).setValues(rows).setWrap(true).setVerticalAlignment('top');
    links.getRange(row, 5, 1, 3).setValues([[safe_(req.name), rows.length - 1, new Date()]]);
    SpreadsheetApp.flush();
    return { ok: true };
  } finally { lock.releaseLock(); }
}

function readData_(data, code) {
  var last = data.getLastRow();
  var codes = data.getRange(1, 1, last, 1).getValues();
  for (var i = 1; i < codes.length; i++) if (codes[i][0] === code) {
    var parts = data.getRange(i + 1, 2, 1, CHUNKS).getValues()[0];
    return { row: i + 1, answers: JSON.parse(parts.map(function (p) { return String(p).slice(1); }).join('') || '{}') };
  }
  return { row: last + 1, answers: {} };
}

function safe_(v) { // text that starts like a formula must stay text
  v = String(v == null ? '' : v).slice(0, 45000);
  return /^[=+\-@']/.test(v) ? "'" + v : v;
}
