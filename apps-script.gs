// Ms. Chau English Lab · Attendance
// Paste all of this into the Apps Script of the Google Sheet that stores attendance
// (Google Sheet → Extensions → Apps Script). See README.md.
//
// To require a password for taking attendance, type it between the quotes below.
// Leave it empty and anyone with the website link can take attendance.
var PASSWORD = '';

// Classes are identified by their name, students by their name inside a class.
var COLS = {
  lop: ['Class', 'Created'],
  hs:  ['Class', 'No.', 'Student', 'Status'],
  dd:  ['Date', 'Class', 'Student', 'Attendance', 'Note', 'Updated']
};
var NAMES = {lop: 'Classes', hs: 'Students', dd: 'Attendance'};
var OLD_NAMES = {lop: 'Lớp', hs: 'Học sinh', dd: 'Điểm danh'};
var ST = {c: 'Present', m: 'Late', p: 'Excused absence', k: 'Unexcused absence'};
var ST_BACK = {'Present': 'c', 'Late': 'm', 'Excused absence': 'p', 'Unexcused absence': 'k',
  'Có mặt': 'c', 'Đi muộn': 'm', 'Vắng có phép': 'p', 'Vắng không phép': 'k'};

function doGet(e) { return out(handle(e.parameter || {})); }
function doPost(e) { return out(handle(JSON.parse(e.postData.contents))); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function handle(b) {
  if (PASSWORD && b.key !== PASSWORD) return {ok: false, error: 'wrong_key'};
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    migrate();
    if (b.op === 'all') return {ok: true, data: readAll(), sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl(), needKey: !!PASSWORD};
    if (b.op === 'marks') { saveMarks(b.cls, b.date, b.patch); return {ok: true}; }
    if (b.op === 'putClass') { putClass(b.c); return {ok: true}; }
    if (b.op === 'renameClass') { renameClass(b.from, b.to); return {ok: true}; }
    if (b.op === 'renameStudent') { renameStudent(b.cls, b.from, b.to); return {ok: true}; }
    if (b.op === 'delClass') { delClass(b.name); return {ok: true}; }
    return {ok: false, error: 'unknown_op'};
  } catch (err) {
    return {ok: false, error: String(err)};
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Sheets ---------- */
function sheet(k) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(NAMES[k]);
  if (!s) {
    s = ss.insertSheet(NAMES[k]);
    s.getRange(1, 1, 1000, COLS[k].length).setNumberFormat('@');
    header(s, k);
    s.setFrozenRows(1);
  }
  return s;
}
function header(s, k) { s.getRange(1, 1, 1, COLS[k].length).setValues([COLS[k]]).setFontWeight('bold').setBackground('#ece6ff'); }
function rows(k) {
  var s = sheet(k), n = s.getLastRow();
  return n < 2 ? [] : s.getRange(2, 1, n - 1, COLS[k].length).getDisplayValues();
}
function writeRows(k, data) {
  var s = sheet(k), n = s.getLastRow(), w = s.getLastColumn() || COLS[k].length;
  if (n > 1) s.getRange(2, 1, n - 1, Math.max(w, COLS[k].length)).clearContent();
  if (data.length) s.getRange(2, 1, data.length, COLS[k].length).setNumberFormat('@').setValues(data);
}
function keepRows(k, fn) { writeRows(k, rows(k).filter(fn)); }
function now() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'); }
function toVN(iso) { var p = iso.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
function toISO(vn) { var p = vn.split('/'); return p[2] + '-' + p[1] + '-' + p[0]; }

/* ---------- Upgrade older sheets (Vietnamese tab names, ID columns) ---------- */
function migrate() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(NAMES).forEach(function (k) {
    var oldS = ss.getSheetByName(OLD_NAMES[k]), newS = ss.getSheetByName(NAMES[k]);
    if (oldS && (!newS || newS.getLastRow() < 2)) { if (newS) ss.deleteSheet(newS); oldS.setName(NAMES[k]); }
  });
  var dd = ss.getSheetByName(NAMES.dd);
  if (!dd || dd.getLastRow() < 1) return;
  var head = dd.getRange(1, 1, 1, 8).getDisplayValues()[0];
  if (head.length < 6 || (head[5] !== 'Class ID' && head[5] !== 'Mã lớp')) return;   // already new layout

  var classNames = {}, studentNames = {};
  var get = function (name, w) { var s = ss.getSheetByName(name), n = s ? s.getLastRow() : 0; return n < 2 ? [] : s.getRange(2, 1, n - 1, w).getDisplayValues(); };
  var oldLop = get(NAMES.lop, 3), oldHs = get(NAMES.hs, 6), oldDd = get(NAMES.dd, 8);
  oldLop.forEach(function (r) { classNames[r[0]] = r[1]; });
  oldHs.forEach(function (r) { studentNames[r[0] + '|' + r[2]] = r[3]; });

  var lop = oldLop.map(function (r) { var t = Number(r[2]); return [r[1], t ? Utilities.formatDate(new Date(t), Session.getScriptTimeZone(), 'dd/MM/yyyy') : r[2]]; });
  var hs = oldHs.map(function (r) { return [classNames[r[0]] || r[1], r[4], r[3], r[5] === 'Đã xoá' ? 'Removed' : r[5] === 'Đang học' ? 'Active' : r[5]]; });
  var dds = oldDd.map(function (r) { return [r[0], classNames[r[5]] || r[1], studentNames[r[5] + '|' + r[6]] || r[2], ST[ST_BACK[r[3]]] || r[3], r[4], r[7]]; });
  [['lop', lop], ['hs', hs], ['dd', dds]].forEach(function (x) {
    var s = ss.getSheetByName(NAMES[x[0]]);
    if (s) { s.clearContents(); s.getRange(1, 1, Math.max(s.getMaxRows(), 2), s.getMaxColumns()).setNumberFormat('@'); }
    s = sheet(x[0]); header(s, x[0]); writeRows(x[0], x[1]);
  });
}

/* ---------- Read ---------- */
function readAll() {
  var classes = rows('lop').filter(function (r) { return r[0]; }).map(function (r) { return {name: r[0], students: []}; });
  var byName = {};
  classes.forEach(function (c) { byName[c.name] = c; });
  rows('hs').filter(function (r) { return r[0] && r[2]; })
    .map(function (r) { return {cls: r[0], order: Number(r[1]) || 0, name: r[2], archived: r[3] === 'Removed'}; })
    .sort(function (a, b) { return a.order - b.order; })
    .forEach(function (s) { if (byName[s.cls]) byName[s.cls].students.push(s.archived ? {name: s.name, archived: true} : {name: s.name}); });
  var att = rows('dd').filter(function (r) { return r[0] && r[1] && r[2]; })
    .map(function (r) { return {date: toISO(r[0]), cls: r[1], sid: r[2], s: ST_BACK[r[3]] || null, n: r[4]}; });
  return {classes: classes, att: att};
}

/* ---------- Write ---------- */
function saveMarks(cls, iso, patch) {
  var s = sheet('dd'), data = rows('dd'), date = toVN(iso);
  var toDelete = [];
  Object.keys(patch).forEach(function (sid) {
    var v = patch[sid], i = -1;
    for (var j = 0; j < data.length; j++) if (data[j][0] === date && data[j][1] === cls && data[j][2] === sid) { i = j; break; }
    var cur = i >= 0 ? {s: ST_BACK[data[i][3]] || null, n: data[i][4]} : {s: null, n: ''};
    if ('s' in v) cur.s = v.s;
    if ('n' in v) cur.n = v.n || '';
    var row = [date, cls, sid, cur.s ? ST[cur.s] : '', cur.n, now()];
    if (!cur.s && !cur.n) { if (i >= 0) toDelete.push(i + 2); }
    else if (i >= 0) { s.getRange(i + 2, 1, 1, row.length).setValues([row]); data[i] = row; }
    else { s.getRange(s.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row]); data.push(row); }
  });
  toDelete.sort(function (a, b) { return b - a; }).forEach(function (r) { s.deleteRow(r); });
}

function putClass(c) {
  var lop = rows('lop');
  if (!lop.some(function (r) { return r[0] === c.name; })) { lop.push([c.name, Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy')]); writeRows('lop', lop); }
  var hs = rows('hs').filter(function (r) { return r[0] !== c.name; });
  c.students.forEach(function (st, i) { hs.push([c.name, String(i + 1), st.name, st.archived ? 'Removed' : 'Active']); });
  writeRows('hs', hs);
}

function renameClass(from, to) {
  [['lop', 0], ['hs', 0], ['dd', 1]].forEach(function (x) {
    var d = rows(x[0]), changed = false;
    d.forEach(function (r) { if (r[x[1]] === from) { r[x[1]] = to; changed = true; } });
    if (changed) writeRows(x[0], d);
  });
}

function renameStudent(cls, from, to) {
  [['hs', 0, 2], ['dd', 1, 2]].forEach(function (x) {
    var d = rows(x[0]), changed = false;
    d.forEach(function (r) { if (r[x[1]] === cls && r[x[2]] === from) { r[x[2]] = to; changed = true; } });
    if (changed) writeRows(x[0], d);
  });
}

function delClass(name) {
  keepRows('lop', function (r) { return r[0] !== name; });
  keepRows('hs', function (r) { return r[0] !== name; });
  keepRows('dd', function (r) { return r[1] !== name; });
}
