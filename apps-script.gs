// Ms. Chau English Lab · Attendance
// Paste all of this into the Apps Script of the Google Sheet that stores attendance
// (Google Sheet → Extensions → Apps Script). See README.md.
//
// Sign-in for the website: type the username and password between the quotes.
// (Keep them only here in Apps Script, never in index.html: the website's code is public.)
// Leave PASSWORD empty and anyone with the website link can open it.
var USERNAME = '';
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
  if (PASSWORD && (String(b.user || '').trim().toLowerCase() !== USERNAME.toLowerCase() || b.key !== PASSWORD)) { Utilities.sleep(800); return {ok: false, error: 'wrong_key'}; }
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

/* ---------- Tidy up older or hand-edited sheets ----------
   Earlier versions used Vietnamese tab names and extra ID columns, and rows may be mixed.
   This reads every row, works out what each value is, and rewrites the three tabs in the
   current layout. The old tabs are kept, renamed "Old ...", so nothing is ever lost. */
var ID_RE = /^[a-z0-9]{8}$/;
var TS_RE = /^\d{2}\/\d{2}\/\d{4} \d{2}:\d{2}$/;
function migrate() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var need = false;
  Object.keys(NAMES).forEach(function (k) {
    if (ss.getSheetByName(OLD_NAMES[k])) need = true;
    var s = ss.getSheetByName(NAMES[k]);
    if (!s) return;
    var w = Math.max(s.getLastColumn(), COLS[k].length);
    var head = s.getRange(1, 1, 1, w).getDisplayValues()[0];
    for (var i = 0; i < w; i++) if ((head[i] || '') !== (COLS[k][i] || '')) need = true;
    if (s.getLastRow() > 1 && w > COLS[k].length && s.getRange(2, COLS[k].length + 1, s.getLastRow() - 1, w - COLS[k].length).getDisplayValues().some(function (r) { return r.some(function (v) { return v !== ''; }); })) need = true;
  });
  if (!need) return;

  var raw = function (k) {
    var out = [];
    [NAMES[k], OLD_NAMES[k]].forEach(function (n) {
      var s = ss.getSheetByName(n);
      if (!s || s.getLastRow() < 2) return;
      out = out.concat(s.getRange(2, 1, s.getLastRow() - 1, Math.max(s.getLastColumn(), 8)).getDisplayValues());
    });
    return out.filter(function (r) { return r.some(function (v) { return v !== ''; }); });
  };
  var lopRaw = raw('lop'), hsRaw = raw('hs'), ddRaw = raw('dd');

  // class ids -> names (from old-style rows)
  var classById = {};
  lopRaw.forEach(function (r) { if (ID_RE.test(r[0]) && r[1]) classById[r[0]] = r[1]; });
  hsRaw.forEach(function (r) { if (ID_RE.test(r[0]) && r[1]) classById[r[0]] = classById[r[0]] || r[1]; });

  // classes, in order of first appearance
  var classes = [], seenClass = {};
  var addClass = function (name, created) { if (name && !seenClass[name]) { seenClass[name] = true; classes.push([name, created || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy')]); } };
  lopRaw.forEach(function (r) {
    if (ID_RE.test(r[0]) && r[1]) { var t = Number(r[2]); addClass(r[1], t ? Utilities.formatDate(new Date(t), Session.getScriptTimeZone(), 'dd/MM/yyyy') : r[2]); }
    else addClass(r[0], r[1]);
  });

  // students
  var students = [], seenSt = {};
  var addSt = function (cls, no, name, status) {
    if (!cls || !name || seenSt[cls + '|' + name]) return;
    seenSt[cls + '|' + name] = true; addClass(cls);
    students.push([cls, no, name, (status === 'Đã xoá' || status === 'Removed') ? 'Removed' : 'Active']);
  };
  hsRaw.forEach(function (r) {
    if (ID_RE.test(r[0]) && ID_RE.test(r[2])) addSt(classById[r[0]] || r[1], r[4], r[3], r[5]);   // Class ID, Class, Student ID, Name, No., Status
    else addSt(r[0], r[1], r[2], r[3]);                                                            // Class, No., Student, Status
  });

  // attendance: newest row wins for each date + class + student
  var att = {}, order = [];
  ddRaw.forEach(function (r) {
    var row;
    if (TS_RE.test(r[7]) && (ID_RE.test(r[5]) || ID_RE.test(r[6]))) row = [r[0], r[1] || classById[r[5]] || '', r[2], r[3], r[4], r[7]];   // old 8-column row
    else row = [r[0], r[1], r[2], r[3], r[4], r[5]];
    if (!row[0] || !row[1] || !row[2]) return;
    row[3] = ST[ST_BACK[row[3]]] || row[3];
    var key = row[0] + '|' + row[1] + '|' + row[2];
    if (!att[key]) order.push(key);
    if (!att[key] || stamp(row[5]) >= stamp(att[key][5])) att[key] = row;
    addSt(row[1], '', row[2], 'Active');
  });
  // number students who had no number
  var counts = {};
  students.forEach(function (st) { counts[st[0]] = Math.max(counts[st[0]] || 0, Number(st[1]) || 0); });
  students.forEach(function (st) { if (!Number(st[1])) st[1] = String(counts[st[0]] = (counts[st[0]] || 0) + 1); });
  var dd = order.map(function (k) { return att[k]; }).sort(function (a, b) { return toISO(a[0]) < toISO(b[0]) ? -1 : toISO(a[0]) > toISO(b[0]) ? 1 : 0; });

  // keep the old tabs as backups, then write fresh tabs
  var stampName = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MM HH:mm');
  Object.keys(NAMES).forEach(function (k) {
    [NAMES[k], OLD_NAMES[k]].forEach(function (n) { var s = ss.getSheetByName(n); if (s) s.setName('Old ' + n + ' ' + stampName); });
  });
  writeRows('lop', classes); writeRows('hs', students); writeRows('dd', dd);
}
function stamp(t) { var m = /^(\d{2})\/(\d{2})\/(\d{4}) (\d{2}):(\d{2})$/.exec(t || ''); return m ? m[3] + m[2] + m[1] + m[4] + m[5] : ''; }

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
