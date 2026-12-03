// Dán toàn bộ đoạn này vào Google Apps Script của Google Sheet lưu điểm danh
// (mở Google Sheet → Tiện ích mở rộng → Apps Script). Xem hướng dẫn trong README.md.
//
// Muốn chỉ người biết mật khẩu mới sửa được điểm danh: điền mật khẩu vào giữa hai dấu ''.
// Để trống thì ai có link web cũng điểm danh được.
var PASSWORD = '';

var COLS = {
  lop: ['Mã lớp', 'Tên lớp', 'Ngày tạo'],
  hs:  ['Mã lớp', 'Lớp', 'Mã HS', 'Họ và tên', 'STT', 'Trạng thái'],
  dd:  ['Ngày', 'Lớp', 'Họ và tên', 'Điểm danh', 'Ghi chú', 'Mã lớp', 'Mã HS', 'Cập nhật lúc']
};
var NAMES = {lop: 'Lớp', hs: 'Học sinh', dd: 'Điểm danh'};
var ST = {c: 'Có mặt', m: 'Đi muộn', p: 'Vắng có phép', k: 'Vắng không phép'};
var ST_BACK = {'Có mặt': 'c', 'Đi muộn': 'm', 'Vắng có phép': 'p', 'Vắng không phép': 'k'};

function doGet(e) { return out(handle(e.parameter || {})); }
function doPost(e) { return out(handle(JSON.parse(e.postData.contents))); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function handle(b) {
  if (PASSWORD && b.key !== PASSWORD) return {ok: false, error: 'wrong_key'};
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    if (b.op === 'all') return {ok: true, data: readAll(), sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl(), needKey: !!PASSWORD};
    if (b.op === 'marks') { saveMarks(b.cls, b.date, b.patch); return {ok: true}; }
    if (b.op === 'clearDay') { keepRows('dd', function (r) { return !(r[5] === b.cls && r[0] === toVN(b.date)); }); return {ok: true}; }
    if (b.op === 'putClass') { putClass(b.c); return {ok: true}; }
    if (b.op === 'delClass') { delClass(b.id); return {ok: true}; }
    return {ok: false, error: 'unknown_op'};
  } catch (err) {
    return {ok: false, error: String(err)};
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Bảng tính ---------- */
function sheet(k) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(NAMES[k]);
  if (!s) {
    s = ss.insertSheet(NAMES[k]);
    s.getRange(1, 1, 1000, COLS[k].length).setNumberFormat('@');
    s.getRange(1, 1, 1, COLS[k].length).setValues([COLS[k]]).setFontWeight('bold').setBackground('#fde68a');
    s.setFrozenRows(1);
  }
  return s;
}
function rows(k) {
  var s = sheet(k), n = s.getLastRow();
  return n < 2 ? [] : s.getRange(2, 1, n - 1, COLS[k].length).getDisplayValues();
}
function writeRows(k, data) {
  var s = sheet(k), n = s.getLastRow(), w = COLS[k].length;
  if (n > 1) s.getRange(2, 1, n - 1, w).clearContent();
  if (data.length) s.getRange(2, 1, data.length, w).setNumberFormat('@').setValues(data);
}
function keepRows(k, fn) { writeRows(k, rows(k).filter(fn)); }
function now() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'); }
function toVN(iso) { var p = iso.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
function toISO(vn) { var p = vn.split('/'); return p[2] + '-' + p[1] + '-' + p[0]; }

/* ---------- Đọc ---------- */
function readAll() {
  var classes = rows('lop').map(function (r) { return {id: r[0], name: r[1], created: Number(r[2]) || 0, students: []}; });
  var byId = {};
  classes.forEach(function (c) { byId[c.id] = c; });
  rows('hs').map(function (r) { return {cls: r[0], id: r[2], name: r[3], order: Number(r[4]) || 0, archived: r[5] === 'Đã xoá'}; })
    .sort(function (a, b) { return a.order - b.order; })
    .forEach(function (s) { if (byId[s.cls]) byId[s.cls].students.push(s.archived ? {id: s.id, name: s.name, archived: true} : {id: s.id, name: s.name}); });
  var att = rows('dd').filter(function (r) { return r[0] && r[5] && r[6]; })
    .map(function (r) { return {date: toISO(r[0]), cls: r[5], sid: r[6], s: ST_BACK[r[3]] || null, n: r[4]}; });
  return {classes: classes, att: att};
}

/* ---------- Ghi ---------- */
function saveMarks(cls, iso, patch) {
  var s = sheet('dd'), data = rows('dd'), date = toVN(iso);
  var lop = rows('lop').filter(function (r) { return r[0] === cls; })[0];
  var names = {};
  rows('hs').forEach(function (r) { if (r[0] === cls) names[r[2]] = r[3]; });
  var toDelete = [];
  Object.keys(patch).forEach(function (sid) {
    var v = patch[sid], i = -1;
    for (var j = 0; j < data.length; j++) if (data[j][0] === date && data[j][5] === cls && data[j][6] === sid) { i = j; break; }
    var cur = i >= 0 ? {s: ST_BACK[data[i][3]] || null, n: data[i][4]} : {s: null, n: ''};
    if ('s' in v) cur.s = v.s;
    if ('n' in v) cur.n = v.n || '';
    var row = [date, lop ? lop[1] : '', names[sid] || '', cur.s ? ST[cur.s] : '', cur.n, cls, sid, now()];
    if (!cur.s && !cur.n) { if (i >= 0) toDelete.push(i + 2); }
    else if (i >= 0) { s.getRange(i + 2, 1, 1, row.length).setValues([row]); data[i] = row; }
    else { s.getRange(s.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row]); data.push(row); }
  });
  toDelete.sort(function (a, b) { return b - a; }).forEach(function (r) { s.deleteRow(r); });
}

function putClass(c) {
  var lop = rows('lop'), found = false;
  lop = lop.map(function (r) { if (r[0] === c.id) { found = true; return [c.id, c.name, r[2]]; } return r; });
  if (!found) lop.push([c.id, c.name, String(c.created || Date.now())]);
  writeRows('lop', lop);

  var hs = rows('hs').filter(function (r) { return r[0] !== c.id; });
  c.students.forEach(function (st, i) { hs.push([c.id, c.name, st.id, st.name, String(i + 1), st.archived ? 'Đã xoá' : 'Đang học']); });
  writeRows('hs', hs);

  // cập nhật tên lớp / tên học sinh trong bảng điểm danh nếu vừa đổi tên
  var names = {};
  c.students.forEach(function (st) { names[st.id] = st.name; });
  var dd = rows('dd'), changed = false;
  dd.forEach(function (r) {
    if (r[5] !== c.id) return;
    if (r[1] !== c.name) { r[1] = c.name; changed = true; }
    if (names[r[6]] && r[2] !== names[r[6]]) { r[2] = names[r[6]]; changed = true; }
  });
  if (changed) writeRows('dd', dd);
}

function delClass(id) {
  keepRows('lop', function (r) { return r[0] !== id; });
  keepRows('hs', function (r) { return r[0] !== id; });
  keepRows('dd', function (r) { return r[5] !== id; });
}
