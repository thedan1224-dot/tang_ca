/**
 * CHẤM CÔNG TĂNG CA - PHÒNG KSCL
 * Backend Google Apps Script + Google Sheet, có phân quyền theo từng người.
 *
 * Sheet "NhanVien": Mã NV | Họ tên | Bộ phận | PIN | Vai trò   (NV = chỉ thấy của mình, QL = thấy tất cả)
 * Sheet "TangCa"  : dữ liệu tăng ca (tự tạo)
 *
 * Mọi yêu cầu đều qua doPost và được kiểm tra Mã NV + PIN ở phía máy chủ.
 * Danh sách tăng ca KHÔNG được trả về nếu chưa đăng nhập đúng.
 * Ai cũng có thể gửi tăng ca cho nhiều người (mỗi người 1 dòng); cột "Người nhập" ghi người gửi.
 */

const SHEET_DATA = 'TangCa';
const SHEET_USERS = 'NhanVien';
const TZ = 'Asia/Ho_Chi_Minh';
const MAX_FAILS = 5;          // sai PIN quá số lần này sẽ bị khóa tạm
const LOCK_SECONDS = 600;     // thời gian khóa (giây)

const HEADERS = [
  'ID', 'Thời gian gửi', 'Ngày', 'Mã NV', 'Họ tên', 'Bộ phận',
  'Bắt đầu', 'Kết thúc', 'Nghỉ (phút)', 'Số giờ',
  'Nội dung công việc', 'Ghi chú', 'Trạng thái', 'Người nhập', 'Sửa lúc', 'Nội dung sửa'
];
const COL = {}; HEADERS.forEach((h, i) => COL[h] = i);
const USER_HEADERS = ['Mã NV', 'Họ tên', 'Bộ phận', 'PIN', 'Vai trò'];

/* ---------- Sheet ---------- */
function dataSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_DATA);
  if (!sh) {
    sh = ss.insertSheet(SHEET_DATA);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    [3, 7, 8].forEach(c => sh.getRange(2, c, sh.getMaxRows() - 1, 1).setNumberFormat('@'));
  } else {
    // Sheet cũ thiếu cột mới (Người nhập, Sửa lúc, Nội dung sửa): tự thêm tiêu đề
    for (let c = 1; c <= HEADERS.length; c++) {
      if (norm_(sh.getRange(1, c).getValue()) === '') {
        sh.getRange(1, c).setValue(HEADERS[c - 1])
          .setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
      }
    }
  }
  return sh;
}

function userSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_USERS);
  if (!sh) {
    sh = ss.insertSheet(SHEET_USERS);
    sh.getRange(1, 1, 1, USER_HEADERS.length).setValues([USER_HEADERS])
      .setFontWeight('bold').setBackground('#c9a227');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, sh.getMaxRows() - 1, 5).setNumberFormat('@'); // giữ nguyên số 0 đầu của PIN
    sh.getRange(2, 1, 2, 5).setValues([
      ['NV001', 'Nguyễn Văn A', 'KSCL', '1111', 'NV'],
      ['QL01', 'Trưởng phòng KSCL', 'KSCL', '9999', 'QL']
    ]);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function fail_(msg) { throw new Error(msg); }
const norm_ = s => String(s == null ? '' : s).trim();

/* ---------- Xác thực ---------- */
function findUser_(empId) {
  const sh = userSheet_();
  const last = sh.getLastRow();
  if (last < 2) return null;
  const data = sh.getRange(2, 1, last - 1, 5).getDisplayValues();
  for (let i = 0; i < data.length; i++) {
    if (norm_(data[i][0]).toLowerCase() === norm_(empId).toLowerCase() && norm_(data[i][0]) !== '') {
      return { row: i + 2, empId: norm_(data[i][0]), name: norm_(data[i][1]), dept: norm_(data[i][2]),
               pin: norm_(data[i][3]), role: norm_(data[i][4]).toUpperCase() === 'QL' ? 'QL' : 'NV' };
    }
  }
  return null;
}

function allUsers_() {
  const sh = userSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 5).getDisplayValues()
    .filter(r => norm_(r[0]) !== '')
    .map(r => ({ empId: norm_(r[0]), name: norm_(r[1]), dept: norm_(r[2]) }));
}

function auth_(body) {
  const cache = CacheService.getScriptCache();
  const key = 'fail_' + norm_(body.empId).toLowerCase();
  const fails = Number(cache.get(key) || 0);
  if (fails >= MAX_FAILS) fail_('Nhập sai quá nhiều lần. Vui lòng thử lại sau 10 phút.');
  const u = findUser_(body.empId);
  if (!u || u.pin === '' || u.pin !== norm_(body.pin)) {
    cache.put(key, String(fails + 1), LOCK_SECONDS);
    fail_('Sai mã nhân viên hoặc mã PIN.');
  }
  cache.remove(key);
  return u;
}

/* ---------- Tính giờ (tính lại ở máy chủ) ---------- */
function calcHours_(start, end, breakMin) {
  const a = Number(start.slice(0, 2)) * 60 + Number(start.slice(3));
  let b = Number(end.slice(0, 2)) * 60 + Number(end.slice(3));
  if (b <= a) b += 24 * 60;
  const mins = Math.max(0, b - a - (Number(breakMin) || 0));
  return Math.round(mins / 60 * 100) / 100;
}

/* ---------- Điểm vào ---------- */
function doGet() {
  dataSheet_(); userSheet_(); // chạy lần đầu sẽ tự tạo 2 sheet TangCa và NhanVien
  return json_({ ok: true, message: 'API chấm công tăng ca KSCL đang chạy.' });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const user = auth_(body);

    switch (body.action) {
      case 'login':
        return json_({ ok: true, user: { empId: user.empId, name: user.name, dept: user.dept, role: user.role } });
      case 'staff':
        return json_({ ok: true, staff: allUsers_().map(u => ({ empId: u.empId, name: u.name, dept: u.dept })) });
      case 'list':
        return json_({ ok: true, rows: listRows_(user, body) });
      case 'add':
        return withLock_(() => addRow_(user, body.record || {}));
      case 'edit':
        return withLock_(() => editRow_(user, body));
      case 'delete':
        return withLock_(() => deleteRow_(user, body.id));
      case 'changePin':
        return withLock_(() => changePin_(user, body.newPin));
      default:
        fail_('Hành động không hợp lệ');
    }
  } catch (err) {
    return json_({ ok: false, error: err.message || String(err) });
  }
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000); // nhiều người gửi cùng lúc sẽ được xếp hàng
  try { return fn(); } finally { try { lock.releaseLock(); } catch (x) {} }
}

/* ---------- Nghiệp vụ ---------- */
function listRows_(user, body) {
  const sh = dataSheet_();
  const last = sh.getLastRow();
  const rows = [];
  if (last < 2) return rows;
  const data = sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
  data.forEach(r => {
    if (r[COL['Trạng thái']] === 'DELETED') return;
    // PHÂN QUYỀN: NV chỉ thấy dòng của mình (hoặc dòng do mình nhập hộ), QL thấy tất cả
    const me = user.empId.toLowerCase();
    if (user.role !== 'QL' && norm_(r[COL['Mã NV']]).toLowerCase() !== me &&
        norm_(r[COL['Người nhập']]).toLowerCase() !== me) return;
    if (body.month && String(r[COL['Ngày']]).slice(0, 7) !== body.month) return;
    rows.push({
      id: r[COL['ID']], sentAt: r[COL['Thời gian gửi']], date: r[COL['Ngày']],
      empId: r[COL['Mã NV']], name: r[COL['Họ tên']], dept: r[COL['Bộ phận']],
      start: r[COL['Bắt đầu']], end: r[COL['Kết thúc']],
      breakMin: Number(r[COL['Nghỉ (phút)']]) || 0, hours: Number(r[COL['Số giờ']]) || 0,
      task: r[COL['Nội dung công việc']], note: r[COL['Ghi chú']],
      enteredBy: r[COL['Người nhập']],
      editedAt: r[COL['Sửa lúc']], editLog: r[COL['Nội dung sửa']]
    });
  });
  rows.sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));
  return rows;
}

function addRow_(user, r) {
  if (!r.id) fail_('Thiếu ID');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(r.date || '')) fail_('Ngày không hợp lệ');
  if (!/^\d{2}:\d{2}$/.test(r.start || '') || !/^\d{2}:\d{2}$/.test(r.end || '')) fail_('Giờ không hợp lệ');
  const hours = calcHours_(r.start, r.end, r.breakMin);
  if (!(hours > 0 && hours <= 24)) fail_('Số giờ không hợp lệ');

  // Danh sách người tăng ca (mặc định là chính người gửi); phải có trong sheet NhanVien
  let ids = Array.isArray(r.empIds) && r.empIds.length ? r.empIds : [user.empId];
  if (ids.length > 100) fail_('Chọn tối đa 100 người mỗi lần gửi');
  const byId = {};
  allUsers_().forEach(u => byId[u.empId.toLowerCase()] = u);
  const people = [];
  ids.forEach(x => {
    const u = byId[norm_(x).toLowerCase()];
    if (!u) fail_('Không có nhân viên mã ' + x);
    if (!people.some(p => p.empId === u.empId)) people.push(u);
  });

  const sh = dataSheet_();
  const last = sh.getLastRow();
  const existing = {};
  if (last >= 2) sh.getRange(2, 1, last - 1, 1).getValues().flat().forEach(v => existing[v] = true);

  const nowStr = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  const out = [];
  people.forEach(p => {
    const rid = people.length === 1 && p.empId === user.empId ? r.id : r.id + '_' + p.empId;
    if (existing[rid]) return;   // đã ghi trước đó (gửi lại do mạng chập chờn)
    const row = new Array(HEADERS.length).fill('');
    row[COL['ID']] = rid;
    row[COL['Thời gian gửi']] = nowStr;
    row[COL['Ngày']] = r.date;
    row[COL['Mã NV']] = p.empId;
    row[COL['Họ tên']] = p.name;
    row[COL['Bộ phận']] = p.dept;
    row[COL['Bắt đầu']] = r.start;
    row[COL['Kết thúc']] = r.end;
    row[COL['Nghỉ (phút)']] = Number(r.breakMin) || 0;
    row[COL['Số giờ']] = hours;
    row[COL['Nội dung công việc']] = norm_(r.task).slice(0, 1000);
    row[COL['Ghi chú']] = norm_(r.note).slice(0, 500);
    row[COL['Trạng thái']] = 'OK';
    row[COL['Người nhập']] = user.empId;   // luôn là người đang đăng nhập
    out.push(row);
  });
  if (out.length) {
    const start = sh.getLastRow() + 1;
    [3, 7, 8].forEach(c => sh.getRange(start, c, out.length, 1).setNumberFormat('@'));
    sh.getRange(start, 1, out.length, HEADERS.length).setValues(out);
    SpreadsheetApp.flush();
  }
  return json_({ ok: true, added: out.length, duplicate: out.length === 0 });
}

function clip_(v, n) { v = String(v == null ? '' : v); return v.length > n ? v.slice(0, n) + '…' : v; }

/** Sửa bản ghi: ghi lại thời gian sửa và nội dung đã sửa (cũ → mới), cộng dồn qua các lần sửa */
function editRow_(user, body) {
  const c = body.changes || {};
  const sh = dataSheet_();
  const last = sh.getLastRow();
  if (last < 2) fail_('Không tìm thấy bản ghi');
  const data = sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (row[COL['ID']] !== body.id || row[COL['Trạng thái']] === 'DELETED') continue;

    const me = user.empId.toLowerCase();
    const allowed = norm_(row[COL['Mã NV']]).toLowerCase() === me || norm_(row[COL['Người nhập']]).toLowerCase() === me;
    if (!allowed && user.role !== 'QL') fail_('Bạn không có quyền sửa bản ghi này');

    const nw = {
      date: norm_(c.date), start: norm_(c.start), end: norm_(c.end),
      breakMin: Number(c.breakMin) || 0,
      task: norm_(c.task).slice(0, 1000), note: norm_(c.note).slice(0, 500)
    };
    if (!/^\d{4}-\d{2}-\d{2}$/.test(nw.date)) fail_('Ngày không hợp lệ');
    if (!/^\d{2}:\d{2}$/.test(nw.start) || !/^\d{2}:\d{2}$/.test(nw.end)) fail_('Giờ không hợp lệ');
    const hours = calcHours_(nw.start, nw.end, nw.breakMin);
    if (!(hours > 0 && hours <= 24)) fail_('Số giờ không hợp lệ');

    const old = {
      date: row[COL['Ngày']], start: row[COL['Bắt đầu']], end: row[COL['Kết thúc']],
      breakMin: Number(row[COL['Nghỉ (phút)']]) || 0, hours: Number(row[COL['Số giờ']]) || 0,
      task: row[COL['Nội dung công việc']], note: row[COL['Ghi chú']]
    };
    const diffs = [];
    const chk = (label, a, b) => { if (String(a) !== String(b)) diffs.push(label + ': "' + clip_(a, 120) + '" → "' + clip_(b, 120) + '"'); };
    chk('Ngày', old.date, nw.date);
    chk('Giờ bắt đầu', old.start, nw.start);
    chk('Giờ kết thúc', old.end, nw.end);
    chk('Nghỉ (phút)', old.breakMin, nw.breakMin);
    if (old.hours !== hours) diffs.push('Số giờ: ' + old.hours + ' → ' + hours);
    chk('Nội dung công việc', old.task, nw.task);
    chk('Ghi chú', old.note, nw.note);
    if (!diffs.length) return json_({ ok: true, unchanged: true });

    const ts = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    const entry = '[' + ts + '] ' + user.name + ' (' + user.empId + ') sửa — ' + diffs.join('; ');
    const prevLog = norm_(row[COL['Nội dung sửa']]);
    const r = i + 2;
    [['Ngày', nw.date], ['Bắt đầu', nw.start], ['Kết thúc', nw.end]].forEach(x =>
      sh.getRange(r, COL[x[0]] + 1).setNumberFormat('@').setValue(x[1]));
    sh.getRange(r, COL['Nghỉ (phút)'] + 1).setValue(nw.breakMin);
    sh.getRange(r, COL['Số giờ'] + 1).setValue(hours);
    sh.getRange(r, COL['Nội dung công việc'] + 1).setValue(nw.task);
    sh.getRange(r, COL['Ghi chú'] + 1).setValue(nw.note);
    sh.getRange(r, COL['Sửa lúc'] + 1).setNumberFormat('@').setValue(ts);
    sh.getRange(r, COL['Nội dung sửa'] + 1).setValue(prevLog ? prevLog + '\n' + entry : entry);
    SpreadsheetApp.flush();
    return json_({ ok: true });
  }
  fail_('Không tìm thấy bản ghi');
}

function deleteRow_(user, id) {
  const sh = dataSheet_();
  const last = sh.getLastRow();
  if (last < 2) fail_('Không tìm thấy bản ghi');
  const data = sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
  for (let i = 0; i < data.length; i++) {
    if (data[i][COL['ID']] === id && data[i][COL['Trạng thái']] !== 'DELETED') {
      const me = user.empId.toLowerCase();
      const allowed = norm_(data[i][COL['Mã NV']]).toLowerCase() === me ||
                      norm_(data[i][COL['Người nhập']]).toLowerCase() === me;
      if (!allowed && user.role !== 'QL') fail_('Bạn không có quyền xóa bản ghi này');
      sh.getRange(i + 2, COL['Trạng thái'] + 1).setValue('DELETED'); // giữ lại trong sheet làm bản sao lưu
      return json_({ ok: true });
    }
  }
  fail_('Không tìm thấy bản ghi');
}

function changePin_(user, newPin) {
  newPin = norm_(newPin);
  if (!/^\d{4,8}$/.test(newPin)) fail_('PIN mới phải gồm 4–8 chữ số');
  userSheet_().getRange(user.row, 4).setNumberFormat('@').setValue(newPin);
  return json_({ ok: true });
}
