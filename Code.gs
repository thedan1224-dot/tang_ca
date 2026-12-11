/**
 * CHẤM CÔNG TĂNG CA - PHÒNG KSCL
 * Backend Google Apps Script + Google Sheet, có phân quyền theo từng người.
 *
 * Sheet "NhanVien": Mã NV | Họ tên | Bộ phận | PIN | Vai trò   (NV = chỉ thấy của mình, QL = thấy tất cả)
 * Sheet "TangCa"  : dữ liệu tăng ca (tự tạo)
 *
 * Mọi yêu cầu đều qua doPost và được kiểm tra Mã NV + PIN ở phía máy chủ.
 * Danh sách tăng ca KHÔNG được trả về nếu chưa đăng nhập đúng.
 */

const SHEET_DATA = 'TangCa';
const SHEET_USERS = 'NhanVien';
const TZ = 'Asia/Ho_Chi_Minh';
const MAX_FAILS = 5;          // sai PIN quá số lần này sẽ bị khóa tạm
const LOCK_SECONDS = 600;     // thời gian khóa (giây)

const TYPES = { 'Ngày thường': 1.5, 'Ngày nghỉ hằng tuần': 2, 'Ngày lễ, Tết': 3 };

const HEADERS = [
  'ID', 'Thời gian gửi', 'Ngày', 'Mã NV', 'Họ tên', 'Bộ phận',
  'Bắt đầu', 'Kết thúc', 'Nghỉ (phút)', 'Số giờ', 'Loại tăng ca', 'Hệ số',
  'Nội dung công việc', 'Ghi chú', 'Trạng thái'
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
      case 'list':
        return json_({ ok: true, rows: listRows_(user, body) });
      case 'add':
        return withLock_(() => addRow_(user, body.record || {}));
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
    // PHÂN QUYỀN: NV chỉ thấy dòng của chính mình, QL thấy tất cả
    if (user.role !== 'QL' && norm_(r[COL['Mã NV']]).toLowerCase() !== user.empId.toLowerCase()) return;
    if (body.month && String(r[COL['Ngày']]).slice(0, 7) !== body.month) return;
    rows.push({
      id: r[COL['ID']], sentAt: r[COL['Thời gian gửi']], date: r[COL['Ngày']],
      empId: r[COL['Mã NV']], name: r[COL['Họ tên']], dept: r[COL['Bộ phận']],
      start: r[COL['Bắt đầu']], end: r[COL['Kết thúc']],
      breakMin: Number(r[COL['Nghỉ (phút)']]) || 0, hours: Number(r[COL['Số giờ']]) || 0,
      type: r[COL['Loại tăng ca']], rate: Number(r[COL['Hệ số']]) || 1,
      task: r[COL['Nội dung công việc']], note: r[COL['Ghi chú']]
    });
  });
  rows.sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));
  return rows;
}

function addRow_(user, r) {
  if (!r.id) fail_('Thiếu ID');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(r.date || '')) fail_('Ngày không hợp lệ');
  if (!/^\d{2}:\d{2}$/.test(r.start || '') || !/^\d{2}:\d{2}$/.test(r.end || '')) fail_('Giờ không hợp lệ');
  if (!(r.type in TYPES)) fail_('Loại tăng ca không hợp lệ');
  const hours = calcHours_(r.start, r.end, r.breakMin);
  if (!(hours > 0 && hours <= 24)) fail_('Số giờ không hợp lệ');

  const sh = dataSheet_();
  const last = sh.getLastRow();
  if (last >= 2) {
    const ids = sh.getRange(2, 1, last - 1, 1).getValues().flat();
    if (ids.indexOf(r.id) !== -1) return json_({ ok: true, duplicate: true }); // gửi lại do mạng chập chờn
  }
  const row = new Array(HEADERS.length).fill('');
  row[COL['ID']] = r.id;
  row[COL['Thời gian gửi']] = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  row[COL['Ngày']] = r.date;
  row[COL['Mã NV']] = user.empId;          // luôn lấy theo người đăng nhập, không cho gửi hộ
  row[COL['Họ tên']] = user.name;
  row[COL['Bộ phận']] = user.dept;
  row[COL['Bắt đầu']] = r.start;
  row[COL['Kết thúc']] = r.end;
  row[COL['Nghỉ (phút)']] = Number(r.breakMin) || 0;
  row[COL['Số giờ']] = hours;
  row[COL['Loại tăng ca']] = r.type;
  row[COL['Hệ số']] = TYPES[r.type];
  row[COL['Nội dung công việc']] = norm_(r.task).slice(0, 500);
  row[COL['Ghi chú']] = norm_(r.note).slice(0, 500);
  row[COL['Trạng thái']] = 'OK';
  const target = sh.getLastRow() + 1;
  [3, 7, 8].forEach(c => sh.getRange(target, c).setNumberFormat('@'));
  sh.getRange(target, 1, 1, HEADERS.length).setValues([row]);
  SpreadsheetApp.flush();
  return json_({ ok: true });
}

function deleteRow_(user, id) {
  const sh = dataSheet_();
  const last = sh.getLastRow();
  if (last < 2) fail_('Không tìm thấy bản ghi');
  const data = sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
  for (let i = 0; i < data.length; i++) {
    if (data[i][COL['ID']] === id && data[i][COL['Trạng thái']] !== 'DELETED') {
      const owner = norm_(data[i][COL['Mã NV']]).toLowerCase() === user.empId.toLowerCase();
      if (!owner && user.role !== 'QL') fail_('Bạn không có quyền xóa bản ghi này');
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
