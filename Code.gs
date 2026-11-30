/**
 * STELLAR - PROJECT REPORT — Apps Script gắn với Google Sheet "QLDA_STELLAR"
 * - doGet: trả trang web (file index.html trong cùng dự án Apps Script)
 * - api_*: trang web gọi qua google.script.run
 * - Menu "QLTK" trong Sheet: tạo mã đăng nhập, sao lưu
 *
 * Quy ước bảng: dòng 1 = tên trường, dòng 2 = mô tả, dữ liệu từ dòng 3.
 */

var TZ = 'Asia/Bangkok';
var DATA_ROW = 3;
var DATE_FIELDS = ['ngay_cdt', 'ngay_thuc_te', 'deadline_cdt', 'kh_bat_dau', 'kh_ket_thuc', 'tuan'];
var TIME_FIELDS = ['thoi_diem'];
var ROLE_REVIEW = ['Trưởng', 'Duyệt'];

/* ============ TRANG WEB ============ */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(cfg_('ten_app') || 'Stellar - Project Report')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* API cho trang đặt ngoài Apps Script (GitHub Pages): POST {fn, args} dạng text/plain */
function apiMap_() {
  return { api_people: api_people, api_login: api_login, api_logout: api_logout, api_load: api_load, api_loadOld: api_loadOld,
    api_addNote: api_addNote, api_addNotes: api_addNotes, api_updateNote: api_updateNote, api_updateTask: api_updateTask,
    api_setReview: api_setReview, api_updateProject: api_updateProject,
    api_createProject: api_createProject, api_assignGroup: api_assignGroup, api_addTask: api_addTask,
    api_deleteTask: api_deleteTask, api_deleteNote: api_deleteNote,
    api_linkSave: api_linkSave, api_linkDelete: api_linkDelete, api_linkOrder: api_linkOrder,
    api_staff: api_staff, api_tkcsCreate: api_tkcsCreate, api_tkcsVerSave: api_tkcsVerSave, api_tkcsVerDelete: api_tkcsVerDelete, api_staffPhoto: api_staffPhoto, api_updateStaff: api_updateStaff };
}
function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    var fn = apiMap_()[req.fn];
    if (!fn) throw new Error('Không có chức năng ' + req.fn);
    out = { ok: true, data: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('QLTK')
    .addItem('Tạo mã đăng nhập cho người chưa có', 'taoMaDangNhap')
    .addItem('Xem mã đăng nhập (để thêm vào Authenticator)', 'xemMaDangNhap')
    .addItem('Tạo tab MauHangMuc (mẫu cho dự án mới)', 'caiMauHangMuc')
    .addItem('Làm mới dữ liệu app (sau khi sửa tay nhiều)', 'lamMoiDuLieuApp')
    .addSeparator()
    .addItem('Gửi email nhắc báo cáo ngay', 'nhacThu6')
    .addItem('Cài nhắc tự động (15h thứ Sáu, 9h thứ Hai)', 'caiDatNhacTuan')
    .addSeparator()
    .addItem('Sao lưu ngay (xuất Excel)', 'saoLuuTuan')
    .addItem('Cài sao lưu tự động mỗi thứ Hai', 'caiDatSaoLuuTuan')
    .addToUi();
}

/* ============ ĐỌC / GHI BẢNG ============ */
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function sh_(name) {
  var s = ss_().getSheetByName(name);
  if (!s) throw new Error('Không thấy tab "' + name + '" trong Sheet.');
  return s;
}

function headers_(s) {
  return s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
}

var _tz = null;
function tz_() { if (!_tz) { try { _tz = ss_().getSpreadsheetTimeZone(); } catch (e) {} _tz = _tz || TZ; } return _tz; }

function fmt_(key, v) {
  if (v instanceof Date) {
    if (TIME_FIELDS.indexOf(key) >= 0) return Utilities.formatDate(v, tz_(), "yyyy-MM-dd'T'HH:mm:ss");
    return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  }
  return v;
}

function readTable_(name) {
  var s = sh_(name);
  var last = s.getLastRow();
  var h = headers_(s);
  if (last < DATA_ROW) return [];
  var vals = s.getRange(DATA_ROW, 1, last - DATA_ROW + 1, h.length).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var row = vals[i], o = {}, any = false;
    for (var j = 0; j < h.length; j++) {
      if (!h[j]) continue;
      var v = fmt_(h[j], row[j]);
      if (v !== '' && v !== null) any = true;
      o[h[j]] = v === null ? '' : v;
    }
    if (any) { o._r = DATA_ROW + i; out.push(o); }
  }
  return out;
}

var MUC_DO = ['gap', 'vm', 'doi', 'ok', 'khong'];
/* Thêm cột vào cuối bảng nếu chưa có (dòng 1 = tên trường, dòng 2 = mô tả) */
function ensureCol_(name, key, label) {
  var s = sh_(name), h = headers_(s);
  if (h.indexOf(key) >= 0) return;
  var c = s.getLastColumn() + 1;
  if (c > s.getMaxColumns()) s.insertColumnsAfter(s.getMaxColumns(), c - s.getMaxColumns());
  s.getRange(1, c).setValue(key); s.getRange(2, c).setValue(label || key);
}

function appendRow_(name, obj) {
  var s = sh_(name), h = headers_(s);
  s.appendRow(h.map(function (k) { return obj[k] === undefined ? '' : obj[k]; }));
}

function findRow_(name, key, value) {
  var s = sh_(name), h = headers_(s), c = h.indexOf(key);
  var last = s.getLastRow();
  if (c < 0 || last < DATA_ROW) return -1;
  var col = s.getRange(DATA_ROW, c + 1, last - DATA_ROW + 1, 1).getValues();
  for (var i = 0; i < col.length; i++) if (String(col[i][0]) === String(value)) return DATA_ROW + i;
  return -1;
}

function cfg_(key) {
  try {
    var s = ss_().getSheetByName('CauHinh');
    var v = s.getRange(1, 1, s.getLastRow(), 2).getValues();
    for (var i = 0; i < v.length; i++) if (String(v[i][0]).trim() === key) return String(v[i][1]).trim();
  } catch (e) {}
  return '';
}

function now_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }

function log_(user, action, table, key, field, oldV, newV) {
  appendRow_('LichSu', { thoi_diem: now_(), nguoi: user, hanh_dong: action, bang: table, khoa: key,
    truong: field, gia_tri_cu: oldV === undefined ? '' : String(oldV), gia_tri_moi: newV === undefined ? '' : String(newV) });
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { var r = fn(); bumpVer_(); return r; } finally { lock.releaseLock(); }
}

/* ============ ĐĂNG NHẬP ============ */
function api_people() {
  return readTable_('NhanSu').filter(function (p) { return p.kich_hoat === 'Có' && p.ten && p.ten.charAt(0) !== '('; })
    .map(function (p) { return { ten: p.ten, vai_tro: p.vai_tro }; });
}

function api_login(ten, code) {
  var p = readTable_('NhanSu').filter(function (x) { return x.ten === ten && x.kich_hoat === 'Có'; })[0];
  if (!p) throw new Error('Tên chưa có trong NhanSu hoặc chưa kích hoạt.');
  var trial = cfg_('che_do_thu') === 'Có';
  if (!trial) {
    if (!p.ma_bi_mat) throw new Error('Người này chưa có mã đăng nhập. Trưởng nhóm chạy menu QLTK → Tạo mã đăng nhập.');
    if (!totpCheck_(String(p.ma_bi_mat), String(code || '').replace(/\s/g, ''))) throw new Error('Mã 6 số không đúng hoặc đã hết hạn. Mở Authenticator và nhập mã mới.');
  }
  var minutes = Number(cfg_('phut_phien')) || 10080;
  var token = Utilities.getUuid();
  var props = PropertiesService.getScriptProperties();
  props.setProperty('tok_' + token, JSON.stringify({ ten: p.ten, vai_tro: p.vai_tro, exp: Date.now() + minutes * 60000 }));
  cleanTokens_(props);
  log_(p.ten, 'Đăng nhập', 'NhanSu', p.ten, '', '', trial ? 'chế độ thử' : 'Authenticator');
  return { token: token, ten: p.ten, vai_tro: p.vai_tro };
}

function api_logout(token) { PropertiesService.getScriptProperties().deleteProperty('tok_' + token); return true; }

function auth_(token) {
  var raw = token && PropertiesService.getScriptProperties().getProperty('tok_' + token);
  if (!raw) throw new Error('PHIEN_HET_HAN');
  var u = JSON.parse(raw);
  if (u.exp < Date.now()) throw new Error('PHIEN_HET_HAN');
  // Lấy vai trò mới nhất trong tab NhanSu, để đổi vai trò có hiệu lực ngay mà không cần đăng nhập lại
  var p = currentRole_(u.ten);
  if (p === null) throw new Error('PHIEN_HET_HAN');
  if (p) u.vai_tro = p;
  return u;
}

function currentRole_(ten) {
  var cache = CacheService.getScriptCache(), key = 'role_' + ten, v = cache.get(key);
  if (v !== null) return v === '#OFF' ? null : v;
  var r = readTable_('NhanSu').filter(function (x) { return x.ten === ten; })[0];
  v = !r ? '' : (r.kich_hoat === 'Có' ? String(r.vai_tro || '') : '#OFF');
  cache.put(key, v, 60);
  return v === '#OFF' ? null : v;
}

function cleanTokens_(props) {
  var all = props.getProperties(), t = Date.now();
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('tok_') !== 0) return;
    try { if (JSON.parse(all[k]).exp < t) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); }
  });
}

/* --- TOTP (Google Authenticator, 30 giây, 6 số) --- */
function base32Decode_(s) {
  var A = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567', bits = 0, val = 0, out = [];
  s = s.toUpperCase().replace(/[^A-Z2-7]/g, '');
  for (var i = 0; i < s.length; i++) {
    val = (val << 5) | A.indexOf(s.charAt(i)); bits += 5;
    if (bits >= 8) { var b = (val >>> (bits - 8)) & 255; out.push(b > 127 ? b - 256 : b); bits -= 8; }
  }
  return out;
}

function totpAt_(secret, step) {
  var msg = [], c = step;
  for (var i = 7; i >= 0; i--) { var b = c & 255; msg[i] = b > 127 ? b - 256 : b; c = Math.floor(c / 256); }
  var h = Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_1, msg, base32Decode_(secret));
  var o = h[19] & 15;
  var n = ((h[o] & 127) << 24) | ((h[o + 1] & 255) << 16) | ((h[o + 2] & 255) << 8) | (h[o + 3] & 255);
  return ('000000' + (n % 1000000)).slice(-6);
}

function totpCheck_(secret, code) {
  if (!/^\d{6}$/.test(code)) return false;
  var step = Math.floor(Date.now() / 30000);
  for (var d = -1; d <= 1; d++) if (totpAt_(secret, step + d) === code) return true;
  return false;
}

function taoMaDangNhap() {
  var s = sh_('NhanSu'), h = headers_(s), rows = readTable_('NhanSu');
  var cSecret = h.indexOf('ma_bi_mat') + 1, made = [];
  rows.forEach(function (p) {
    if (p.kich_hoat !== 'Có' || p.ma_bi_mat || !p.ten || p.ten.charAt(0) === '(') return;
    var A = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567', sec = '';
    for (var i = 0; i < 16; i++) sec += A.charAt(Math.floor(Math.random() * 32));
    s.getRange(p._r, cSecret).setValue(sec);
    made.push(p.ten);
  });
  var msg = made.length ? 'Đã tạo mã cho: ' + made.join(', ') + '.\nMở menu QLTK → Xem mã đăng nhập để thêm vào Authenticator.' : 'Mọi người kích hoạt đều đã có mã.';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
}

function xemMaDangNhap() {
  var app = encodeURIComponent(cfg_('ten_app') || 'Quan ly Du an Stellar');
  var lines = readTable_('NhanSu').filter(function (p) { return p.ma_bi_mat; }).map(function (p) {
    return p.ten + ': ' + p.ma_bi_mat + '\n   otpauth://totp/' + app + ':' + encodeURIComponent(p.ten) + '?secret=' + p.ma_bi_mat + '&issuer=' + app;
  });
  var msg = lines.length ? 'Trong Google Authenticator: + → Nhập khóa thiết lập → Tên tài khoản tùy ý, Khóa = chuỗi 16 ký tự, Loại = Dựa trên thời gian.\n\n' + lines.join('\n') : 'Chưa ai có mã. Chạy "Tạo mã đăng nhập" trước.';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
}

/* ============ API ĐỌC ============ */
/* ---- Tải dữ liệu nhanh: bộ nhớ đệm + chỉ gửi ghi chú gần đây ---- */
var RECENT_WEEKS = 12;     // số tuần ghi chú gửi ngay khi mở app; cũ hơn tải sau
var CHUNK = 30000;         // ký tự mỗi mảnh cache (giới hạn 100KB/mảnh)

function dataVer_() { return PropertiesService.getScriptProperties().getProperty('data_ver') || '1'; }
function bumpVer_() { PropertiesService.getScriptProperties().setProperty('data_ver', String(Date.now())); }
function onEdit() { bumpVer_(); }   // sửa tay trong Sheet thì app cũng lấy bản mới
function lamMoiDuLieuApp() { bumpVer_(); try { SpreadsheetApp.getUi().alert('Đã làm mới. Lần mở app tới sẽ đọc lại toàn bộ Sheet.'); } catch (e) {} }

function pack_(rows, drop) {
  var cols = [];
  rows.forEach(function (r) { Object.keys(r).forEach(function (k) { if (k !== '_r' && (drop || []).indexOf(k) < 0 && cols.indexOf(k) < 0) cols.push(k); }); });
  return { cols: cols, rows: rows.map(function (r) { return cols.map(function (k) { return r[k] === undefined ? '' : r[k]; }); }) };
}

function buildSnapshot_() {
  var dm = {};
  var s = sh_('DanhMuc'), v = s.getDataRange().getValues();
  for (var c = 0; c < v[0].length; c++) {
    var k = String(v[0][c]).trim(); if (!k) continue;
    dm[k] = [];
    for (var r = 1; r < v.length; r++) if (String(v[r][c]).trim()) dm[k].push(String(v[r][c]).trim());
  }
  return {
    ten_app: cfg_('ten_app'),
    DuAn: readTable_('DuAn'), MocCDT: readTable_('MocCDT'), CongViec: readTable_('CongViec'),
    BaoCaoTuan: readTable_('BaoCaoTuan'), DanhGiaTuan: readTable_('DanhGiaTuan'),
    LienKet: ss_().getSheetByName('LienKet') ? readTable_('LienKet') : [],
    TKCS: ss_().getSheetByName('TKCS') ? readTable_('TKCS') : [],
    TKCS_PB: ss_().getSheetByName('TKCS_PB') ? readTable_('TKCS_PB') : [],
    NhanSu: api_people(), MauHangMuc: template_(), DanhMuc: dm
  };
}

function snapshot_() {
  var ver = dataVer_(), cache = CacheService.getScriptCache(), key = 'snap_' + ver;
  try {
    var n = Number(cache.get(key + '_n'));
    if (n) {
      var keys = []; for (var i = 0; i < n; i++) keys.push(key + '_' + i);
      var got = cache.getAll(keys), parts = [];
      for (var j = 0; j < n; j++) { if (got[keys[j]] == null) { parts = null; break; } parts.push(got[keys[j]]); }
      if (parts) return JSON.parse(parts.join(''));
    }
  } catch (e) {}
  var snap = buildSnapshot_(), str = JSON.stringify(snap), map = {}, m = 0;
  for (var p = 0; p < str.length; p += CHUNK) map[key + '_' + (m++)] = str.substr(p, CHUNK);
  map[key + '_n'] = String(m);
  try { cache.putAll(map, 21600); } catch (e) {}
  return snap;
}

function mondayOf_(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() - ((d.getDay() + 6) % 7)); }

function api_load(token) {
  var u = auth_(token), snap = snapshot_();
  var monday = mondayOf_(new Date());
  var cut = Utilities.formatDate(new Date(monday.getTime() - RECENT_WEEKS * 7 * 864e5), tz_(), 'yyyy-MM-dd');
  var recent = snap.BaoCaoTuan.filter(function (n) { return n.tuan >= cut; });
  return {
    user: u, ver: dataVer_(), ten_app: snap.ten_app,
    tuan_hien_tai: Utilities.formatDate(monday, tz_(), 'yyyy-MM-dd'),
    tu_tuan: cut, so_ghi_chu_cu: snap.BaoCaoTuan.length - recent.length,
    DuAn: pack_(snap.DuAn), MocCDT: pack_(snap.MocCDT), CongViec: pack_(snap.CongViec, ['dong_goc']),
    BaoCaoTuan: pack_(recent), DanhGiaTuan: pack_(snap.DanhGiaTuan), LienKet: pack_(snap.LienKet || []), TKCS: pack_(snap.TKCS || []), TKCS_PB: pack_(snap.TKCS_PB || []),
    NhanSu: snap.NhanSu, MauHangMuc: pack_(snap.MauHangMuc), DanhMuc: snap.DanhMuc
  };
}

/* Danh sách nhân sự (tab NhanVien). Ngày sinh chỉ trả cho Trưởng và người duyệt. */
function api_staff(token) {
  var u = auth_(token);
  if (!ss_().getSheetByName('NhanVien')) return [];
  var admin = ROLE_REVIEW.indexOf(u.vai_tro) >= 0;
  return readTable_('NhanVien').filter(function (r) { return r.ho_ten && r.trang_thai !== 'Nghỉ việc'; }).map(function (r) {
    if (!admin) delete r.ngay_sinh;
    delete r.anh_lon;
    return r;
  });
}

/* Ảnh đại diện cỡ lớn của 1 người (chỉ tải khi bấm vào ảnh) */
function api_staffPhoto(token, ma) {
  auth_(token);
  var r = findRow_('NhanVien', 'ma', ma);
  if (r < 0) return '';
  var s = sh_('NhanVien'), h = headers_(s), c = h.indexOf('anh_lon'), c2 = h.indexOf('anh');
  var v = s.getRange(r, 1, 1, h.length).getValues()[0];
  return String((c >= 0 && v[c]) || (c2 >= 0 && v[c2]) || '');
}

/* Sửa thông tin nhân sự: chỉ Trưởng và người duyệt */
var STAFF_FIELDS = ['don_vi_1', 'don_vi_2', 'bo_mon', 'vai_tro', 'kiem_nhiem', 'loai_ns', 'chuc_danh', 'quan_ly', 'email', 'sdt', 'ngay_sinh', 'ngay_vao', 'anh', 'trang_thai', 'ten_goi', 'ghi_chu'];
function api_updateStaff(token, p) {
  var u = auth_(token);
  if (ROLE_REVIEW.indexOf(u.vai_tro) < 0) throw new Error('Only Lead or Reviewer can edit staff.');
  return withLock_(function () {
    ensureCol_('NhanVien', 'bo_mon', 'Bộ môn (chuyên môn)');
    ensureCol_('NhanVien', 'vai_tro', 'Vai trò');
    ensureCol_('NhanVien', 'kiem_nhiem', 'Kiêm nhiệm (mỗi dòng: Vai trò | Ban | Phòng | Ghi chú)');
    ensureCol_('NhanVien', 'loai_ns', 'Loại (Staff / Collaborator / Intern)');
    var r = findRow_('NhanVien', 'ma', p.ma);
    if (r < 0) throw new Error('Staff not found: ' + p.ma);
    var s = sh_('NhanVien'), h = headers_(s), cur = s.getRange(r, 1, 1, h.length).getValues()[0], changed = {};
    if (p.quan_ly && findRow_('NhanVien', 'ho_ten', p.quan_ly) < 0) throw new Error('Manager not in list: ' + p.quan_ly);
    STAFF_FIELDS.forEach(function (k) {
      if (p[k] === undefined || h.indexOf(k) < 0) return;
      var old = fmt_(k, cur[h.indexOf(k)]), v = String(p[k]).trim();
      if (String(old) === v) return;
      var c = s.getRange(r, h.indexOf(k) + 1);
      if (k === 'sdt' || k === 'ngay_sinh' || k === 'ngay_vao') c.setNumberFormat('@');
      c.setValue(v);
      log_(u.ten, 'Sửa nhân sự', 'NhanVien', p.ma, k, old, v);
      changed[k] = v;
    });
    return changed;
  });
}

/* Ghi chú cũ hơn mốc `before` (app tải ngầm sau khi đã mở) */
function api_loadOld(token, before) {
  auth_(token);
  return pack_(snapshot_().BaoCaoTuan.filter(function (n) { return n.tuan < before; }));
}

/* ============ API GHI ============ */
function api_addNote(token, n) {
  var u = auth_(token);
  return withLock_(function () {
    if (!n || !n.ma_da || !n.cv_id || !n.tuan || !String(n.noi_dung || '').trim()) throw new Error('Thiếu dự án, hạng mục, tuần hoặc nội dung.');
    var tr = findRow_('CongViec', 'id', n.cv_id);
    if (tr < 0) throw new Error('Không thấy hạng mục ' + n.cv_id + '.');
    var ch = headers_(sh_('CongViec')), owner = String(sh_('CongViec').getRange(tr, ch.indexOf('nguoi_pt') + 1).getValue());
    if (owner !== u.ten && ROLE_REVIEW.indexOf(u.vai_tro) < 0) throw new Error('Hạng mục này do ' + (owner || 'người khác') + ' phụ trách. Chỉ người phụ trách hoặc người duyệt được ghi.');
    var row = {
      id: 'W' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 900 + 100),
      ma_da: n.ma_da, cv_id: n.cv_id, tuan: n.tuan, loai: n.loai || 'Đã làm',
      noi_dung: String(n.noi_dung).trim(), loai_vm: n.loai === 'Vướng mắc' ? (n.loai_vm || 'Khác') : '',
      nguoi_nhap: u.ten, thoi_diem: now_(), nguon: 'Web', tinh_trang: 'Nhập tay', ghi_chu_ra: ''
    };
    if (MUC_DO.indexOf(n.muc_do) >= 0) { ensureCol_('BaoCaoTuan', 'muc_do', 'Mức độ'); row.muc_do = n.muc_do; }
    appendRow_('BaoCaoTuan', row);
    log_(u.ten, 'Thêm ghi chú', 'BaoCaoTuan', row.id, 'noi_dung', '', row.noi_dung);
    return row;
  });
}

/* Gửi nhiều ghi chú một lần (màn Báo cáo nhanh) */
function api_addNotes(token, list, person) {
  var u = auth_(token);
  if (person && person !== u.ten && ROLE_REVIEW.indexOf(u.vai_tro) < 0) throw new Error('Chỉ người duyệt được gửi báo cáo thay người khác.');
  if (!list || !list.length) throw new Error('Chưa có ghi chú nào để gửi.');
  if (list.length > 200) throw new Error('Gửi tối đa 200 ghi chú một lần.');
  return withLock_(function () {
    var ids = {}, s = sh_('CongViec'), h = headers_(s), last = s.getLastRow();
    var ci = h.indexOf('id'), cp = h.indexOf('nguoi_pt'), reviewer = ROLE_REVIEW.indexOf(u.vai_tro) >= 0;
    if (last >= DATA_ROW) s.getRange(DATA_ROW, 1, last - DATA_ROW + 1, h.length).getValues().forEach(function (r) { ids[String(r[ci])] = String(r[cp]); });
    if (list.some(function (n) { return n && MUC_DO.indexOf(n.muc_do) >= 0; })) ensureCol_('BaoCaoTuan', 'muc_do', 'Mức độ');
    var bh = headers_(sh_('BaoCaoTuan')), rows = [], out = [], t = now_(), stamp = Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss');
    list.forEach(function (n, i) {
      if (!n || ids[n.cv_id] === undefined || !n.tuan || !String(n.noi_dung || '').trim()) throw new Error('Có ghi chú thiếu hạng mục, tuần hoặc nội dung (dòng ' + (i + 1) + ').');
      if (!reviewer && ids[n.cv_id] !== u.ten) throw new Error('Có hạng mục không do bạn phụ trách (dòng ' + (i + 1) + ').');
      var row = { id: 'W' + stamp + ('00' + i).slice(-3), ma_da: n.ma_da, cv_id: n.cv_id, tuan: n.tuan, loai: n.loai || 'Đã làm',
        noi_dung: String(n.noi_dung).trim(), loai_vm: n.loai === 'Vướng mắc' ? (n.loai_vm || 'Khác') : '',
        nguoi_nhap: u.ten, thoi_diem: t, nguon: 'Web', tinh_trang: 'Nhập tay', ghi_chu_ra: person && person !== u.ten ? 'Gửi thay ' + person : '' };
      if (MUC_DO.indexOf(n.muc_do) >= 0) row.muc_do = n.muc_do;
      rows.push(bh.map(function (k) { return row[k] === undefined ? '' : row[k]; }));
      out.push(row);
    });
    var b = sh_('BaoCaoTuan');
    b.getRange(b.getLastRow() + 1, 1, rows.length, bh.length).setValues(rows);
    log_(u.ten, 'Gửi báo cáo nhanh', 'BaoCaoTuan', out[0].id, 'so_ghi_chu', '', rows.length);
    return out;
  });
}

function api_updateNote(token, p) {
  var u = auth_(token);
  return withLock_(function () {
    if (p.muc_do !== undefined) {
      if (ROLE_REVIEW.indexOf(u.vai_tro) < 0) throw new Error('Chỉ Trưởng hoặc người duyệt được đổi mức độ.');
      if (p.muc_do !== '' && MUC_DO.indexOf(p.muc_do) < 0) throw new Error('Mức độ không hợp lệ.');
      ensureCol_('BaoCaoTuan', 'muc_do', 'Mức độ');
    }
    var r = findRow_('BaoCaoTuan', 'id', p.id);
    if (r < 0) throw new Error('Không thấy ghi chú.');
    var s = sh_('BaoCaoTuan'), h = headers_(s), cur = s.getRange(r, 1, 1, h.length).getValues()[0];
    var get = function (k) { return fmt_(k, cur[h.indexOf(k)]); };
    var reviewer = ROLE_REVIEW.indexOf(u.vai_tro) >= 0;
    if (!reviewer && get('nguoi_nhap') !== u.ten) throw new Error('Chỉ người nhập hoặc người duyệt được sửa ghi chú này.');
    var allowed = ['noi_dung', 'loai', 'loai_vm', 'tuan'];
    if (reviewer) allowed.push('tinh_trang', 'muc_do');
    if (p.tuan !== undefined && !/^\d{4}-\d{2}-\d{2}$/.test(String(p.tuan))) throw new Error('Ngày không hợp lệ.');
    var changed = {};
    allowed.forEach(function (k) {
      if (p[k] === undefined || String(p[k]) === String(get(k))) return;
      s.getRange(r, h.indexOf(k) + 1).setValue(p[k]);
      log_(u.ten, 'Sửa ghi chú', 'BaoCaoTuan', p.id, k, get(k), p[k]);
      changed[k] = p[k];
    });
    return changed;
  });
}

function api_updateTask(token, p) {
  var u = auth_(token);
  return withLock_(function () {
    var r = findRow_('CongViec', 'id', p.id);
    if (r < 0) throw new Error('Không thấy hạng mục.');
    var s = sh_('CongViec'), h = headers_(s), cur = s.getRange(r, 1, 1, h.length).getValues()[0];
    var get = function (k) { return fmt_(k, cur[h.indexOf(k)]); };
    var reviewer = ROLE_REVIEW.indexOf(u.vai_tro) >= 0;
    if (!reviewer && get('nguoi_pt') !== u.ten) throw new Error('Chỉ người phụ trách hạng mục hoặc người duyệt được sửa.');
    var allowed = ['tien_do', 'trang_thai', 'vuong_mac', 'kh_bat_dau', 'kh_ket_thuc', 'ghi_chu'];
    if (reviewer) allowed = allowed.concat(['deadline_cdt', 'nguoi_pt', 'can_ra', 'ten']);
    if (p.ten !== undefined && !String(p.ten).trim()) throw new Error('Tên hạng mục không được để trống.');
    var changed = {};
    allowed.forEach(function (k) {
      if (p[k] === undefined || String(p[k]) === String(get(k))) return;
      var v = p[k];
      if (k === 'tien_do' && v !== '') { v = Number(v); if (v > 1) v = v / 100; v = Math.max(0, Math.min(1, v)); }
      s.getRange(r, h.indexOf(k) + 1).setValue(v);
      log_(u.ten, 'Sửa hạng mục', 'CongViec', p.id, k, get(k), v);
      changed[k] = v;
    });
    return changed;
  });
}

function api_setReview(token, p) {
  var u = auth_(token);
  if (ROLE_REVIEW.indexOf(u.vai_tro) < 0) throw new Error('Chỉ người duyệt được chốt đánh giá tuần.');
  return withLock_(function () {
    var rows = readTable_('DanhGiaTuan').filter(function (x) { return x.ma_da === p.ma_da && x.tuan === p.tuan; });
    var obj = { ma_da: p.ma_da, tuan: p.tuan, rag: p.rag || '', giai_doan: p.giai_doan || '', thanh_qua: p.thanh_qua || '',
      diem_nong: p.diem_nong || '', nguoi_duyet: u.ten, thoi_diem: now_() };
    if (rows.length) {
      var s = sh_('DanhGiaTuan'), h = headers_(s);
      s.getRange(rows[0]._r, 1, 1, h.length).setValues([h.map(function (k) { return obj[k] === undefined ? '' : obj[k]; })]);
      log_(u.ten, 'Sửa đánh giá tuần', 'DanhGiaTuan', p.ma_da + '|' + p.tuan, 'rag', rows[0].rag, obj.rag);
    } else {
      appendRow_('DanhGiaTuan', obj);
      log_(u.ten, 'Chốt đánh giá tuần', 'DanhGiaTuan', p.ma_da + '|' + p.tuan, 'rag', '', obj.rag);
    }
    return obj;
  });
}

function api_updateProject(token, p) {
  var u = auth_(token);
  if (u.vai_tro !== 'Trưởng') throw new Error('Chỉ Trưởng được sửa thông tin dự án.');
  return withLock_(function () {
    var r = findRow_('DuAn', 'ma', p.ma);
    if (r < 0) throw new Error('Không thấy dự án.');
    var s = sh_('DuAn'), h = headers_(s), cur = s.getRange(r, 1, 1, h.length).getValues()[0], changed = {};
    ['ten', 'ten_thuong_mai', 'ten_goi_khac', 'trang_thai', 'ghi_chu'].forEach(function (k) {
      if (p[k] === undefined || String(p[k]) === String(cur[h.indexOf(k)])) return;
      s.getRange(r, h.indexOf(k) + 1).setValue(p[k]);
      log_(u.ten, 'Sửa dự án', 'DuAn', p.ma, k, cur[h.indexOf(k)], p[k]);
      changed[k] = p[k];
    });
    return changed;
  });
}

/* ============ SAO LƯU ============ */
function saoLuuTuan() {
  var id = ss_().getId();
  var url = 'https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx';
  var blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob();
  blob.setName('QLTK_SaoLuu_' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd') + '.xlsx');
  var folderId = cfg_('thu_muc_sao_luu');
  var folder = folderId ? DriveApp.getFolderById(folderId) : (DriveApp.getFileById(id).getParents().hasNext() ? DriveApp.getFileById(id).getParents().next() : DriveApp.getRootFolder());
  var f = folder.createFile(blob);
  Logger.log('Đã sao lưu: ' + f.getName());
  return f.getName();
}

function caiDatSaoLuuTuan() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'saoLuuTuan') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('saoLuuTuan').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(7).create();
  try { SpreadsheetApp.getUi().alert('Đã cài: mỗi thứ Hai khoảng 7h sẽ xuất một bản Excel vào thư mục sao lưu.'); } catch (e) {}
}

/* ============ NHẮC BÁO CÁO TUẦN ============ */
function mondayIso_(offsetWeeks) {
  var d = new Date(), tz = tz_();
  var dow = Number(Utilities.formatDate(d, tz, 'u')); // 1 = thứ Hai
  d = new Date(d.getTime() - (dow - 1) * 864e5 + (offsetWeeks || 0) * 7 * 864e5);
  return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
}
function addDays_(iso, n) { var p = iso.split('-'); var d = new Date(+p[0], +p[1] - 1, +p[2] + n); return Utilities.formatDate(d, tz_(), 'yyyy-MM-dd'); }

/* Danh sách hạng mục còn thiếu báo cáo của từng người trong tuần `w` (giống màn Báo cáo nhanh) */
function thieuBaoCao_(w) {
  var run = ['Đang triển khai', 'Chờ CĐT/phòng ban', 'Chờ thẩm tra/thẩm định'], done = ['Hoàn thành', 'Không thực hiện'];
  var pj = {}; readTable_('DuAn').forEach(function (p) { if (p.trang_thai === 'Đang chạy') pj[p.ma] = p.ten; });
  var notes = {}; readTable_('BaoCaoTuan').forEach(function (n) { (notes[n.cv_id] = notes[n.cv_id] || []).push(n); });
  var from = addDays_(w, -28), to28 = addDays_(w, 28), miss = {};
  readTable_('CongViec').forEach(function (t) {
    if (!t.nguoi_pt || t.cap === 'moc' || t.cap === 'xoa' || !pj[t.ma_da]) return;
    var ns = notes[t.id] || [], st = t.trang_thai, td = Number(t.tien_do);
    if (!st && t.tien_do !== '') st = td >= 0.999 ? 'Hoàn thành' : (td <= 0 ? 'Chưa bắt đầu' : 'Đang triển khai');
    if (ns.some(function (n) { return n.tuan === w && n.nguon !== 'Excel gốc'; })) return;
    if (done.indexOf(st) >= 0) return;
    var active = run.indexOf(st) >= 0 || (td > 0 && td < 1) || ns.some(function (n) { return n.tuan >= from && n.tuan < w; }) ||
      (t.deadline_cdt && t.deadline_cdt >= w && t.deadline_cdt <= to28);
    if (!active) return;
    (miss[t.nguoi_pt] = miss[t.nguoi_pt] || []).push(pj[t.ma_da] + ' — ' + (t.cap === 'nhom' ? 'Nhóm ' + t.nhom + ' (ghi chung)' : t.ten));
  });
  return miss;
}

function guiNhac_(w, lan) {
  var miss = thieuBaoCao_(w), link = cfg_('link_app') || ScriptApp.getService().getUrl();
  var app = cfg_('ten_app') || 'Stellar - Project Report', sent = [], noMail = [];
  var people = readTable_('NhanSu').filter(function (p) { return p.kich_hoat === 'Có'; });
  people.forEach(function (p) {
    var m = miss[p.ten]; if (!m || !m.length) return;
    if (!p.email) { noMail.push(p.ten); return; }
    var body = 'Chào ' + p.ten + ',\n\n' + (lan === 2 ? 'Báo cáo tuần ' : 'Nhắc báo cáo tuần ') + w.split('-').reverse().join('/') +
      ' còn ' + m.length + ' hạng mục chưa cập nhật:\n\n- ' + m.slice(0, 30).join('\n- ') + (m.length > 30 ? '\n…' : '') +
      '\n\nMở app, vào màn Báo cáo nhanh, chọn "Đúng kế hoạch" cho việc làm như đã hẹn, chỉ ghi thêm chỗ có thay đổi hoặc vướng mắc.\n' + link + '\n';
    MailApp.sendEmail(p.email, '[' + app + '] ' + (lan === 2 ? 'Còn thiếu báo cáo tuần ' : 'Nhắc báo cáo tuần ') + w.split('-').reverse().join('/'), body);
    sent.push(p.ten + ' (' + m.length + ')');
  });
  var lead = people.filter(function (p) { return p.vai_tro === 'Trưởng' && p.email; });
  var sum = 'Tuần ' + w + ' — đã nhắc: ' + (sent.join(', ') || 'không ai') + (noMail.length ? '\nChưa có email trong NhanSu: ' + noMail.join(', ') : '');
  if (lan === 2) lead.forEach(function (p) { MailApp.sendEmail(p.email, '[' + app + '] Tổng hợp thiếu báo cáo tuần ' + w.split('-').reverse().join('/'), sum + '\n\n' + link); });
  log_('Hệ thống', 'Nhắc báo cáo lần ' + lan, 'BaoCaoTuan', w, '', '', sum);
  return sum;
}
function nhacThu6() { var r = guiNhac_(mondayIso_(0), 1); try { SpreadsheetApp.getUi().alert(r); } catch (e) { Logger.log(r); } }
function nhacThu2() { guiNhac_(mondayIso_(-1), 2); }

function caiDatNhacTuan() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (['nhacThu6', 'nhacThu2'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('nhacThu6').timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(15).create();
  ScriptApp.newTrigger('nhacThu2').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(9).create();
  try { SpreadsheetApp.getUi().alert('Đã cài nhắc: 15h thứ Sáu (tuần hiện tại) và 9h thứ Hai (người còn thiếu tuần trước, kèm tổng hợp gửi Trưởng). Nhớ điền cột email trong NhanSu.'); } catch (e) {}
}

/* ============ DỰ ÁN MỚI, GIAO VIỆC ============ */
function appendRows_(name, objs) {
  if (!objs.length) return;
  var s = sh_(name), h = headers_(s);
  s.getRange(s.getLastRow() + 1, 1, objs.length, h.length).setValues(objs.map(function (o) { return h.map(function (k) { return o[k] === undefined ? '' : o[k]; }); }));
}
function needReview_(u) { if (ROLE_REVIEW.indexOf(u.vai_tro) < 0) throw new Error('Chỉ Trưởng hoặc người duyệt được làm việc này.'); }

function api_createProject(token, p) {
  var u = auth_(token); needReview_(u);
  return withLock_(function () {
    var ten = String(p.ten || '').trim();
    if (!ten) throw new Error('Chưa có tên dự án.');
    if (['LHS', 'RMH', 'UNI'].indexOf(p.luong) < 0) throw new Error('Chọn luồng LHS, RMH hoặc UNI.');
    var all = readTable_('DuAn'), low = ten.toLowerCase(), max = 0;
    all.forEach(function (d) {
      if (String(d.ten).trim().toLowerCase() === low) throw new Error('Đã có dự án tên "' + ten + '". Tên ngắn không được trùng.');
      var m = String(d.ma).match(new RegExp('^' + p.luong + '-(\\d+)$')); if (m) max = Math.max(max, Number(m[1]));
    });
    var ma = p.luong + '-' + ('0' + (max + 1)).slice(-2);
    var tpl = template_().filter(function (r) { return r.mau === p.mau; });
    if (!tpl.length) throw new Error('Không có mẫu hạng mục "' + p.mau + '".');
    var groups = p.nhom || {}, giao = p.giao || {};
    var duan = { ma: ma, ten: ten, ten_thuong_mai: p.ten_thuong_mai || '', ten_goi_khac: p.ten_goi_khac || '', luong: p.luong,
      loai_hinh: p.loai_hinh || p.mau, mau: p.mau, trang_thai: p.trang_thai || 'Đang chạy', sheet_goc: 'Tạo trên app', ghi_chu: '' };
    var moc = ['Khởi công', 'Rumor', 'Booking', 'Mở bán'].map(function (m) { return { ma_da: ma, moc: m, ten_goc: m, ngay_cdt: (p.moc || {})[m] || '' }; });
    var tasks = [], n = 0;
    tpl.forEach(function (r) {
      if (groups[r.nhom] === false) return;
      n++;
      tasks.push({ id: ma + '-' + ('00' + n).slice(-3), ma_da: ma, nhom: String(r.nhom), ten_nhom: r.ten_nhom, cap: r.cap, stt: r.cap === 'hangmuc' ? r.stt : '',
        ten: r.ten, nguoi_pt: giao[r.nhom] !== undefined ? giao[r.nhom] : (r.nguoi_pt_mac_dinh || ''), deadline_cdt: '', kh_bat_dau: '', kh_ket_thuc: '',
        tien_do: '', trang_thai: r.cap === 'hangmuc' ? 'Chưa bắt đầu' : '', tinh_trang_goc: '', vuong_mac: '', ghi_chu: '', can_ra: '', dong_goc: '' });
    });
    appendRows_('DuAn', [duan]); appendRows_('MocCDT', moc); appendRows_('CongViec', tasks);
    log_(u.ten, 'Tạo dự án', 'DuAn', ma, 'ten', '', ten + ' (' + tasks.length + ' dòng hạng mục)');
    return { duan: duan, moc: moc, tasks: tasks };
  });
}

function api_assignGroup(token, ma, nhom, nguoi) {
  var u = auth_(token); needReview_(u);
  return withLock_(function () {
    var s = sh_('CongViec'), h = headers_(s), last = s.getLastRow(), c = h.indexOf('nguoi_pt'), ids = [];
    if (last < DATA_ROW) return [];
    var v = s.getRange(DATA_ROW, 1, last - DATA_ROW + 1, h.length).getValues();
    v.forEach(function (r, i) {
      if (String(r[h.indexOf('ma_da')]) !== ma || String(r[h.indexOf('nhom')]) !== String(nhom) || r[h.indexOf('cap')] === 'moc') return;
      if (String(r[c]) === nguoi) return;
      s.getRange(DATA_ROW + i, c + 1).setValue(nguoi);
      ids.push(String(r[h.indexOf('id')]));
    });
    log_(u.ten, 'Giao cả nhóm', 'CongViec', ma + '|' + nhom, 'nguoi_pt', '', nguoi + ' (' + ids.length + ' dòng)');
    return ids;
  });
}

function api_addTask(token, p) {
  var u = auth_(token); needReview_(u);
  return withLock_(function () {
    var ten = String(p.ten || '').trim();
    if (!p.ma_da || !ten) throw new Error('Thiếu dự án hoặc tên hạng mục.');
    var rows = readTable_('CongViec').filter(function (t) { return t.ma_da === p.ma_da && String(t.nhom) === String(p.nhom); });
    var head = rows.filter(function (t) { return t.cap === 'nhom'; })[0];
    var stt = rows.reduce(function (m, t) { return Math.max(m, Number(t.stt) || 0); }, 0) + 1;
    var row = { id: p.ma_da + '-N' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss'), ma_da: p.ma_da, nhom: String(p.nhom),
      ten_nhom: head ? head.ten_nhom : (rows[0] ? rows[0].ten_nhom : ''), cap: 'hangmuc', stt: stt, ten: ten,
      nguoi_pt: p.nguoi_pt || (head ? head.nguoi_pt : ''), deadline_cdt: p.deadline_cdt || '', kh_bat_dau: '', kh_ket_thuc: '',
      tien_do: '', trang_thai: 'Chưa bắt đầu', tinh_trang_goc: '', vuong_mac: '', ghi_chu: '', can_ra: '', dong_goc: '' };
    appendRows_('CongViec', [row]);
    log_(u.ten, 'Thêm hạng mục', 'CongViec', row.id, 'ten', '', ten);
    return row;
  });
}

/* ============ BỚT HẠNG MỤC, XÓA GHI CHÚ ============ */
/* Hạng mục không xóa hẳn: đổi cấp thành "xoa" để ẩn khỏi app, giữ lịch sử ghi chú. Muốn khôi phục: sửa cột cap về "hangmuc". */
function api_deleteTask(token, id) {
  var u = auth_(token); needReview_(u);
  return withLock_(function () {
    var r = findRow_('CongViec', 'id', id);
    if (r < 0) throw new Error('Không thấy hạng mục.');
    var s = sh_('CongViec'), h = headers_(s), c = h.indexOf('cap') + 1, old = s.getRange(r, c).getValue();
    if (old === 'nhom' || old === 'moc') throw new Error('Không bớt được dòng nhóm hoặc mốc.');
    s.getRange(r, c).setValue('xoa');
    log_(u.ten, 'Bớt hạng mục', 'CongViec', id, 'cap', old, 'xoa');
    return true;
  });
}

function api_deleteNote(token, id) {
  var u = auth_(token);
  return withLock_(function () {
    var r = findRow_('BaoCaoTuan', 'id', id);
    if (r < 0) throw new Error('Không thấy ghi chú.');
    var s = sh_('BaoCaoTuan'), h = headers_(s), row = s.getRange(r, 1, 1, h.length).getValues()[0];
    if (ROLE_REVIEW.indexOf(u.vai_tro) < 0 && String(row[h.indexOf('nguoi_nhap')]) !== u.ten) throw new Error('Chỉ người nhập hoặc người duyệt được xóa ghi chú này.');
    log_(u.ten, 'Xóa ghi chú', 'BaoCaoTuan', id, 'noi_dung', row[h.indexOf('noi_dung')], '');
    s.deleteRow(r);
    return true;
  });
}

/* ============ NÚT HỒ SƠ LIÊN QUAN (tab LienKet, tự tạo khi cần) ============ */
var LK_COLS = ['id', 'ma_da', 'ten', 'url', 'thu_tu', 'nguoi_tao', 'thoi_diem'];
var LK_LABEL = ['ID (không sửa)', 'Mã dự án', 'Tên nút', 'Đường link', 'Thứ tự', 'Người tạo', 'Thời điểm'];
function lkSheet_() {
  var ss = ss_(), s = ss.getSheetByName('LienKet');
  if (!s) {
    s = ss.insertSheet('LienKet');
    s.getRange(1, 1, 1, LK_COLS.length).setValues([LK_COLS]).setFontWeight('bold').setBackground('#1F4E78').setFontColor('#FFFFFF');
    s.getRange(2, 1, 1, LK_COLS.length).setValues([LK_LABEL]).setFontStyle('italic').setBackground('#DCE6F2');
    s.setFrozenRows(2); s.setColumnWidth(3, 200); s.setColumnWidth(4, 420);
  }
  return s;
}
function lkCanCreate_(u, ma) {
  if (ROLE_REVIEW.indexOf(u.vai_tro) >= 0) return true;
  return readTable_('CongViec').some(function (t) { return t.ma_da === ma && t.nguoi_pt === u.ten; });
}

function api_linkSave(token, p) {
  var u = auth_(token);
  var ten = String(p.ten || '').trim(), url = String(p.url || '').trim();
  if (!ten) throw new Error('Chưa có tên nút.');
  if (!/^https?:\/\//i.test(url)) throw new Error('Đường link phải bắt đầu bằng http:// hoặc https://');
  return withLock_(function () {
    var s = lkSheet_(), h = headers_(s);
    if (!p.id) {
      if (!lkCanCreate_(u, p.ma_da)) throw new Error('Chỉ người tham gia dự án hoặc người duyệt được tạo nút.');
      var max = 0; readTable_('LienKet').forEach(function (l) { if (l.ma_da === p.ma_da) max = Math.max(max, Number(l.thu_tu) || 0); });
      var row = { id: 'L' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10), ma_da: p.ma_da, ten: ten, url: url,
        thu_tu: max + 1, nguoi_tao: u.ten, thoi_diem: now_() };
      appendRow_('LienKet', row);
      log_(u.ten, 'Tạo nút hồ sơ', 'LienKet', row.id, 'url', '', url);
      return row;
    }
    var r = findRow_('LienKet', 'id', p.id);
    if (r < 0) throw new Error('Không thấy nút.');
    var cur = s.getRange(r, 1, 1, h.length).getValues()[0];
    if (ROLE_REVIEW.indexOf(u.vai_tro) < 0 && String(cur[h.indexOf('nguoi_tao')]) !== u.ten) throw new Error('Chỉ người tạo nút hoặc người duyệt được sửa.');
    s.getRange(r, h.indexOf('ten') + 1).setValue(ten);
    s.getRange(r, h.indexOf('url') + 1).setValue(url);
    log_(u.ten, 'Sửa nút hồ sơ', 'LienKet', p.id, 'url', cur[h.indexOf('url')], url);
    return { id: p.id, ten: ten, url: url };
  });
}

function api_linkDelete(token, id) {
  var u = auth_(token);
  return withLock_(function () {
    var s = lkSheet_(), h = headers_(s), r = findRow_('LienKet', 'id', id);
    if (r < 0) throw new Error('Không thấy nút.');
    var cur = s.getRange(r, 1, 1, h.length).getValues()[0];
    if (ROLE_REVIEW.indexOf(u.vai_tro) < 0 && String(cur[h.indexOf('nguoi_tao')]) !== u.ten) throw new Error('Chỉ người tạo nút hoặc người duyệt được xóa.');
    log_(u.ten, 'Xóa nút hồ sơ', 'LienKet', id, 'url', cur[h.indexOf('url')], '');
    s.deleteRow(r);
    return true;
  });
}

function api_linkOrder(token, ma, ids) {
  var u = auth_(token); needReview_(u);
  return withLock_(function () {
    var s = lkSheet_(), h = headers_(s), c = h.indexOf('thu_tu') + 1;
    (ids || []).forEach(function (id, i) { var r = findRow_('LienKet', 'id', id); if (r > 0) s.getRange(r, c).setValue(i + 1); });
    log_(u.ten, 'Sắp xếp nút hồ sơ', 'LienKet', ma, 'thu_tu', '', (ids || []).join(','));
    return true;
  });
}

/* ============ THƯ MỤC TKCS (Thiết kế cơ sở) — tab TKCS ============
   Folder nằm trên MÁY TÍNH, đồng bộ lên Google Drive mục "Máy tính" (Computers) bằng Google Drive for desktop.
   Cấu trúc trên máy: <Thư mục gốc>/<Mã DA Tên DA không dấu>/TKCS/<Kien truc, Ket cau, ...>  (tạo bằng file TaoFolderTKCS.bat)
   CauHinh, khóa 'tkcs_thu_muc_goc' = link thư mục gốc trong mục Máy tính trên Drive.
   Script chỉ TÌM folder đã đồng bộ lên và gắn link vào nút; không tự tạo (Drive không đồng bộ ngược folder tạo từ web về máy). */
var TKCS_HM = [
  ['kien_truc', 'Kien truc'], ['ket_cau', 'Ket cau'], ['mep', 'MEP'], ['hvac', 'HVAC'],
  ['pccc', 'PCCC'], ['htkt', 'HTKT'], ['xlnt', 'XLNT']
];
var TK_COLS = ['ma_da', 'hang_muc', 'ten_folder', 'url', 'folder_id', 'co_noi_dung', 'link_mo', 'loai_link', 'nguoi_tao', 'thoi_diem'];
var TK_LABEL = ['Mã dự án', 'Hạng mục', 'Tên folder', 'Link folder hạng mục', 'ID folder (không sửa)', 'Có nội dung (tự quét)', 'Link nút mở (file hoặc folder)', 'Loại link', 'Người gắn', 'Thời điểm quét'];

function tkSheet_() {
  var ss = ss_(), s = ss.getSheetByName('TKCS');
  if (!s) {
    s = ss.insertSheet('TKCS');
    s.getRange(1, 1, 1, TK_COLS.length).setValues([TK_COLS]).setFontWeight('bold').setBackground('#1F4E78').setFontColor('#FFFFFF');
    s.getRange(2, 1, 1, TK_LABEL.length).setValues([TK_LABEL]).setFontStyle('italic').setBackground('#DCE6F2');
    s.setFrozenRows(2); s.setColumnWidth(4, 380);
  }
  TK_COLS.forEach(function (k, i) { ensureCol_('TKCS', k, TK_LABEL[i]); });
  return s;
}
function tkRoot_() {
  var v = cfg_('tkcs_thu_muc_goc'), m = v && v.match(/[-\w]{25,}/);
  if (!m) throw new Error('Chưa khai báo thư mục gốc TKCS (CauHinh → tkcs_thu_muc_goc).');
  return DriveApp.getFolderById(m[0]);
}
function findSub_(parent, test) {
  var it = parent.getFolders();
  while (it.hasNext()) { var f = it.next(); if (test(f.getName().trim())) return f; }
  return null;
}
function take_(it, n) { var a = []; while (it.hasNext() && a.length < n) a.push(it.next()); return a; }
/* Xác định nút trỏ vào đâu: folder chỉ có 1 file (vd 1 PDF) → link thẳng file; chỉ có 1 folder con → đi tiếp vào trong;
   có từ 2 thứ trở lên → link folder đó; rỗng → null. */
function tkTarget_(f, depth) {
  var fs = take_(f.getFiles(), 2), ds = take_(f.getFolders(), 3).filter(function (d) { return d.getFiles().hasNext() || d.getFolders().hasNext(); });
  if (!fs.length && !ds.length) return null;
  if (fs.length === 1 && !ds.length) return { url: fs[0].getUrl(), loai: 'file', ten: fs[0].getName() };
  if (!fs.length && ds.length === 1 && (depth || 0) < 3) return tkTarget_(ds[0], (depth || 0) + 1);
  return { url: f.getUrl(), loai: 'folder', ten: f.getName() };
}

/* Tìm folder TKCS của 1 dự án (đồng bộ từ máy lên), ghi/cập nhật link và cờ "có nội dung" vào tab TKCS.
   Trả về các dòng của dự án (đủ 7 hạng mục nếu tìm thấy folder). */
function tkcsLink_(ma, user, root) {
  var s = tkSheet_(), h = headers_(s), last = s.getLastRow(), t = now_();
  var vals = last > 2 ? s.getRange(3, 1, last - 2, h.length).getValues() : [];
  var C = {}; TK_COLS.forEach(function (k) { C[k] = h.indexOf(k); });
  var rowOf = {};
  vals.forEach(function (v, i) { if (String(v[C.ma_da]) === ma) rowOf[String(v[C.hang_muc]) === 'tahk' ? 'hvac' : String(v[C.hang_muc])] = i; });  // 'tahk' = tên cũ của HVAC
  var pj = findSub_(root || tkRoot_(), function (n) { return n === ma || n.indexOf(ma + ' ') === 0; });
  var tk = pj && findSub_(pj, function (n) { return n.toUpperCase() === 'TKCS'; });
  var out = [];
  if (!tk) {  // không còn folder dự án trong thư mục gốc → xóa link cũ của dự án
    Object.keys(rowOf).sort(function (x, y) { return rowOf[y] - rowOf[x]; }).forEach(function (k) { s.deleteRow(rowOf[k] + 3); });
    return out;
  }
  TKCS_HM.forEach(function (hm) {
    var i = rowOf[hm[0]], f = null;
    // Luôn tìm theo tên trong thư mục gốc hiện tại (CauHinh), không dùng ID cũ, để đổi thư mục gốc là link tự đổi theo
    if (tk) f = findSub_(tk, function (n) { n = n.toLowerCase(); return n === hm[1].toLowerCase() || (hm[0] === 'hvac' && n === 'tahk'); });
    if (!f) { if (i !== undefined) { ['url', 'folder_id', 'co_noi_dung', 'link_mo', 'loai_link'].forEach(function (k) { vals[i][C[k]] = ''; }); s.getRange(i + 3, 1, 1, h.length).setValues([vals[i]]); } return; }
    var tg = tkTarget_(f);
    if (f.getName() !== hm[1]) { try { f.setName(hm[1]); } catch (e) {} }  // đổi tên folder cũ (TAHK → HVAC) nếu Drive cho phép
    var obj = { ma_da: ma, hang_muc: hm[0], ten_folder: hm[1], url: f.getUrl(), folder_id: f.getId(),
      co_noi_dung: tg ? 'Có' : '', link_mo: tg ? tg.url : '', loai_link: tg ? tg.loai : '', nguoi_tao: i !== undefined ? vals[i][C.nguoi_tao] : (user || ''), thoi_diem: t };
    var row = TK_COLS.map(function (k) { return obj[k]; });
    if (i !== undefined) { TK_COLS.forEach(function (k) { vals[i][C[k]] = obj[k]; }); s.getRange(i + 3, 1, 1, h.length).setValues([vals[i]]); }
    else appendRow_('TKCS', obj);
    out.push(obj);
  });
  return out;
}
function api_tkcsCreate(token, ma) {
  var u = auth_(token);
  if (!lkCanCreate_(u, ma)) throw new Error('Chỉ người tham gia dự án hoặc người duyệt được gắn thư mục.');
  return withLock_(function () {
    var rows = tkcsLink_(ma, u.ten);
    if (!rows.length) throw new Error('Chưa thấy folder ' + ma + ' trên Drive (mục Máy tính). Chạy TaoFolderTKCS.bat trên máy và chờ Drive đồng bộ xong rồi bấm lại.');
    log_(u.ten, 'Quét thư mục TKCS', 'TKCS', ma, '', '', rows.filter(function (r) { return r.co_noi_dung; }).length + '/' + rows.length + ' có nội dung');
    return rows;
  });
}
/* Quét lại toàn bộ dự án: gắn link + cập nhật mục nào đã có file. Chạy tay, hoặc tự động mỗi giờ (caiQuetTKCSTuDong). */
function lienKetFolderTKCS() {
  var kq = [], root = tkRoot_();
  withLock_(function () {
    readTable_('DuAn').forEach(function (p) {
      if (!p.ma) return;
      var r = tkcsLink_(p.ma, '', root);
      if (r.length) kq.push(p.ma + ': ' + r.filter(function (x) { return x.co_noi_dung; }).length + '/' + r.length);
    });
  });
  Logger.log(kq.join(' | ') || 'Chưa thấy folder dự án nào');
}
/* Phiên bản / link nhập tay cho từng hạng mục TKCS (tab TKCS_PB). Có bản nhập tay thì nút mở bản mới nhất, ưu tiên hơn link tự quét. */
var PB_COLS = ['id', 'ma_da', 'hang_muc', 'phien_ban', 'ngay', 'url', 'ghi_chu', 'nguoi_tao', 'thoi_diem'];
var PB_LABEL = ['ID (không sửa)', 'Mã dự án', 'Hạng mục', 'Phiên bản', 'Ngày phát hành', 'Link (file hoặc folder)', 'Ghi chú', 'Người nhập', 'Thời điểm'];
function pbSheet_() {
  var ss = ss_(), s = ss.getSheetByName('TKCS_PB');
  if (!s) {
    s = ss.insertSheet('TKCS_PB');
    s.getRange(1, 1, 1, PB_COLS.length).setValues([PB_COLS]).setFontWeight('bold').setBackground('#1F4E78').setFontColor('#FFFFFF');
    s.getRange(2, 1, 1, PB_LABEL.length).setValues([PB_LABEL]).setFontStyle('italic').setBackground('#DCE6F2');
    s.setFrozenRows(2); s.setColumnWidth(6, 380);
  }
  return s;
}
function api_tkcsVerSave(token, p) {
  var u = auth_(token); needReview_(u);
  var url = String(p.url || '').trim(), ver = String(p.phien_ban || '').trim();
  if (!/^https?:\/\//i.test(url)) throw new Error('Đường link phải bắt đầu bằng http:// hoặc https://');
  if (!ver) throw new Error('Chưa có tên phiên bản.');
  if (TKCS_HM.map(function (h) { return h[0]; }).indexOf(p.hang_muc) < 0) throw new Error('Hạng mục không hợp lệ.');
  return withLock_(function () {
    var s = pbSheet_(), h = headers_(s);
    var obj = { ma_da: p.ma_da, hang_muc: p.hang_muc, phien_ban: ver, ngay: String(p.ngay || '').slice(0, 10), url: url,
      ghi_chu: String(p.ghi_chu || '').trim(), nguoi_tao: u.ten, thoi_diem: now_() };
    if (!p.id) {
      obj.id = 'V' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
      appendRow_('TKCS_PB', obj);
      log_(u.ten, 'Thêm phiên bản TKCS', 'TKCS_PB', obj.id, 'url', '', url);
      return obj;
    }
    var r = findRow_('TKCS_PB', 'id', p.id);
    if (r < 0) throw new Error('Không thấy phiên bản.');
    var cur = s.getRange(r, 1, 1, h.length).getValues()[0];
    obj.id = p.id;
    s.getRange(r, 1, 1, h.length).setValues([h.map(function (k, i) { return obj[k] !== undefined ? obj[k] : cur[i]; })]);
    log_(u.ten, 'Sửa phiên bản TKCS', 'TKCS_PB', p.id, 'url', cur[h.indexOf('url')], url);
    return obj;
  });
}
function api_tkcsVerDelete(token, id) {
  var u = auth_(token); needReview_(u);
  return withLock_(function () {
    var s = pbSheet_(), h = headers_(s), r = findRow_('TKCS_PB', 'id', id);
    if (r < 0) throw new Error('Không thấy phiên bản.');
    log_(u.ten, 'Xóa phiên bản TKCS', 'TKCS_PB', id, 'url', s.getRange(r, h.indexOf('url') + 1).getValue(), '');
    s.deleteRow(r);
    return true;
  });
}

/* Chạy 1 lần: cài lịch tự quét TKCS mỗi giờ */
function caiQuetTKCSTuDong() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'lienKetFolderTKCS') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('lienKetFolderTKCS').timeBased().everyHours(1).create();
  Logger.log('Đã cài: tự quét TKCS mỗi giờ');
}

/* Nạp ảnh đại diện: tải anh_nhanvien.json (ảnh nhỏ) và anh_nhanvien_lon.json (ảnh lớn) lên Google Drive, rồi chạy hàm này 1 lần.
   Mỗi file dạng {"Họ tên": "data:image/jpeg;base64,..."}; ghi vào cột 'anh' và 'anh_lon' của tab NhanVien theo họ tên. */
function napAnhNhanVien() {
  ensureCol_('NhanVien', 'anh_lon', 'Ảnh lớn (tự nạp)');
  var s = sh_('NhanVien'), h = headers_(s), cTen = h.indexOf('ho_ten'), n = s.getLastRow() - 2;
  if (n < 1) return;
  var ten = s.getRange(3, cTen + 1, n, 1).getValues(), log = [];
  [['anh_nhanvien.json', 'anh'], ['anh_nhanvien_lon.json', 'anh_lon']].forEach(function (x) {
    var it = DriveApp.getFilesByName(x[0]);
    if (!it.hasNext()) { log.push('Không thấy ' + x[0]); return; }
    var map = JSON.parse(it.next().getBlob().getDataAsString('UTF-8')), c = h.indexOf(x[1]);
    var col = s.getRange(3, c + 1, n, 1).getValues(), dem = 0;
    for (var i = 0; i < n; i++) { var u = map[String(ten[i][0]).trim()]; if (u) { col[i][0] = u; dem++; } }
    s.getRange(3, c + 1, n, 1).setValues(col);
    log.push(x[1] + ': ' + dem + ' người');
  });
  Logger.log(log.join(' | '));
}
