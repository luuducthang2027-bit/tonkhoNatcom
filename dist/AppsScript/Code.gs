/* Tồn kho các chi nhánh – Web App dùng chung.
   Triển khai: Thực thi với tư cách "Tôi", ai có quyền truy cập: người trong tổ chức (hoặc danh sách cụ thể).
   Dữ liệu chung lưu NGAY TRONG GOOGLE SHEET:
   - Nếu script mở từ Google Sheet (Tiện ích mở rộng > Apps Script) thì dùng chính Sheet đó (vd "Tồn Biểu Đồ").
   - Nếu script độc lập thì tự tạo 1 Google Sheet tên "Tồn kho chi nhánh - Dữ liệu chung" trong Drive của người triển khai.
   Sheet "PhienChung": mỗi ngày chốt gồm nhiều dòng (dữ liệu nén cắt khúc) – đừng sửa tay. */
var SHEET = 'PhienChung', CHUNK = 45000;

function api_(p) {
  var out = function (o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); };
  try {
    var a = p.args || [], fn = p.fn;
    // Tab "Phiếu đi đường" mở công khai theo yêu cầu: CHỈ lệnh đọc này không cần đăng nhập.
    // Mọi người chỉ nhận bản công khai (phiếu kho → kho). Phiếu kho → trạm và thanh lý chỉ trả cho admin AssetHome.
    if (fn === 'pdLoad') { var pu = p.tk ? qlts_(p.tk, 'kho', true) : null; return out({ ok: true, data: pdLoad_(!!pu && pu.role === 'admin') }); }
    // Mọi lệnh khác đều phải đăng nhập AssetHome và được cấp tool "kho". Quyền admin = vai trò admin của tài khoản AssetHome
    // (không còn mật khẩu admin dùng chung, không còn khóa KEY). Lệnh ghi và kiểm tra admin luôn đọc lại tài khoản, không dùng bộ nhớ đệm.
    var sensitive = (fn === 'saveSnap' || fn === 'pdSave' || fn === 'whoami' || fn === 'adminCheck');
    var u = qlts_(p.tk, 'kho', sensitive);
    if (!u) return out({ ok: false, error: 'LOGIN' });
    var admin = u.role === 'admin';
    if (fn === 'whoami') return out({ ok: true, data: { admin: admin, user: u.user, name: u.name } });
    if (fn === 'adminCheck') return out({ ok: true, data: admin ? { ok: true } : { ok: false, msg: 'Tài khoản AssetHome này chưa có vai trò admin.' } });
    if (fn === 'listSnaps') return out({ ok: true, data: listSnaps_() });
    if (fn === 'loadSnap') return out({ ok: true, data: loadSnap_(a[0]) });
    if (fn === 'saveSnap') {
      if (!admin) return out({ ok: false, error: 'Chỉ tài khoản admin AssetHome được lưu phiên' });
      return out({ ok: true, data: saveSnap_(a[0], a[1], u.user) });
    }
    if (fn === 'pdSave') {
      if (!admin) return out({ ok: false, error: 'Chỉ tài khoản admin AssetHome được nạp file phiếu' });
      return out({ ok: true, data: pdSave_(a[0], a[1], a[2], u.user, a[3]) });
    }
    return out({ ok: false, error: 'Hàm không hợp lệ' });
  } catch (e) { return out({ ok: false, error: String(e.message || e) }); }
}
function doPost(e) {
  var b = {}; try { b = JSON.parse(e.postData.contents); } catch (x) {}
  return api_(b);
}
// Giao diện chỉ chạy ở GitHub Pages (có đăng nhập AssetHome); link /exec chỉ còn là máy chủ dữ liệu
function doGet() {
  return ContentService.createTextOutput('Tồn kho các chi nhánh: mở tại https://luuducthang2027-bit.github.io/tonkhoNatcom/');
}
function ss_() {
  var s = null;
  try { s = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (s) return s;
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('SSID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  s = SpreadsheetApp.create('Tồn kho chi nhánh - Dữ liệu chung');
  p.setProperty('SSID', s.getId());
  return s;
}
function sh_() {
  var s = ss_(), sh = s.getSheetByName(SHEET);
  if (!sh) {
    sh = s.insertSheet(SHEET);
    sh.getRange('A1:E1').setValues([['Ngày chốt', 'Cập nhật (ms)', 'Người lưu', 'Khúc', 'Dữ liệu nén – không sửa tay']]).setFontWeight('bold');
    sh.getRange('A:A').setNumberFormat('@'); sh.getRange('E:E').setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}
function who_() { try { return Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail(); } catch (e) { return ''; } }
function find_(sh, cut) {
  var n = sh.getLastRow(); if (n < 2) return { first: 0, count: 0 };
  var v = sh.getRange(2, 1, n - 1, 1).getValues(), first = 0, count = 0;
  for (var i = 0; i < v.length; i++) if (String(v[i][0]) === cut) { if (!first) first = i + 2; count++; }
  return { first: first, count: count };
}
function saveSnap_(cut, txt, who) {
  cut = String(cut);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(cut)) throw new Error('Ngày chốt không hợp lệ');
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = sh_(), f = find_(sh, cut), at = new Date().getTime(), by = String(who || who_() || ''), rows = [];
    if (!txt) throw new Error('Không có dữ liệu để lưu');
    if (String(txt).length > 8000000) throw new Error('Dữ liệu phiên quá lớn');
    for (var i = 0, k = 0; i < txt.length; i += CHUNK, k++) rows.push([cut, String(at), by, String(k), txt.substr(i, CHUNK)]);
    var r0 = sh.getLastRow() + 1;
    sh.getRange(r0, 1, rows.length, 5).setNumberFormat('@').setValues(rows);
    SpreadsheetApp.flush();
    if (f.count) sh.deleteRows(f.first, f.count); // ghi bản mới xong mới xóa bản cũ
    return { id: cut, name: 'ton_kho_' + cut, at: at, by: by };
  } finally { lock.releaseLock(); }
}
function listSnaps_() {
  var sh = sh_(), n = sh.getLastRow(), out = [], seen = {};
  if (n < 2) return out;
  var v = sh.getRange(2, 1, n - 1, 3).getValues();
  for (var i = 0; i < v.length; i++) {
    var c = String(v[i][0]);
    if (/^\d{4}-\d{2}-\d{2}$/.test(c) && !seen[c]) { seen[c] = 1; out.push({ id: c, name: 'ton_kho_' + c, at: Number(v[i][1]) || 0, by: String(v[i][2] || '') }); }
  }
  out.sort(function (a, b) { return a.id < b.id ? 1 : -1; });
  return out;
}
function loadSnap_(id) {
  var sh = sh_(), n = sh.getLastRow(), rows = [], at = 0;
  if (n > 1) sh.getRange(2, 1, n - 1, 2).getValues().forEach(function (r, i) { if (String(r[0]) === String(id)) { rows.push([i + 2, Number(r[1])]); at = Math.max(at, Number(r[1])); } });
  rows = rows.filter(function (r) { return r[1] === at; }).map(function (r) { return r[0]; }); // chỉ lấy lần lưu mới nhất
  if (!rows.length) throw new Error('Không thấy phiên ' + id + ' trong Sheet');
  var v = sh.getRange(rows[0], 4, rows[rows.length - 1] - rows[0] + 1, 2).getValues();
  v.sort(function (a, b) { return Number(a[0]) - Number(b[0]); });
  return v.map(function (r) { return String(r[1]); }).join('');
}
/* ===== Phiếu đi đường =====
   Tab "PhieuDiDuong": sổ phiếu nén cắt khúc (đừng sửa tay). Tab "PhieuDiDuong_TongHop": bảng tổng hợp từng lần nạp, đọc được. */
var PD_SHEET = 'PhieuDiDuong', PD_PUB = 'PhieuDiDuong_CongKhai', PD_SUM = 'PhieuDiDuong_TongHop';
function pdSh_(name) {
  var s = ss_(), sh = s.getSheetByName(name);
  if (!sh) {
    sh = s.insertSheet(name);
    sh.getRange('A1:D1').setValues([['Cập nhật (ms)', 'Người nạp', 'Khúc', 'Dữ liệu nén – không sửa tay']]).setFontWeight('bold');
    sh.getRange('A:D').setNumberFormat('@'); sh.setFrozenRows(1);
  }
  return sh;
}
function pdAt_(sh) {
  var n = sh.getLastRow(), at = 0;
  if (n > 1) sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r) { at = Math.max(at, Number(r[0]) || 0); });
  return at;
}
function pdRead_(name) {
  var sh = ss_().getSheetByName(name), at = sh ? pdAt_(sh) : 0; if (!at) return { at: 0, txt: '' };
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().filter(function (r) { return Number(r[0]) === at; });
  v.sort(function (a, b) { return Number(a[2]) - Number(b[2]); });
  return { at: at, txt: v.map(function (r) { return String(r[3]); }).join('') };
}
function pdWrite_(name, txt, at, who) {
  var sh = pdSh_(name), rows = [], old = sh.getLastRow() - 1;
  for (var i = 0, k = 0; i < txt.length; i += CHUNK, k++) rows.push([String(at), String(who || ''), String(k), txt.substr(i, CHUNK)]);
  sh.getRange(old + 2, 1, rows.length, 4).setNumberFormat('@').setValues(rows);
  SpreadsheetApp.flush();
  if (old > 0) sh.deleteRows(2, old); // ghi bản mới xong mới xóa bản cũ
}
function pdLoad_(admin) {
  if (admin) { var f = pdRead_(PD_SHEET), ps = ss_().getSheetByName(PD_PUB); return { at: f.at, txt: f.txt, full: true, pub: !!ps && pdAt_(ps) === f.at }; }
  var c = CacheService.getScriptCache(), m = c.get('pdpub'); if (m) return JSON.parse(m);
  var r = pdRead_(PD_PUB), o = { at: r.at, txt: r.txt, full: false }, j = JSON.stringify(o);
  if (r.at && j.length < 90000) try { c.put('pdpub', j, 1800); } catch (e) {}
  return o;
}
function pdSave_(txt, base, sum, who, pub) {
  txt = String(txt || ''); pub = String(pub || '');
  if (!/^(gz|js):/.test(txt)) throw new Error('Dữ liệu phiếu không đúng định dạng');
  if (!/^(gz|js):/.test(pub)) throw new Error('Trang đang mở là bản cũ: tải lại trang (Ctrl+F5) rồi nạp lại');
  if (txt.length + pub.length > 8000000) throw new Error('Dữ liệu phiếu quá lớn');
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var cur = pdAt_(pdSh_(PD_SHEET));
    if (cur !== (Number(base) || 0)) throw new Error('CONFLICT'); // máy khác vừa nạp: trình duyệt sẽ tải bản mới, gộp rồi lưu lại
    var at = Math.max(new Date().getTime(), cur + 1);
    pdWrite_(PD_SHEET, txt, at, who); pdWrite_(PD_PUB, pub, at, who);
    CacheService.getScriptCache().remove('pdpub');
    try { pdSum_(sum); } catch (e) {}
    return { at: at };
  } finally { lock.releaseLock(); }
}
function pdSum_(sum) {
  if (!Array.isArray(sum) || !sum.length) return;
  var s = ss_(), sh = s.getSheetByName(PD_SUM) || s.insertSheet(PD_SUM), H = ['Ngày báo cáo', 'Phiếu treo', 'USD treo', 'Mới phát sinh', 'USD mới', 'Đã xử lý so lần trước', 'USD đã xử lý', 'Rời danh sách chưa rõ', 'Lũy kế xử lý', 'Lũy kế USD'];
  var v = sum.slice(-1000).filter(function (r) { return /^\d{4}-\d{2}-\d{2}$/.test(String(r[0])); }).map(function (r) {
    return H.map(function (_, i) { return i ? (r[i] === '' || r[i] == null || isNaN(r[i]) ? '' : Number(r[i])) : String(r[0]); });
  });
  sh.clearContents(); sh.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight('bold'); sh.setFrozenRows(1);
  if (v.length) { sh.getRange(2, 1, v.length, 1).setNumberFormat('@'); sh.getRange(2, 1, v.length, H.length).setValues(v); }
}
/* Chạy thử 1 lần trong trình soạn thảo để cấp quyền Sheet/Drive. */
function authorize() { return ss_().getUrl(); }



/* Quyền admin lấy từ vai trò admin của tài khoản AssetHome (trang chủ > Người dùng & quyền). Không còn mật khẩu admin riêng của tool.
   Nếu trước đây đã đặt thuộc tính tập lệnh ADMIN_KEY hoặc KEY: vào Cài đặt dự án > Thuộc tính tập lệnh và xóa chúng. */

/* ===== Kiểm tra phiên đăng nhập trang chủ AssetHome (24/12/2026) =====
   Tool chỉ trả dữ liệu cho người đã đăng nhập trang chủ và được cấp quyền tool này.
   Đọc thẳng Google Sheet "Home Web" (cùng tài khoản chủ), không cần khóa bí mật trong mã. */
var QLTS_HOME = '1pU9gkyYcVsawNL8U0Ck2kvjwCp6wwWr9C7cMMxWSodM';
function qlts_(token, app, fresh) {
  token = String(token || '');
  if (token.length < 40 || token.length > 120) return null;
  var c = CacheService.getScriptCache(), k = 'ql_' + token, raw = fresh ? null : c.get(k), u = null;
  if (raw) u = JSON.parse(raw);
  else {
    var ss = SpreadsheetApp.openById(QLTS_HOME), s = ss.getSheetByName('Sessions').getDataRange().getValues(), name = '';
    for (var i = 1; i < s.length; i++) if (s[i][0] === token && new Date(s[i][3]) > new Date()) { name = String(s[i][1]).toLowerCase(); break; }
    if (!name) return null;
    ss.getSheetByName('Users').getDataRange().getValues().slice(1).forEach(function (r) {
      if (String(r[0]).toLowerCase() === name && !(r[7] === false || String(r[7]).toUpperCase() === 'FALSE')) u = { user: name, name: String(r[3] || name), role: String(r[4]), apps: String(r[5] || ''), canImport: r[6] === true || String(r[6]).toUpperCase() === 'TRUE' };
    });
    if (!u) { c.remove(k); return null; }
    c.put(k, JSON.stringify(u), fresh ? 60 : 300);
  }
  return u.role === 'admin' || u.apps === '*' || u.apps.split(',').indexOf(app) >= 0 ? u : null;
}
