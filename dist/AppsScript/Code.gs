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
    var key = PropertiesService.getScriptProperties().getProperty('KEY');
    var a = p.args || [], fn = p.fn;
    // Xem phiên: phải đăng nhập AssetHome (được cấp tool "kho"), hoặc có mật khẩu admin / KEY của tool
    if (fn !== 'adminCheck' && fn !== 'saveSnap' && !qlts_(p.tk, 'kho') && !(p.pw && isAdmin_(p.pw)) && !(key && String(p.key || '') === key)) return out({ ok: false, error: 'LOGIN' });
    if (fn === 'listSnaps') return out({ ok: true, data: listSnaps_() });
    if (fn === 'loadSnap') return out({ ok: true, data: loadSnap_(a[0]) });
    // Admin trang chủ AssetHome = admin tool (không cần mật khẩu admin riêng của tool)
    var portalAdmin = (function () { var q = qlts_(p.tk, 'kho'); return !!(q && q.role === 'admin'); })();
    if (fn === 'saveSnap') return out({ ok: true, data: saveSnap_(a[0], a[1], a[2], portalAdmin) });
    if (fn === 'adminCheck') return out({ ok: true, data: portalAdmin ? { ok: true, portal: true } : adminCheck_(a[0]) });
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
function isAdmin_(pw) {
  try {
    var a = Session.getActiveUser().getEmail(), e = Session.getEffectiveUser().getEmail();
    if (a && e && a === e) return true;
  } catch (x) {}
  var k = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!k || !pw) return false;
  var c = CacheService.getScriptCache(), n = Number(c.get('adm_sai') || 0);
  if (n >= 30) throw new Error('Nhập sai quá nhiều lần, thử lại sau 15 phút');
  if (String(pw) === k) return true;
  c.put('adm_sai', String(n + 1), 900);
  return false;
}
function adminCheck_(pw) {
  if (isAdmin_(pw)) return { ok: true };
  var k = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  return { ok: false, msg: k ? 'Sai mật khẩu admin.' : 'Chưa đặt mật khẩu admin: mở Apps Script, sửa và chạy hàm datMatKhauAdmin().' };
}
function saveSnap_(cut, txt, pw, portalAdmin) {
  if (portalAdmin !== true && !isAdmin_(pw)) throw new Error('Cần đăng nhập admin để lưu phiên');
  cut = String(cut);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(cut)) throw new Error('Ngày chốt không hợp lệ');
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = sh_(), f = find_(sh, cut), at = new Date().getTime(), by = who_(), rows = [];
    if (!txt) throw new Error('Không có dữ liệu để lưu');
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
/* Chạy thử 1 lần trong trình soạn thảo để cấp quyền Sheet/Drive. */
function authorize() { return ss_().getUrl(); }



/* Mật khẩu admin: đặt trong Cài đặt dự án > Thuộc tính tập lệnh > ADMIN_KEY, không ghi trong mã. Admin mới thấy Nạp dữ liệu, Đối soát, Chưa phân loại và được lưu phiên. */

/* ===== Kiểm tra phiên đăng nhập trang chủ AssetHome (24/12/2026) =====
   Tool chỉ trả dữ liệu cho người đã đăng nhập trang chủ và được cấp quyền tool này.
   Đọc thẳng Google Sheet "Home Web" (cùng tài khoản chủ), không cần khóa bí mật trong mã. */
var QLTS_HOME = '1pU9gkyYcVsawNL8U0Ck2kvjwCp6wwWr9C7cMMxWSodM';
function qlts_(token, app) {
  token = String(token || '');
  if (token.length < 40 || token.length > 120) return null;
  var c = CacheService.getScriptCache(), k = 'ql_' + token, raw = c.get(k), u = null;
  if (raw) u = JSON.parse(raw);
  else {
    var ss = SpreadsheetApp.openById(QLTS_HOME), s = ss.getSheetByName('Sessions').getDataRange().getValues(), name = '';
    for (var i = 1; i < s.length; i++) if (s[i][0] === token && new Date(s[i][3]) > new Date()) { name = String(s[i][1]).toLowerCase(); break; }
    if (!name) return null;
    ss.getSheetByName('Users').getDataRange().getValues().slice(1).forEach(function (r) {
      if (String(r[0]).toLowerCase() === name && !(r[7] === false || String(r[7]).toUpperCase() === 'FALSE')) u = { user: name, name: String(r[3] || name), role: String(r[4]), apps: String(r[5] || ''), canImport: r[6] === true || String(r[6]).toUpperCase() === 'TRUE' };
    });
    if (!u) return null;
    c.put(k, JSON.stringify(u), 300);
  }
  return u.role === 'admin' || u.apps === '*' || u.apps.split(',').indexOf(app) >= 0 ? u : null;
}
