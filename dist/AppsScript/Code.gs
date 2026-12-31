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
    var sensitive = (fn === 'saveSnap' || fn === 'pdSave' || fn === 'kkCreate' || fn === 'kkStatus' || fn === 'kkSave' || fn === 'whoami' || fn === 'adminCheck');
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
    if (fn === 'kkList') return out({ ok: true, data: kkList_().filter(function (d) { return admin || d.st !== 'H'; }) });
    if (fn === 'kkLoad') return out({ ok: true, data: kkLoad_(a[0]) });
    if (fn === 'kkSave') return out({ ok: true, data: kkSave_(a[0], a[1], u.name || u.user) });
    if (fn === 'kkCreate' || fn === 'kkStatus') {
      if (!admin) return out({ ok: false, error: 'Chỉ tài khoản admin AssetHome được tạo hoặc khóa đợt kiểm kê' });
      return out({ ok: true, data: fn === 'kkCreate' ? kkCreate_(a[0], a[1], u.name || u.user) : kkStatus_(a[0], a[1], u.name || u.user) });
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
/* ===== Kiểm kê kho chi nhánh =====
   4 tab đọc được bằng mắt: KiemKe_Dot (các đợt), KiemKe_SoSach (tồn sổ chụp lúc tạo đợt), KiemKe_Dem (số đếm), KiemKe_NhatKy (ai sửa gì, lúc nào).
   Tạo/khóa/hủy đợt: chỉ admin AssetHome. Nhập đếm: ai có quyền tool "kho", khi đợt đang mở. Đếm = trống nghĩa là chưa đếm, 0 là đã đếm và không thấy hàng. */
var KK_H = {
  KiemKe_Dot: ['Mã đợt', 'Tên đợt', 'Ngày chốt sổ', 'Bắt đầu', 'Hạn xong', 'Trạng thái', 'Phạm vi (JSON)', 'Người tạo', 'Lúc tạo (ms)'],
  KiemKe_SoSach: ['Mã đợt', 'Chi nhánh', 'Loại kho', 'Mã kho', 'Mã hàng', 'Tên hàng', 'SL sổ', 'Đơn giá USD'],
  KiemKe_Dem: ['Mã đợt', 'Mã kho', 'Mã hàng', 'Tên hàng', 'Nhập sau chốt', 'Xuất sau chốt', 'Đếm thực tế', 'Nguyên nhân', 'Ghi chú', 'Ngoài sổ', 'Đơn giá USD', 'Người đếm', 'Lúc lưu (ms)'],
  KiemKe_NhatKy: ['Lúc', 'Người', 'Mã đợt', 'Mã kho', 'Mã hàng', 'Số cũ', 'Số mới']
};
var KK_TXT = { KiemKe_Dot: [1, 2, 3, 4, 5, 6, 7, 8], KiemKe_SoSach: [1, 2, 3, 4, 5, 6], KiemKe_Dem: [1, 2, 3, 4, 8, 9, 10, 12], KiemKe_NhatKy: [1, 2, 3, 4, 5] };
var KK_CN = ['ART', 'CEN', 'NOR', 'NOT', 'OUE01', 'OUE02', 'OUE03', 'SUD'], KK_LOAI = ['NEW', 'NOC', 'ROT', 'BROKEN', 'TOOL', 'KHAC'];
var KK_LYDO = ['', 'nhap', 'xuat', 'nham', 'dem', 'mat', 'hong', 'khac'];
function kkSh_(name) {
  var s = ss_(), sh = s.getSheetByName(name);
  if (!sh) { sh = s.insertSheet(name); sh.getRange(1, 1, 1, KK_H[name].length).setValues([KK_H[name]]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
// chữ bắt đầu bằng = + - @ được chèn khoảng trắng phía trước để Sheet không hiểu là công thức
function kkT_(v, n) { v = String(v == null ? '' : v).replace(/[\u0000-\u001f]+/g, ' ').trim().slice(0, n || 200); return /^[=+\-@']/.test(v) ? ' ' + v : v; }
function kkN_(v, neg) { if (typeof v !== 'number' || !isFinite(v) || Math.abs(v) > 1e9 || (v < 0 && !neg)) throw new Error('Số không hợp lệ'); return Math.round(v * 1e6) / 1e6; }
function kkRead_(name) { var sh = kkSh_(name), n = sh.getLastRow(); return n < 2 ? [] : sh.getRange(2, 1, n - 1, KK_H[name].length).getValues(); }
function kkPut_(sh, name, r0, rows) {
  var need = r0 + rows.length - 1 - sh.getMaxRows(); if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need + 200);
  KK_TXT[name].forEach(function (c) { sh.getRange(r0, c, rows.length, 1).setNumberFormat('@'); });
  sh.getRange(r0, 1, rows.length, rows[0].length).setValues(rows);
}
function kkS_(v) { return String(v == null ? '' : v).trim(); }
function kkDot_(r) { var sc = []; try { sc = JSON.parse(r[6]); } catch (e) {} return { id: kkS_(r[0]), name: kkS_(r[1]), cut: kkS_(r[2]), from: kkS_(r[3]), due: kkS_(r[4]), st: kkS_(r[5]), sc: sc, by: kkS_(r[7]), at: Number(r[8]) || 0 }; }
function kkDem_(r) { return { k: kkS_(r[1]), c: kkS_(r[2]), n: kkS_(r[3]), i: Number(r[4]) || 0, o: Number(r[5]) || 0, q: r[6] === '' ? null : Number(r[6]), r: kkS_(r[7]), t: kkS_(r[8]), x: kkS_(r[9]) === '1' ? 1 : 0, p: r[10] === '' ? null : Number(r[10]), by: kkS_(r[11]), at: Number(r[12]) || 0 }; }
function kkList_() { return kkRead_('KiemKe_Dot').map(kkDot_).sort(function (a, b) { return b.at - a.at; }); }
function kkLoad_(id) {
  id = String(id); var d = kkList_().filter(function (x) { return x.id === id; })[0]; if (!d) throw new Error('Không thấy đợt kiểm kê');
  return { dot: d,
    so: kkRead_('KiemKe_SoSach').filter(function (r) { return kkS_(r[0]) === id; }).map(function (r) { return [kkS_(r[1]), kkS_(r[2]), kkS_(r[3]), kkS_(r[4]), kkS_(r[5]), Number(r[6]) || 0, r[7] === '' ? null : Number(r[7])]; }),
    dem: kkRead_('KiemKe_Dem').filter(function (r) { return kkS_(r[0]) === id; }).map(kkDem_) };
}
function kkLock_(f) { var l = LockService.getScriptLock(); l.waitLock(30000); try { var r = f(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); } }
function kkCreate_(d, rows, who) {
  d = d || {}; rows = rows || [];
  var D = /^\d{4}-\d{2}-\d{2}$/, name = kkT_(d.name, 80); if (!name) throw new Error('Thiếu tên đợt');
  if (!D.test(d.cut) || !D.test(d.from) || !D.test(d.due) || d.due < d.from) throw new Error('Ngày không hợp lệ');
  if (!Array.isArray(d.sc) || !d.sc.length || d.sc.length > 200 || !Array.isArray(rows) || rows.length > 20000) throw new Error('Phạm vi không hợp lệ');
  var ks = {}, sc = d.sc.map(function (x) { var k = kkS_(x[2]); if (KK_CN.indexOf(x[0]) < 0 || KK_LOAI.indexOf(x[1]) < 0 || k.indexOf(x[0] + '_') !== 0 || k.length > 60 || ks[k]) throw new Error('Kho không hợp lệ'); ks[k] = x; return [x[0], x[1], k]; });
  return kkLock_(function () {
    var at = new Date().getTime(), id = 'KK' + at, seen = {};
    var v = rows.map(function (r) {
      var k = kkS_(r[0]), c = kkS_(r[1]), key = k + '\u0001' + c; if (!ks[k] || !c || c.length > 60 || seen[key]) throw new Error('Dòng sổ không hợp lệ: ' + k + ' ' + c); seen[key] = 1;
      return [id, ks[k][0], ks[k][1], k, kkT_(c, 60), kkT_(r[2], 300), kkN_(r[3], true), r[4] == null ? '' : kkN_(r[4])];
    });
    var so = kkSh_('KiemKe_SoSach'), ds = kkSh_('KiemKe_Dot'); if (v.length) kkPut_(so, 'KiemKe_SoSach', so.getLastRow() + 1, v);
    kkPut_(ds, 'KiemKe_Dot', ds.getLastRow() + 1, [[id, name, d.cut, d.from, d.due, 'M', JSON.stringify(sc), kkT_(who, 60), at]]);
    return { id: id };
  });
}
/* M = đang mở, K = đã khóa, H = đã hủy (ẩn khỏi danh sách của người dùng thường, dữ liệu vẫn giữ trong Sheet) */
function kkStatus_(id, st, who) {
  if (['M', 'K', 'H'].indexOf(st) < 0) throw new Error('Trạng thái không hợp lệ');
  return kkLock_(function () {
    var a = kkRead_('KiemKe_Dot'); for (var i = 0; i < a.length; i++) if (kkS_(a[i][0]) === String(id)) {
      kkSh_('KiemKe_Dot').getRange(i + 2, 6).setValue(st); var l = kkSh_('KiemKe_NhatKy');
      kkPut_(l, 'KiemKe_NhatKy', l.getLastRow() + 1, [[new Date().toISOString(), kkT_(who, 60), String(id), '(trạng thái)', '', kkS_(a[i][5]), st]]); return { ok: true };
    } throw new Error('Không thấy đợt kiểm kê');
  });
}
/* items: [{k,c,n,i,o,q,r,t,p,at}], at = lúc lưu của bản đang sửa (0 = chưa có). Dòng đã bị máy khác sửa thì KHÔNG ghi đè, trả về ở conf. */
function kkSave_(id, items, who) {
  id = String(id); if (!Array.isArray(items) || !items.length || items.length > 300) throw new Error('Số dòng gửi không hợp lệ');
  return kkLock_(function () {
    var d = kkList_().filter(function (x) { return x.id === id; })[0]; if (!d) throw new Error('Không thấy đợt kiểm kê'); if (d.st !== 'M') throw new Error('KHOA');
    var ks = {}, so = {}, cur = {}; d.sc.forEach(function (x) { ks[x[2]] = 1; });
    kkRead_('KiemKe_SoSach').forEach(function (r) { if (kkS_(r[0]) === id) so[kkS_(r[3]) + '\u0001' + kkS_(r[4])] = kkS_(r[5]); });
    kkRead_('KiemKe_Dem').forEach(function (r, i) { if (kkS_(r[0]) === id) cur[kkS_(r[1]) + '\u0001' + kkS_(r[2])] = { row: i + 2, d: kkDem_(r) }; });
    var at = new Date().getTime(), add = [], upd = [], log = [], ok = [], conf = [], bad = [], seen = {}, sh = kkSh_('KiemKe_Dem');
    items.forEach(function (x) {
      var k = kkS_(x && x.k), c = kkS_(x && x.c), key = k + '\u0001' + c, o = cur[key], v;
      try {
        if (!ks[k] || !c || c.length > 60 || seen[key]) throw new Error('Kho hoặc mã không hợp lệ');
        if (KK_LYDO.indexOf(String(x.r || '')) < 0) throw new Error('Nguyên nhân không hợp lệ');
        var out = !(key in so); if (out && !kkS_(x.n)) throw new Error('Hàng ngoài sổ cần có tên');
        v = [id, k, kkT_(c, 60), kkT_(out ? x.n : so[key], 300), kkN_(x.i || 0), kkN_(x.o || 0), x.q == null ? '' : kkN_(x.q), String(x.r || ''), kkT_(x.t, 300), out ? '1' : '', out && x.p != null ? kkN_(x.p) : '', kkT_(who, 60), at];
      } catch (e) { bad.push({ k: k, c: c, e: e.message }); return; }
      seen[key] = 1;
      if (o && o.d.at !== (Number(x.at) || 0)) {
        var y = kkDem_(v); // lần gửi lại sau khi rớt mạng: máy chủ đã có đúng số này thì coi như xong
        if (y.q === o.d.q && y.i === o.d.i && y.o === o.d.o && y.r === o.d.r && y.t === o.d.t) ok.push([k, c, o.d.at, o.d.by]); else conf.push(o.d);
        return;
      }
      if (o) upd.push([o.row, v]); else add.push(v);
      if (!o || o.d.q !== (v[6] === '' ? null : v[6])) log.push([new Date(at).toISOString(), kkT_(who, 60), id, k, kkT_(c, 60), o && o.d.q != null ? o.d.q : '', v[6]]);
      ok.push([k, c, at, who]);
    });
    upd.forEach(function (u) { kkPut_(sh, 'KiemKe_Dem', u[0], [u[1]]); });
    if (add.length) kkPut_(sh, 'KiemKe_Dem', sh.getLastRow() + 1, add);
    if (log.length) { var l = kkSh_('KiemKe_NhatKy'); kkPut_(l, 'KiemKe_NhatKy', l.getLastRow() + 1, log); }
    return { ok: ok, conf: conf, bad: bad };
  });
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
