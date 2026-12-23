/**
 * Tàu Vũ Trụ Dậy Thì – máy chủ tài khoản và thống kê.
 * Dữ liệu nằm trong MỘT Google Sheet do script tự tạo (id lưu ở Script Properties, khóa SHEET_ID).
 * Không thu email, họ tên hay số điện thoại. Mật khẩu chỉ lưu dạng băm có muối.
 */
var CFG = { TZ: 'Asia/Ho_Chi_Minh', ITER: 300, MAX_REG_PER_DAY: 300, MAX_VISIT_PER_DAY: 5000, MAX_STATE: 20000, MAX_FAILS: 5, LOCK_MIN: 10 };
var SH = { SUM: 'Tổng quan', DAY: 'Theo ngày', USER: 'Tài khoản', LOG: 'Nhật ký', HELP: 'Hướng dẫn', REACT: 'Phản hồi', ASK: 'Câu hỏi', REVIEW: 'Duyệt nội dung', PP: 'Trước - sau' };
// Cột của sheet Tài khoản
var U = { NAME: 1, CREATED: 2, ACTIVE: 3, LOGINS: 4, STATIONS: 5, QUIZ: 6, VIDEOS: 7, XP: 8, TEMP: 9, SALT: 10, HASH: 11, TOKENS: 12, FAILS: 13, LOCK: 14, STATE: 15 };

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Tàu Vũ Trụ Dậy Thì')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  var out;
  try { out = api(JSON.parse(e.postData.contents)); } catch (err) { out = { ok: false, err: 'server' }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Cửa vào duy nhất cho trang web (google.script.run.api hoặc POST). */
function api(req) {
  try {
    req = req && typeof req === 'object' ? req : {};
    switch (String(req.a || '')) {
      case 'visit': return visit_(req);
      case 'register': return register_(req);
      case 'login': return login_(req);
      case 'load': return load_(req);
      case 'save': return save_(req);
      case 'logout': return logout_(req);
      case 'react': return react_(req);
      case 'reacts': return reacts_();
      case 'ask': return ask_(req);
      case 'meta': return meta_();
      case 'pp': return pp_(req);
      case 'delete': return delete_(req);
    }
    return { ok: false, err: 'bad_action' };
  } catch (err) {
    console.error(err && err.stack || err);
    return { ok: false, err: 'server' };
  }
}

/** Chạy một lần trong trình soạn để cấp quyền và tạo Sheet. Chạy lại không tạo thêm. Trả về link Sheet trong nhật ký. */
function setup() {
  var ss = ss_();
  console.log('Sheet thống kê: ' + ss.getUrl());
}

/* ---------------- tiện ích ---------------- */
function today_() { return Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm:ss'); }
function b64_(bytes) { return Utilities.base64EncodeWebSafe(bytes); }
function sha_(s) { return b64_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function hash_(pw, salt) {
  var saltBytes = Utilities.newBlob(salt).getBytes();
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  for (var i = 0; i < CFG.ITER; i++) b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, b.concat(saltBytes));
  return b64_(b);
}
function rand_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); }
function int_(v, max) { v = Math.floor(Number(v)); return isFinite(v) && v > 0 ? Math.min(v, max) : 0; }
function name_(v) { v = String(v == null ? '' : v).trim().toLowerCase(); return /^[a-z0-9_.]{3,20}$/.test(v) ? v : ''; }
function pass_(v) { v = String(v == null ? '' : v); return v.length >= 6 && v.length <= 64 ? v : ''; }

function ss_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    id = p.getProperty('SHEET_ID');
    if (id) return SpreadsheetApp.openById(id);
    var ss = build_();
    p.setProperty('SHEET_ID', ss.getId());
    return ss;
  } finally { lock.releaseLock(); }
}

function build_() {
  var ss = SpreadsheetApp.create('Tàu Vũ Trụ Dậy Thì – Thống kê (admin)');
  ss.setSpreadsheetLocale('en_US'); ss.setSpreadsheetTimeZone(CFG.TZ);
  var head = function (sh, cols) {
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#10102A').setFontColor('#00F0FF');
    sh.setFrozenRows(1);
  };
  var sum = ss.getSheets()[0]; sum.setName(SH.SUM);
  var day = ss.insertSheet(SH.DAY); day.getRange('A:A').setNumberFormat('@');
  head(day, ['Ngày', 'Lượt truy cập', 'Khách khác nhau', 'Tài khoản mới', 'Lượt đăng nhập', 'Tài khoản hoạt động']);
  var user = ss.insertSheet(SH.USER); user.getRange('A:C').setNumberFormat('@'); user.getRange('I:O').setNumberFormat('@');
  head(user, ['Tên đăng nhập', 'Ngày tạo', 'Hoạt động gần nhất', 'Số lần đăng nhập', 'Trạm đã đi', 'Câu trắc nghiệm đúng', 'Video đã xem', 'XP', 'Mật khẩu tạm (admin nhập để đặt lại)', 'salt', 'hash', 'tokens', 'fails', 'lock', 'state']);
  user.hideColumns(U.SALT, 6); user.setColumnWidth(1, 160); user.setColumnWidth(3, 170); user.setColumnWidth(9, 260);
  var log = ss.insertSheet(SH.LOG); log.getRange('A:D').setNumberFormat('@');
  head(log, ['Thời gian', 'Ngày', 'Loại', 'Ai (tên đăng nhập hoặc mã khách ẩn danh)']);
  log.setColumnWidth(1, 170); log.setColumnWidth(4, 300);
  var help = ss.insertSheet(SH.HELP);
  help.getRange(1, 1, 9, 1).setValues([
    ['Hướng dẫn cho admin'],
    ['• Tổng quan: số liệu tổng và biểu đồ theo ngày. Theo ngày: mỗi ngày một dòng.'],
    ['• Lượt truy cập: mỗi lần mở trang (mỗi phiên trình duyệt đếm một lần). Khách khác nhau: số thiết bị/trình duyệt khác nhau trong ngày.'],
    ['• Tài khoản mới: số tài khoản được tạo trong ngày. Lượt đăng nhập: số lần nhập mật khẩu thành công (không tính lần tạo tài khoản).'],
    ['• Tài khoản hoạt động: số tài khoản khác nhau có đăng ký, đăng nhập hoặc quay lại dùng trong ngày.'],
    ['• Quên mật khẩu: sang sheet Tài khoản, gõ mật khẩu tạm (từ 6 ký tự) vào cột "Mật khẩu tạm" ở dòng của học sinh. Lần đăng nhập kế tiếp bằng mật khẩu đó sẽ thành mật khẩu mới và ô này tự xóa.'],
    ['• Xóa tài khoản: xóa cả dòng trong sheet Tài khoản.'],
    ['• Tải về Excel: Tệp → Tải xuống → Microsoft Excel (.xlsx).'],
    ['• Đừng đổi tên các sheet, đừng xóa hay đổi thứ tự cột (kể cả các cột đang ẩn ở sheet Tài khoản).']
  ]);
  help.getRange('A1').setFontWeight('bold').setFontSize(14); help.setColumnWidth(1, 900);
  sum.getRange('A1').setValue('Tàu Vũ Trụ Dậy Thì – Thống kê').setFontWeight('bold').setFontSize(16);
  sum.getRange('A3:B10').setValues([
    ['Hôm nay', ''],
    ['Lượt truy cập hôm nay', "=IFERROR(VLOOKUP(TEXT(TODAY(),\"yyyy-mm-dd\"),'Theo ngày'!A:F,2,FALSE),0)"],
    ['Tài khoản mới hôm nay', "=IFERROR(VLOOKUP(TEXT(TODAY(),\"yyyy-mm-dd\"),'Theo ngày'!A:F,4,FALSE),0)"],
    ['Lượt đăng nhập hôm nay', "=IFERROR(VLOOKUP(TEXT(TODAY(),\"yyyy-mm-dd\"),'Theo ngày'!A:F,5,FALSE),0)"],
    ['Từ trước tới nay', ''],
    ['Tổng lượt truy cập', "=SUM('Theo ngày'!B2:B)"],
    ['Tổng số tài khoản', "=COUNTA('Tài khoản'!A2:A)"],
    ['Tổng lượt đăng nhập', "=SUM('Theo ngày'!E2:E)"]
  ]);
  sum.getRange('A3').setFontWeight('bold').setFontColor('#B5179E'); sum.getRange('A7').setFontWeight('bold').setFontColor('#B5179E');
  sum.getRange('B4:B10').setFontWeight('bold').setFontSize(14).setHorizontalAlignment('left');
  sum.setColumnWidth(1, 240); sum.setColumnWidth(2, 120);
  try {
    var chart = sum.newChart().asLineChart()
      .addRange(day.getRange('A1:B400')).addRange(day.getRange('D1:E400'))
      .setNumHeaders(1).setPosition(3, 4, 0, 0)
      .setOption('title', 'Truy cập, tài khoản mới và đăng nhập theo ngày').setOption('width', 760).setOption('height', 380)
      .setOption('legend', { position: 'bottom' }).build();
    sum.insertChart(chart);
  } catch (e) { console.error(e); }
  return ss;
}

/** Trả về số dòng của hôm nay trong sheet Theo ngày (tạo nếu chưa có). Gọi khi đang giữ khóa. */
function dayRow_(ss, day) {
  var sh = ss.getSheetByName(SH.DAY), lr = sh.getLastRow();
  if (lr >= 2 && String(sh.getRange(lr, 1).getValue()) === day) return lr;
  var r = lr + 1;
  sh.getRange(r, 1, 1, 6).setValues([[day, 0,
    "=COUNTUNIQUE(IFERROR(FILTER('Nhật ký'!D:D,TEXT('Nhật ký'!B:B,\"yyyy-mm-dd\")=TEXT(A" + r + ",\"yyyy-mm-dd\"),'Nhật ký'!C:C=\"truy cập\")))", 0, 0,
    "=COUNTUNIQUE(IFERROR(FILTER('Nhật ký'!D:D,TEXT('Nhật ký'!B:B,\"yyyy-mm-dd\")=TEXT(A" + r + ",\"yyyy-mm-dd\"),'Nhật ký'!C:C<>\"truy cập\")))"]]);
  return r;
}

/** Ghi một sự kiện: tăng bộ đếm của ngày và thêm dòng nhật ký. col = cột bộ đếm (0 nếu không tăng). Gọi khi đang giữ khóa. */
function bump_(ss, type, who, col, cap) {
  var day = today_(), sh = ss.getSheetByName(SH.DAY), r = dayRow_(ss, day);
  if (col) {
    var c = sh.getRange(r, col), n = Number(c.getValue()) || 0;
    if (cap && n >= cap) return false;
    c.setValue(n + 1);
  }
  ss.getSheetByName(SH.LOG).appendRow([now_(), day, type, who]);
  return true;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { return { ok: false, err: 'busy' }; }
  try { return fn(); } finally { lock.releaseLock(); }
}

function findUser_(ss, name) {
  var sh = ss.getSheetByName(SH.USER), lr = sh.getLastRow();
  if (lr < 2) return null;
  var cell = sh.getRange(2, U.NAME, lr - 1, 1).createTextFinder(name).matchEntireCell(true).matchCase(true).findNext();
  if (!cell) return null;
  var row = cell.getRow();
  return { sh: sh, row: row, v: sh.getRange(row, 1, 1, U.STATE).getValues()[0] };
}

function auth_(ss, req) {
  var name = name_(req.u), tok = String(req.t || '');
  if (!name || tok.length < 32 || tok.length > 80) return null;
  var u = findUser_(ss, name);
  if (!u) return null;
  var list = String(u.v[U.TOKENS - 1] || '').split(',');
  return list.indexOf(sha_(tok)) >= 0 ? u : null;
}

function state_(u) { var s = String(u.v[U.STATE - 1] || ''); try { return s ? JSON.parse(s) : null; } catch (e) { return null; } }

/* ---------------- các hành động ---------------- */
function visit_(req) {
  var vid = String(req.v || ''); if (!/^[a-z0-9]{8,24}$/.test(vid)) vid = 'khach';
  return withLock_(function () { bump_(ss_(), 'truy cập', vid, 2, CFG.MAX_VISIT_PER_DAY); return { ok: true }; });
}

function register_(req) {
  var name = name_(req.u), pw = pass_(req.p);
  if (!name) return { ok: false, err: 'bad_name' };
  if (!pw) return { ok: false, err: 'bad_pass' };
  var salt = rand_().slice(0, 24), h = hash_(pw, salt), tok = rand_();
  return withLock_(function () {
    var ss = ss_();
    if (findUser_(ss, name)) return { ok: false, err: 'taken' };
    if (!bump_(ss, 'đăng ký', name, 4, CFG.MAX_REG_PER_DAY)) return { ok: false, err: 'reg_full' };
    var row = []; row[U.NAME - 1] = name; row[U.CREATED - 1] = now_(); row[U.ACTIVE - 1] = now_(); row[U.LOGINS - 1] = 0;
    row[U.STATIONS - 1] = 0; row[U.QUIZ - 1] = 0; row[U.VIDEOS - 1] = 0; row[U.XP - 1] = 0; row[U.TEMP - 1] = '';
    row[U.SALT - 1] = salt; row[U.HASH - 1] = h; row[U.TOKENS - 1] = sha_(tok); row[U.FAILS - 1] = '0'; row[U.LOCK - 1] = ''; row[U.STATE - 1] = '';
    ss.getSheetByName(SH.USER).appendRow(row);
    return { ok: true, u: name, t: tok, state: null };
  });
}

function login_(req) {
  var name = name_(req.u), pw = String(req.p == null ? '' : req.p);
  if (!name || !pw || pw.length > 64) return { ok: false, err: 'wrong' };
  var ss = ss_(), pre = findUser_(ss, name);
  if (!pre) return { ok: false, err: 'wrong' };
  var want = hash_(pw, String(pre.v[U.SALT - 1]));
  return withLock_(function () {
    var u = findUser_(ss, name); if (!u) return { ok: false, err: 'wrong' };
    var v = u.v, sh = u.sh, r = u.row, nowMs = Date.now();
    if (Number(v[U.LOCK - 1]) > nowMs) return { ok: false, err: 'locked' };
    var temp = String(v[U.TEMP - 1] || ''), okTemp = temp.length >= 6 && temp === pw;
    var ok = okTemp || (String(v[U.SALT - 1]) === String(pre.v[U.SALT - 1]) && String(v[U.HASH - 1]) === want);
    if (!ok) {
      var f = (Number(v[U.FAILS - 1]) || 0) + 1;
      if (f >= CFG.MAX_FAILS) { sh.getRange(r, U.FAILS, 1, 2).setValues([['0', String(nowMs + CFG.LOCK_MIN * 60000)]]); return { ok: false, err: 'locked' }; }
      sh.getRange(r, U.FAILS).setValue(String(f));
      return { ok: false, err: 'wrong' };
    }
    if (okTemp) { var salt = rand_().slice(0, 24); sh.getRange(r, U.TEMP, 1, 3).setValues([['', salt, hash_(pw, salt)]]); }
    var tok = rand_(), list = String(v[U.TOKENS - 1] || '').split(',').filter(String);
    if (okTemp) list = [];
    list.push(sha_(tok)); list = list.slice(-3);
    sh.getRange(r, U.ACTIVE, 1, 2).setValues([[now_(), (Number(v[U.LOGINS - 1]) || 0) + 1]]);
    sh.getRange(r, U.TOKENS, 1, 3).setValues([[list.join(','), '0', '']]);
    bump_(ss, 'đăng nhập', name, 5, 0);
    return { ok: true, u: name, t: tok, state: state_(u) };
  });
}

function load_(req) {
  var ss = ss_(), u = auth_(ss, req);
  if (!u) return { ok: false, err: 'auth' };
  if (String(u.v[U.ACTIVE - 1] || '').slice(0, 10) !== today_()) {
    withLock_(function () { u.sh.getRange(u.row, U.ACTIVE).setValue(now_()); bump_(ss, 'quay lại', u.v[U.NAME - 1], 0, 0); return 0; });
  }
  return { ok: true, u: u.v[U.NAME - 1], state: state_(u) };
}

function save_(req) {
  var ss = ss_(), u = auth_(ss, req);
  if (!u) return { ok: false, err: 'auth' };
  var s; try { s = JSON.stringify(req.state || {}); } catch (e) { return { ok: false, err: 'bad_state' }; }
  if (s.length > CFG.MAX_STATE) return { ok: false, err: 'too_big' };
  var m = req.sum || {};
  u.sh.getRange(u.row, U.STATIONS, 1, 4).setValues([[int_(m.stations, 99), int_(m.quiz, 999), int_(m.videos, 999), int_(m.xp, 99999)]]);
  u.sh.getRange(u.row, U.STATE).setValue(s);
  return { ok: true };
}

function logout_(req) {
  var ss = ss_(), u = auth_(ss, req);
  if (!u) return { ok: true };
  var h = sha_(String(req.t)), list = String(u.v[U.TOKENS - 1] || '').split(',').filter(function (x) { return x && x !== h; });
  u.sh.getRange(u.row, U.TOKENS).setValue(list.join(','));
  return { ok: true };
}

/* ---------------- phản hồi ẩn danh theo trạm (chỉ lưu số đếm) ---------------- */
function reactSheet_(ss) {
  var sh = ss.getSheetByName(SH.REACT); if (sh) return sh;
  sh = ss.insertSheet(SH.REACT); sh.getRange('A:A').setNumberFormat('@');
  sh.getRange(1, 1, 1, 4).setValues([['Trạm', '😮 Mới biết', '🙋 Mình cũng vậy', '🤔 Còn thắc mắc']]).setFontWeight('bold').setBackground('#10102A').setFontColor('#00F0FF');
  sh.setFrozenRows(1); return sh;
}
function react_(req) {
  var s = String(req.s || ''), r = Number(req.r);
  if (!/^[a-z0-9]{2,4}$/.test(s) || !(r === 0 || r === 1 || r === 2)) return { ok: false, err: 'bad' };
  return withLock_(function () {
    var ss = ss_(), sh = reactSheet_(ss), lr = sh.getLastRow(), row = 0;
    if (lr >= 2) { var c = sh.getRange(2, 1, lr - 1, 1).createTextFinder(s).matchEntireCell(true).findNext(); if (c) row = c.getRow(); }
    if (!row) { row = lr + 1; sh.getRange(row, 1, 1, 4).setValues([[s, 0, 0, 0]]); }
    var cell = sh.getRange(row, 2 + r), n = (Number(cell.getValue()) || 0) + 1; if (n > 1000000) return { ok: false };
    cell.setValue(n); CacheService.getScriptCache().remove('reacts');
    return { ok: true, n: n };
  });
}
function reacts_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('reacts'); if (hit) return { ok: true, c: JSON.parse(hit) };
  var sh = reactSheet_(ss_()), lr = sh.getLastRow(), out = {};
  if (lr >= 2) sh.getRange(2, 1, lr - 1, 4).getValues().forEach(function (v) { out[v[0]] = [Number(v[1]) || 0, Number(v[2]) || 0, Number(v[3]) || 0]; });
  cache.put('reacts', JSON.stringify(out), 60);
  return { ok: true, c: out };
}

/* ---------------- bản 15: hộp câu hỏi, duyệt nội dung, trước - sau, xóa tài khoản ---------------- */
var STN = {"b1": "Da", "b2": "Tuần hoàn", "b3": "Tiêu hóa", "b4": "Hô hấp", "b5": "Xương", "b6": "Cơ", "b7": "Thần kinh", "b8": "Nội tiết", "t1": "01 Chỉ huy", "t2": "02 Hệ sinh dục 3D", "t2b": "02B Giải phẫu", "t3": "03 Một ngày", "t4": "04 Sinh sản", "t5": "05 Tình cảm", "t6": "06 Đúng/Sai", "t7": "07 Kỹ năng", "t8": "08 Internet", "t9": "09 Sẵn sàng", "t10": "10 Lần đầu", "t11": "11 Giới", "t12": "12 Ảnh & mạng", "t13": "13 Năng lượng", "t14": "14 Cảm xúc", "t15": "15 An toàn", "t16": "16 Mở lời", "t17": "17 Dấu vết số", "end": "Đích"};
function head15_(sh, cols, widths) {
  sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#10102A').setFontColor('#00F0FF').setWrap(true);
  sh.setFrozenRows(1); widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
}
/** Chữ do học sinh gõ: bỏ ký tự điều khiển, che số điện thoại và email, không để Sheets hiểu thành công thức. */
function clean_(t, max) {
  t = String(t == null ? '' : t).replace(/[\u0000-\u001f]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max);
  t = t.replace(/[\w.+-]+@[\w-]+\.[\w.]+/g, '[email đã che]').replace(/(\+?84|0)([ .-]?\d){8,10}/g, '[số đã che]');
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}
/** Giới hạn số lượt gửi mỗi ngày cho cả trang. Gọi khi đang giữ khóa. */
function quota_(key, max) {
  var p = PropertiesService.getScriptProperties(), k = 'Q_' + key, v = String(p.getProperty(k) || '').split('|'), d = today_(), n = v[0] === d ? Number(v[1]) || 0 : 0;
  if (n >= max) return false; p.setProperty(k, d + '|' + (n + 1)); return true;
}
function askSheet_(ss) {
  var sh = ss.getSheetByName(SH.ASK); if (sh) return sh;
  sh = ss.insertSheet(SH.ASK); sh.getRange('A:C').setNumberFormat('@'); sh.getRange('D:E').setNumberFormat('@');
  head15_(sh, ['Ngày', 'Cần chú ý', 'Câu hỏi (ẩn danh)', 'Câu trả lời chung cho cả lớp', 'Người trả lời', 'Đăng lên web'], [100, 130, 420, 460, 180, 110]);
  sh.getRange('C:D').setWrap(true); sh.getRange('F2:F1000').insertCheckboxes();
  sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().whenTextContains('KHẨN').setBackground('#FFD6DE').setFontColor('#B00020').setBold(true).setRanges([sh.getRange('B2:B1000')]).build()]);
  return sh;
}
function firstEmpty_(sh, col) { var v = sh.getRange(1, col, sh.getMaxRows(), 1).getValues(), i = v.length; while (i > 0 && v[i - 1][0] === '') i--; return i + 1; }
/** Chỉ lưu ngày (không lưu giờ, không lưu mã máy hay tên đăng nhập). */
function ask_(req) {
  var q = clean_(req.q, 400); if (q.length < 5) return { ok: false, err: 'short' };
  return withLock_(function () {
    if (!quota_('ask', 200)) return { ok: false, err: 'full' };
    var sh = askSheet_(ss_()), r = firstEmpty_(sh, 3); if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
    sh.getRange(r, 1, 1, 3).setValues([[today_(), req.r ? 'KHẨN: đọc ngay' : '', q]]);
    if (r > 1000) sh.getRange(r, 6).insertCheckboxes();
    return { ok: true };
  });
}
function reviewSheet_(ss) {
  var sh = ss.getSheetByName(SH.REVIEW); if (sh) return sh;
  sh = ss.insertSheet(SH.REVIEW); sh.getRange('A:E').setNumberFormat('@');
  head15_(sh, ['Mã', 'Điểm dừng', 'Người duyệt (họ tên thật)', 'Chức danh, nơi công tác', 'Ngày duyệt', 'Đã duyệt', 'Ghi chú cần sửa'], [60, 170, 230, 280, 110, 90, 360]);
  var ids = Object.keys(STN); sh.getRange(2, 1, ids.length, 2).setValues(ids.map(function (k) { return [k, STN[k]]; })); sh.getRange(2, 6, ids.length, 1).insertCheckboxes(); return sh;
}
/** Phần công khai: câu trả lời đã tick Đăng, và điểm dừng đã tick Đã duyệt có tên người duyệt. */
function meta_() {
  var c = CacheService.getScriptCache(), hit = c.get('meta15'); if (hit) return JSON.parse(hit);
  var ss = ss_(), as = ss.getSheetByName(SH.ASK), rs = ss.getSheetByName(SH.REVIEW), out = { ok: true, qa: [], review: {} };
  if (!as || !rs || !ss.getSheetByName(SH.PP)) withLock_(function () { as = askSheet_(ss); rs = reviewSheet_(ss); ppSheet_(ss); return { ok: true }; });
  if (as) { var n = firstEmpty_(as, 3) - 2; if (n > 0) as.getRange(2, 1, n, 6).getValues().forEach(function (v) { if (v[5] === true && v[3]) out.qa.push({ q: String(v[2]).replace(/^'/, ''), a: String(v[3]), by: String(v[4] || '') }); }); }
  if (rs) { var m = rs.getLastRow() - 1; if (m > 0) rs.getRange(2, 1, m, 6).getDisplayValues().forEach(function (v) { if (v[5] === 'TRUE' && v[2].trim()) out.review[v[0]] = { who: v[2], role: v[3], date: v[4] }; }); }
  out.qa = out.qa.slice(-60).reverse(); var s = JSON.stringify(out); if (s.length < 90000) c.put('meta15', s, 300);
  return out;
}
function ppSheet_(ss) {
  var sh = ss.getSheetByName(SH.PP); if (sh) return sh;
  sh = ss.insertSheet(SH.PP); sh.getRange('A:C').setNumberFormat('@');
  head15_(sh, ['Ngày', 'Lớp', 'Lúc', 'Câu 1 Tuổi dậy thì', 'Câu 2 Kinh nguyệt, mộng tinh', 'Câu 3 Lời đồng ý', 'Câu 4 Ảnh riêng tư', 'Câu 5 Dấu vết số', 'Tổng đúng'], [100, 70, 70, 110, 110, 110, 110, 110, 80]);
  sh.getRange('K1:M1').setValues([['Tỷ lệ đúng', 'Trước', 'Sau']]).setFontWeight('bold').setBackground('#10102A').setFontColor('#F9F002');
  sh.getRange('K2:K7').setValues([['Câu 1'], ['Câu 2'], ['Câu 3'], ['Câu 4'], ['Câu 5'], ['Số lượt làm']]);
  ['D', 'E', 'F', 'G', 'H'].forEach(function (c, i) { sh.getRange(2 + i, 12).setFormula('=IFERROR(AVERAGEIF(C:C,"Trước",' + c + ':' + c + '),"")'); sh.getRange(2 + i, 13).setFormula('=IFERROR(AVERAGEIF(C:C,"Sau",' + c + ':' + c + '),"")'); });
  sh.getRange('L7').setFormula('=COUNTIF(C:C,"Trước")'); sh.getRange('M7').setFormula('=COUNTIF(C:C,"Sau")'); sh.getRange('L2:M6').setNumberFormat('0%'); return sh;
}
function pp_(req) {
  var r = req.r; if (!Array.isArray(r) || r.length !== 5) return { ok: false, err: 'bad' };
  r = r.map(function (x) { return x === 1 ? 1 : 0; }); var c = String(req.c || '').toUpperCase(); if (!/^[0-9A-Z]{0,6}$/.test(c)) c = '';
  return withLock_(function () {
    if (!quota_('pp', 1500)) return { ok: false, err: 'full' };
    var sh = ppSheet_(ss_()), n = firstEmpty_(sh, 1); if (n > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 500);
    sh.getRange(n, 1, 1, 9).setValues([[today_(), c, req.ph ? 'Sau' : 'Trước'].concat(r, [r.reduce(function (a, b) { return a + b; }, 0)])]);
    return { ok: true };
  });
}
/** Học sinh tự xóa tài khoản: xóa dòng tài khoản và thay tên trong nhật ký. */
function delete_(req) {
  return withLock_(function () {
    var ss = ss_(), u = auth_(ss, req); if (!u) return { ok: false, err: 'auth' };
    var nm = String(u.v[U.NAME - 1]); u.sh.deleteRow(u.row);
    var log = ss.getSheetByName(SH.LOG), lr = log.getLastRow();
    if (lr >= 2) log.getRange(2, 4, lr - 1, 1).createTextFinder(nm).matchEntireCell(true).matchCase(true).replaceAllWith('(đã xóa)');
    return { ok: true };
  });
}
