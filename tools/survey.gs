/** Tạo khảo sát góp ý cho dự án Tàu Vũ Trụ Dậy Thì:
 *  Google Form (công khai, không thu email) + Google Sheet nhận câu trả lời + tab "Báo cáo" có biểu đồ.
 *  Chạy hàm setupSurvey() một lần. Link in ra ở Nhật ký thực thi. */
var WEB = 'https://script.google.com/macros/s/AKfycby4ruw7SqnxQfgvwJD0MydWn7FwzUI4_OxUS66PnlBEX8FAeRXZHRxPx1zWCI_IRd6C/exec';
var SCALE = ['1', '2', '3', '4', '5'];
var Q = {
  role: 'Bạn là ai?',
  dev: 'Bạn đã dùng web trên thiết bị nào?',
  content: 'Đánh giá NỘI DUNG (1 = rất chưa tốt, 5 = rất tốt)',
  fav: 'Phần nào bạn thích nhất?',
  hard: 'Phần nào khó hiểu hoặc cần viết lại? (ghi tên trạm)',
  add: 'Nên thêm nội dung gì?',
  wrong: 'Có thông tin nào bạn thấy chưa chính xác? (ghi tên trạm và lý do, nguồn nếu có)',
  visual: 'Đánh giá HÌNH ẢNH & TRẢI NGHIỆM (1 = rất chưa tốt, 5 = rất tốt)',
  vchange: 'Hình ảnh, hiệu ứng nào nên đổi hoặc thêm?',
  bug: 'Bạn có gặp lỗi không? Mô tả ngắn: ở đâu, trên máy gì',
  nps: 'Bạn có muốn giới thiệu web này cho bạn bè hoặc lớp khác không?',
  note: 'Lời nhắn khác cho nhóm làm dự án'
};
var CONTENT_ROWS = ['Dễ hiểu', 'Đúng khoa học', 'Phù hợp học sinh lớp 7', 'Tế nhị, không gây ngại', 'Hữu ích để tự chăm sóc bản thân'];
var VISUAL_ROWS = ['Hình ảnh đẹp, hấp dẫn', 'Thiên hà 3D dễ điều hướng', 'Mô hình cơ thể 3D dễ hiểu', 'Hiệu ứng hologram', 'Chạy mượt trên máy của bạn', 'Dễ dùng trên điện thoại'];
var ROLES = ['Học sinh', 'Giáo viên', 'Phụ huynh', 'Cán bộ y tế / tâm lý học đường', 'Khác'];
var FAVS = ['Thiên hà 3D (trang chủ)', '7 hành tinh cơ thể', '01 Chỉ huy', '02 Cơ thể 3D', '02B Giải phẫu', '03 Một ngày', '04 Sinh sản', '05 Tình cảm', '06 Đúng/Sai', '07 Kỹ năng', '08 Internet', '09 Sẵn sàng', '10 Lần đầu', '11 Giới', '12 Ảnh & mạng', 'Thư viện video', 'Hỏi xoáy đáp xoay', 'Theo dõi chu kỳ', 'Hồ sơ & huy hiệu'];

function setupSurvey() {
  var form = FormApp.create('Góp ý: Tàu Vũ Trụ Dậy Thì');
  form.setDescription('Cảm ơn bạn đã thử web "Tàu Vũ Trụ Dậy Thì" – web giáo dục giới tính và sức khỏe sinh sản cho học sinh lớp 7.\n' +
    'Mở web tại: ' + WEB + '\n\n' +
    'Góp ý của bạn giúp nội dung và hình ảnh hay hơn. Mất khoảng 3 phút.\n' +
    'Không cần ghi tên. Học sinh vui lòng KHÔNG ghi họ tên, trường, số điện thoại hay thông tin cá nhân vào các ô trả lời.');
  form.setCollectEmail(false);
  form.setAllowResponseEdits(false);
  form.setShowLinkToRespondAgain(true);
  form.setProgressBar(true);
  form.setConfirmationMessage('Cảm ơn bạn! Góp ý đã được gửi tới nhóm làm dự án. 🚀');

  form.addMultipleChoiceItem().setTitle(Q.role).setChoiceValues(ROLES).setRequired(true);
  form.addCheckboxItem().setTitle(Q.dev).setChoiceValues(['Máy tính', 'Điện thoại', 'Máy tính bảng']);

  form.addPageBreakItem().setTitle('Phần 1 · Nội dung').setHelpText('Kiến thức, cách giải thích, giọng văn.');
  form.addGridItem().setTitle(Q.content).setRows(CONTENT_ROWS).setColumns(SCALE).setRequired(true);
  form.addCheckboxItem().setTitle(Q.fav).setChoiceValues(FAVS);
  form.addParagraphTextItem().setTitle(Q.hard);
  form.addParagraphTextItem().setTitle(Q.add);
  form.addParagraphTextItem().setTitle(Q.wrong);

  form.addPageBreakItem().setTitle('Phần 2 · Hình ảnh & trải nghiệm').setHelpText('Giao diện, hình minh họa, 3D, tốc độ.');
  form.addGridItem().setTitle(Q.visual).setRows(VISUAL_ROWS).setColumns(SCALE).setRequired(true);
  form.addParagraphTextItem().setTitle(Q.vchange);
  form.addParagraphTextItem().setTitle(Q.bug);

  form.addPageBreakItem().setTitle('Phần 3 · Tổng kết');
  form.addScaleItem().setTitle(Q.nps).setBounds(0, 10).setLabels('Chắc chắn không', 'Chắc chắn có').setRequired(true);
  form.addParagraphTextItem().setTitle(Q.note);

  try { form.setPublished(true); } catch (e) {}
  form.setAcceptingResponses(true);

  var ss = SpreadsheetApp.create('Góp ý Tàu Vũ Trụ Dậy Thì – Dữ liệu & Báo cáo');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();
  Utilities.sleep(3000);
  ss = SpreadsheetApp.openById(ss.getId());
  var resp = ss.getSheets().filter(function (s) { return s.getFormUrl(); })[0] || ss.getSheets()[0];
  resp.setName('Câu trả lời');
  ss.getSheets().forEach(function (s) { if (s.getName() !== 'Câu trả lời' && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s); });
  buildReport(ss, resp);

  var pub = form.getPublishedUrl(), short = pub;
  try { short = form.shortenFormUrl(pub); } catch (e) {}
  Logger.log('FORM_PUBLIC=' + short);
  Logger.log('FORM_LONG=' + pub);
  Logger.log('FORM_EDIT=' + form.getEditUrl());
  Logger.log('FORM_SUMMARY=' + form.getEditUrl().replace(/\/edit.*$/, '/edit#responses'));
  Logger.log('SHEET=' + ss.getUrl());
  Logger.log('REPORT=' + ss.getUrl() + '#gid=' + ss.getSheetByName('Báo cáo').getSheetId());
}

function colOf(resp, title) {
  var h = resp.getRange(1, 1, 1, resp.getLastColumn()).getValues()[0];
  for (var i = 0; i < h.length; i++) if (String(h[i]).indexOf(title) === 0) return i + 1;
  throw new Error('Không thấy cột: ' + title);
}
function L(c) { var s = ''; while (c > 0) { var m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }

function buildReport(ss, resp) {
  var R = "'Câu trả lời'!";
  var rep = ss.insertSheet('Báo cáo', 0);
  rep.setHiddenGridlines(true);
  var ink = '#07060F', cy = '#00B8D4', mg = '#D81B9E';
  rep.getRange('A1').setValue('BÁO CÁO GÓP Ý · TÀU VŨ TRỤ DẬY THÌ').setFontSize(18).setFontWeight('bold').setFontColor(mg);
  rep.getRange('A2').setValue('Tự cập nhật khi có câu trả lời mới. Điểm 1–5; giới thiệu 0–10.').setFontColor('#666666');

  rep.getRange('A4:B4').setValues([['Tổng số phản hồi', '=COUNTA(' + R + 'A2:A)']]);
  rep.getRange('A5:B5').setValues([['Điểm giới thiệu trung bình (0–10)', '=IFERROR(ROUND(AVERAGE(' + R + L(colOf(resp, Q.nps)) + '2:' + L(colOf(resp, Q.nps)) + '),1),"–")']]);
  rep.getRange('A4:A5').setFontWeight('bold'); rep.getRange('B4:B5').setFontSize(14).setFontWeight('bold').setFontColor(cy);

  // điểm trung bình từng tiêu chí
  var row = 7;
  rep.getRange(row, 1, 1, 3).setValues([['Tiêu chí', 'Điểm TB (1–5)', 'Số lượt chấm']]);
  styleHead(rep.getRange(row, 1, 1, 3), ink);
  var crit = CONTENT_ROWS.map(function (r) { return ['Nội dung · ' + r, Q.content + ' [' + r + ']']; })
    .concat(VISUAL_ROWS.map(function (r) { return ['Hình ảnh · ' + r, Q.visual + ' [' + r + ']']; }));
  var vals = crit.map(function (c) { var col = L(colOf(resp, c[1])); var rg = R + col + '2:' + col;
    return [c[0], '=IFERROR(ROUND(AVERAGE(ARRAYFORMULA(IFERROR(VALUE(' + rg + '),""))),2),0)', '=COUNTA(' + rg + ')']; });
  rep.getRange(row + 1, 1, vals.length, 3).setValues(vals);
  var critEnd = row + vals.length;
  rep.getRange(row + 1, 2, vals.length, 1).setNumberFormat('0.00');
  var chart = rep.newChart().setChartType(Charts.ChartType.BAR).addRange(rep.getRange(row, 1, vals.length + 1, 2))
    .setPosition(row, 5, 0, 0).setOption('title', 'Điểm trung bình từng tiêu chí').setOption('legend', { position: 'none' })
    .setOption('hAxis', { minValue: 0, maxValue: 5 }).setOption('colors', [cy]).setOption('width', 620).setOption('height', 380).build();
  rep.insertChart(chart);

  // người góp ý
  row = Math.max(critEnd, 7 + 19) + 3;
  rep.getRange(row, 1, 1, 2).setValues([['Người góp ý', 'Số lượt']]); styleHead(rep.getRange(row, 1, 1, 2), ink);
  var rc = L(colOf(resp, Q.role));
  rep.getRange(row + 1, 1, ROLES.length, 2).setValues(ROLES.map(function (r) { return [r, '=COUNTIF(' + R + rc + '2:' + rc + ',"' + r + '")']; }));
  rep.insertChart(rep.newChart().setChartType(Charts.ChartType.PIE).addRange(rep.getRange(row, 1, ROLES.length + 1, 2))
    .setPosition(row, 5, 0, 0).setOption('title', 'Ai đang góp ý').setOption('pieHole', 0.45).setOption('width', 420).setOption('height', 260).build());
  var roleEnd = row + ROLES.length;

  // phần được thích
  row = Math.max(roleEnd, row + 13) + 3;
  rep.getRange(row, 1, 1, 2).setValues([['Phần được thích nhất', 'Số lượt chọn']]); styleHead(rep.getRange(row, 1, 1, 2), ink);
  var fc = L(colOf(resp, Q.fav));
  rep.getRange(row + 1, 1, FAVS.length, 2).setValues(FAVS.map(function (f) { return [f, '=COUNTIF(' + R + fc + '2:' + fc + ',"*' + f.replace(/[*?~]/g, '~$&') + '*")']; }));
  rep.insertChart(rep.newChart().setChartType(Charts.ChartType.BAR).addRange(rep.getRange(row, 1, FAVS.length + 1, 2))
    .setPosition(row, 5, 0, 0).setOption('title', 'Phần được thích nhất').setOption('legend', { position: 'none' }).setOption('colors', [mg])
    .setOption('width', 620).setOption('height', 460).build());
  var favEnd = row + FAVS.length;

  // góp ý chữ mới nhất
  row = Math.max(favEnd, row + 23) + 4;
  var heads = ['Thời gian', 'Người góp ý', 'Khó hiểu / cần sửa', 'Nên thêm', 'Chưa chính xác', 'Hình ảnh nên đổi', 'Lỗi gặp phải', 'Lời nhắn'];
  rep.getRange(row - 1, 1).setValue('GÓP Ý BẰNG CHỮ (mới nhất ở trên)').setFontWeight('bold').setFontColor(mg);
  rep.getRange(row, 1, 1, heads.length).setValues([heads]); styleHead(rep.getRange(row, 1, 1, heads.length), ink);
  var cols = ['A', rc, L(colOf(resp, Q.hard)), L(colOf(resp, Q.add)), L(colOf(resp, Q.wrong)), L(colOf(resp, Q.vchange)), L(colOf(resp, Q.bug)), L(colOf(resp, Q.note))];
  var arr = '{' + cols.map(function (c) { return R + c + '2:' + c; }).join(',') + '}';
  rep.getRange(row + 1, 1).setFormula('=IFERROR(SORT(FILTER(' + arr + ',' + R + 'A2:A<>""),1,FALSE),"Chưa có góp ý")');
  rep.getRange(row + 1, 1, 200, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  rep.getRange(row + 1, 3, 200, 6).setWrap(true).setVerticalAlignment('top');

  rep.setColumnWidth(1, 300); rep.setColumnWidth(2, 130); rep.setColumnWidth(3, 220);
  for (var c = 4; c <= 8; c++) rep.setColumnWidth(c, 220);
  rep.setFrozenRows(2);
}
function styleHead(rg, ink) { rg.setBackground(ink).setFontColor('#FFFFFF').setFontWeight('bold'); }
