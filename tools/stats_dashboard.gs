/** Dashboard thống kê website · Tàu Vũ Trụ Dậy Thì (giao diện neon giống web)
 * Chạy buildStatsDashboard() một lần: dựng lại tab "Tổng quan" (giữ tên và gid) thành dashboard,
 * và sửa công thức "Khách khác nhau" / "Tài khoản hoạt động" ở tab "Theo ngày".
 * Mọi số liệu sau đó tự cập nhật khi có người vào web. Máy chủ web không ghi vào tab "Tổng quan".
 */
var ST_SHEET_ID = '1kmvJbNWU4vbARn70j4pfyJlWYApmQzqNVJqx2zX0jNg';
var ST_NAMES = { b1: 'Da', b2: 'Tuần hoàn', b3: 'Tiêu hóa', b4: 'Hô hấp', b5: 'Xương', b6: 'Cơ', b7: 'Thần kinh', b8: 'Nội tiết',
  t1: '01 Chỉ huy', t2: '02 Hệ sinh dục 3D', t2b: '02B Giải phẫu', t3: '03 Một ngày', t4: '04 Sinh sản', t5: '05 Tình cảm', t6: '06 Đúng/Sai',
  t7: '07 Kỹ năng', t8: '08 Internet', t9: '09 Sẵn sàng', t10: '10 Lần đầu', t11: '11 Giới', t12: '12 Ảnh & mạng', t13: '13 Năng lượng',
  t14: '14 Cảm xúc', t15: '15 An toàn', t16: '16 Mở lời', end: 'Đích' };

function buildStatsDashboard() {
  var ss = SpreadsheetApp.openById(ST_SHEET_ID);
  var LOGN = "'Nhật ký'!", DAYN = "'Theo ngày'!", USRN = "'Tài khoản'!", RXN = "'Phản hồi'!";
  var day = ss.getSheetByName('Theo ngày');

  // ---- 1. sửa công thức khách khác nhau / tài khoản hoạt động (ngày trong Nhật ký bị Sheets đổi thành kiểu ngày)
  var lr = day.getLastRow();
  for (var r = 2; r <= lr; r++) {
    day.getRange(r, 3).setFormula("=COUNTUNIQUE(IFERROR(FILTER('Nhật ký'!D:D,TEXT('Nhật ký'!B:B,\"yyyy-mm-dd\")=TEXT(A" + r + ",\"yyyy-mm-dd\"),'Nhật ký'!C:C=\"truy cập\")))");
    day.getRange(r, 6).setFormula("=COUNTUNIQUE(IFERROR(FILTER('Nhật ký'!D:D,TEXT('Nhật ký'!B:B,\"yyyy-mm-dd\")=TEXT(A" + r + ",\"yyyy-mm-dd\"),'Nhật ký'!C:C<>\"truy cập\")))");
  }

  // ---- 2. tab phụ ẩn _dash: số liệu cho biểu đồ
  var hp = ss.getSheetByName('_dash') || ss.insertSheet('_dash');
  hp.getCharts().forEach(function (c) { hp.removeChart(c); });
  hp.clear();
  if (hp.getMaxColumns() < 30) hp.insertColumnsAfter(hp.getMaxColumns(), 30 - hp.getMaxColumns());
  var K = 'TEXT(' + LOGN + 'B2:B,"yyyy-mm-dd")', TY = LOGN + 'C2:C', WHO = LOGN + 'D2:D';
  // A:D 30 ngày: ngày · lượt truy cập · khách khác nhau · tài khoản hoạt động
  hp.getRange(1, 1, 1, 4).setValues([['Ngày', 'Lượt truy cập', 'Khách khác nhau', 'Tài khoản hoạt động']]);
  for (var d = 29; d >= 0; d--) {
    var rr = 2 + (29 - d), key = 'TEXT(TODAY()-' + d + ',"yyyy-mm-dd")';
    hp.getRange(rr, 1).setFormula('=TEXT(TODAY()-' + d + ',"dd/mm")');
    hp.getRange(rr, 2).setFormula('=SUMPRODUCT((' + K + '=' + key + ')*(' + TY + '="truy cập"))');
    hp.getRange(rr, 3).setFormula('=COUNTUNIQUE(IFERROR(FILTER(' + WHO + ',' + K + '=' + key + ',' + TY + '="truy cập")))');
    hp.getRange(rr, 4).setFormula('=COUNTUNIQUE(IFERROR(FILTER(' + WHO + ',' + K + '=' + key + ',' + TY + '<>"truy cập")))');
  }
  var d30 = hp.getRange(1, 1, 31, 3), d30acc = hp.getRange('A1:A31');
  // F:G giờ trong ngày
  hp.getRange(1, 6, 1, 2).setValues([['Giờ', 'Lượt truy cập']]);
  for (var h = 0; h < 24; h++) {
    hp.getRange(2 + h, 6).setValue((h < 10 ? '0' : '') + h + 'h');
    hp.getRange(2 + h, 7).setFormula('=SUMPRODUCT((' + TY + '="truy cập")*(IFERROR(HOUR(' + LOGN + 'A2:A),-1)=' + h + '))');
  }
  var hourRg = hp.getRange(1, 6, 25, 2);
  // I:J thứ trong tuần
  var WD = ['Thứ 2', 'Thứ 3', 'Thứ 4', 'Thứ 5', 'Thứ 6', 'Thứ 7', 'Chủ nhật'];
  hp.getRange(1, 9, 1, 2).setValues([['Thứ', 'Lượt truy cập']]);
  WD.forEach(function (w, i) { hp.getRange(2 + i, 9).setValue(w); hp.getRange(2 + i, 10).setFormula('=SUMPRODUCT((' + TY + '="truy cập")*(IFERROR(WEEKDAY(' + LOGN + 'B2:B,2),0)=' + (i + 1) + '))'); });
  var wdRg = hp.getRange(1, 9, 8, 2);
  // L:M loại sự kiện
  var EV = [['Truy cập', 'truy cập'], ['Quay lại (tài khoản)', 'quay lại'], ['Đăng nhập', 'đăng nhập'], ['Đăng ký', 'đăng ký']];
  hp.getRange(1, 12, 1, 2).setValues([['Loại', 'Số lần']]);
  EV.forEach(function (e, i) { hp.getRange(2 + i, 12).setValue(e[0]); hp.getRange(2 + i, 13).setFormula('=COUNTIF(' + TY + ',"' + e[1] + '")'); });
  var evRg = hp.getRange(1, 12, 5, 2);
  // O:R phản hồi ẩn danh theo trạm (tên trạm + 3 loại)
  hp.getRange(1, 15, 1, 4).setValues([['Trạm', 'Mới biết', 'Mình cũng vậy', 'Còn thắc mắc']]);
  var mapArr = '{' + Object.keys(ST_NAMES).map(function (k) { return '"' + k + '","' + ST_NAMES[k] + '"'; }).join(';') + '}';
  hp.getRange('O2').setFormula('=IFERROR(ARRAYFORMULA(SORT(FILTER({IFERROR(VLOOKUP(' + RXN + 'A2:A,' + mapArr + ',2,FALSE),' + RXN + 'A2:A),' + RXN + 'B2:D},' + RXN + 'A2:A<>""),4,FALSE,2,FALSE)),"")');
  var rxRg = hp.getRange(1, 15, 16, 4);
  // T:W tài khoản tích cực (tên, trạm, XP, câu đúng)
  hp.getRange(1, 20, 1, 4).setValues([['Tài khoản', 'Trạm đã đi', 'XP', 'Câu đúng']]);
  hp.getRange('T2').setFormula('=IFERROR(SORT(FILTER({' + USRN + 'A2:A,' + USRN + 'E2:E,' + USRN + 'H2:H,' + USRN + 'F2:F},' + USRN + 'A2:A<>""),3,FALSE),"")');
  // Y: nhật ký gần nhất
  hp.getRange('Y1').setFormula('=IFERROR(SORT(FILTER({' + LOGN + 'A2:A,' + LOGN + 'C2:C,' + LOGN + 'D2:D},' + LOGN + 'A2:A<>""),1,FALSE),"")');
  hp.hideSheet();

  // ---- 3. tab Tổng quan → dashboard
  var sh = ss.getSheetByName('Tổng quan');
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear(); sh.clearConditionalFormatRules();
  ss.setActiveSheet(sh); ss.moveActiveSheet(1);
  sh.setHiddenGridlines(true); sh.setFrozenRows(0);
  var NC = 13, NR = 200;
  if (sh.getMaxColumns() < NC) sh.insertColumnsAfter(sh.getMaxColumns(), NC - sh.getMaxColumns());
  if (sh.getMaxColumns() > NC) sh.deleteColumns(NC + 1, sh.getMaxColumns() - NC);
  if (sh.getMaxRows() < NR) sh.insertRowsAfter(sh.getMaxRows(), NR - sh.getMaxRows());
  sh.setRowHeights(1, sh.getMaxRows(), 21);
  sh.setTabColor('#00F0FF');

  var PAGE = '#07060F', PANEL = '#10102A', PANEL2 = '#0C0C22', LINE = '#26264A', TXT = '#E6F1FF', MUT = '#A3ABD0', HEAD = '#9FF8FF',
    CY = '#00F0FF', MG = '#FF2BD6', YL = '#F9F002', GR = '#5CFFB0', RD = '#FF5C7A', PU = '#9B7BFF', GOLD = '#F9C83C';
  var FH = 'Chakra Petch', FB = 'Be Vietnam Pro';
  [16, 170, 75, 75, 16, 170, 75, 75, 16, 170, 75, 75, 16].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange(1, 1, sh.getMaxRows(), NC).setBackground(PAGE).setFontFamily(FB).setFontSize(10).setVerticalAlignment('middle').setFontColor(TXT);
  var BLK = [2, 6, 10], BW = 320, SEC = 0, rules = [];

  function section(r, c, w, title, color) {
    SEC++;
    sh.getRange(r, c, 1, w).merge().setValue((SEC < 10 ? '0' : '') + SEC + '  //  ' + title).setFontFamily(FH).setFontSize(12).setFontWeight('bold').setFontColor(color)
      .setBorder(null, null, true, null, null, null, color, SpreadsheetApp.BorderStyle.SOLID);
    sh.setRowHeight(r, 34);
  }
  function headRow(rg) { rg.setFontFamily(FH).setFontWeight('bold').setFontColor(HEAD).setFontSize(9); }
  function zebra(rg, i) { rg.setBackground(i % 2 === 0 ? PANEL : PANEL2); }
  function axis(o) { o = o || {}; o.textStyle = { color: MUT, fontName: FB, fontSize: 10 }; o.gridlines = { color: LINE }; o.minorGridlines = { color: PANEL }; o.baselineColor = LINE; o.titleTextStyle = { color: MUT, fontName: FB, italic: false }; return o; }
  function legend(pos) { return { position: pos, textStyle: { color: TXT, fontName: FB, fontSize: 10 } }; }
  function chart(type, ranges, r, c, w, h, opt) {
    var b = sh.newChart().setChartType(type).setPosition(r, c, 0, 4)
      .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH).setNumHeaders(1)
      .setOption('width', w).setOption('height', h).setOption('fontName', FB)
      .setOption('backgroundColor', { fill: PANEL, stroke: LINE, strokeWidth: 1 })
      .setOption('chartArea', { backgroundColor: PANEL, left: 44, top: 24, width: '86%', height: '70%' })
      .setOption('legend', legend('none')).setOption('titleTextStyle', { color: TXT, fontName: FH })
      .setOption('pieSliceBorderColor', PANEL).setOption('pieSliceTextStyle', { color: '#07060F', fontName: FH, fontSize: 12 })
      .setOption('hAxis', axis()).setOption('vAxis', axis());
    [].concat(ranges).forEach(function (rg) { b = b.addRange(rg); });
    Object.keys(opt || {}).forEach(function (k) { b = b.setOption(k, opt[k]); });
    sh.insertChart(b.build());
  }
  function bar(val, max, color) { return 'IF(N(' + val + ')=0,"",SPARKLINE(N(' + val + '),{"charttype","bar";"max",' + max + ';"color1","' + color + '";"empty","zero"}))'; }

  // ---- đầu trang
  sh.setRowHeight(1, 18); sh.setRowHeight(2, 52); sh.setRowHeight(3, 24); sh.setRowHeight(4, 14); sh.setRowHeight(5, 14);
  sh.getRange(1, 1, 4, NC).setBackground('#05050C');
  sh.getRange('B1:L1').merge().setValue('TÀU VŨ TRỤ DẬY THÌ  //  TRUNG TÂM ĐIỀU KHIỂN · ADMIN').setFontFamily(FH).setFontSize(9).setFontWeight('bold').setFontColor(MG).setVerticalAlignment('bottom');
  sh.getRange('B2:L2').merge().setValue('Thống kê truy cập').setFontFamily(FH).setFontSize(26).setFontWeight('bold').setFontColor('#FFFFFF');
  sh.getRange('B3:L3').merge().setFormula('="● TRỰC TUYẾN  ·  Tự cập nhật khi có người vào web  ·  Lần ghi gần nhất: "&IFERROR(TEXT(MAX(' + LOGN + 'A2:A),"dd/mm/yyyy hh:mm"),IFERROR(INDEX(' + LOGN + 'A:A,COUNTA(' + LOGN + 'A:A)),"–"))&"  ·  Chỉ chủ tài khoản xem được"').setFontColor(HEAD).setFontSize(9);
  sh.getRange(4, 1, 1, NC).setBorder(null, null, true, null, null, null, CY, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // ---- 6 ô chỉ số
  var today = 'TEXT(TODAY(),"yyyy-mm-dd")', yday = 'TEXT(TODAY()-1,"yyyy-mm-dd")';
  var visToday = 'SUMPRODUCT((' + K + '=' + today + ')*(' + TY + '="truy cập"))', visY = 'SUMPRODUCT((' + K + '=' + yday + ')*(' + TY + '="truy cập"))';
  var uniqToday = 'COUNTUNIQUE(IFERROR(FILTER(' + WHO + ',' + K + '=' + today + ',' + TY + '="truy cập")))';
  var uniqAll = 'COUNTUNIQUE(IFERROR(FILTER(' + WHO + ',' + TY + '="truy cập")))';
  var accAll = 'COUNTA(' + USRN + 'A2:A)', accNew = 'SUMPRODUCT((' + K + '=' + today + ')*(' + TY + '="đăng ký"))';
  var act7 = 'COUNTUNIQUE(IFERROR(FILTER(' + WHO + ',' + K + '>=TEXT(TODAY()-6,"yyyy-mm-dd"),' + TY + '<>"truy cập")))';
  var kpi = [
    ['LƯỢT TRUY CẬP HÔM NAY', '=' + visToday, '=IF(' + visY + '=0,"Hôm qua: 0","So với hôm qua: "&TEXT((' + visToday + '-' + visY + ')/' + visY + ',"+0%;-0%;0%")&"  ("&' + visY + '&" lượt)")', CY],
    ['KHÁCH KHÁC NHAU HÔM NAY', '=' + uniqToday, '="Thiết bị / trình duyệt khác nhau"', MG],
    ['TỔNG LƯỢT TRUY CẬP', "=SUM(" + DAYN + "B2:B)", '="Tổng khách khác nhau: "&' + uniqAll, YL],
    ['TỔNG SỐ TÀI KHOẢN', '=' + accAll, '="+"&' + accNew + '&" tài khoản mới hôm nay"', GR],
    ['TÀI KHOẢN HOẠT ĐỘNG 7 NGÀY', '=' + act7, '="Có đăng nhập hoặc quay lại dùng"', PU],
    ['PHẢN HỒI ẨN DANH', '=IFERROR(SUM(' + RXN + 'B2:D),0)', '="Lượt bấm 😮 🙋 🤔 ở cuối trạm"', RD]
  ];
  kpi.forEach(function (k, i) {
    var r = 6 + Math.floor(i / 3) * 4, c = BLK[i % 3];
    sh.getRange(r, c, 3, 3).setBackground(PANEL).setBorder(true, true, true, true, false, false, LINE, SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(r, c, 1, 3).setBorder(true, null, null, null, null, null, k[3], SpreadsheetApp.BorderStyle.SOLID_THICK);
    sh.getRange(r, c, 1, 3).merge().setValue('  ' + k[0]).setFontFamily(FH).setFontSize(9).setFontWeight('bold').setFontColor(HEAD);
    sh.getRange(r + 1, c, 1, 3).merge().setFormula(k[1]).setFontFamily(FH).setFontSize(30).setFontWeight('bold').setFontColor(k[3]).setHorizontalAlignment('left').setNumberFormat('#,##0');
    sh.getRange(r + 2, c, 1, 3).merge().setFormula(k[2]).setFontSize(9).setFontColor(MUT);
  });
  [6, 10].forEach(function (r) { sh.setRowHeight(r, 24); sh.setRowHeight(r + 1, 50); sh.setRowHeight(r + 2, 24); sh.setRowHeight(r + 3, 12); });

  // ---- 01 30 ngày
  var r = 15;
  section(r, 2, 11, 'LƯỢT TRUY CẬP 30 NGÀY QUA', CY);
  chart(Charts.ChartType.COMBO, [d30], r + 1, 2, BW * 3 + 32, 260, {
    seriesType: 'bars', series: { 0: { color: CY }, 1: { type: 'line', color: MG, lineWidth: 3, pointSize: 4 } },
    legend: legend('bottom'), vAxis: axis({ minValue: 0, format: '0' }), hAxis: axis({ slantedText: true, slantedTextAngle: 45 }) });
  r = r + 1 + 13;

  // ---- 02 giờ cao điểm · 03 ngày trong tuần
  section(r, 2, 7, 'GIỜ CAO ĐIỂM', MG);
  section(r, 10, 3, 'NGÀY TRONG TUẦN', YL);
  sh.getRange(r + 1, 2, 1, 7).merge().setFormula('=IFERROR("Đông nhất lúc "&INDEX(_dash!F2:F25,MATCH(MAX(_dash!G2:G25),_dash!G2:G25,0))&"  ·  "&MAX(_dash!G2:G25)&" lượt",)').setFontColor(GOLD).setFontFamily(FH).setFontWeight('bold');
  sh.getRange(r + 1, 10, 1, 3).merge().setFormula('=IFERROR("Đông nhất: "&INDEX(_dash!I2:I8,MATCH(MAX(_dash!J2:J8),_dash!J2:J8,0)),)').setFontColor(GOLD).setFontFamily(FH).setFontWeight('bold');
  chart(Charts.ChartType.COLUMN, [hourRg], r + 2, 2, BW * 2 + 16, 230, { colors: [MG], vAxis: axis({ minValue: 0, format: '0' }), hAxis: axis({ textStyle: { color: MUT, fontSize: 8 } }) });
  chart(Charts.ChartType.BAR, [wdRg], r + 2, 10, BW, 230, { colors: [YL], hAxis: axis({ minValue: 0, format: '0' }), vAxis: axis() });
  r = r + 2 + 12;

  // ---- 04 loại hoạt động · 05 phản hồi theo trạm
  section(r, 2, 3, 'LOẠI HOẠT ĐỘNG', GR);
  section(r, 6, 7, 'PHẢN HỒI ẨN DANH THEO TRẠM', RD);
  var evCols = [CY, GR, YL, MG];
  EV.forEach(function (e, i) {
    var rr = r + 1 + i;
    zebra(sh.getRange(rr, 2, 1, 3), i);
    sh.getRange(rr, 2).setRichTextValue(SpreadsheetApp.newRichTextValue().setText('●  ' + e[0]).setTextStyle(0, 1, SpreadsheetApp.newTextStyle().setForegroundColor(evCols[i]).build()).build());
    sh.getRange(rr, 3, 1, 2).merge().setFormula('=_dash!M' + (i + 2)).setFontFamily(FH).setFontSize(13).setFontWeight('bold').setFontColor(evCols[i]).setHorizontalAlignment('center').setNumberFormat('#,##0');
    sh.setRowHeight(rr, 26);
  });
  chart(Charts.ChartType.PIE, [evRg], r + 6, 2, BW, 230, { is3D: true, colors: evCols, legend: legend('bottom'), pieSliceText: 'value' });
  headRow(sh.getRange(r + 1, 6, 1, 7));
  sh.getRange(r + 1, 6).setValue('TRẠM'); sh.getRange(r + 1, 7).setValue('😮 MỚI BIẾT').setHorizontalAlignment('center'); sh.getRange(r + 1, 8).setValue('🙋 CŨNG VẬY').setHorizontalAlignment('center');
  sh.getRange(r + 1, 10).setValue('🤔 CÒN THẮC MẮC').setHorizontalAlignment('center'); sh.getRange(r + 1, 11, 1, 2).merge().setValue('MỨC THẮC MẮC');
  for (var i = 1; i <= 14; i++) {
    var rr2 = r + 1 + i;
    zebra(sh.getRange(rr2, 6, 1, 7), i - 1);
    sh.getRange(rr2, 6).setFormula('=IFERROR(INDEX(_dash!O:O,' + (i + 1) + '),"")');
    sh.getRange(rr2, 7).setFormula('=IFERROR(INDEX(_dash!P:P,' + (i + 1) + '),"")').setFontFamily(FH).setFontWeight('bold').setFontColor(CY).setHorizontalAlignment('center');
    sh.getRange(rr2, 8).setFormula('=IFERROR(INDEX(_dash!Q:Q,' + (i + 1) + '),"")').setFontFamily(FH).setFontWeight('bold').setFontColor(GR).setHorizontalAlignment('center');
    sh.getRange(rr2, 10).setFormula('=IFERROR(INDEX(_dash!R:R,' + (i + 1) + '),"")').setFontFamily(FH).setFontWeight('bold').setFontColor(YL).setHorizontalAlignment('center');
    sh.getRange(rr2, 11, 1, 2).merge().setFormula('=IFERROR(' + bar('INDEX(_dash!R:R,' + (i + 1) + ')', 'MAX(1,_dash!R2:R)', YL) + ',"")');
    sh.setRowHeight(rr2, 22);
  }
  sh.getRange(r + 16, 6, 1, 7).merge().setValue('Cột "Còn thắc mắc" cao → trạm đó nên được giải thích thêm hoặc đưa vào giờ học.').setFontColor(MUT).setFontSize(9);
  r = r + 18;

  // ---- 06 tài khoản tích cực
  section(r, 2, 11, 'TÀI KHOẢN TÍCH CỰC NHẤT  ·  THEO XP', GOLD);
  headRow(sh.getRange(r + 1, 2, 1, 11));
  sh.getRange(r + 1, 2).setValue('HẠNG · TÊN ĐĂNG NHẬP'); sh.getRange(r + 1, 3).setValue('TRẠM').setHorizontalAlignment('center'); sh.getRange(r + 1, 4).setValue('XP').setHorizontalAlignment('center');
  sh.getRange(r + 1, 6).setValue('CÂU ĐÚNG').setHorizontalAlignment('center'); sh.getRange(r + 1, 7, 1, 2).merge().setValue('TIẾN ĐỘ 26 TRẠM'); sh.getRange(r + 1, 10, 1, 3).merge().setValue('XP SO VỚI NGƯỜI DẪN ĐẦU');
  for (var j = 1; j <= 10; j++) {
    var rr3 = r + 1 + j;
    zebra(sh.getRange(rr3, 2, 1, 11), j - 1);
    sh.getRange(rr3, 2).setFormula('=IFERROR(IF(INDEX(_dash!T:T,' + (j + 1) + ')="","","' + (j < 10 ? '0' : '') + j + '   "&INDEX(_dash!T:T,' + (j + 1) + ')),"")').setFontColor(j <= 3 ? GOLD : TXT).setFontWeight(j <= 3 ? 'bold' : 'normal');
    sh.getRange(rr3, 3).setFormula('=IFERROR(INDEX(_dash!U:U,' + (j + 1) + '),"")').setFontFamily(FH).setHorizontalAlignment('center').setFontColor(CY);
    sh.getRange(rr3, 4).setFormula('=IFERROR(INDEX(_dash!V:V,' + (j + 1) + '),"")').setFontFamily(FH).setFontWeight('bold').setHorizontalAlignment('center').setFontColor(GOLD);
    sh.getRange(rr3, 6).setFormula('=IFERROR(INDEX(_dash!W:W,' + (j + 1) + '),"")').setFontFamily(FH).setHorizontalAlignment('center').setFontColor(GR);
    sh.getRange(rr3, 7, 1, 2).merge().setFormula('=IFERROR(' + bar('INDEX(_dash!U:U,' + (j + 1) + ')', 26, CY) + ',"")');
    sh.getRange(rr3, 10, 1, 3).merge().setFormula('=IFERROR(' + bar('INDEX(_dash!V:V,' + (j + 1) + ')', 'MAX(1,_dash!V2:V)', GOLD) + ',"")');
    sh.setRowHeight(rr3, 24);
  }
  sh.getRange(r + 12, 2, 1, 11).merge().setValue('Chỉ admin thấy bảng này; web không có bảng xếp hạng công khai. Đặt lại mật khẩu: sang tab "Tài khoản", cột "Mật khẩu tạm".').setFontColor(MUT).setFontSize(9);
  r = r + 14;

  // ---- 07 nhật ký gần nhất
  section(r, 2, 11, 'HOẠT ĐỘNG GẦN NHẤT', PU);
  headRow(sh.getRange(r + 1, 2, 1, 11));
  sh.getRange(r + 1, 2).setValue('THỜI GIAN'); sh.getRange(r + 1, 3, 1, 2).merge().setValue('LOẠI'); sh.getRange(r + 1, 6, 1, 7).merge().setValue('AI (tên đăng nhập hoặc mã khách ẩn danh)');
  for (var q = 1; q <= 12; q++) {
    var rq = r + 1 + q;
    zebra(sh.getRange(rq, 2, 1, 11), q - 1);
    sh.getRange(rq, 2).setFormula('=IFERROR(TEXT(INDEX(_dash!Y:Y,' + q + '),"dd/mm hh:mm"),"")').setFontColor(MUT).setFontFamily(FH);
    sh.getRange(rq, 3, 1, 2).merge().setFormula('=IFERROR(INDEX(_dash!Z:Z,' + q + '),"")');
    sh.getRange(rq, 6, 1, 7).merge().setFormula('=IFERROR(INDEX(_dash!AA:AA,' + q + '),"")').setFontColor(MUT);
    sh.setRowHeight(rq, 22);
  }
  var typeRg = sh.getRange(r + 2, 3, 12, 2);
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('đăng ký').setFontColor(MG).setBold(true).setRanges([typeRg]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('quay lại').setFontColor(GR).setRanges([typeRg]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('đăng nhập').setFontColor(YL).setRanges([typeRg]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('truy cập').setFontColor(CY).setRanges([typeRg]).build());
  r = r + 14;

  // ---- chân trang
  sh.getRange(r + 1, 2, 1, 11).merge().setValue('Số liệu: tab Theo ngày, Nhật ký, Tài khoản, Phản hồi (máy chủ web tự ghi)  ·  Tải Excel: Tệp → Tải xuống → Microsoft Excel  ·  Dự án lớp 7A1 – THCS và THPT Trần Đại Nghĩa')
    .setFontColor(MUT).setFontSize(8).setBorder(true, null, null, null, null, null, LINE, SpreadsheetApp.BorderStyle.SOLID);
  sh.setConditionalFormatRules(rules);
  if (sh.getMaxRows() > r + 3) sh.deleteRows(r + 4, sh.getMaxRows() - (r + 3));
  SpreadsheetApp.flush();
  Logger.log('STATS=' + ss.getUrl() + '#gid=' + sh.getSheetId());
}
