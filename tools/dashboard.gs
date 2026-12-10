/** Dashboard góp ý · Tàu Vũ Trụ Dậy Thì (bản 3: giao diện neon giống web)
 * Chạy buildDashboard() một lần. Sau đó mọi số liệu, biểu đồ tự cập nhật khi có phiếu mới.
 * Công thức dùng tham chiếu cả cột (A:A) nên không trượt khi Google Form chèn dòng.
 * Sửa câu hỏi hay lựa chọn trong Form thì chạy lại buildDashboard(). KHÔNG chạy setupSurvey().
 */
var DB_SHEET_ID = '1uqODz7yI-Vb4hKmzhE6tdG-QIvvbfBibo8aS01xbDyg';
var DB_FORM_ID = '1y1IjznkJrKqJbrA8ALneNtpteX0zXa6_O1JW5azBpDo';
var DB_GID = 1296596417;

function buildDashboard() {
  var ss = SpreadsheetApp.openById(DB_SHEET_ID);
  var resp = ss.getSheetByName('Câu trả lời');
  var form = FormApp.openById(DB_FORM_ID);
  var R = "'Câu trả lời'!";
  function C(l) { return R + l + ':' + l; }

  // ---- cột theo tiêu đề
  var head = resp.getRange(1, 1, 1, resp.getLastColumn()).getValues()[0].map(String);
  function col(p) { for (var i = 0; i < head.length; i++) if (head[i].indexOf(p) === 0) return L_(i + 1); throw new Error('Không thấy cột: ' + p); }
  function cols(p) { var o = []; head.forEach(function (h, i) { if (h.indexOf(p) === 0) o.push([h, L_(i + 1)]); }); return o; }
  var cT = 'A', cRole = col('Bạn là ai'), cDev = col('Bạn đã dùng web trên thiết bị'), cFav = col('Phần nào bạn thích nhất'),
    cHard = col('Phần nào khó hiểu'), cAdd = col('Nên thêm'), cWrong = col('Có thông tin nào bạn thấy chưa chính xác'),
    cVis = col('Hình ảnh, hiệu ứng nào nên đổi'), cBug = col('Bạn có gặp lỗi'), cNps = col('Bạn có muốn giới thiệu'), cNote = col('Lời nhắn');
  var content = cols('Đánh giá NỘI DUNG'), visual = cols('Đánh giá HÌNH ẢNH');
  function short(h) { var m = h.match(/\[(.*)\]\s*$/); return m ? m[1] : h; }
  function choicesOf(p) {
    var it = form.getItems().filter(function (x) { return x.getTitle().indexOf(p) === 0; })[0];
    if (!it) return [];
    var t = it.getType(), T = FormApp.ItemType;
    var ch = t === T.CHECKBOX ? it.asCheckboxItem().getChoices() : t === T.MULTIPLE_CHOICE ? it.asMultipleChoiceItem().getChoices() : t === T.LIST ? it.asListItem().getChoices() : [];
    return ch.map(function (c) { return c.getValue(); });
  }
  var roles = choicesOf('Bạn là ai'), devs = choicesOf('Bạn đã dùng web trên thiết bị'), favs = choicesOf('Phần nào bạn thích nhất');
  if (!roles.length) roles = ['Học sinh', 'Giáo viên', 'Phụ huynh', 'Khác'];
  if (!devs.length) devs = ['Máy tính', 'Điện thoại'];
  function esc(v) { return String(v).replace(/"/g, '""'); }
  function wild(v) { return '"*' + esc(v).replace(/[*?~]/g, '~$&') + '*"'; }
  function emojiRole(v) { v = v.toLowerCase(); return v.indexOf('học sinh') >= 0 ? '🧒' : v.indexOf('giáo viên') >= 0 ? '📚' : v.indexOf('phụ huynh') >= 0 ? '🧑' : v.indexOf('y tế') >= 0 ? '🩺' : '🙂'; }
  function emojiDev(v) { v = v.toLowerCase(); return v.indexOf('bảng') >= 0 ? '📲' : v.indexOf('điện thoại') >= 0 ? '📱' : v.indexOf('máy tính') >= 0 ? '💻' : '🖥'; }

  // =================== tab phụ (ẩn) _dash: số liệu cho biểu đồ + thẻ góp ý
  var hp = ss.getSheetByName('_dash') || ss.insertSheet('_dash');
  hp.getCharts().forEach(function (c) { hp.removeChart(c); });
  hp.clear();
  if (hp.getMaxColumns() < 40) hp.insertColumnsAfter(hp.getMaxColumns(), 40 - hp.getMaxColumns());
  var allScores = content.concat(visual);
  var low = '(' + allScores.map(function (c) { return '(' + C(c[1]) + '<=2)*(LEN(' + C(c[1]) + ')>0)'; }).join('+') + ')';
  var todoTxt = 'IF(LEN(' + C(cWrong) + '),"⚠ Chưa chính xác: "&' + C(cWrong) + '&CHAR(10),"")&IF(LEN(' + C(cBug) + '),"🐞 Lỗi: "&' + C(cBug) + '&CHAR(10),"")&IF(LEN(' + C(cHard) + '),"✏ Khó hiểu: "&' + C(cHard) + '&CHAR(10),"")&IF(' + low + '>0,"⬇ Có tiêu chí chấm 1–2","")';
  var todoCond = '(ROW(' + C(cT) + ')>1)*(' + C(cT) + '<>"")*((LEN(' + C(cWrong) + ')>0)+(LEN(' + C(cBug) + ')>0)+' + low + '>0)';
  hp.getRange('A1').setFormula('=IFERROR(ARRAYFORMULA(SORT(FILTER({' + C(cT) + ',' + C(cRole) + ',' + todoTxt + '},' + todoCond + '),1,FALSE)),"")');
  var fbTxt = 'IF(LEN(' + C(cAdd) + '),"➕ Nên thêm: "&' + C(cAdd) + '&CHAR(10),"")&IF(LEN(' + C(cVis) + '),"🎨 Hình ảnh: "&' + C(cVis) + '&CHAR(10),"")&IF(LEN(' + C(cNote) + '),"💬 Lời nhắn: "&' + C(cNote) + ',"")';
  var fbCond = '(ROW(' + C(cT) + ')>1)*(' + C(cT) + '<>"")*((LEN(' + C(cAdd) + ')>0)+(LEN(' + C(cVis) + ')>0)+(LEN(' + C(cNote) + ')>0)>0)';
  hp.getRange('E1').setFormula('=IFERROR(ARRAYFORMULA(SORT(FILTER({' + C(cT) + ',' + C(cRole) + ',' + fbTxt + '},' + fbCond + '),1,FALSE)),"")');
  // J:K phần thích · M:N người góp ý · P:Q thiết bị · S:T nhóm giới thiệu · V:W đồng hồ · Y:Z tiêu chí · AB:AC 14 ngày · AE:AF điểm 0–10
  function put(c0, header, list) {
    hp.getRange(1, c0, 1, 2).setValues([header]);
    list.forEach(function (x, i) { hp.getRange(i + 2, c0).setValue(x[0]); hp.getRange(i + 2, c0 + 1).setFormula(x[1]); });
    return hp.getRange(1, c0, list.length + 1, 2);
  }
  var favRg = put(10, ['Phần', 'Lượt'], favs.map(function (v) { return [v, '=COUNTIF(' + C(cFav) + ',' + wild(v) + ')']; }));
  put(13, ['Người góp ý', 'Số'], roles.map(function (v) { return [v, '=COUNTIF(' + C(cRole) + ',"' + esc(v) + '")']; }));
  var devRg = put(16, ['Thiết bị', 'Số'], devs.map(function (v) { return [v, '=COUNTIF(' + C(cDev) + ',' + wild(v) + ')']; }));
  var npsGrpRg = put(19, ['Nhóm', 'Số'], [['Ủng hộ (9–10)', '=COUNTIF(' + C(cNps) + ',">=9")'], ['Trung lập (7–8)', '=COUNTIFS(' + C(cNps) + ',">=7",' + C(cNps) + ',"<=8")'], ['Chưa muốn (0–6)', '=COUNTIF(' + C(cNps) + ',"<=6")']]);
  var cRefs = content.map(function (c) { return C(c[1]); }).join(','), vRefs = visual.map(function (c) { return C(c[1]); }).join(',');
  hp.getRange(1, 22, 8, 2).setValues([['Chỉ số', 'Giá trị'], ['Nội dung', ''], ['', ''], ['Chỉ số', 'Giá trị'], ['Hình ảnh', ''], ['', ''], ['Chỉ số', 'Giá trị'], ['Giới thiệu', '']]);
  hp.getRange('W2').setFormula('=IFERROR(ROUND(AVERAGE(' + cRefs + '),2),0)');
  hp.getRange('W5').setFormula('=IFERROR(ROUND(AVERAGE(' + vRefs + '),2),0)');
  hp.getRange('W8').setFormula('=IFERROR(ROUND(AVERAGE(' + C(cNps) + '),1),0)');
  var g1 = hp.getRange('V1:W2'), g2 = hp.getRange('V4:W5'), g3 = hp.getRange('V7:W8');
  var critRg = put(25, ['Tiêu chí', 'Điểm TB'], allScores.map(function (c, i) { return [short(c[0]), '=IFERROR(ROUND(AVERAGE(' + C(c[1]) + '),2),0)']; }));
  hp.getRange(1, 28, 1, 2).setValues([['Ngày', 'Phiếu']]);
  for (var d = 13; d >= 0; d--) {
    var rr0 = 2 + (13 - d);
    hp.getRange(rr0, 28).setFormula('=TEXT(TODAY()-' + d + ',"dd/mm")');
    hp.getRange(rr0, 29).setFormula('=COUNTIFS(' + C(cT) + ',">="&(TODAY()-' + d + '),' + C(cT) + ',"<"&(TODAY()-' + d + '+1))');
  }
  var dayRg = hp.getRange(1, 28, 15, 2);
  hp.getRange(1, 31, 1, 2).setValues([['Điểm', 'Số người']]);
  for (var s = 0; s <= 10; s++) { hp.getRange(s + 2, 31).setValue("'" + s); hp.getRange(s + 2, 32).setFormula('=COUNTIF(' + C(cNps) + ',' + s + ')'); }
  var npsDistRg = hp.getRange(1, 31, 12, 2);
  hp.hideSheet();

  // =================== tab Dashboard · giao diện giống web Tàu Vũ Trụ Dậy Thì (giữ gid cũ)
  var sh = ss.getSheets().filter(function (x) { return x.getSheetId() === DB_GID; })[0] || ss.getSheetByName('Dashboard') || ss.insertSheet('Dashboard', 0);
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear(); sh.clearConditionalFormatRules();
  sh.setName('Dashboard'); ss.setActiveSheet(sh); ss.moveActiveSheet(1);
  sh.setHiddenGridlines(true); sh.setFrozenRows(0);
  var NC = 13, NR = 240;
  if (sh.getMaxColumns() < NC) sh.insertColumnsAfter(sh.getMaxColumns(), NC - sh.getMaxColumns());
  if (sh.getMaxColumns() > NC) sh.deleteColumns(NC + 1, sh.getMaxColumns() - NC);
  if (sh.getMaxRows() < NR) sh.insertRowsAfter(sh.getMaxRows(), NR - sh.getMaxRows());
  sh.setRowHeights(1, sh.getMaxRows(), 21);
  sh.setTabColor('#FF2BD6');

  // bảng màu web: nền đêm, neon cyan / hồng / vàng
  var PAGE = '#07060F', PANEL = '#10102A', PANEL2 = '#0C0C22', LINE = '#26264A', TXT = '#E6F1FF', MUT = '#A3ABD0', HEAD = '#9FF8FF',
    CY = '#00F0FF', MG = '#FF2BD6', YL = '#F9F002', GR = '#5CFFB0', RD = '#FF5C7A', PU = '#9B7BFF', GOLD = '#F9C83C';
  var FH = 'Chakra Petch', FB = 'Be Vietnam Pro';
  [16, 170, 75, 75, 16, 170, 75, 75, 16, 170, 75, 75, 16].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange(1, 1, sh.getMaxRows(), NC).setBackground(PAGE).setFontFamily(FB).setFontSize(10).setVerticalAlignment('middle').setFontColor(TXT);
  var BLK = [2, 6, 10], BW = 320, SEC = 0;

  function section(r, c, w, title, color) {
    SEC++;
    sh.getRange(r, c, 1, w).merge().setValue((SEC < 10 ? '0' : '') + SEC + '  //  ' + title).setFontFamily(FH).setFontSize(12).setFontWeight('bold').setFontColor(color)
      .setBorder(null, null, true, null, null, null, color, SpreadsheetApp.BorderStyle.SOLID);
    sh.setRowHeight(r, 34);
  }
  function headRow(rg) { rg.setFontFamily(FH).setFontWeight('bold').setFontColor(HEAD).setFontSize(9); }
  function zebra(rg, i) { rg.setBackground(i % 2 === 0 ? PANEL : PANEL2); }
  function axis(o) { o = o || {}; o.textStyle = { color: MUT, fontName: FB, fontSize: 10 }; o.gridlines = { color: LINE }; o.minorGridlines = { color: PANEL }; o.baselineColor = LINE; o.titleTextStyle = { color: MUT, fontName: FB, italic: false }; return o; }
  function chart(type, rg, r, c, w, h, opt) {
    var b = sh.newChart().setChartType(type).addRange(rg).setPosition(r, c, 0, 4)
      .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH).setNumHeaders(1)
      .setOption('width', w).setOption('height', h).setOption('fontName', FB)
      .setOption('backgroundColor', { fill: PANEL, stroke: LINE, strokeWidth: 1 })
      .setOption('chartArea', { backgroundColor: PANEL })
      .setOption('legend', { position: 'none', textStyle: { color: TXT, fontName: FB, fontSize: 10 } })
      .setOption('titleTextStyle', { color: TXT, fontName: FH })
      .setOption('pieSliceBorderColor', PANEL).setOption('pieSliceTextStyle', { color: '#07060F', fontName: FH, fontSize: 12 })
      .setOption('hAxis', axis()).setOption('vAxis', axis());
    Object.keys(opt || {}).forEach(function (k) { b = b.setOption(k, opt[k]); });
    sh.insertChart(b.build());
  }
  function tryChart(types, rg, r, c, w, h, opt, fallbackOpt) {
    try { chart(types[0], rg, r, c, w, h, opt); return types[0]; }
    catch (e) { Logger.log('Biểu đồ ' + types[0] + ' không dựng được, dùng loại thay thế: ' + e); chart(types[1], rg, r, c, w, h, fallbackOpt || opt); return types[1]; }
  }
  function legend(pos) { return { position: pos, textStyle: { color: TXT, fontName: FB, fontSize: 10 } }; }
  function stars(x) { return 'IF(N(' + x + ')=0,"☆☆☆☆☆",REPT("★",ROUND(' + x + '))&REPT("☆",5-ROUND(' + x + ')))'; }
  function verdict(x, max) { return 'IF(N(' + x + ')=0,"chưa có điểm",IF(' + x + '>=' + (max * .9) + ',"XUẤT SẮC",IF(' + x + '>=' + (max * .7) + ',"TỐT",IF(' + x + '>=' + (max * .5) + ',"CẦN CẢI THIỆN","CẦN XỬ LÝ NGAY"))))'; }
  function bar(val, max, color) { return 'IF(N(' + val + ')=0,"",SPARKLINE(N(' + val + '),{"charttype","bar";"max",' + max + ';"color1",' + color + ';"empty","zero"}))'; }
  function tone(x) { return 'IF(' + x + '>=4,"' + GR + '",IF(' + x + '>=3,"' + YL + '","' + RD + '"))'; }

  // ---- đầu trang
  sh.setRowHeight(1, 18); sh.setRowHeight(2, 52); sh.setRowHeight(3, 24); sh.setRowHeight(4, 14);
  sh.getRange(1, 1, 4, NC).setBackground('#05050C');
  sh.getRange('B1:L1').merge().setValue('TÀU VŨ TRỤ DẬY THÌ  //  BẢNG ĐIỀU KHIỂN GÓP Ý').setFontFamily(FH).setFontSize(9).setFontWeight('bold').setFontColor(MG).setVerticalAlignment('bottom');
  sh.getRange('B2:L2').merge().setValue('Dashboard góp ý').setFontFamily(FH).setFontSize(26).setFontWeight('bold').setFontColor('#FFFFFF');
  sh.getRange('B3:L3').merge().setFormula('="● TRỰC TUYẾN  ·  Tự cập nhật khi có phiếu mới  ·  Phiếu gần nhất: "&IF(COUNTA(' + C(cT) + ')<2,"chưa có",TEXT(MAX(' + C(cT) + '),"dd/mm/yyyy hh:mm"))&"  ·  Thang điểm 1–5 và 0–10"').setFontColor(HEAD).setFontSize(9);
  sh.getRange(4, 1, 1, NC).setBorder(null, null, true, null, null, null, CY, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.setRowHeight(5, 14);

  // ---- 6 ô chỉ số (giống thẻ số liệu trên web)
  var npsN = 'COUNT(' + C(cNps) + ')', promo = 'COUNTIF(' + C(cNps) + ',">=9")', detr = 'COUNTIF(' + C(cNps) + ',"<=6")';
  var roleList = 'FILTER(' + C(cRole) + ',ROW(' + C(cRole) + ')>1,' + C(cRole) + '<>"")';
  var kpi = [
    ['TỔNG PHẢN HỒI', '=MAX(0,COUNTA(' + C(cT) + ')-1)', '="+"&COUNTIF(' + C(cT) + ',">="&(TODAY()-6))&" phiếu trong 7 ngày qua"', CY, '0', MUT],
    ['ĐIỂM NỘI DUNG / 5', '=_dash!W2', '=' + stars('_dash!W2') + '&"   "&' + verdict('_dash!W2', 5), MG, '0.00', GOLD],
    ['HÌNH ẢNH & TRẢI NGHIỆM / 5', '=_dash!W5', '=' + stars('_dash!W5') + '&"   "&' + verdict('_dash!W5', 5), CY, '0.00', GOLD],
    ['MUỐN GIỚI THIỆU / 10', '=_dash!W8', '=IF(' + npsN + '=0,"chưa có","NPS  "&TEXT(ROUND((' + promo + '-' + detr + ')/' + npsN + '*100,0),"+0;-0;0")&"   ·   thang −100 … +100")', GR, '0.0', MUT],
    ['NHÓM NGƯỜI GÓP Ý', '=IFERROR(COUNTA(UNIQUE(' + roleList + ')),0)', '="Đông nhất: "&IFERROR(INDEX(SORT(QUERY(' + roleList + ',"select Col1, count(Col1) group by Col1 label count(Col1) \'\'",0),2,FALSE),1,1),"–")', YL, '0', MUT],
    ['CẦN XỬ LÝ', '=IFERROR(ROWS(FILTER(_dash!A:A,_dash!A:A<>"")),0)', '=IF(IFERROR(ROWS(FILTER(_dash!A:A,_dash!A:A<>"")),0)=0,"✓ Không có vấn đề tồn đọng","Báo sai · lỗi · chấm 1–2  →  xem mục 08")', RD, '0', MUT]
  ];
  kpi.forEach(function (k, i) {
    var r = 6 + Math.floor(i / 3) * 4, c = BLK[i % 3];
    sh.getRange(r, c, 3, 3).setBackground(PANEL).setBorder(true, true, true, true, false, false, LINE, SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(r, c, 1, 3).setBorder(true, null, null, null, null, null, k[3], SpreadsheetApp.BorderStyle.SOLID_THICK);
    sh.getRange(r, c, 1, 3).merge().setValue('  ' + k[0]).setFontFamily(FH).setFontSize(9).setFontWeight('bold').setFontColor(HEAD);
    sh.getRange(r + 1, c, 1, 3).merge().setFormula(k[1]).setFontFamily(FH).setFontSize(30).setFontWeight('bold').setFontColor(k[3]).setHorizontalAlignment('left').setNumberFormat(k[4]);
    sh.getRange(r + 2, c, 1, 3).merge().setFormula(k[2]).setFontSize(9).setFontColor(k[5]);
  });
  [6, 10].forEach(function (r) { sh.setRowHeight(r, 24); sh.setRowHeight(r + 1, 50); sh.setRowHeight(r + 2, 24); sh.setRowHeight(r + 3, 12); });

  // ---- 01 ĐỒNG HỒ ĐIỂM
  var r = 15;
  section(r, 2, 11, 'ĐỒNG HỒ ĐIỂM', PU);
  [[g1, 5], [g2, 5], [g3, 10]].forEach(function (g, i) {
    var max = g[1];
    tryChart([Charts.ChartType.GAUGE, Charts.ChartType.PIE], g[0], r + 1, BLK[i], BW, 190,
      { min: 0, max: max, redFrom: 0, redTo: max * .6, yellowFrom: max * .6, yellowTo: max * .8, greenFrom: max * .8, greenTo: max, minorTicks: 5, redColor: RD, yellowColor: YL, greenColor: GR },
      { is3D: true, legend: legend('none') });
  });
  r = r + 11;

  // ---- 02 ĐIỂM TỪNG TIÊU CHÍ
  r += 1;
  section(r, 2, 11, 'ĐIỂM TỪNG TIÊU CHÍ  ·  THANG 1–5', MG);
  var th = r + 1;
  sh.getRange(th, 2, 1, 3).merge().setValue('TIÊU CHÍ');
  sh.getRange(th, 6).setValue('ĐIỂM'); sh.getRange(th, 7, 1, 2).merge().setValue('XẾP LOẠI'); sh.getRange(th, 10, 1, 3).merge().setValue('THANH ĐIỂM  (đầy = 5)');
  headRow(sh.getRange(th, 2, 1, 11)); sh.getRange(th, 6).setHorizontalAlignment('center');
  allScores.forEach(function (k, i) {
    var rr = th + 1 + i, grp = i < content.length, ref = '_dash!Z' + (i + 2);
    zebra(sh.getRange(rr, 2, 1, 11), i);
    sh.getRange(rr, 2, 1, 3).merge().setRichTextValue(SpreadsheetApp.newRichTextValue().setText((grp ? 'NỘI DUNG   ' : 'HÌNH ẢNH   ') + short(k[0]))
      .setTextStyle(0, grp ? 8 : 8, SpreadsheetApp.newTextStyle().setForegroundColor(grp ? MG : CY).setFontFamily(FH).setBold(true).setFontSize(8).build()).build());
    sh.getRange(rr, 6).setFormula('=' + ref).setNumberFormat('0.00').setFontFamily(FH).setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center');
    sh.getRange(rr, 7, 1, 2).merge().setFormula('=' + stars(ref)).setFontColor(GOLD).setFontSize(12);
    sh.getRange(rr, 10, 1, 3).merge().setFormula('=' + bar(ref, 5, tone(ref)));
    sh.setRowHeight(rr, 26);
  });
  var critEnd = th + allScores.length;
  var scoreRg = sh.getRange(th + 1, 6, allScores.length, 1);
  var rules = [
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(4).setFontColor(GR).setRanges([scoreRg]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(3, 3.999).setFontColor(YL).setRanges([scoreRg]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(0.01, 2.999).setFontColor(RD).setRanges([scoreRg]).build()
  ];
  var rr2 = critEnd + 2;
  sh.getRange(rr2, 2, 1, 11).merge().setValue('MẠNG NHỆN ĐIỂM  ·  hình càng tròn đều và sát vòng ngoài thì mọi tiêu chí càng tốt; chỗ lõm vào là chỗ cần cải thiện').setFontColor(MUT).setFontSize(9);
  tryChart([Charts.ChartType.RADAR, Charts.ChartType.BAR], critRg, rr2 + 1, 2, BW * 3 + 32, 380,
    { colors: ['#D4119F'], lineWidth: 3, pointSize: 6, vAxis: axis({ viewWindow: { min: 0, max: 5 } }), hAxis: axis({ textStyle: { color: TXT, fontName: FB, fontSize: 11 } }),
      backgroundColor: { fill: '#EAF6FF', stroke: CY, strokeWidth: 2 }, chartArea: { backgroundColor: '#EAF6FF' }, 'vAxis.gridlines.color': '#B9C6E6', 'hAxis.gridlines.color': '#B9C6E6' },
    { colors: [MG], hAxis: axis({ viewWindow: { min: 0, max: 5 } }) });
  r = rr2 + 1 + 19;

  // ---- 03 AI ĐANG GÓP Ý (mỗi chấm = 1 người)
  section(r, 2, 11, 'AI ĐANG GÓP Ý  ·  MỖI CHẤM LÀ MỘT NGƯỜI', YL);
  var roleCols = [YL, MG, CY, GR, PU, RD];
  headRow(sh.getRange(r + 1, 2, 1, 11)); sh.getRange(r + 1, 2).setValue('NHÓM'); sh.getRange(r + 1, 3).setValue('SỐ NGƯỜI').setHorizontalAlignment('center'); sh.getRange(r + 1, 4, 1, 7).merge().setValue('BIỂU ĐỒ CHẤM'); sh.getRange(r + 1, 11, 1, 2).merge().setValue('TỈ LỆ').setHorizontalAlignment('right');
  roles.forEach(function (v, i) {
    var rr = r + 2 + i, ref = '_dash!N' + (i + 2), col = roleCols[i % roleCols.length];
    zebra(sh.getRange(rr, 2, 1, 11), i);
    sh.getRange(rr, 2).setValue(v).setWrap(true);
    sh.getRange(rr, 3).setFormula('=' + ref).setFontFamily(FH).setFontSize(13).setFontWeight('bold').setFontColor(col).setHorizontalAlignment('center');
    sh.getRange(rr, 4, 1, 7).merge().setFormula('=IF(N(' + ref + ')=0,"·",REPT("● ",MIN(' + ref + ',30))&IF(' + ref + '>30,"  +"&(' + ref + '-30),""))').setFontColor(col).setFontSize(13);
    sh.getRange(rr, 11, 1, 2).merge().setFormula('=IFERROR(' + ref + '/SUM(_dash!N2:N' + (roles.length + 1) + '),0)').setNumberFormat('0%').setFontFamily(FH).setFontColor(MUT).setHorizontalAlignment('right');
    sh.setRowHeight(rr, 30);
  });
  r = r + 2 + roles.length + 1;

  // ---- 04 THIẾT BỊ · 05 NHÓM GIỚI THIỆU · 06 ĐIỂM 0–10
  section(r, 2, 3, 'THIẾT BỊ', CY);
  section(r, 6, 3, 'NHÓM GIỚI THIỆU', GR);
  section(r, 10, 3, 'ĐIỂM GIỚI THIỆU 0–10', PU);
  var dr = r + 1, devCols = [CY, MG, YL, GR];
  devs.forEach(function (v, i) {
    zebra(sh.getRange(dr + i, 2, 1, 3), i);
    sh.getRange(dr + i, 2).setRichTextValue(SpreadsheetApp.newRichTextValue().setText('●  ' + v).setTextStyle(0, 1, SpreadsheetApp.newTextStyle().setForegroundColor(devCols[i % 4]).build()).build());
    sh.getRange(dr + i, 3, 1, 2).merge().setFormula('=_dash!Q' + (i + 2)).setFontFamily(FH).setFontSize(13).setFontWeight('bold').setFontColor(devCols[i % 4]).setHorizontalAlignment('center');
    sh.setRowHeight(dr + i, 26);
  });
  [['Ủng hộ  ·  9–10', 'T2', GR], ['Trung lập  ·  7–8', 'T3', YL], ['Chưa muốn  ·  0–6', 'T4', RD]].forEach(function (x, i) {
    zebra(sh.getRange(dr + i, 6, 1, 3), i);
    sh.getRange(dr + i, 6).setRichTextValue(SpreadsheetApp.newRichTextValue().setText('●  ' + x[0]).setTextStyle(0, 1, SpreadsheetApp.newTextStyle().setForegroundColor(x[2]).build()).build());
    sh.getRange(dr + i, 7, 1, 2).merge().setFormula('=_dash!' + x[1]).setFontFamily(FH).setFontSize(13).setFontWeight('bold').setFontColor(x[2]).setHorizontalAlignment('center');
    sh.setRowHeight(dr + i, 26);
  });
  var nTop = Math.max(devs.length, 3), chartRow = dr + nTop + 1;
  chart(Charts.ChartType.PIE, devRg, chartRow, 2, BW, 230, { is3D: true, colors: devCols, legend: legend('bottom'), pieSliceText: 'value' });
  chart(Charts.ChartType.PIE, npsGrpRg, chartRow, 6, BW, 230, { is3D: true, colors: [GR, YL, RD], legend: legend('bottom'), pieSliceText: 'value' });
  chart(Charts.ChartType.COLUMN, npsDistRg, dr, 10, BW, 230 + (nTop + 1) * 26, { colors: [PU], vAxis: axis({ minValue: 0, maxValue: 4, format: '0' }), hAxis: axis({ title: 'Điểm giới thiệu' }) });
  r = chartRow + 12;

  // ---- 07 PHẦN ĐƯỢC THÍCH NHẤT
  section(r, 2, 11, 'PHẦN ĐƯỢC THÍCH NHẤT  ·  XẾP HẠNG', MG);
  var nF = favs.length, sorted = 'SORT(_dash!J2:K' + (nF + 1) + ',2,FALSE)', fr = r + 2;
  headRow(sh.getRange(r + 1, 2, 1, 7)); sh.getRange(r + 1, 2, 1, 2).merge().setValue('HẠNG  ·  PHẦN'); sh.getRange(r + 1, 4).setValue('LƯỢT').setHorizontalAlignment('center'); sh.getRange(r + 1, 6, 1, 3).merge().setValue('MỨC ĐỘ YÊU THÍCH');
  for (var i = 1; i <= nF; i++) {
    var rr = fr + i - 1, cnt = 'INDEX(' + sorted + ',' + i + ',2)';
    zebra(sh.getRange(rr, 2, 1, 7), i - 1);
    sh.getRange(rr, 2, 1, 2).merge().setFormula('=IFERROR("' + (i < 10 ? '0' : '') + i + '   "&INDEX(' + sorted + ',' + i + ',1),"")').setFontSize(10);
    sh.getRange(rr, 4).setFormula('=IFERROR(' + cnt + ',"")').setFontFamily(FH).setFontWeight('bold').setHorizontalAlignment('center').setFontColor(MG);
    sh.getRange(rr, 6, 1, 3).merge().setFormula('=IFERROR(' + bar(cnt, 'MAX(1,_dash!K2:K' + (nF + 1) + ')', '"' + (i <= 3 ? GOLD : MG) + '"') + ',"")');
    sh.setRowHeight(rr, 24);
  }
  if (nF) {
    var top3 = sh.getRange(fr, 2, Math.min(3, nF), 3);
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=N($D' + fr + ')>0').setFontColor(GOLD).setBold(true).setRanges([top3]).build());
    chart(Charts.ChartType.PIE, favRg, r + 1, 10, BW, Math.max(300, (nF + 1) * 24), { is3D: true, legend: legend('bottom'), pieSliceText: 'none',
      colors: [MG, CY, YL, GR, PU, RD, '#00B3A4', '#F06292', '#7986CB', '#FFB74D', '#4DB6AC', '#BA68C8', '#90A4AE', '#AED581', '#FF8A65', '#4FC3F7', '#DCE775', '#9575CD', '#A1887F'] });
  }
  r = fr + Math.max(nF, 12) + 2;

  // ---- 08 PHIẾU 14 NGÀY
  section(r, 2, 11, 'PHIẾU GỬI VỀ  ·  14 NGÀY QUA', CY);
  chart(Charts.ChartType.COLUMN, dayRg, r + 1, 2, BW * 3 + 32, 220, { colors: [CY], vAxis: axis({ minValue: 0, maxValue: 4, format: '0' }), hAxis: axis() });
  r = r + 1 + 11;

  // ---- 09 CẦN XỬ LÝ · 10 GÓP Ý BẰNG CHỮ
  function cards(r0, title, color, startCol, n, emptyMsg) {
    section(r0, 2, 11, title, color);
    headRow(sh.getRange(r0 + 1, 2, 1, 11));
    sh.getRange(r0 + 1, 2).setValue('THỜI GIAN · NGƯỜI GỬI');
    sh.getRange(r0 + 1, 3, 1, 10).merge().setValue('NỘI DUNG');
    var A = '_dash!' + L_(startCol) + ':' + L_(startCol), B = '_dash!' + L_(startCol + 1) + ':' + L_(startCol + 1), X = '_dash!' + L_(startCol + 2) + ':' + L_(startCol + 2);
    for (var i = 1; i <= n; i++) {
      var rr = r0 + 1 + i;
      sh.getRange(rr, 2, 1, 11).setBackground(PANEL).setBorder(null, null, true, null, null, null, LINE, SpreadsheetApp.BorderStyle.SOLID);
      sh.getRange(rr, 2).setFormula('=IFERROR(IF(INDEX(' + A + ',' + i + ')="","",TEXT(INDEX(' + A + ',' + i + '),"dd/mm/yyyy hh:mm")&CHAR(10)&INDEX(' + B + ',' + i + ')),"")')
        .setWrap(true).setVerticalAlignment('top').setFontColor(MUT).setFontSize(9);
      sh.getRange(rr, 3, 1, 10).merge().setFormula(i === 1 ? '=IFERROR(IF(INDEX(' + X + ',1)="","' + emptyMsg + '",INDEX(' + X + ',1)),"' + emptyMsg + '")' : '=IFERROR(INDEX(' + X + ',' + i + '),"")')
        .setWrap(true).setVerticalAlignment('top').setFontColor(TXT);
      sh.setRowHeight(rr, 46);
    }
    sh.getRange(r0 + 2, 2, n, 1).setBorder(null, true, null, null, null, null, color, SpreadsheetApp.BorderStyle.SOLID_THICK);
    return r0 + 1 + n;
  }
  var e = cards(r, 'CẦN XỬ LÝ  ·  BÁO SAI, GẶP LỖI HOẶC CHẤM 1–2  ·  MỚI NHẤT Ở TRÊN', RD, 1, 8, '✓ Chưa có việc cần xử lý');
  e = cards(e + 2, 'GÓP Ý BẰNG CHỮ  ·  NÊN THÊM, HÌNH ẢNH, LỜI NHẮN  ·  MỚI NHẤT Ở TRÊN', CY, 5, 15, 'Chưa có góp ý bằng chữ');

  // ---- chân trang
  sh.getRange(e + 2, 2, 1, 11).merge().setValue('Nguồn: phiếu góp ý Google Form  ·  Số liệu tự tính lại khi có phiếu mới  ·  Dự án lớp 7A1 – Trường THCS và THPT Trần Đại Nghĩa').setFontColor(MUT).setFontSize(8)
    .setBorder(true, null, null, null, null, null, LINE, SpreadsheetApp.BorderStyle.SOLID);
  sh.setConditionalFormatRules(rules);
  if (sh.getMaxRows() > e + 4) sh.deleteRows(e + 5, sh.getMaxRows() - (e + 4));

  resp.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
  SpreadsheetApp.flush();
  Logger.log('DASHBOARD=' + ss.getUrl() + '#gid=' + sh.getSheetId());
}

function L_(c) { var s = ''; while (c > 0) { var m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
