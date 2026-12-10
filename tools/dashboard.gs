/** Dashboard góp ý · Tàu Vũ Trụ Dậy Thì (bản infographic + 3D)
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

  // =================== tab Dashboard (giữ gid cũ)
  var sh = ss.getSheets().filter(function (x) { return x.getSheetId() === DB_GID; })[0] || ss.getSheetByName('Dashboard') || ss.insertSheet('Dashboard', 0);
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear(); sh.clearConditionalFormatRules();
  sh.setName('Dashboard'); ss.setActiveSheet(sh); ss.moveActiveSheet(1);
  sh.setHiddenGridlines(true); sh.setFrozenRows(0);
  if (sh.getMaxColumns() < 13) sh.insertColumnsAfter(sh.getMaxColumns(), 13 - sh.getMaxColumns());
  if (sh.getMaxRows() < 260) sh.insertRowsAfter(sh.getMaxRows(), 260 - sh.getMaxRows());
  sh.setRowHeights(1, 260, 21);

  var INK = '#0B0A1F', CY = '#0097B2', MG = '#C2188F', YL = '#C98A00', GR = '#11A36B', RD = '#D93A4A', PU = '#6C4CE0', MUT = '#6B6F8E', BG = '#F4F5FA', LINE = '#E1E3EE', GOLD = '#E8A400';
  [16, 170, 75, 75, 16, 170, 75, 75, 16, 170, 75, 75, 16].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange('A1:M260').setFontFamily('Roboto').setFontSize(10).setVerticalAlignment('middle').setFontColor(INK);
  var BLK = [2, 6, 10], BW = 320;

  function section(r, c, w, title, color) {
    sh.getRange(r, c, 1, w).merge().setValue(title).setFontSize(12).setFontWeight('bold').setFontColor(color)
      .setBorder(null, null, true, null, null, null, color, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    sh.setRowHeight(r, 32);
  }
  function chart(type, rg, r, c, w, h, opt) {
    var b = sh.newChart().setChartType(type).addRange(rg).setPosition(r, c, 0, 4)
      .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH).setNumHeaders(1)
      .setOption('width', w).setOption('height', h).setOption('fontName', 'Roboto');
    Object.keys(opt || {}).forEach(function (k) { b = b.setOption(k, opt[k]); });
    sh.insertChart(b.build());
  }
  function tryChart(types, rg, r, c, w, h, opt, fallbackOpt) {
    try { chart(types[0], rg, r, c, w, h, opt); return types[0]; }
    catch (e) { Logger.log('Biểu đồ ' + types[0] + ' không dựng được, dùng loại thay thế: ' + e); chart(types[1], rg, r, c, w, h, fallbackOpt || opt); return types[1]; }
  }
  function stars(x) { return 'IF(N(' + x + ')=0,"☆☆☆☆☆",REPT("★",ROUND(' + x + '))&REPT("☆",5-ROUND(' + x + ')))'; }
  function mood(x, max) { return 'IF(N(' + x + ')=0,"",IF(' + x + '>=' + (max * .9) + ',"😍",IF(' + x + '>=' + (max * .7) + ',"🙂",IF(' + x + '>=' + (max * .5) + ',"😐","🙁"))))'; }

  // ---- tiêu đề
  sh.setRowHeight(1, 60); sh.setRowHeight(2, 26); sh.setRowHeight(3, 12);
  sh.getRange('A1:M2').setBackground(INK);
  sh.getRange('B1:L1').merge().setValue('🚀  DASHBOARD GÓP Ý · TÀU VŨ TRỤ DẬY THÌ').setFontSize(20).setFontWeight('bold').setFontColor('#FFFFFF');
  sh.getRange('B2:L2').merge().setFormula('="Tự cập nhật khi có phiếu mới  ·  Phiếu gần nhất: "&IF(COUNTA(' + C(cT) + ')<2,"chưa có",TEXT(MAX(' + C(cT) + '),"dd/mm/yyyy hh:mm"))&"  ·  Điểm 1–5 (5 là tốt nhất), giới thiệu 0–10"').setFontColor('#9FF8FF');

  // ---- 6 ô chỉ số
  var npsN = 'COUNT(' + C(cNps) + ')', promo = 'COUNTIF(' + C(cNps) + ',">=9")', detr = 'COUNTIF(' + C(cNps) + ',"<=6")';
  var roleList = 'FILTER(' + C(cRole) + ',ROW(' + C(cRole) + ')>1,' + C(cRole) + '<>"")';
  var kpi = [
    ['📨  TỔNG PHẢN HỒI', '=MAX(0,COUNTA(' + C(cT) + ')-1)', '="7 ngày qua: "&COUNTIF(' + C(cT) + ',">="&(TODAY()-6))&" phiếu"', CY, '0'],
    ['📚  ĐIỂM NỘI DUNG', '=_dash!W2', '=' + stars('_dash!W2') + '&"  "&' + mood('_dash!W2', 5) + '&"  trên 5"', MG, '0.00'],
    ['🎨  HÌNH ẢNH & TRẢI NGHIỆM', '=_dash!W5', '=' + stars('_dash!W5') + '&"  "&' + mood('_dash!W5', 5) + '&"  trên 5"', CY, '0.00'],
    ['📣  MUỐN GIỚI THIỆU (0–10)', '=_dash!W8', '=IF(' + npsN + '=0,"chưa có",' + mood('_dash!W8', 10) + '&"  Chỉ số NPS: "&ROUND((' + promo + '-' + detr + ')/' + npsN + '*100,0)&" (−100…100)")', GR, '0.0'],
    ['👥  NHÓM NGƯỜI GÓP Ý', '=IFERROR(COUNTA(UNIQUE(' + roleList + ')),0)', '="nhiều nhất: "&IFERROR(INDEX(SORT(QUERY(' + roleList + ',"select Col1, count(Col1) group by Col1 label count(Col1) \'\'",0),2,FALSE),1,1),"–")', YL, '0'],
    ['🛠  CẦN XỬ LÝ', '=IFERROR(ROWS(FILTER(_dash!A:A,_dash!A:A<>"")),0)', '=IF(IFERROR(ROWS(FILTER(_dash!A:A,_dash!A:A<>"")),0)=0,"✅ chưa có vấn đề nào","báo sai, gặp lỗi hoặc chấm 1–2 ↓")', RD, '0']
  ];
  kpi.forEach(function (k, i) {
    var r = 4 + Math.floor(i / 3) * 4, c = BLK[i % 3];
    sh.getRange(r, c, 3, 3).setBackground(BG).setBorder(true, true, true, true, false, false, LINE, SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(r, c, 3, 1).setBorder(null, true, null, null, null, null, k[3], SpreadsheetApp.BorderStyle.SOLID_THICK);
    sh.getRange(r, c, 1, 3).merge().setValue('  ' + k[0]).setFontSize(9).setFontWeight('bold').setFontColor(MUT);
    sh.getRange(r + 1, c, 1, 3).merge().setFormula(k[1]).setFontSize(28).setFontWeight('bold').setFontColor(k[3]).setHorizontalAlignment('left').setNumberFormat(k[4]);
    sh.getRange(r + 2, c, 1, 3).merge().setFormula(k[2]).setFontSize(10).setFontColor(i === 1 || i === 2 ? GOLD : MUT);
  });
  [4, 8].forEach(function (r) { sh.setRowHeight(r, 22); sh.setRowHeight(r + 1, 46); sh.setRowHeight(r + 2, 22); sh.setRowHeight(r + 3, 12); });

  // ---- 1. ĐỒNG HỒ ĐIỂM
  var r = 13;
  section(r, 2, 11, '⏱  ĐỒNG HỒ ĐIỂM', PU);
  [[g1, 5, 'Nội dung'], [g2, 5, 'Hình ảnh'], [g3, 10, 'Giới thiệu']].forEach(function (g, i) {
    var max = g[1];
    tryChart([Charts.ChartType.GAUGE, Charts.ChartType.PIE], g[0], r + 1, BLK[i], BW, 190,
      { min: 0, max: max, redFrom: 0, redTo: max * .6, yellowFrom: max * .6, yellowTo: max * .8, greenFrom: max * .8, greenTo: max, minorTicks: 5 },
      { is3D: true, title: g[2], legend: { position: 'none' } });
  });
  r = r + 11;

  // ---- 2. ĐIỂM TỪNG TIÊU CHÍ: sao + radar
  r += 1;
  section(r, 2, 11, '⭐  ĐIỂM TỪNG TIÊU CHÍ (1–5)', MG);
  var th = r + 1;
  sh.getRange(th, 2, 1, 3).merge().setValue('Tiêu chí');
  sh.getRange(th, 6).setValue('Điểm'); sh.getRange(th, 7, 1, 2).merge().setValue('Đánh giá'); sh.getRange(th, 10, 1, 3).merge().setValue('Thanh điểm (đầy = 5)');
  sh.getRange(th, 2, 1, 11).setFontWeight('bold').setFontColor(MUT).setFontSize(9);
  allScores.forEach(function (k, i) {
    var rr = th + 1 + i, grp = i < content.length;
    sh.getRange(rr, 2, 1, 3).merge().setValue((grp ? '📚 ' : '🎨 ') + short(k[0]));
    sh.getRange(rr, 6).setFormula('=_dash!Z' + (i + 2)).setNumberFormat('0.00').setFontWeight('bold').setHorizontalAlignment('center');
    sh.getRange(rr, 7, 1, 2).merge().setFormula('=' + stars('_dash!Z' + (i + 2)) + '&" "&' + mood('_dash!Z' + (i + 2), 5)).setFontColor(GOLD).setFontSize(12);
    sh.getRange(rr, 10, 1, 3).merge().setFormula('=IF(N(F' + rr + ')=0,"",SPARKLINE(N(F' + rr + '),{"charttype","bar";"max",5;"color1",IF(F' + rr + '>=4,"' + GR + '",IF(F' + rr + '>=3,"' + YL + '","' + RD + '"))}))');
    sh.setRowHeight(rr, 26);
    sh.getRange(rr, 2, 1, 11).setBackground(i % 2 === 0 ? BG : '#FFFFFF');
  });
  var critEnd = th + allScores.length;
  var scoreRg = sh.getRange(th + 1, 6, allScores.length, 1);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(4).setFontColor(GR).setRanges([scoreRg]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(0.01, 3.999).setFontColor(YL).setRanges([scoreRg]).build()
  ]);
  var rr2 = critEnd + 2;
  sh.getRange(rr2, 2, 1, 11).merge().setValue('🕸  Mạng nhện điểm: càng tròn đều và sát mép ngoài thì mọi tiêu chí càng tốt').setFontColor(MUT).setFontSize(9);
  tryChart([Charts.ChartType.RADAR, Charts.ChartType.BAR], critRg, rr2 + 1, 2, BW * 3 + 32, 380,
    { legend: { position: 'none' }, colors: [MG], vAxis: { viewWindow: { min: 0, max: 5 } }, lineWidth: 3, pointSize: 6, fontSize: 11 },
    { legend: { position: 'none' }, colors: [MG], hAxis: { viewWindow: { min: 0, max: 5 } } });
  r = rr2 + 1 + 19;

  // ---- 3. HÌNH NGƯỜI
  section(r, 2, 11, '👥  AI ĐANG GÓP Ý · mỗi biểu tượng là 1 người', YL);
  roles.forEach(function (v, i) {
    var rr = r + 1 + i, rowRef = '_dash!N' + (i + 2), ic = emojiRole(v);
    sh.getRange(rr, 2).setValue(ic + '  ' + v).setWrap(true).setFontWeight('bold');
    sh.getRange(rr, 3).setFormula('=' + rowRef).setFontSize(14).setFontWeight('bold').setFontColor(YL).setHorizontalAlignment('center');
    sh.getRange(rr, 4, 1, 9).merge().setFormula('=IF(N(' + rowRef + ')=0,"·",REPT("' + ic + '",MIN(' + rowRef + ',40))&IF(' + rowRef + '>40,"  +"&(' + rowRef + '-40),""))').setFontSize(15);
    sh.setRowHeight(rr, 32);
    sh.getRange(rr, 2, 1, 11).setBackground(i % 2 === 0 ? BG : '#FFFFFF');
  });
  r = r + 1 + roles.length + 1;

  // ---- 4. Thiết bị · nhóm giới thiệu · phân bố 0–10
  section(r, 2, 3, '💻  THIẾT BỊ ĐÃ DÙNG', CY);
  section(r, 6, 3, '📣  NHÓM GIỚI THIỆU', GR);
  section(r, 10, 3, '📊  ĐIỂM GIỚI THIỆU 0–10', PU);
  var dr = r + 1;
  devs.forEach(function (v, i) {
    sh.getRange(dr + i, 2).setValue(emojiDev(v) + '  ' + v).setFontWeight('bold');
    sh.getRange(dr + i, 3).setFormula('=_dash!Q' + (i + 2)).setFontSize(14).setFontWeight('bold').setFontColor(CY).setHorizontalAlignment('center');
    sh.setRowHeight(dr + i, 26);
  });
  [['💚  Ủng hộ (9–10)', 'T2', GR], ['💛  Trung lập (7–8)', 'T3', YL], ['❤  Chưa muốn (0–6)', 'T4', RD]].forEach(function (x, i) {
    sh.getRange(dr + i, 6).setValue(x[0]).setFontWeight('bold');
    sh.getRange(dr + i, 7).setFormula('=_dash!' + x[1]).setFontSize(14).setFontWeight('bold').setFontColor(x[2]).setHorizontalAlignment('center');
    sh.setRowHeight(dr + i, 26);
  });
  var nTop = Math.max(devs.length, 3);
  var chartRow = dr + nTop + 1;
  chart(Charts.ChartType.PIE, devRg, chartRow, 2, BW, 230, { is3D: true, colors: [CY, MG, YL, GR], legend: { position: 'bottom' }, pieSliceText: 'value' });
  chart(Charts.ChartType.PIE, npsGrpRg, chartRow, 6, BW, 230, { is3D: true, colors: [GR, YL, RD], legend: { position: 'bottom' }, pieSliceText: 'value' });
  chart(Charts.ChartType.COLUMN, npsDistRg, dr, 10, BW, 230 + (nTop + 1) * 26, { legend: { position: 'none' }, colors: [PU], vAxis: { minValue: 0, maxValue: 4, format: '0' }, hAxis: { title: 'Điểm giới thiệu' } });
  r = chartRow + 12;

  // ---- 5. PHẦN ĐƯỢC THÍCH NHẤT
  section(r, 2, 11, '🏆  PHẦN ĐƯỢC THÍCH NHẤT', MG);
  var nF = favs.length, sorted = 'SORT(_dash!J2:K' + (nF + 1) + ',2,FALSE)';
  var fr = r + 1, nShow = nF;
  for (var i = 1; i <= nShow; i++) {
    var rr = fr + i - 1;
    sh.getRange(rr, 2, 1, 2).merge().setFormula('=IFERROR(IF(INDEX(' + sorted + ',' + i + ',2)=0,"     ",CHOOSE(' + Math.min(i, 4) + ',"🥇 ","🥈 ","🥉 ","#' + i + '  "))&INDEX(' + sorted + ',' + i + ',1),"")')
      .setFontWeight(i <= 3 ? 'bold' : 'normal').setFontSize(i <= 3 ? 11 : 10);
    sh.getRange(rr, 4).setFormula('=IFERROR(INDEX(' + sorted + ',' + i + ',2),"")').setFontWeight('bold').setHorizontalAlignment('center').setFontColor(MG);
    sh.getRange(rr, 6, 1, 3).merge().setFormula('=IFERROR(IF(INDEX(' + sorted + ',' + i + ',2)=0,"",SPARKLINE(INDEX(' + sorted + ',' + i + ',2),{"charttype","bar";"max",MAX(1,_dash!K2:K' + (nF + 1) + ');"color1","' + (i <= 3 ? GOLD : MG) + '"})),"")');
    sh.setRowHeight(rr, i <= 3 ? 28 : 22);
    sh.getRange(rr, 2, 1, 7).setBackground(i % 2 ? BG : '#FFFFFF');
  }
  var medalRg = sh.getRange(fr, 2, Math.min(3, nShow), 7);
  var cf = sh.getConditionalFormatRules();
  cf.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=N($D' + fr + ')>0').setBackground('#FFF1C9').setRanges([medalRg]).build());
  sh.setConditionalFormatRules(cf);
  if (nF) chart(Charts.ChartType.PIE, favRg, fr, 10, BW, Math.max(290, nShow * 24 + 20), { is3D: true, legend: { position: 'right', textStyle: { fontSize: 9 } }, pieSliceText: 'none',
    colors: [MG, CY, YL, GR, PU, RD, '#00B3A4', '#F06292', '#7986CB', '#FFB74D', '#4DB6AC', '#BA68C8', '#90A4AE', '#AED581', '#FF8A65', '#4FC3F7', '#DCE775', '#9575CD', '#A1887F'] });
  r = fr + Math.max(nShow, 13) + 2;

  // ---- 6. PHIẾU 14 NGÀY QUA
  section(r, 2, 11, '📅  PHIẾU GỬI VỀ 14 NGÀY QUA', CY);
  chart(Charts.ChartType.COLUMN, dayRg, r + 1, 2, BW * 3 + 32, 220, { legend: { position: 'none' }, colors: [CY], vAxis: { minValue: 0, maxValue: 4, format: '0' } });
  r = r + 1 + 11;

  // ---- 7 + 8. thẻ góp ý
  function cards(r0, title, color, startCol, n, emptyMsg) {
    section(r0, 2, 11, title, color);
    sh.getRange(r0 + 1, 2).setValue('Thời gian · người gửi').setFontWeight('bold').setFontColor(MUT).setFontSize(9);
    sh.getRange(r0 + 1, 3, 1, 10).merge().setValue('Nội dung').setFontWeight('bold').setFontColor(MUT).setFontSize(9);
    var A = '_dash!' + L_(startCol) + ':' + L_(startCol), B = '_dash!' + L_(startCol + 1) + ':' + L_(startCol + 1), X = '_dash!' + L_(startCol + 2) + ':' + L_(startCol + 2);
    for (var i = 1; i <= n; i++) {
      var rr = r0 + 1 + i;
      sh.getRange(rr, 2).setFormula('=IFERROR(IF(INDEX(' + A + ',' + i + ')="","",TEXT(INDEX(' + A + ',' + i + '),"dd/mm/yyyy hh:mm")&CHAR(10)&INDEX(' + B + ',' + i + ')),"")')
        .setWrap(true).setVerticalAlignment('top').setFontColor(MUT).setFontSize(9);
      sh.getRange(rr, 3, 1, 10).merge().setFormula(i === 1 ? '=IFERROR(IF(INDEX(' + X + ',1)="","' + emptyMsg + '",INDEX(' + X + ',1)),"' + emptyMsg + '")' : '=IFERROR(INDEX(' + X + ',' + i + '),"")')
        .setWrap(true).setVerticalAlignment('top');
      sh.setRowHeight(rr, 46);
      sh.getRange(rr, 2, 1, 11).setBorder(null, null, true, null, null, null, LINE, SpreadsheetApp.BorderStyle.SOLID);
    }
    return r0 + 1 + n;
  }
  var e = cards(r, '🛠  CẦN XỬ LÝ · báo sai nội dung, gặp lỗi hoặc chấm 1–2 (mới nhất ở trên)', RD, 1, 8, '✅ Chưa có việc cần xử lý');
  cards(e + 2, '💬  GÓP Ý BẰNG CHỮ · nên thêm, hình ảnh, lời nhắn (mới nhất ở trên)', INK, 5, 15, 'Chưa có góp ý bằng chữ');

  resp.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
  SpreadsheetApp.flush();
  Logger.log('DASHBOARD=' + ss.getUrl() + '#gid=' + sh.getSheetId());
}

function L_(c) { var s = ''; while (c > 0) { var m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
