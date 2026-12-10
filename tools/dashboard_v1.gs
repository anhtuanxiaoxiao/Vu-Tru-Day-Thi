/** Dashboard góp ý · Tàu Vũ Trụ Dậy Thì
 * Chạy buildDashboard() một lần. Sau đó số liệu tự cập nhật mỗi khi có người gửi phiếu.
 * Công thức dùng tham chiếu cả cột (A:A) nên không bị trượt khi Google Form chèn dòng mới.
 * Thêm/sửa câu hỏi hay lựa chọn trong Form thì chạy lại buildDashboard().
 */
var DB_SHEET_ID = '1uqODz7yI-Vb4hKmzhE6tdG-QIvvbfBibo8aS01xbDyg';
var DB_FORM_ID = '1y1IjznkJrKqJbrA8ALneNtpteX0zXa6_O1JW5azBpDo';
var DB_GID = 1296596417; // tab "Báo cáo" cũ: giữ gid để link cũ vẫn mở đúng

function buildDashboard() {
  var ss = SpreadsheetApp.openById(DB_SHEET_ID);
  var resp = ss.getSheetByName('Câu trả lời');
  var form = FormApp.openById(DB_FORM_ID);
  var R = "'Câu trả lời'!";
  function C(l) { return R + l + ':' + l; }

  // ---- cột theo tiêu đề câu hỏi
  var head = resp.getRange(1, 1, 1, resp.getLastColumn()).getValues()[0].map(String);
  function col(p) { for (var i = 0; i < head.length; i++) if (head[i].indexOf(p) === 0) return L_(i + 1); throw new Error('Không thấy cột: ' + p); }
  function cols(p) { var o = []; head.forEach(function (h, i) { if (h.indexOf(p) === 0) o.push([h, L_(i + 1)]); }); return o; }
  var cT = 'A', cRole = col('Bạn là ai'), cDev = col('Bạn đã dùng web trên thiết bị'), cFav = col('Phần nào bạn thích nhất'),
    cHard = col('Phần nào khó hiểu'), cAdd = col('Nên thêm'), cWrong = col('Có thông tin nào bạn thấy chưa chính xác'),
    cVis = col('Hình ảnh, hiệu ứng nào nên đổi'), cBug = col('Bạn có gặp lỗi'), cNps = col('Bạn có muốn giới thiệu'), cNote = col('Lời nhắn');
  var content = cols('Đánh giá NỘI DUNG'), visual = cols('Đánh giá HÌNH ẢNH');
  function short(h) { var m = h.match(/\[(.*)\]\s*$/); return m ? m[1] : h; }

  // ---- lựa chọn lấy thẳng từ Form
  function choicesOf(p) {
    var it = form.getItems().filter(function (x) { return x.getTitle().indexOf(p) === 0; })[0];
    if (!it) return [];
    var t = it.getType(), T = FormApp.ItemType;
    var ch = t === T.CHECKBOX ? it.asCheckboxItem().getChoices() : t === T.MULTIPLE_CHOICE ? it.asMultipleChoiceItem().getChoices() : t === T.LIST ? it.asListItem().getChoices() : [];
    return ch.map(function (c) { return c.getValue(); });
  }
  var roles = choicesOf('Bạn là ai'), devs = choicesOf('Bạn đã dùng web trên thiết bị'), favs = choicesOf('Phần nào bạn thích nhất');

  // ---- tab phụ (ẩn) sắp xếp góp ý chữ
  var hp = ss.getSheetByName('_dash') || ss.insertSheet('_dash');
  hp.clear();
  var allScores = content.concat(visual);
  var low = '(' + allScores.map(function (c) { return '(' + C(c[1]) + '<=2)*(LEN(' + C(c[1]) + ')>0)'; }).join('+') + ')';
  var todoTxt = 'IF(LEN(' + C(cWrong) + '),"⚠ Chưa chính xác: "&' + C(cWrong) + '&CHAR(10),"")&IF(LEN(' + C(cBug) + '),"🐞 Lỗi: "&' + C(cBug) + '&CHAR(10),"")&IF(LEN(' + C(cHard) + '),"✏ Khó hiểu: "&' + C(cHard) + '&CHAR(10),"")&IF(' + low + '>0,"⬇ Có tiêu chí chấm 1–2","")';
  var todoCond = '(ROW(' + C(cT) + ')>1)*(' + C(cT) + '<>"")*((LEN(' + C(cWrong) + ')>0)+(LEN(' + C(cBug) + ')>0)+' + low + '>0)';
  hp.getRange('A1').setFormula('=IFERROR(ARRAYFORMULA(SORT(FILTER({' + C(cT) + ',' + C(cRole) + ',' + todoTxt + '},' + todoCond + '),1,FALSE)),"")');
  var fbTxt = 'IF(LEN(' + C(cAdd) + '),"➕ Nên thêm: "&' + C(cAdd) + '&CHAR(10),"")&IF(LEN(' + C(cVis) + '),"🎨 Hình ảnh: "&' + C(cVis) + '&CHAR(10),"")&IF(LEN(' + C(cNote) + '),"💬 Lời nhắn: "&' + C(cNote) + ',"")';
  var fbCond = '(ROW(' + C(cT) + ')>1)*(' + C(cT) + '<>"")*((LEN(' + C(cAdd) + ')>0)+(LEN(' + C(cVis) + ')>0)+(LEN(' + C(cNote) + ')>0)>0)';
  hp.getRange('E1').setFormula('=IFERROR(ARRAYFORMULA(SORT(FILTER({' + C(cT) + ',' + C(cRole) + ',' + fbTxt + '},' + fbCond + '),1,FALSE)),"")');
  hp.hideSheet();

  // ---- tab Dashboard (giữ gid cũ)
  var sh = ss.getSheets().filter(function (s) { return s.getSheetId() === DB_GID; })[0] || ss.getSheetByName('Dashboard') || ss.insertSheet('Dashboard', 0);
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear(); sh.clearConditionalFormatRules();
  sh.setName('Dashboard'); ss.setActiveSheet(sh); ss.moveActiveSheet(1);
  sh.setHiddenGridlines(true); sh.setFrozenRows(0);
  if (sh.getMaxColumns() < 13) sh.insertColumnsAfter(sh.getMaxColumns(), 13 - sh.getMaxColumns());
  if (sh.getMaxRows() < 220) sh.insertRowsAfter(sh.getMaxRows(), 220 - sh.getMaxRows());

  var INK = '#0B0A1F', CY = '#0097B2', MG = '#C2188F', YL = '#C98A00', GR = '#11A36B', RD = '#D93A4A', MUT = '#6B6F8E', BG = '#F4F5FA', LINE = '#E1E3EE';
  [16, 170, 75, 75, 16, 170, 75, 75, 16, 170, 75, 75, 16].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange('A1:M220').setFontFamily('Roboto').setFontSize(10).setVerticalAlignment('middle').setFontColor(INK);
  var BLK = [2, 6, 10]; // 3 khối cột: B–D, F–H, J–L

  // ---- tiêu đề
  sh.setRowHeight(1, 56); sh.setRowHeight(2, 26); sh.setRowHeight(3, 12);
  sh.getRange('A1:M2').setBackground(INK);
  sh.getRange('B1:L1').merge().setValue('DASHBOARD GÓP Ý · TÀU VŨ TRỤ DẬY THÌ').setFontSize(20).setFontWeight('bold').setFontColor('#FFFFFF');
  sh.getRange('B2:L2').merge().setFormula('="Tự cập nhật khi có phiếu mới  ·  Phiếu gần nhất: "&IF(COUNTA(' + C(cT) + ')<2,"chưa có",TEXT(MAX(' + C(cT) + '),"dd/mm/yyyy hh:mm"))&"  ·  Điểm 1–5 (5 là tốt nhất), giới thiệu 0–10"').setFontColor('#9FF8FF');

  // ---- 6 ô chỉ số
  var contentRefs = content.map(function (c) { return C(c[1]); }).join(','), visualRefs = visual.map(function (c) { return C(c[1]); }).join(',');
  var npsN = 'COUNT(' + C(cNps) + ')', promo = 'COUNTIF(' + C(cNps) + ',">=9")', detr = 'COUNTIF(' + C(cNps) + ',"<=6")';
  var roleList = 'FILTER(' + C(cRole) + ',ROW(' + C(cRole) + ')>1,' + C(cRole) + '<>"")';
  var kpi = [
    ['TỔNG PHẢN HỒI', '=MAX(0,COUNTA(' + C(cT) + ')-1)', '="7 ngày qua: "&COUNTIF(' + C(cT) + ',">="&(TODAY()-6))&" phiếu"', CY, '0'],
    ['ĐIỂM NỘI DUNG', '=IFERROR(ROUND(AVERAGE(' + contentRefs + '),2),"–")', '="trên 5  ·  "&COUNT(' + contentRefs + ')&" lượt chấm"', MG, '0.00'],
    ['ĐIỂM HÌNH ẢNH & TRẢI NGHIỆM', '=IFERROR(ROUND(AVERAGE(' + visualRefs + '),2),"–")', '="trên 5  ·  "&COUNT(' + visualRefs + ')&" lượt chấm"', CY, '0.00'],
    ['MUỐN GIỚI THIỆU (TB 0–10)', '=IFERROR(ROUND(AVERAGE(' + C(cNps) + '),1),"–")', '=IF(' + npsN + '=0,"chưa có","Chỉ số NPS: "&ROUND((' + promo + '-' + detr + ')/' + npsN + '*100,0)&"  (−100 đến 100)")', GR, '0.0'],
    ['NHÓM NGƯỜI GÓP Ý', '=IFERROR(COUNTA(UNIQUE(' + roleList + ')),0)', '="nhiều nhất: "&IFERROR(INDEX(SORT(QUERY(' + roleList + ',"select Col1, count(Col1) group by Col1 label count(Col1) \'\'",0),2,FALSE),1,1),"–")', YL, '0'],
    ['CẦN XỬ LÝ', '=IFERROR(ROWS(FILTER(_dash!A:A,_dash!A:A<>"")),0)', '="báo sai, gặp lỗi hoặc chấm 1–2"', RD, '0']
  ];
  kpi.forEach(function (k, i) {
    var r = 4 + Math.floor(i / 3) * 4, c = BLK[i % 3];
    sh.getRange(r, c, 3, 3).setBackground(BG).setBorder(true, true, true, true, false, false, LINE, SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(r, c, 3, 1).setBorder(null, true, null, null, null, null, k[3], SpreadsheetApp.BorderStyle.SOLID_THICK);
    sh.getRange(r, c, 1, 3).merge().setValue('  ' + k[0]).setFontSize(9).setFontWeight('bold').setFontColor(MUT);
    sh.getRange(r + 1, c, 1, 3).merge().setFormula(k[1]).setFontSize(26).setFontWeight('bold').setFontColor(k[3]).setHorizontalAlignment('left').setNumberFormat(k[4]);
    sh.getRange(r + 2, c, 1, 3).merge().setFormula(k[2]).setFontSize(9).setFontColor(MUT);
  });
  [4, 8].forEach(function (r) { sh.setRowHeight(r, 22); sh.setRowHeight(r + 1, 44); sh.setRowHeight(r + 2, 20); sh.setRowHeight(r + 3, 12); });

  // ---- tiện ích
  function section(r, c, w, title, color) {
    sh.getRange(r, c, 1, w).merge().setValue(title).setFontSize(11).setFontWeight('bold').setFontColor(color)
      .setBorder(null, null, true, null, null, null, color, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    sh.setRowHeight(r, 30);
  }
  function headRow(r, c, vals) { sh.getRange(r, c, 1, vals.length).setValues([vals]).setFontWeight('bold').setFontColor(MUT).setFontSize(9); }
  function bar(cell, max, color) { return '=IF(N(' + cell + ')=0,"",SPARKLINE(N(' + cell + '),{"charttype","bar";"max",' + max + ';"color1","' + color + '"}))'; }
  function esc(v) { return String(v).replace(/"/g, '""'); }
  function wild(v) { return '"*' + esc(v).replace(/[*?~]/g, '~$&') + '*"'; }

  // ---- ĐIỂM TỪNG TIÊU CHÍ (B–L)
  var r0 = 13;
  section(r0, 2, 11, 'ĐIỂM TỪNG TIÊU CHÍ (1–5)', MG);
  sh.getRange(r0 + 1, 2, 1, 3).merge().setValue('Tiêu chí');
  sh.getRange(r0 + 1, 6).setValue('Điểm TB'); sh.getRange(r0 + 1, 7).setValue('Lượt');
  sh.getRange(r0 + 1, 8, 1, 5).merge().setValue('Thanh điểm (đầy = 5)');
  sh.getRange(r0 + 1, 2, 1, 11).setFontWeight('bold').setFontColor(MUT).setFontSize(9);
  var crit = content.map(function (c) { return ['Nội dung · ' + short(c[0]), c[1]]; }).concat(visual.map(function (c) { return ['Hình ảnh · ' + short(c[0]), c[1]]; }));
  crit.forEach(function (k, i) {
    var r = r0 + 2 + i;
    sh.getRange(r, 2, 1, 3).merge().setValue(k[0]);
    sh.getRange(r, 6).setFormula('=IFERROR(ROUND(AVERAGE(' + C(k[1]) + '),2),"–")').setNumberFormat('0.00').setFontWeight('bold').setHorizontalAlignment('right');
    sh.getRange(r, 7).setFormula('=COUNT(' + C(k[1]) + ')').setFontColor(MUT).setHorizontalAlignment('right');
    sh.getRange(r, 8, 1, 5).merge().setFormula('=IF(N(F' + r + ')=0,"",SPARKLINE(N(F' + r + '),{"charttype","bar";"max",5;"color1",IF(F' + r + '>=4,"' + GR + '",IF(F' + r + '>=3,"' + YL + '","' + RD + '"))}))');
    sh.setRowHeight(r, 24);
    if (i % 2 === 0) sh.getRange(r, 2, 1, 11).setBackground(BG);
  });
  var critEnd = r0 + 1 + crit.length;
  var scoreRg = sh.getRange(r0 + 2, 6, crit.length, 1);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(4).setFontColor(GR).setRanges([scoreRg]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(3, 3.999).setFontColor(YL).setRanges([scoreRg]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(3).setFontColor(RD).setRanges([scoreRg]).build()
  ]);

  // ---- 3 khối đếm: người góp ý · thiết bị · điểm giới thiệu
  var r1 = critEnd + 3;
  function countBlock(c, title, color, list, ref, isWild) {
    section(r1, c, 3, title, color);
    headRow(r1 + 1, c, ['Lựa chọn', 'Số', '']);
    var a = r1 + 2, b = r1 + 1 + list.length;
    list.forEach(function (v, i) {
      var rr = a + i;
      sh.getRange(rr, c).setValue(v).setWrap(true);
      sh.getRange(rr, c + 1).setFormula('=COUNTIF(' + ref + ',' + (isWild ? wild(v) : '"' + esc(v) + '"') + ')').setFontWeight('bold');
      sh.getRange(rr, c + 2).setFormula(bar(L_(c + 1) + rr, 'MAX(1,' + L_(c + 1) + '$' + a + ':' + L_(c + 1) + '$' + b + ')', color));
      sh.setRowHeight(rr, 24);
    });
    return b;
  }
  var e1 = countBlock(2, 'AI ĐANG GÓP Ý', YL, roles.length ? roles : ['Học sinh', 'Giáo viên', 'Phụ huynh', 'Khác'], C(cRole), false);
  var e2 = countBlock(6, 'THIẾT BỊ ĐÃ DÙNG', CY, devs.length ? devs : ['Máy tính', 'Điện thoại'], C(cDev), true);
  section(r1, 10, 3, 'MUỐN GIỚI THIỆU (0–10)', GR);
  headRow(r1 + 1, 10, ['Điểm', 'Số', '']);
  for (var s = 10; s >= 0; s--) {
    var rr = r1 + 2 + (10 - s), tone = s >= 9 ? GR : s <= 6 ? RD : YL;
    sh.getRange(rr, 10).setValue(s + (s >= 9 ? '  · ủng hộ' : s <= 6 ? '  · chưa muốn' : '  · trung lập')).setFontColor(tone);
    sh.getRange(rr, 11).setFormula('=COUNTIF(' + C(cNps) + ',' + s + ')').setFontWeight('bold');
    sh.getRange(rr, 12).setFormula(bar('K' + rr, 'MAX(1,K$' + (r1 + 2) + ':K$' + (r1 + 12) + ')', tone));
    sh.setRowHeight(rr, 24);
  }
  var e3 = r1 + 12;

  // biểu đồ tròn dưới 2 khối đầu
  var pieRow = Math.max(e1, e2) + 1;
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.PIE).addRange(sh.getRange(r1 + 2, 2, e1 - r1 - 1, 2))
    .setPosition(pieRow, 2, 0, 6).setOption('pieHole', 0.55).setOption('legend', { position: 'right', textStyle: { fontSize: 10 } })
    .setOption('pieSliceText', 'none').setOption('colors', [MG, CY, YL, GR, '#7B6CFF', MUT]).setOption('width', 312).setOption('height', 170).build());
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.PIE).addRange(sh.getRange(r1 + 2, 6, e2 - r1 - 1, 2))
    .setPosition(pieRow, 6, 0, 6).setOption('pieHole', 0.55).setOption('legend', { position: 'right', textStyle: { fontSize: 10 } })
    .setOption('pieSliceText', 'none').setOption('colors', [CY, MG, YL, GR, MUT]).setOption('width', 312).setOption('height', 170).build());

  // ---- PHẦN ĐƯỢC THÍCH NHẤT (B–H) · 14 NGÀY QUA (J–L)
  var r2 = Math.max(pieRow + 8, e3 + 2);
  var favList = favs.length ? favs : ['Thiên hà 3D (trang chủ)', 'Thư viện video'];
  section(r2, 2, 7, 'PHẦN ĐƯỢC THÍCH NHẤT', MG);
  headRow(r2 + 1, 2, ['Phần', 'Lượt', '']);
  var fa = r2 + 2, fb = r2 + 1 + favList.length;
  favList.forEach(function (v, i) {
    var rr = fa + i;
    sh.getRange(rr, 2).setValue(v);
    sh.getRange(rr, 3).setFormula('=COUNTIF(' + C(cFav) + ',' + wild(v) + ')').setFontWeight('bold');
    sh.getRange(rr, 4, 1, 5).merge().setFormula(bar('C' + rr, 'MAX(1,C$' + fa + ':C$' + fb + ')', MG));
    sh.setRowHeight(rr, 22);
    if (i % 2 === 0) sh.getRange(rr, 2, 1, 7).setBackground(BG);
  });
  section(r2, 10, 3, 'PHIẾU 14 NGÀY QUA', CY);
  headRow(r2 + 1, 10, ['Ngày', 'Phiếu', '']);
  for (var d = 0; d < 14; d++) {
    var rd = r2 + 2 + d;
    sh.getRange(rd, 10).setFormula('=TODAY()-' + (13 - d)).setNumberFormat('dd/mm/yyyy').setHorizontalAlignment('left');
    sh.getRange(rd, 11).setFormula('=COUNTIFS(' + C(cT) + ',">="&J' + rd + ',' + C(cT) + ',"<"&(J' + rd + '+1))').setFontWeight('bold');
    sh.getRange(rd, 12).setFormula(bar('K' + rd, 'MAX(1,K$' + (r2 + 2) + ':K$' + (r2 + 15) + ')', CY));
  }
  var e4 = Math.max(fb, r2 + 15);

  // ---- thẻ góp ý (đọc từ tab _dash)
  function cards(r, title, color, startCol, n, emptyMsg) {
    section(r, 2, 11, title, color);
    headRow(r + 1, 2, ['Thời gian · người gửi']);
    sh.getRange(r + 1, 3, 1, 10).merge().setValue('Nội dung').setFontWeight('bold').setFontColor(MUT).setFontSize(9);
    var A = '_dash!' + L_(startCol) + ':' + L_(startCol), B = '_dash!' + L_(startCol + 1) + ':' + L_(startCol + 1), X = '_dash!' + L_(startCol + 2) + ':' + L_(startCol + 2);
    for (var i = 1; i <= n; i++) {
      var rr = r + 1 + i;
      sh.getRange(rr, 2).setFormula('=IFERROR(IF(INDEX(' + A + ',' + i + ')="","",TEXT(INDEX(' + A + ',' + i + '),"dd/mm/yyyy hh:mm")&CHAR(10)&INDEX(' + B + ',' + i + ')),"")')
        .setWrap(true).setVerticalAlignment('top').setFontColor(MUT).setFontSize(9);
      sh.getRange(rr, 3, 1, 10).merge().setFormula(i === 1 ? '=IFERROR(IF(INDEX(' + X + ',1)="","' + emptyMsg + '",INDEX(' + X + ',1)),"' + emptyMsg + '")' : '=IFERROR(INDEX(' + X + ',' + i + '),"")')
        .setWrap(true).setVerticalAlignment('top');
      sh.setRowHeight(rr, 46);
      sh.getRange(rr, 2, 1, 11).setBorder(null, null, true, null, null, null, LINE, SpreadsheetApp.BorderStyle.SOLID);
    }
    return r + 1 + n;
  }
  var e5 = cards(e4 + 3, 'CẦN XỬ LÝ · báo sai nội dung, gặp lỗi hoặc chấm 1–2 (mới nhất ở trên)', RD, 1, 8, 'Chưa có việc cần xử lý 👍');
  cards(e5 + 3, 'GÓP Ý BẰNG CHỮ · nên thêm, hình ảnh, lời nhắn (mới nhất ở trên)', INK, 5, 15, 'Chưa có góp ý bằng chữ');

  resp.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
  SpreadsheetApp.flush();
  Logger.log('DASHBOARD=' + ss.getUrl() + '#gid=' + sh.getSheetId());
}

function L_(c) { var s = ''; while (c > 0) { var m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
