/**
 * 生成側の修正：出勤簿タブの日付を書き込む処理
 *
 *   貼り先 : Apps Script プロジェクト「出勤簿管理」の コード.gs
 *   置換対象: 既存の updateStaffSheet()（234〜266行目あたり）を丸ごと差し替え
 *
 * 直した不具合は2つ。
 *
 *  1. 日付の年ずれ
 *     元のコード 262行目は
 *         sheet.getRange(rowNum, 2).setValue(mo + '/' + da);
 *     と「1/16」という文字列を書いていた。スプレッドシートは文字列の日付を
 *     「実行した時点の年」で解釈するので、2026年中に2027年分のブックを作ると
 *     B列が全部2026年になる。曜（C列）は d.getDay() から出しているため正しく、
 *     「曜だけ合っていて年がずれる」という症状になっていた。
 *     → 文字列ではなく日付そのものを setValue する。
 *
 *  2. 期間外のゴミ行が残る
 *     元のコード 256行目は
 *         for (var i = 0; i < dayRows.length && i < dates.length; i++)
 *     で、テンプレートの31行に対して28日・30日の月だと余った行に手を付けない。
 *     そこにテンプレートの「4/15 水」が残り続ける。
 *     → 日付行のブロックを「最初の日付行〜合計行の1つ上」で取り、
 *       期間を超えた行は B〜F をクリアする。
 *
 * ついでの保険:
 *   - 日付行の判定を、文字列 "3/16" でも日付そのものでも拾えるようにした。
 *     一度このコードで作ったブックをテンプレートにしても壊れない。
 *   - 日数より行数が少ないときは書かずに例外を投げる。
 *     テンプレートの行数を減らしてしまったときに、黙って日数が欠けるのを防ぐ。
 *   - セル単位の setValue をやめて一括書き込みにした（1タブ155回 → 3回）。
 *
 * 残っている別件:
 *   - PERIODS（コード.gs 118〜135行目）は 2027/8/16 期で終わっている。
 *     23期を作るには追記が必要。
 *   - 給与一覧の行の並び・グループ名・明細の背景色は、このコードではなく
 *     テンプレート（SOURCE_SS_ID = 1z4LBS4ecpBw6586g4O2xLPBZ8L0oWkDTw9g7SUGI-ik）
 *     側の問題。テンプレートを直せば以降のブックは全部直る。
 */

var WEEK_ = ['日','月','火','水','木','金','土'];

/** B列の値が「日付行」のものか（文字列 "3/16" でも、日付そのものでも拾う） */
function isDayRowValue_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return true;
  return /^\d{1,2}\/\d{1,2}$/.test(String(v).trim());
}

function updateStaffSheet(sheet, period, startDate, endDate) {
  var data = sheet.getDataRange().getValues();
  var firstDayRow = 0;
  var lastDayRow = 0;
  var totalRow = 0;

  for (var r = 0; r < data.length; r++) {
    var row = data[r];
    for (var c = 0; c < row.length; c++) {
      var val = String(row[c]);
      if (val.indexOf('2026/3/16') >= 0 || val.indexOf('3/16〜4/15') >= 0 ||
          val.indexOf('2026年3月16日') >= 0) {
        var newVal = val
          .replace(/2026\/3\/16〜2026\/4\/15/g, period.start + '〜' + period.end)
          .replace(/2026年3月16日〜2026年4月15日/g, formatLong(period))
          .replace(/3\/16〜4\/15/g, formatPeriodShort(period));
        sheet.getRange(r + 1, c + 1).setValue(newVal);
      }
    }
    if (isDayRowValue_(row[1])) {
      if (!firstDayRow) firstDayRow = r + 1;
      lastDayRow = r + 1;
    }
    if (!totalRow && firstDayRow && String(row[1]).trim() === '合計') totalRow = r + 1;
  }

  if (!firstDayRow) return;

  // 日付行のブロックは「最初の日付行 〜 合計行の1つ上」。
  // 前回の期間が短くて空いている行も、ここに含めて必ず埋め直す。
  var bottom = totalRow ? totalRow - 1 : lastDayRow;
  if (bottom < lastDayRow) bottom = lastDayRow;
  var rows = bottom - firstDayRow + 1;

  var dates = generateDates(startDate, endDate);
  if (dates.length > rows) {
    throw new Error(sheet.getName() + ': 日付行が ' + rows + '行しかありませんが、' +
                    period.label + ' は ' + dates.length + '日あります。' +
                    'テンプレートの行数を確認してください。');
  }

  var bc = [];
  var def = [];
  for (var i = 0; i < rows; i++) {
    if (i < dates.length) {
      var d = dates[i];
      // 文字列ではなく日付そのものを入れる（文字列だと実行した年で解釈されてしまう）
      bc.push([new Date(d.getFullYear(), d.getMonth(), d.getDate()), WEEK_[d.getDay()]]);
      def.push(['', '', 0]);
    } else {
      bc.push(['', '']);      // 期間外（28日・30日の月の余り行）
      def.push(['', '', '']);
    }
  }

  sheet.getRange(firstDayRow, 2, rows, 1).setNumberFormat('m/d');
  sheet.getRange(firstDayRow, 2, rows, 2).setValues(bc);
  sheet.getRange(firstDayRow, 4, rows, 3).setValues(def);

  Logger.log('  ' + sheet.getName() + ': R' + firstDayRow + '〜R' + bottom +
             ' に ' + dates.length + '日分' +
             (rows > dates.length ? '（残り ' + (rows - dates.length) + '行はクリア）' : ''));
}
