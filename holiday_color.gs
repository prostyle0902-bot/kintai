/**
 * 出勤簿の祝日を赤字にする（単独で動きます・実行するとすぐ書き込みます）
 *
 * 対象：22期_PA勤怠フォルダの給与一覧スプレッドシート12本
 *
 * やること
 *   日本の祝日カレンダーを見て、その期に含まれる祝日の行（B〜I列）を
 *   赤字（#c00000）にする条件付き書式を、各出勤簿タブの先頭に入れる。
 *
 * なぜ条件付き書式なのか
 *   セルに直接色を塗ると、あとで日付を入れ直したときに色だけが前の並びで
 *   残ってしまう（実際に12月期でそれが起きていた）。条件付き書式なら
 *   日付が変わっても色が自動で追従する。
 *
 * なぜ年を見ずに月日だけで判定するのか
 *   2027年のブックは B列の日付の年が1年前（2026年）のまま。曜と集計期間は
 *   2027年で正しい。年を見ると当たらないので月日だけで判定する。
 *   日付の年を直したあとも同じように効く。
 *
 * なぜ土日を除外するのか
 *   スプレッドシートの条件付き書式は「最初に一致したルールだけ」が効く。
 *   祝日ルールを先頭に置くと、日曜に当たった祝日（2027/3/21 春分の日）で
 *   日曜の背景色が消えてしまう。土日は元から赤・青なので祝日ルールの対象外に
 *   して、土日の見た目をそのまま残す。
 *
 * 使い方
 *   Apps Script に貼って colorHolidays() を実行するだけ。
 *   初回はGoogleカレンダーへのアクセス許可を聞かれる。
 *   6分制限に当たっても、もう一度実行すれば続きから進む。
 *
 * 何度実行しても結果は同じ（前に入れた祝日ルールは置き換える）。
 */

var HOL = {
  // 22期_PA勤怠フォルダ（1JQPlAe-jOMhCxg2jIbajcIyG0w7zXa6F）の給与一覧12本
  SPREADSHEET_IDS: [
    '1Dxr27E2tGwiPKESxWWB8HCGDaX0i2jwtSqfL5Lyc9tw', // 2026_9_16 - 2026_10_15
    '1SSRb1I2RD6cOkRmBqW0tcZBVIntf_4RHDzDpzqXHi4w', // 2026_10_16 - 2026_11_15
    '1ARP6ApVaj7VzSKBuz0P5TcdnbH8BQJ5J5IzB_AQgmBw', // 2026_11_16 - 2026_12_15
    '19IalEf2e3nv3aUak30IaLBY8VgnySob9qm2BiflMjcs', // 2026_12_16 - 2027_1_15
    '1awRXj9U0C18D_gT0tM5u14AENE-zak4d6pafseX5gAM', // 2027_1_16  - 2027_2_15
    '1rju65K08_cefudwVkKcfw4gJh4uPAWc8kDgpqmeFYC4', // 2027_2_16  - 2027_3_15
    '18bugMUJZtAQucKRLLA8CAawEiw7IrndNGHhDBIfOpbs', // 2027_3_16  - 2027_4_15
    '1QUPZqD496tJqtLUh04su1FmmzD4Q8GmcN0yTS9YhsD0', // 2027_4_16  - 2027_5_15
    '1S5Oq5bHtxBM2JaQApzfkOk2BPu9_GN04MjVCGM5XDn8', // 2027_5_16  - 2027_6_15
    '1K2q7smAXcqW0VF12FbSmo4vWSjOEwewYgAKfzX6dzWU', // 2027_6_16  - 2027_7_15
    '1MrtFtRVKxG97mIHiRkX27fkVXxrQNYy9Y5-Q__oZE8Y', // 2027_7_16  - 2027_8_15
    '1TrgIpopQedhDhzCyx4I0-uqg38ravAP0lw1HnBd3Y6o', // 2027_8_16  - 2027_9_15
  ],

  COLOR: '#c00000',     // 社員の勤怠の日曜と同じ赤
  FIRST_ROW: 6,         // 日次データの先頭行
  COL_START: 2,         // B列
  COL_COUNT: 8,         // B〜I列
  PERIOD_ROW: 4,        // 集計期間が書いてある行
  LIMIT_MS: 240000,     // 4分で区切って次回に回す（GASの上限は6分）

  // 出勤簿ではないタブ
  SKIP_TABS: ['SS_ID管理', '_時刻リスト', 'Sheet1', 'Sheet2', 'Sheet3'],

  // Googleカレンダーが読めなかったときに使う（2026/9〜2027/9 の祝日・API確認済み）
  FALLBACK: [
    '2026-09-21', '2026-09-22', '2026-09-23', '2026-10-12', '2026-11-03',
    '2026-11-23', '2027-01-01', '2027-01-11', '2027-02-11', '2027-02-23',
    '2027-03-21', '2027-03-22', '2027-04-29', '2027-05-03', '2027-05-04',
    '2027-05-05', '2027-07-19', '2027-08-11', '2027-09-20', '2027-09-23',
  ],
};


/** これを実行する */
function colorHolidays() {
  const log = [];
  const t0 = Date.now();
  const props = PropertiesService.getScriptProperties();
  const KEY = 'colorHolidays.done';
  const done = Number(props.getProperty(KEY) || 0);

  const holidays = holLoadHolidays(log);
  if (!holidays.length) {
    Logger.log('祝日が1日も取れませんでした。中止します。');
    return;
  }

  let i = done;
  for (; i < HOL.SPREADSHEET_IDS.length; i++) {
    if (Date.now() - t0 > HOL.LIMIT_MS) break;

    let ss;
    try {
      ss = SpreadsheetApp.openById(HOL.SPREADSHEET_IDS[i]);
    } catch (e) {
      log.push('[' + (i + 1) + '/12] 開けません : ' + e.message);
      continue;
    }

    try {
      log.push('[' + (i + 1) + '/12] ' + ss.getName() + ' … ' + holOneBook(ss, holidays));
    } catch (e) {
      log.push('[' + (i + 1) + '/12] ' + ss.getName() + ' … !! 中断: ' + e.message);
    }
    SpreadsheetApp.flush();
    props.setProperty(KEY, String(i + 1));
  }

  log.push('');
  if (i < HOL.SPREADSHEET_IDS.length) {
    log.push('*** 時間切れのため ' + i + '本目までで中断しました。');
    log.push('    もう一度 colorHolidays() を実行すると ' + (i + 1) + '本目から続きます。***');
  } else {
    props.deleteProperty(KEY);
    log.push('*** 12本すべて完了しました。***');
  }
  Logger.log(log.join('\n'));
}


/** 進捗を消して最初からやり直す */
function resetHolidayProgress() {
  PropertiesService.getScriptProperties().deleteProperty('colorHolidays.done');
  Logger.log('進捗の記録を消しました。次の実行は1本目から始まります。');
}


/* ------------------------------------------------------------------ */

/** 1ブック分。戻り値はログ用の1行 */
function holOneBook(ss, holidays) {
  const sheets = ss.getSheets().filter(function (sh) {
    const name = sh.getName();
    if (HOL.SKIP_TABS.indexOf(name) >= 0) return false;
    if (name.indexOf('給与一覧') === 0) return false;
    return true;
  });
  if (!sheets.length) return 'タブなし';

  // 集計期間は全タブ共通なので、先頭タブから一度だけ読む
  const period = holReadPeriod(sheets[0]);
  if (!period) return '!! 集計期間が読めません（' + sheets[0].getName() + '）';

  const hit = holidays.filter(function (h) {
    return h.date >= period.start && h.date <= period.end;
  });

  const formula = holFormula(hit);
  const lastRow = HOL.FIRST_ROW + period.days - 1;

  let touched = 0;
  sheets.forEach(function (sh) {
    const keep = sh.getConditionalFormatRules().filter(function (r) {
      return !holIsHolidayRule(r);
    });
    if (formula) {
      const rule = SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied(formula)
        .setFontColor(HOL.COLOR)
        .setRanges([sh.getRange(
          HOL.FIRST_ROW, HOL.COL_START, period.days, HOL.COL_COUNT)])
        .build();
      keep.unshift(rule);          // 先頭に置く（土日ルールより前）
    }
    sh.setConditionalFormatRules(keep);
    touched += 1;
  });

  const label = hit.length
    ? hit.map(function (h) { return h.label; }).join('、')
    : '祝日なし';
  return touched + 'タブ / ' + label
    + '（B' + HOL.FIRST_ROW + ':I' + lastRow + '）';
}


/**
 * 祝日ルールの判定式を組み立てる。年は見ない（日付の年が1年ずれているため）。
 * 土日は元から赤・青なので除外する（条件付き書式は最初に一致したルールだけが効くので、
 * 除外しないと日曜に当たった祝日で日曜の背景色が消える）。
 */
function holFormula(hit) {
  if (!hit.length) return '';

  // 月ごとにまとめる
  const byMonth = {};
  hit.forEach(function (h) {
    const m = h.date.getMonth() + 1;
    if (!byMonth[m]) byMonth[m] = [];
    byMonth[m].push(h.date.getDate());
  });

  const terms = Object.keys(byMonth).map(function (m) {
    const days = byMonth[m];
    const dayTest = days.length === 1
      ? 'DAY($B6)=' + days[0]
      : 'OR(' + days.map(function (d) { return 'DAY($B6)=' + d; }).join(',') + ')';
    return 'AND(MONTH($B6)=' + m + ',' + dayTest + ')';
  });

  const dateTest = terms.length === 1 ? terms[0] : 'OR(' + terms.join(',') + ')';
  return '=AND(' + dateTest + ',$C6<>"土",$C6<>"日")';
}


/** このスクリプトが前に入れた祝日ルールかどうか */
function holIsHolidayRule(rule) {
  const cond = rule.getBooleanCondition();
  if (!cond) return false;
  if (cond.getCriteriaType() !== SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA) return false;
  const v = cond.getCriteriaValues();
  return !!(v && v.length && String(v[0]).indexOf('MONTH($B6)') >= 0);
}


/** 4行目の「集計期間：2027年3月16日〜2027年4月15日」から期間を読む */
function holReadPeriod(sh) {
  const row = sh.getRange(HOL.PERIOD_ROW, 1, 1, 12).getDisplayValues()[0].join(' ');
  const m = row.match(
    /(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日[^\d]{1,4}(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日/);
  if (!m) return null;

  const start = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  const end = new Date(Number(m[4]), Number(m[5]) - 1, Number(m[6]));
  const days = Math.round((end - start) / 86400000) + 1;
  if (days < 25 || days > 32) return null;     // 読み違えていたら使わない
  return { start: start, end: end, days: days };
}


/**
 * 日本の祝日カレンダーから祝日を取る。
 * このカレンダーには七五三・クリスマス・節分・母の日・銀行休業日なども
 * 混ざっているので、説明の1行目が「祝日」のものだけを拾う。
 */
function holLoadHolidays(log) {
  const from = new Date(2026, 8, 1);    // 2026-09-01
  const to = new Date(2027, 11, 31);    // 2027-12-31
  const out = [];

  try {
    const cal = CalendarApp.getCalendarById(
      'ja.japanese#holiday@group.v.calendar.google.com');
    if (cal) {
      cal.getEvents(from, to).forEach(function (ev) {
        const desc = String(ev.getDescription() || '').split('\n')[0].trim();
        if (desc !== '祝日') return;
        const d = ev.getAllDayStartDate();
        out.push({ date: new Date(d.getFullYear(), d.getMonth(), d.getDate()),
                   label: holFmt(d) + ' ' + ev.getTitle() });
      });
    }
  } catch (e) {
    log.push('カレンダーが読めません（' + e.message + '）。内蔵のリストを使います。');
  }

  if (!out.length) {
    log.push('カレンダーから祝日が取れませんでした。内蔵のリストを使います。');
    HOL.FALLBACK.forEach(function (s) {
      const p = s.split('-');
      const d = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
      out.push({ date: d, label: holFmt(d) });
    });
  }

  out.sort(function (a, b) { return a.date - b.date; });
  log.push('祝日 ' + out.length + '日を読み込みました。');
  log.push('');
  return out;
}


function holFmt(d) {
  return (d.getMonth() + 1) + '/' + d.getDate();
}
