/**
 * 出勤簿タブの日付列（B列）を集計期間に合わせ直し、期間外の残り行を消す
 *
 * 背景
 *   2027年の期のブックは、B列の日付だけが1年ちょうど（365日）前のまま
 *   だった。曜（C列）と集計期間（B4）は2027年で正しかったので、
 *   表示（m/d 書式）では気づけず、年で判定する集計だけが狂う状態。
 *     2027/2/16期 小林メグ B6 = 46069（2026/2/16）… 正しくは 46434（2027/2/16）
 *     C6 = 火 … 2027/2/16 は火曜なので曜は正しい（2026/2/16 は月曜）
 *   あわせて、31日に満たない期では前の期の日付が文字列のまま残っていた。
 *     2027/2/16期（28日）… R34〜R36 に「4/13」「4/14」「4/15」
 *     2027/4/16期・6/16期（30日）… R36 に「4/15」
 *
 * 2026/12/17 に22期12本へ Sheets API で適用済み。
 *   ズレていたのは2027年の8本（1/16期〜8/16期）。各51タブ。
 *   2026年の4本（9/16・10/16・11/16・12/16期）は元から正しく無改変。
 *   期間内の曜が2027年のカレンダーと全日一致することを確認したうえで、
 *   集計期間から日付を組み直した。D〜I列（打刻・数式）には触れていない。
 *
 * 何度流しても結果は変わらない。23期以降の点検にそのまま使える。
 *
 * sheet_cleanup.gs の fixDateColumn() / cleanupExtraRows() を1本にまとめ直したもの。
 * 以後はこちらを使う（あちらは attendance_lib.gs に依存していて単独では動かない）。
 *
 * 使い方
 *   Apps Script に貼って fixDates() を実行するだけ。
 *   確認用の空実行はない。実行＝即書き込み。
 */

var DTF = {
  SPREADSHEET_IDS: [
    '1Dxr27E2tGwiPKESxWWB8HCGDaX0i2jwtSqfL5Lyc9tw', // 2026/9/16-10/15
    '1SSRb1I2RD6cOkRmBqW0tcZBVIntf_4RHDzDpzqXHi4w', // 2026/10/16-11/15
    '1ARP6ApVaj7VzSKBuz0P5TcdnbH8BQJ5J5IzB_AQgmBw', // 2026/11/16-12/15
    '19IalEf2e3nv3aUak30IaLBY8VgnySob9qm2BiflMjcs', // 2026/12/16-2027/1/15
    '1awRXj9U0C18D_gT0tM5u14AENE-zak4d6pafseX5gAM', // 2027/1/16-2/15
    '1rju65K08_cefudwVkKcfw4gJh4uPAWc8kDgpqmeFYC4', // 2027/2/16-3/15
    '18bugMUJZtAQucKRLLA8CAawEiw7IrndNGHhDBIfOpbs', // 2027/3/16-4/15
    '1QUPZqD496tJqtLUh04su1FmmzD4Q8GmcN0yTS9YhsD0', // 2027/4/16-5/15
    '1S5Oq5bHtxBM2JaQApzfkOk2BPu9_GN04MjVCGM5XDn8', // 2027/5/16-6/15
    '1K2q7smAXcqW0VF12FbSmo4vWSjOEwewYgAKfzX6dzWU', // 2027/6/16-7/15
    '1MrtFtRVKxG97mIHiRkX27fkVXxrQNYy9Y5-Q__oZE8Y', // 2027/7/16-8/15
    '1TrgIpopQedhDhzCyx4I0-uqg38ravAP0lw1HnBd3Y6o', // 2027/8/16-9/15
  ],
  SKIP_TABS: ['SS_ID管理', '_時刻リスト', '給与一覧', 'Sheet1', 'Sheet2', 'Sheet3', 'Sheet4',
              'シート1', 'シート2', 'シート3', 'シート4'],
  PERIOD_ROW: 4,     // B4 集計期間
  FIRST_ROW: 6,      // 日次データの先頭
  LAST_ROW: 36,      // 日次データの最終行（31日分）
  WEEK: '月火水木金土日',
  LIMIT_MS: 240000,
};


function fixDates() {
  const started = Date.now();
  const store = PropertiesService.getScriptProperties();
  const from = Number(store.getProperty('fixDates.done') || 0);
  const log = [];
  let i = from;

  for (; i < DTF.SPREADSHEET_IDS.length; i++) {
    if (Date.now() - started > DTF.LIMIT_MS) break;

    let ss;
    try {
      ss = SpreadsheetApp.openById(DTF.SPREADSHEET_IDS[i]);
    } catch (e) {
      log.push('[' + (i + 1) + '/' + DTF.SPREADSHEET_IDS.length + '] 開けません: ' + e.message);
      continue;
    }
    log.push('');
    log.push('[' + (i + 1) + '/' + DTF.SPREADSHEET_IDS.length + '] ' + ss.getName());
    dtfFixBook(ss, log);
    SpreadsheetApp.flush();
  }

  if (i < DTF.SPREADSHEET_IDS.length) {
    store.setProperty('fixDates.done', String(i));
    log.push('');
    log.push('*** 時間切れのため ' + i + '本目までで中断しました。');
    log.push('    もう一度 fixDates() を実行すると ' + (i + 1) + '本目から続きます。***');
  } else {
    store.deleteProperty('fixDates.done');
    log.push('');
    log.push('*** 全' + DTF.SPREADSHEET_IDS.length + '本の処理を終えました。***');
  }
  Logger.log(log.join('\n'));
}

/** 進捗の記録を消す。最初からやり直したいとき用 */
function resetDateProgress() {
  PropertiesService.getScriptProperties().deleteProperty('fixDates.done');
  Logger.log('進捗の記録を消しました。次の実行は1本目から始まります。');
}


/* ------------------------------------------------------------------ */

function dtfFixBook(ss, log) {
  let fixed = 0, cleared = 0, ok = 0, skipped = 0;

  ss.getSheets().forEach(function (sh) {
    const name = sh.getName();
    if (DTF.SKIP_TABS.indexOf(name) >= 0) return;
    if (name.indexOf('出勤簿') === 0) return;      // 念のため

    const period = dtfPeriod(sh);
    if (!period) { skipped += 1; return; }

    const rows = DTF.LAST_ROW - DTF.FIRST_ROW + 1;  // 31
    const range = sh.getRange(DTF.FIRST_ROW, 2, rows, 2);   // B..C
    const cur = range.getValues();

    // 期待する値を組み立てる。期間内は日付と曜、期間外は空。
    const want = [];
    for (let k = 0; k < rows; k++) {
      if (k < period.days) {
        const d = new Date(period.start.getTime());
        d.setDate(d.getDate() + k);
        want.push([d, DTF.WEEK[(d.getDay() + 6) % 7]]);
      } else {
        want.push(['', '']);
      }
    }

    // 期間内の曜が食い違うタブは触らない。生成がおかしい可能性があるため。
    let conflict = '';
    for (let k = 0; k < period.days; k++) {
      const got = String(cur[k][1] === null ? '' : cur[k][1]).trim();
      if (got && got !== want[k][1]) {
        conflict = 'R' + (DTF.FIRST_ROW + k) + ' 曜が「' + got + '」（期待 ' + want[k][1] + '）';
        break;
      }
    }
    if (conflict) {
      log.push('  !! ' + name + ' … ' + conflict + '。このタブは触りません');
      skipped += 1;
      return;
    }

    // 変更が要るかどうか
    let dateNG = 0, tailNG = 0, first = '';
    for (let k = 0; k < rows; k++) {
      const got = cur[k][0];
      if (k < period.days) {
        if (dtfKey(got) === dtfKey(want[k][0])) continue;
        dateNG += 1;
        if (!first) first = 'R' + (DTF.FIRST_ROW + k) + ' ' + dtfShow(got) + ' → ' + dtfShow(want[k][0]);
      } else {
        if (got === '' || got === null) continue;
        tailNG += 1;
      }
    }
    if (!dateNG && !tailNG) { ok += 1; return; }

    range.setValues(want);
    if (dateNG) { fixed += 1; log.push('  · ' + name + ' 日付 ' + dateNG + '件  ' + first); }
    if (tailNG) { cleared += 1; log.push('  · ' + name + ' 期間外 ' + tailNG + '行を消去（R'
      + (DTF.FIRST_ROW + period.days) + '〜R' + DTF.LAST_ROW + '）'); }
  });

  log.push('  日付を直したタブ ' + fixed + ' / 期間外を消したタブ ' + cleared
    + ' / 元から正しいタブ ' + ok + ' / 対象外 ' + skipped);
}

/** B4 の「集計期間：2027年2月16日〜2027年3月15日」を読む */
function dtfPeriod(sh) {
  const text = String(sh.getRange(DTF.PERIOD_ROW, 2).getValue() || '');
  const m = text.match(/(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日[^\d]{1,4}(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日/);
  if (!m) return null;
  const start = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  const end   = new Date(Number(m[4]), Number(m[5]) - 1, Number(m[6]));
  const days = Math.round((end - start) / 86400000) + 1;
  if (days < 25 || days > 31) return null;     // 想定外の期間は触らない
  return { start: start, end: end, days: days };
}

function dtfKey(v) {
  if (!(v instanceof Date) || isNaN(v.getTime())) return '';
  return v.getFullYear() + '-' + (v.getMonth() + 1) + '-' + v.getDate();
}

function dtfShow(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return dtfKey(v);
  return v === '' || v === null ? '(空)' : '「' + v + '」';
}
