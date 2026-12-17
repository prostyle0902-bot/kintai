/**
 * 出勤簿の土日を社員の勤怠と同じ配色にする（実行するとすぐ書き込みます）
 *
 * 社員の勤怠（kintai_YYYYMM）に合わせた配色
 *   平日  … 文字は黒、背景はそのまま
 *   土曜  … 行（B〜I列）の背景 #d6e4f0、曜の文字 #1f4e79
 *   日曜  … 行（B〜I列）の背景 #fce4d6、曜の文字 #c00000
 *
 * 背景は条件付き書式（曜の列を見る）で付ける。直接塗らないのは、
 * 日付を入れ直したときに色がずれないようにするため。
 * 2026/12/16〜2027/1/15 のブックがまさにその状態で、12/16(水)が青、
 * 12/17(木)が赤、肝心の土日が黒になっていた。
 *
 * 2026/12/16〜2027/9/15 の9本はすべて Sheets API で適用済み。
 * このスクリプトは同じ内容を何度流しても結果が変わらないので、
 * 日付を入れ直したあとの手当てや、新しい期のブックへの適用に使える。
 * WC_BOOKS を対象のブックに差し替えてから実行すること。
 *
 * 使い方
 *   Apps Script に貼って applyWeekendColors() を実行するだけ。
 *   確認用の空実行はありません。実行するとその場で書き換えます。
 *   結果は「実行ログ」（表示 → ログ）に出ます。
 *   途中で6分制限に当たったら、もう一度実行すれば続きから再開します。
 */

const WC_BOOKS = [
  '19IalEf2e3nv3aUak30IaLBY8VgnySob9qm2BiflMjcs', // 2026/12/16-2027/1/15
  '1awRXj9U0C18D_gT0tM5u14AENE-zak4d6pafseX5gAM', // 2027/1/16-2/15
  '1rju65K08_cefudwVkKcfw4gJh4uPAWc8kDgpqmeFYC4', // 2027/2/16-3/15
  '18bugMUJZtAQucKRLLA8CAawEiw7IrndNGHhDBIfOpbs', // 2027/3/16-4/15
  '1QUPZqD496tJqtLUh04su1FmmzD4Q8GmcN0yTS9YhsD0', // 2027/4/16-5/15
  '1S5Oq5bHtxBM2JaQApzfkOk2BPu9_GN04MjVCGM5XDn8', // 2027/5/16-6/15
  '1K2q7smAXcqW0VF12FbSmo4vWSjOEwewYgAKfzX6dzWU', // 2027/6/16-7/15
  '1MrtFtRVKxG97mIHiRkX27fkVXxrQNYy9Y5-Q__oZE8Y', // 2027/7/16-8/15
  '1TrgIpopQedhDhzCyx4I0-uqg38ravAP0lw1HnBd3Y6o', // 2027/8/16-9/15
];

const WC_SAT_BG = '#d6e4f0';   // 土曜の行の背景
const WC_SAT_FG = '#1f4e79';   // 土曜の「曜」の文字
const WC_SUN_BG = '#fce4d6';   // 日曜の行の背景
const WC_SUN_FG = '#c00000';   // 日曜の「曜」の文字
const WC_LIMIT_MS = 240000;    // ここを超えたら中断して次回に回す


function applyWeekendColors() {
  const log = [];
  const props = PropertiesService.getScriptProperties();
  const KEY = 'wc:progress';
  let from = Number(props.getProperty(KEY) || 0);
  if (from >= WC_BOOKS.length) from = 0;
  if (from > 0) log.push('前回の続き（' + (from + 1) + '本目）から再開します');

  const t0 = Date.now();
  let i = from, totalTabs = 0;

  for (; i < WC_BOOKS.length; i++) {
    if (i > from && Date.now() - t0 > WC_LIMIT_MS) break;

    let ss;
    try {
      ss = SpreadsheetApp.openById(WC_BOOKS[i]);
    } catch (e) {
      log.push('[' + (i + 1) + '/' + WC_BOOKS.length + '] !! 開けません: ' + e.message);
      continue;
    }

    let done = 0, skipped = 0, note = '';
    ss.getSheets().forEach(function (sh) {
      const rows = wcDataRows(sh);
      if (!rows) { skipped += 1; return; }
      wcApply(sh, rows.start, rows.end);
      if (!note) note = 'R' + rows.start + '〜R' + rows.end;
      done += 1;
    });

    log.push('[' + (i + 1) + '/' + WC_BOOKS.length + '] ' + ss.getName()
      + ' … 出勤簿 ' + done + 'タブに適用（日次 ' + note + '、対象外 ' + skipped + '）');
    totalTabs += done;
    SpreadsheetApp.flush();
  }

  log.push('');
  if (i < WC_BOOKS.length) {
    props.setProperty(KEY, String(i));
    log.push('*** 時間切れのため ' + i + '本目までで中断しました。');
    log.push('    もう一度 applyWeekendColors() を実行すると ' + (i + 1) + '本目から続きます。***');
  } else {
    props.deleteProperty(KEY);
    log.push('*** 全' + WC_BOOKS.length + '本 完了。のべ ' + totalTabs + 'タブ ***');
  }
  Logger.log(log.join('\n'));
}


/** 進捗の記録を消して、次の実行を1本目からにする */
function wcResetProgress() {
  PropertiesService.getScriptProperties().deleteProperty('wc:progress');
  Logger.log('進捗の記録を消しました。次の実行は1本目から始まります。');
}


/* ------------------------------------------------------------------ */

/**
 * 出勤簿タブの日次データの行範囲を返す。出勤簿でなければ null。
 * B列の「日付」の次の行から「合計」の前の行まで。
 */
function wcDataRows(sh) {
  const last = sh.getLastRow();
  if (last < 10) return null;
  const b = sh.getRange(1, 2, Math.min(last, 60), 1).getValues();
  if (String(b[0][0]).indexOf('出勤簿') < 0) return null;

  let header = 0, total = 0;
  for (let i = 0; i < b.length; i++) {
    const v = String(b[i][0]).trim();
    if (!header && v === '日付') header = i + 1;
    if (header && !total && v === '合計') total = i + 1;
  }
  if (!header || !total || total <= header + 1) return null;
  return { start: header + 1, end: total - 1 };
}

/** 平日を黒にし、土日の条件付き書式を入れ直す */
function wcApply(sh, start, end) {
  const n = end - start + 1;

  // 1) 散らばっていた青・赤をいったん全部黒に戻す（背景には触らない）
  sh.getRange(start, 2, n, 8).setFontColor('#000000');

  // 2) 条件付き書式を入れ直す。曜の列(C)を先に置くと、土日の行でも
  //    曜だけが濃い色のまま残る（社員の勤怠と同じ見え方）
  const wd = sh.getRange(start, 3, n, 1);     // C列（曜）
  const row = sh.getRange(start, 2, n, 8);    // B〜I列
  const f = function (day) { return '=$C' + start + '="' + day + '"'; };

  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(f('土')).setBackground(WC_SAT_BG).setFontColor(WC_SAT_FG)
      .setRanges([wd]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(f('日')).setBackground(WC_SUN_BG).setFontColor(WC_SUN_FG)
      .setRanges([wd]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(f('土')).setBackground(WC_SAT_BG)
      .setRanges([row]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(f('日')).setBackground(WC_SUN_BG)
      .setRanges([row]).build(),
  ]);
}
