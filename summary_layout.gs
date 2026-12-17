/**
 * 給与一覧タブの「衣幡千明」の行をトータルステイ群へ移し、参照と合計を整える
 *
 * 背景
 *   生成側は衣幡千明（トータルステイ分）の行を、すぐ上の
 *   「衣幡千明（海事・横河）」の行をコピーして作っている。そのため
 *     ・行が「▶ 海事・横河」群の中に置かれる
 *     ・F列が海事・横河側と同じ行番号を指す（通勤手当や深夜割増を拾う）
 *     ・店舗別合計 SUM(F35:F40) の外側に落ちて、総合計にも入らない
 *   という3点が同時に起きる。本スクリプトはその3点をまとめて直す。
 *
 * 正しい姿（9/16期がこの形）
 *   R34 ▶ トータルステイ
 *   R35  24 衣幡千明            ← 群の先頭
 *   R36  25 河野千恵子 … R41 30 岡田 梨沙
 *   R42 ▶ 市川東病院  R43〜R45
 *   R46 ▶ 海事・横河
 *   R47  34 衣幡千明（海事・横河）
 *   店舗別合計 トータルステイ = SUM(F35:F41)
 *
 * 2026/12/17 に22期12本へ Sheets API で適用済み（9/16期は元から正しいので無改変）。
 * 何度流しても結果は変わらない。23期以降の点検にそのまま使える。
 *
 * 使い方
 *   Apps Script に貼って fixSummaryLayout() を実行するだけ。
 *   確認用の空実行はない。実行＝即書き込み。
 */

var LAY = {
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
  SUMMARY_TAB: '給与一覧',
  STAFF: '衣幡千明',            // 動かす行の氏名（B列）
  GROUP: '▶ トータルステイ',     // 移動先の群見出し（A列）
  SUBTOTAL_LABEL: 'トータルステイ', // 店舗別合計の行（A列）
  LIMIT_MS: 240000,
};


function fixSummaryLayout() {
  const started = Date.now();
  const store = PropertiesService.getScriptProperties();
  const from = Number(store.getProperty('fixSummaryLayout.done') || 0);
  const log = [];
  let i = from;

  for (; i < LAY.SPREADSHEET_IDS.length; i++) {
    if (Date.now() - started > LAY.LIMIT_MS) break;

    let ss;
    try {
      ss = SpreadsheetApp.openById(LAY.SPREADSHEET_IDS[i]);
    } catch (e) {
      log.push('[' + (i + 1) + '/' + LAY.SPREADSHEET_IDS.length + '] 開けません: ' + e.message);
      continue;
    }
    const head = '[' + (i + 1) + '/' + LAY.SPREADSHEET_IDS.length + '] ' + ss.getName();
    const sh = ss.getSheetByName(LAY.SUMMARY_TAB);
    if (!sh) { log.push(head + ' … 給与一覧タブなし'); continue; }

    log.push(head);
    layFixBook(sh, log);
    SpreadsheetApp.flush();
  }

  if (i < LAY.SPREADSHEET_IDS.length) {
    store.setProperty('fixSummaryLayout.done', String(i));
    log.push('');
    log.push('*** 時間切れのため ' + i + '本目までで中断しました。');
    log.push('    もう一度 fixSummaryLayout() を実行すると ' + (i + 1) + '本目から続きます。***');
  } else {
    store.deleteProperty('fixSummaryLayout.done');
    log.push('');
    log.push('*** 全' + LAY.SPREADSHEET_IDS.length + '本の処理を終えました。***');
  }
  Logger.log(log.join('\n'));
}

/** 進捗の記録を消す。最初からやり直したいとき用 */
function resetLayoutProgress() {
  PropertiesService.getScriptProperties().deleteProperty('fixSummaryLayout.done');
  Logger.log('進捗の記録を消しました。次の実行は1本目から始まります。');
}


/* ------------------------------------------------------------------ */

function layFixBook(sh, log) {
  const grid = sh.getDataRange().getValues();   // 1タブ1回だけ読む

  // 1) 氏名の行と群見出しの行を探す
  const staffRow = layFindRow(grid, 1, LAY.STAFF);          // B列
  const groupRow = layFindRow(grid, 0, LAY.GROUP);          // A列
  if (!staffRow) { log.push('  · 「' + LAY.STAFF + '」の行が見つかりません'); return; }
  if (!groupRow) { log.push('  · 「' + LAY.GROUP + '」の見出しが見つかりません'); return; }

  // 2) 必要なら移動する（群見出しの直下へ）
  if (staffRow === groupRow + 1) {
    log.push('  · R' + staffRow + ' すでに ' + LAY.GROUP + ' の先頭にあります');
  } else if (staffRow < groupRow) {
    log.push('  · R' + staffRow + ' は見出しより上にあります。手で確認してください');
    return;
  } else {
    sh.moveRows(sh.getRange(staffRow + ':' + staffRow), groupRow + 1);
    log.push('  · R' + staffRow + ' → R' + (groupRow + 1) + ' へ移動');
  }

  // 3) F列を本人の出勤簿の「差引支給額」行に向け直す
  layRepointNet(sh, groupRow + 1, log);

  // 4) No列を振り直す（▶ 見出しの行は飛ばす）
  layRenumber(sh, log);

  // 5) 店舗別合計を群の範囲に合わせる
  layFixSubtotal(sh, log);
}

/** 出勤簿タブの「差引支給額」行を見て F列の参照を直す */
function layRepointNet(sh, row, log) {
  const tab = String(sh.getRange(row, 2).getValue()).trim();
  const src = sh.getParent().getSheetByName(tab);
  if (!src) { log.push('    F列: 「' + tab + '」タブなし。参照は触りません'); return; }

  const items = src.getRange(40, 2, 16, 1).getValues();    // B40:B55 が給与明細の項目名
  let netRow = 0, label = '';
  for (let k = 0; k < items.length; k++) {
    const v = String(items[k][0] === null ? '' : items[k][0]).trim();
    if (v.indexOf('差引支給額') !== 0) continue;
    netRow = 40 + k; label = v;
    break;                                                  // 最初の「差引支給額…」が本人の分
  }
  if (!netRow) { log.push('    F列: 「差引支給額」の行が見つかりません'); return; }

  const want = "='" + tab + "'!G" + netRow;
  const cell = sh.getRange(row, 6);
  const now = cell.getFormula();
  if (now === want) { log.push('    F列: すでに ' + want + '（' + label + '）'); return; }
  cell.setFormula(want);
  log.push('    F列: ' + (now || '(値)') + ' → ' + want + '（' + label + '）');
}

/** B列に氏名がある行だけ 1,2,3… と振り直す */
function layRenumber(sh, log) {
  const last = sh.getLastRow();
  const names = sh.getRange(1, 2, last, 1).getValues();
  const nos = sh.getRange(1, 1, last, 1).getValues();

  let n = 0, changed = 0;
  const out = [];
  for (let r = 0; r < last; r++) {
    const name = String(names[r][0] === null ? '' : names[r][0]).trim();
    const cur = nos[r][0];
    if (r + 1 < 5 || !name) { out.push([cur]); continue; }   // 見出し・空行はそのまま
    if (String(cur).indexOf('▶') === 0) { out.push([cur]); continue; }
    if (typeof cur !== 'number' && cur !== '') { out.push([cur]); continue; }
    n += 1;
    if (cur !== n) changed += 1;
    out.push([n]);
  }
  if (!changed) { log.push('    No列: 変更なし（1〜' + n + '）'); return; }
  sh.getRange(1, 1, last, 1).setValues(out);
  log.push('    No列: ' + changed + 'セルを振り直し（1〜' + n + '）');
}

/** 「▶ トータルステイ」群の members を数えて SUM の範囲を合わせる */
function layFixSubtotal(sh, log) {
  const last = sh.getLastRow();
  const colA = sh.getRange(1, 1, last, 1).getValues();
  const colB = sh.getRange(1, 2, last, 1).getValues();

  const head = layFindRow(colA, 0, LAY.GROUP);
  if (!head) { log.push('    店舗別合計: 群見出しが見つかりません'); return; }

  // 見出しの次から、次の ▶ 見出し（または氏名の切れ目）までが群の範囲
  let end = head;
  for (let r = head + 1; r <= last; r++) {
    const a = String(colA[r - 1][0] === null ? '' : colA[r - 1][0]).trim();
    const b = String(colB[r - 1][0] === null ? '' : colB[r - 1][0]).trim();
    if (a.indexOf('▶') === 0 || !b) break;
    end = r;
  }
  if (end === head) { log.push('    店舗別合計: 群が空です'); return; }

  // 店舗別合計のブロックから該当行を探す（氏名欄より下にある）
  let sumRow = 0;
  for (let r = end + 1; r <= last; r++) {
    const a = String(colA[r - 1][0] === null ? '' : colA[r - 1][0]).trim();
    if (a === LAY.SUBTOTAL_LABEL) { sumRow = r; break; }
  }
  if (!sumRow) { log.push('    店舗別合計: 「' + LAY.SUBTOTAL_LABEL + '」の行が見つかりません'); return; }

  const want = '=SUM(F' + (head + 1) + ':F' + end + ')';
  const cell = sh.getRange(sumRow, 6);
  const now = cell.getFormula();
  if (now === want) { log.push('    店舗別合計: すでに ' + want); return; }
  cell.setFormula(want);
  log.push('    店舗別合計 R' + sumRow + ': ' + (now || '(値)') + ' → ' + want);
}

/** 指定列（0=A, 1=B）が text と一致する行番号を返す。全角・半角スペースの違いは吸収する */
function layFindRow(grid, col, text) {
  const want = String(text).replace(/[\s　]+/g, '');
  for (let r = 0; r < grid.length; r++) {
    const row = grid[r];
    if (!row) continue;
    const v = String(row[col] === null || row[col] === undefined ? '' : row[col]).replace(/[\s　]+/g, '');
    if (v === want) return r + 1;
  }
  return 0;
}
