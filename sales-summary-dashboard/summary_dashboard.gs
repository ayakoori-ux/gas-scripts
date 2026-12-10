/**
 * 売上サマリー ダッシュボード
 *
 * 「売上データ」シートを月ごとに集計して「月次サマリー」シートに書き込み、
 * 月次推移を棒グラフで表示する。
 * setDailyTrigger() を一度実行すると、毎朝9時に runDashboard() が自動実行される。
 *
 * このスクリプトはスプレッドシートに紐づけて（コンテナバインドで）使う前提。
 */

// ===== 設定 =====
const SD_SOURCE_SHEET_NAME = '売上データ';   // 集計元のシート名
const SD_SUMMARY_SHEET_NAME = '月次サマリー'; // 出力先のシート名
const SD_HEADER_ROWS = 1;                     // 集計元シートの見出し行数
const SD_TRIGGER_HOUR = 9;                    // 自動実行する時刻（時）
const SD_CHART_TITLE = '月次売上推移';

/**
 * メイン処理：売上データを月ごとに集計し、サマリーとグラフを作り直す。
 */
function runDashboard() {
  // 手動実行とトリガー実行が重なったときに二重で書き込まないようにロックする
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30 * 1000)) {
    console.warn('別の runDashboard が実行中のため、今回の処理はスキップしました。');
    return;
  }

  try {
    console.log('集計を開始します。');
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const sourceSheet = ss.getSheetByName(SD_SOURCE_SHEET_NAME);
    if (!sourceSheet) {
      throw new Error(`「${SD_SOURCE_SHEET_NAME}」シートが見つかりません。`);
    }

    // 売上データを読み込んで月ごとに集計する
    const rows = readSalesRows_(sourceSheet);
    const summary = aggregateByMonth_(rows);
    console.log(`読み込み ${rows.length} 行 / 集計結果 ${summary.length} か月分`);

    // 月次サマリーを書き直し、グラフを作り直す
    const summarySheet = getOrCreateSheet_(ss, SD_SUMMARY_SHEET_NAME);
    writeSummary_(summarySheet, summary);
    rebuildChart_(summarySheet, summary.length);

    console.log('集計が完了しました。');
  } catch (e) {
    console.error(`集計中にエラーが発生しました: ${e.message}\n${e.stack}`);
    throw e; // トリガー実行時に失敗通知メールが届くよう、もう一度投げる
  } finally {
    lock.releaseLock();
  }
}

/**
 * 毎朝9時に runDashboard を自動実行するトリガーを登録する。
 * 重複しないよう、既存の runDashboard トリガーは削除してから登録し直す。
 */
function setDailyTrigger() {
  try {
    const handlerName = 'runDashboard';

    // 既存の同じトリガーを削除する
    const existing = ScriptApp.getProjectTriggers()
      .filter((t) => t.getHandlerFunction() === handlerName);
    existing.forEach((t) => ScriptApp.deleteTrigger(t));
    if (existing.length > 0) {
      console.log(`既存のトリガーを ${existing.length} 件削除しました。`);
    }

    // 毎日9時台に実行するトリガーを作成する（GAS の仕様で実行時刻は9:00〜10:00の間になる）
    ScriptApp.newTrigger(handlerName)
      .timeBased()
      .everyDays(1)
      .atHour(SD_TRIGGER_HOUR)
      .nearMinute(0)
      .create();

    console.log(`毎朝${SD_TRIGGER_HOUR}時に ${handlerName} を実行するトリガーを登録しました。`);
  } catch (e) {
    console.error(`トリガーの登録に失敗しました: ${e.message}`);
    throw e;
  }
}

// ===== 以下は補助関数 =====

/**
 * 集計元シートから {date, amount} の配列を読み込む。
 * 日付や金額が読み取れない行（空行など）は飛ばす。
 */
function readSalesRows_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= SD_HEADER_ROWS) {
    return [];
  }

  // A〜D列をまとめて読み込む（日付・担当者名・商品名・金額）
  const values = sheet
    .getRange(SD_HEADER_ROWS + 1, 1, lastRow - SD_HEADER_ROWS, 4)
    .getValues();

  const rows = [];
  let skipped = 0;
  values.forEach((row, i) => {
    const date = toDate_(row[0]);
    const amount = toNumber_(row[3]);

    // 完全な空行は数えずに飛ばす
    if (row.every((cell) => cell === '' || cell === null)) {
      return;
    }
    if (!date || amount === null) {
      skipped++;
      console.warn(`${SD_HEADER_ROWS + 1 + i} 行目を読み飛ばしました（日付または金額が不正）: ${JSON.stringify(row)}`);
      return;
    }
    rows.push({ date: date, amount: amount });
  });

  if (skipped > 0) {
    console.warn(`読み飛ばした行: ${skipped} 行`);
  }
  return rows;
}

/**
 * 行の配列を月ごとに集計し、月の古い順に並べて返す。
 * 戻り値: [{ year, month, total, count }, ...]
 */
function aggregateByMonth_(rows) {
  const map = {};
  rows.forEach((r) => {
    const year = r.date.getFullYear();
    const month = r.date.getMonth() + 1;
    const key = year * 100 + month; // 例: 202601（並べ替え用の数値キー）
    if (!map[key]) {
      map[key] = { key: key, year: year, month: month, total: 0, count: 0 };
    }
    map[key].total += r.amount;
    map[key].count += 1;
  });

  return Object.keys(map)
    .map((k) => map[k])
    .sort((a, b) => a.key - b.key);
}

/**
 * 月次サマリーシートをクリアしてから、見出しと集計結果を書き込む。
 */
function writeSummary_(sheet, summary) {
  sheet.clear();

  const header = [['月', '合計売上', '件数']];
  const body = summary.map((s) => [`${s.year}年${s.month}月`, s.total, s.count]);
  const output = header.concat(body);

  // 「2026年1月」が日付に自動変換されないよう、A列を書式なしテキストにしてから書き込む
  sheet.getRange(1, 1, output.length, 1).setNumberFormat('@');
  sheet.getRange(1, 1, output.length, 3).setValues(output);

  // 見た目を整える
  sheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#f1f3f4');
  if (body.length > 0) {
    sheet.getRange(2, 2, body.length, 1).setNumberFormat('#,##0');
    sheet.getRange(2, 3, body.length, 1).setNumberFormat('#,##0');
  }
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, 3);
}

/**
 * 月次サマリーシートの既存グラフを削除し、月次推移の棒グラフを作り直す。
 * データが1件もないときはグラフを作らない。
 */
function rebuildChart_(sheet, monthCount) {
  // sheet.clear() ではグラフは消えないので、別途削除する
  sheet.getCharts().forEach((chart) => sheet.removeChart(chart));

  if (monthCount === 0) {
    console.log('集計対象のデータがないため、グラフは作成しませんでした。');
    return;
  }

  // A列（月）と B列（合計売上）を見出し込みで使う
  const range = sheet.getRange(1, 1, monthCount + 1, 2);
  const chart = sheet.newChart()
    .setChartType(Charts.ChartType.COLUMN) // 縦棒グラフ
    .addRange(range)
    .setNumHeaders(1)
    .setPosition(2, 5, 0, 0) // E2 セルの位置に配置
    .setOption('title', SD_CHART_TITLE)
    .setOption('legend', { position: 'none' })
    .setOption('hAxis', { title: '月' })
    .setOption('vAxis', { title: '合計売上（円）', format: '#,##0', minValue: 0 })
    .setOption('width', 640)
    .setOption('height', 360)
    .build();
  sheet.insertChart(chart);
}

/**
 * シートを取得する。存在しなければ新しく作る。
 */
function getOrCreateSheet_(ss, name) {
  const sheet = ss.getSheetByName(name);
  if (sheet) {
    return sheet;
  }
  console.log(`「${name}」シートがないため作成します。`);
  return ss.insertSheet(name);
}

/**
 * セルの値を Date に変換する。変換できなければ null を返す。
 * Date 型のセルと、「2026/01/05」「2026-01-05」のような文字列の両方に対応する。
 */
function toDate_(value) {
  if (value instanceof Date) {
    return isNaN(value.getTime()) ? null : value;
  }
  if (typeof value === 'string') {
    const m = value.trim().match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/);
    if (m) {
      const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
      return isNaN(d.getTime()) ? null : d;
    }
  }
  return null;
}

/**
 * セルの値を数値に変換する。変換できなければ null を返す。
 * 「12,000」「¥12,000」のような文字列にも対応する。
 */
function toNumber_(value) {
  if (typeof value === 'number') {
    return isNaN(value) ? null : value;
  }
  if (typeof value === 'string') {
    const cleaned = value.replace(/[,，¥￥円\s]/g, '');
    if (cleaned === '') {
      return null;
    }
    const n = Number(cleaned);
    return isNaN(n) ? null : n;
  }
  return null;
}
