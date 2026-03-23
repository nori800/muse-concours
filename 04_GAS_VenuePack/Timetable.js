/**
 * Timetable.js
 * タイムテーブル ハイブリッド運用
 *
 * 「GASで下書き生成 → 人間が休憩列に時間入力 → GASで時刻再計算＆休憩行自動挿入」
 *
 * 手順書との対応: Step 17e / 第4章4-2
 *
 * ■ ミニテスト手順
 *   テスト用運営管理シート（群馬県）で以下を実行:
 *
 *   【下書き生成テスト】
 *   1) メニュー > ミューズ > タイムスケジュール下書き生成
 *   2) 以下を検証:
 *      - 03_タイムテーブルに全参加者がヘッダー付きで展開されていること
 *      - K列（インターバル）に00_設定の値がセットされていること
 *      - 課題曲の演奏時間(分)が5になっていること
 *
 *   【時刻再計算テスト】
 *   1) L列（休憩）に「15」を入力
 *   2) メニュー > ミューズ > タイムテーブル時刻再計算
 *   3) 以下を検証:
 *      - 休憩を入力した行の下に休憩行が自動挿入されていること
 *      - 最下部に成績発表行が追加されていること
 *      - C列・D列が再計算されていること
 */

/* eslint-disable no-unused-vars */

// ===========================================================================
// 03_タイムテーブル ヘッダー・列定義（新フォーマット）
// ===========================================================================

var TIMETABLE_HEADERS_ = [
  '演奏順',           // A (0)
  '受付時間',         // B (1)
  '開始時間',         // C (2)
  '終了時間',         // D (3)
  '受付番号',         // E (4)
  '氏名',             // F (5)
  '参加部門',         // G (6)
  '参加種別',         // H (7)
  'コース',           // I (8)
  '演奏時間(分)',     // J (9)
  'インターバル（分）', // K (10)
  '休憩',             // L (11)
  '備考',             // M (12)
];

var TT_ = {
  ORDER:          0,   // A
  RECEPTION_TIME: 1,   // B
  START_TIME:     2,   // C
  END_TIME:       3,   // D
  RECEPTION_NO:   4,   // E
  NAME:           5,   // F
  DIVISION:       6,   // G
  CATEGORY:       7,   // H
  COURSE:         8,   // I
  PERF_MINUTES:   9,   // J
  INTERVAL:       10,  // K
  BREAK:          11,  // L
  REMARKS:        12,  // M
};

// 休憩行・成績発表行の識別用ラベル
var BREAK_LABEL_ = '＜休憩＞';
var RESULT_LABEL_ = '成績発表';

// ===========================================================================
// メイン機能A: generateTimetableDraft() -- 下書き生成
// ===========================================================================

/**
 * 03_タイムテーブルに全参加者の下書きを生成する。
 *
 * 処理フロー:
 * 1. 04_表示順マスタからコース順を取得
 * 2. 01_参加者一覧から参加者データを取得（動画審査は除外）
 * 3. 00_設定から開始時刻・インターバルを取得
 * 4. 参加者を (部門, 種別, コース) でグルーピング
 * 5. 表示順マスタの順序に従い展開:
 *    - コース内の参加者順は Fisher-Yates シャッフル
 *    - セクション（部門+種別）切替時にセクション見出し行を挿入
 *    - 各行のK列（インターバル）に00_設定の値をセット
 * 6. 03_タイムテーブルにヘッダー＋データ行を書き込み
 * 7. 初回時刻計算（recalculateTimetable を内部呼出し）
 */
function generateTimetableDraft() {
  var displayOrderEntries = getDisplayOrderMaster();

  var result = getParticipants();
  var participants = result.participants;
  var headerMap = result.headerMap;

  if (participants.length === 0) {
    throw new Error(
      '01_参加者一覧に参加者データがありません。\n' +
      '以下を確認してください:\n' +
      '1) 00_設定の「会場名」と「申し込み管理シートファイルID」が正しいか\n' +
      '2) IMPORTRANGE の許可を実行したか\n' +
      '3) 運営DBの名簿｜生徒に該当会場のデータがあるか'
    );
  }

  var perfCol = getColByName(
    headerMap, CONFIG.PARTICIPANT_COLUMNS.PERFORMANCE, false
  );

  var settings = getSettings();
  var startTime = parseTimeValue_(settings['開始時刻']);
  if (!startTime) {
    throw new Error(
      '開始時刻が設定されていません。\n' +
      '00_設定シートに開始時刻を入力してください。'
    );
  }

  var defaultInterval = Number(settings['インターバル（分）']) || 2;

  // ------------------------------------------------------------------
  // 参加者を (部門|種別|コース) でグルーピング（動画審査は除外）
  // ------------------------------------------------------------------
  var groups = {};
  for (var i = 0; i < participants.length; i++) {
    var p = participants[i];
    if (p.division === '動画審査') continue;

    var key = p.division + '|' + p.category + '|' + p.course;
    if (!groups[key]) groups[key] = [];

    var rawPerfTime = perfCol ? p.rawRow[perfCol - 1] : null;
    groups[key].push({
      receptionNo:        p.receptionNo,
      name:               p.name,
      division:           p.division,
      category:           p.category,
      course:             p.course,
      rawPerformanceTime: rawPerfTime,
    });
  }

  // ------------------------------------------------------------------
  // 表示順マスタに従い行データを構築
  // ------------------------------------------------------------------
  var rows = [];
  var prevSection = '';
  var perfOrder = 1;
  var matchedKeys = {};

  for (var d = 0; d < displayOrderEntries.length; d++) {
    var entry = displayOrderEntries[d];
    var groupKey = entry.division + '|' + entry.category + '|' + entry.course;
    var group = groups[groupKey];
    if (!group || group.length === 0) continue;

    matchedKeys[groupKey] = true;

    // セクション切替: 部門+種別 が前と異なれば見出し行を挿入
    var currentSection = entry.division + '|' + entry.category;
    if (currentSection !== prevSection) {
      rows.push(buildSectionHeaderRow_(entry.category, entry.division));
      prevSection = currentSection;
    }

    shuffleArray_(group);

    for (var g = 0; g < group.length; g++) {
      var participant = group[g];
      var perfMinutes = getPerformanceMinutes_(
        participant.division,
        participant.rawPerformanceTime
      );

      var row = createEmptyRow_();
      row[TT_.ORDER]        = perfOrder;
      row[TT_.RECEPTION_NO] = participant.receptionNo;
      row[TT_.NAME]         = participant.name;
      row[TT_.DIVISION]     = participant.division;
      row[TT_.CATEGORY]     = participant.category;
      row[TT_.COURSE]       = participant.course;
      row[TT_.PERF_MINUTES] = perfMinutes;
      row[TT_.INTERVAL]     = defaultInterval;
      rows.push(row);
      perfOrder++;
    }
  }

  if (rows.length === 0) {
    throw new Error(
      'タイムテーブルに出力するデータがありません。\n' +
      '04_表示順マスタのコースと01_参加者一覧のコースが一致しているか確認してください。'
    );
  }

  // 表示順マスタに一致しなかった参加者グループの警告ログ
  var allKeys = Object.keys(groups);
  var unmatchedWarnings = [];
  var unmatchedParticipants = [];
  for (var u = 0; u < allKeys.length; u++) {
    if (!matchedKeys[allKeys[u]]) {
      var parts = allKeys[u].split('|');
      var unmatchedGroup = groups[allKeys[u]];
      unmatchedWarnings.push(
        parts[0] + ' / ' + parts[1] + ' / ' + parts[2] +
        '（' + unmatchedGroup.length + '名）'
      );
      // 個別の参加者情報も収集
      for (var up = 0; up < unmatchedGroup.length; up++) {
        unmatchedParticipants.push({
          receptionNo: unmatchedGroup[up].receptionNo,
          name: unmatchedGroup[up].name,
          division: parts[0],
          category: parts[1],
          course: parts[2],
        });
      }
    }
  }
  if (unmatchedWarnings.length > 0) {
    Logger.log(
      'WARNING: 以下のコースの参加者が04_表示順マスタに一致しませんでした:\n  ' +
      unmatchedWarnings.join('\n  ')
    );
  }

  // ------------------------------------------------------------------
  // 成績発表行を追加（下書き生成時にも表示）
  // ------------------------------------------------------------------
  var resultMinutes = Number(settings['成績発表']) || 30;
  var resultRow = createEmptyRow_();
  resultRow[TT_.ORDER] = RESULT_LABEL_;
  resultRow[TT_.PERF_MINUTES] = resultMinutes;
  resultRow[TT_.INTERVAL] = 0;
  rows.push(resultRow);

  // ------------------------------------------------------------------
  // シートに書き込み
  // ------------------------------------------------------------------
  writeTimetableSheet_(rows);

  // 最初のデータ行（2行目）の C列 に開始時刻をセット
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TIMETABLE);
  sheet.getRange(2, TT_.START_TIME + 1).setValue(formatTime_(startTime));

  // 初回時刻計算（休憩行挿入なし、成績発表は既に追加済み）
  recalculateTimetableInternal_(false);

  // 成績発表の開始時刻を取得（最終行のC列）
  var lastDataRow = sheet.getLastRow();
  var resultStartTime = sheet.getRange(lastDataRow, TT_.START_TIME + 1).getValue();
  var resultEndTime = sheet.getRange(lastDataRow, TT_.END_TIME + 1).getValue();

  Logger.log(
    'タイムテーブル下書き生成完了: 参加者 ' + (perfOrder - 1) + '名, 全 ' + rows.length + '行'
  );

  // 戻り値: マッチしなかった参加者情報を含む
  return {
    participantCount: perfOrder - 1,
    rowCount: rows.length,
    unmatchedWarnings: unmatchedWarnings,
    unmatchedParticipants: unmatchedParticipants,
    resultStartTime: resultStartTime,
    resultEndTime: resultEndTime,
  };
}

// ===========================================================================
// メイン機能B: recalculateTimetable() -- 時刻再計算＆休憩行挿入
// ===========================================================================

/**
 * 03_タイムテーブルの時刻を再計算し、休憩行を自動挿入する。
 *
 * 処理フロー:
 * 1. L列（休憩）に数値が入っている行を検出
 * 2. その行の下に休憩行を自動挿入
 * 3. 既存の休憩行・成績発表行を削除（重複防止）
 * 4. 最下部に成績発表行を追加
 * 5. 全行の開始時間・終了時間を再計算
 *
 * 計算ルール:
 * - 終了時間(D) = 開始時間(C) + 演奏時間(J) + インターバル(K)
 * - 次行の開始時間(C) = 当行の終了時間(D)
 * - 休憩行: 終了時間 = 開始時間 + 休憩時間
 */
function recalculateTimetable() {
  recalculateTimetableInternal_(true);
}

/**
 * 時刻再計算の内部実装。
 *
 * @param {boolean} insertBreaksAndResult 休憩行挿入と成績発表追加を行うか
 * @private
 */
function recalculateTimetableInternal_(insertBreaksAndResult) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TIMETABLE);
  if (!sheet) {
    throw new Error(
      CONFIG.SHEET_NAMES.TIMETABLE + ' シートが見つかりません。'
    );
  }

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    throw new Error(
      '03_タイムテーブルにデータがありません。\n' +
      '先に「タイムスケジュール下書き生成」を実行してください。'
    );
  }

  var settings = getSettings();
  var resultMinutes = Number(settings['成績発表']) || 30;

  if (insertBreaksAndResult) {
    // ------------------------------------------------------------------
    // Step 0: 通常行のK列（インターバル）値を受付番号をキーに保持
    // ------------------------------------------------------------------
    var intervalBackup = backupIntervalValues_(sheet);

    // ------------------------------------------------------------------
    // Step 1: 既存の休憩行・成績発表行を削除
    // ------------------------------------------------------------------
    removeAutoInsertedRows_(sheet);

    // ------------------------------------------------------------------
    // Step 2: L列（休憩）に数値がある行の下に休憩行を挿入
    // ------------------------------------------------------------------
    insertBreakRows_(sheet);

    // ------------------------------------------------------------------
    // Step 3: 最下部に成績発表行を追加
    // ------------------------------------------------------------------
    appendResultRow_(sheet, resultMinutes);

    // ------------------------------------------------------------------
    // Step 3.5: 通常行のK列値を復元
    // ------------------------------------------------------------------
    restoreIntervalValues_(sheet, intervalBackup);
  }

  // ------------------------------------------------------------------
  // Step 4: 時刻再計算
  // ------------------------------------------------------------------
  calculateTimes_(sheet, settings);
}

/**
 * 通常行のK列（インターバル）値を受付番号をキーにバックアップする。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @returns {Object.<string, number>} { receptionNo: intervalValue }
 * @private
 */
function backupIntervalValues_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return {};

  var colCount = TIMETABLE_HEADERS_.length;
  var data = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
  var backup = {};

  for (var i = 0; i < data.length; i++) {
    var receptionNo = String(data[i][TT_.RECEPTION_NO] || '').trim();
    var orderValue = String(data[i][TT_.ORDER] || '').trim();

    // 通常行のみ（休憩行・成績発表行・セクション見出し行は除外）
    if (!receptionNo) continue;
    if (orderValue === BREAK_LABEL_ || orderValue === RESULT_LABEL_) continue;

    var intervalValue = data[i][TT_.INTERVAL];
    if (intervalValue !== '' && intervalValue !== null && intervalValue !== undefined) {
      backup[receptionNo] = Number(intervalValue);
    }
  }

  return backup;
}

/**
 * バックアップしたK列（インターバル）値を復元する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {Object.<string, number>} backup バックアップデータ
 * @private
 */
function restoreIntervalValues_(sheet, backup) {
  if (!backup || Object.keys(backup).length === 0) return;

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;

  var colCount = TIMETABLE_HEADERS_.length;
  var data = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();

  for (var i = 0; i < data.length; i++) {
    var receptionNo = String(data[i][TT_.RECEPTION_NO] || '').trim();
    if (!receptionNo) continue;

    if (backup.hasOwnProperty(receptionNo)) {
      var rowNum = i + 2;
      sheet.getRange(rowNum, TT_.INTERVAL + 1).setValue(backup[receptionNo]);
    }
  }
}

/**
 * 自動挿入された休憩行・成績発表行を削除する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @private
 */
function removeAutoInsertedRows_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;

  var colCount = TIMETABLE_HEADERS_.length;
  var data = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();

  var rowsToDelete = [];
  for (var i = data.length - 1; i >= 0; i--) {
    var orderValue = String(data[i][TT_.ORDER] || '').trim();
    if (orderValue === BREAK_LABEL_ || orderValue === RESULT_LABEL_) {
      rowsToDelete.push(i + 2);
    }
  }

  for (var d = 0; d < rowsToDelete.length; d++) {
    sheet.deleteRow(rowsToDelete[d]);
  }
}

/**
 * L列（休憩）に数値がある行の下に休憩行を挿入する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @private
 */
function insertBreakRows_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;

  var colCount = TIMETABLE_HEADERS_.length;
  var data = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();

  var insertions = [];
  for (var i = 0; i < data.length; i++) {
    var breakMinutes = Number(data[i][TT_.BREAK]) || 0;
    if (breakMinutes > 0) {
      insertions.push({
        afterRow: i + 2,
        minutes: breakMinutes,
      });
    }
  }

  for (var j = insertions.length - 1; j >= 0; j--) {
    var ins = insertions[j];
    sheet.insertRowAfter(ins.afterRow);

    var breakRow = createEmptyRow_();
    breakRow[TT_.ORDER] = BREAK_LABEL_;
    breakRow[TT_.PERF_MINUTES] = ins.minutes;
    breakRow[TT_.INTERVAL] = 0;

    sheet.getRange(ins.afterRow + 1, 1, 1, colCount).setValues([breakRow]);

    sheet.getRange(ins.afterRow, TT_.BREAK + 1).setValue('');
  }
}

/**
 * 最下部に成績発表行を追加する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} resultMinutes 成績発表の所要時間（分）
 * @private
 */
function appendResultRow_(sheet, resultMinutes) {
  var colCount = TIMETABLE_HEADERS_.length;
  var resultRow = createEmptyRow_();
  resultRow[TT_.ORDER] = RESULT_LABEL_;
  resultRow[TT_.PERF_MINUTES] = resultMinutes;
  resultRow[TT_.INTERVAL] = 0;

  var lastRow = sheet.getLastRow();
  sheet.getRange(lastRow + 1, 1, 1, colCount).setValues([resultRow]);
}

/**
 * 全行の開始時間・終了時間を計算する。
 *
 * 計算ルール:
 * - 終了時刻 = 開始時刻 + 演奏時間（インターバルは含まない）
 * - 次行の開始時刻 = 当行の終了時刻 + 当行のインターバル
 * - 特殊行（休憩・成績発表・セクション見出し）: インターバルなし
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {Object} settings 00_設定の値
 * @private
 */
function calculateTimes_(sheet, settings) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;

  var dataRows = lastRow - 1;
  var colCount = TIMETABLE_HEADERS_.length;

  var data = sheet.getRange(2, 1, dataRows, colCount).getValues();

  var baseTime = parseTimeValue_(data[0][TT_.START_TIME]);
  if (!baseTime) {
    baseTime = parseTimeValue_(settings['開始時刻']);
    if (!baseTime) {
      throw new Error(
        '基準時刻が取得できません。\n' +
        'C2セルに開始時刻を入力するか、00_設定の開始時刻を設定してください。'
      );
    }
  }

  var resultC = [];
  var resultD = [];
  var currentStart = baseTime;

  for (var i = 0; i < dataRows; i++) {
    var row = data[i];
    var orderValue = String(row[TT_.ORDER] || '').trim();
    var perfMinutes = Number(row[TT_.PERF_MINUTES]) || 0;
    var intervalMinutes = Number(row[TT_.INTERVAL]) || 0;
    var receptionNo = String(row[TT_.RECEPTION_NO] || '').trim();

    var isSpecialRow = (orderValue === BREAK_LABEL_ ||
                        orderValue === RESULT_LABEL_ ||
                        receptionNo === '');

    // 終了時刻 = 開始時刻 + 演奏時間のみ（インターバルは含まない）
    var endTime = addMinutes_(currentStart, perfMinutes);

    resultC.push([formatTime_(currentStart)]);
    resultD.push([formatTime_(endTime)]);

    // 次行の開始時刻 = 当行の終了時刻 + インターバル（特殊行はインターバルなし）
    if (isSpecialRow) {
      currentStart = endTime;
    } else {
      currentStart = addMinutes_(endTime, intervalMinutes);
    }
  }

  sheet.getRange(2, TT_.START_TIME + 1, dataRows, 1).setValues(resultC);
  sheet.getRange(2, TT_.END_TIME + 1, dataRows, 1).setValues(resultD);

  // 中央揃え（setNumberFormat は型付き列でエラーになるため行わない）
  try {
    sheet.getRange(2, TT_.START_TIME + 1, dataRows, 2)
         .setHorizontalAlignment('center');
  } catch (_) {}

  Logger.log('タイムテーブル時刻再計算完了: ' + dataRows + '行');
}

// ===========================================================================
// 内部ヘルパー関数
// ===========================================================================

/**
 * セクション見出し行（1行分の配列）を生成する。
 *
 * @param {string} category 参加種別（ピアノ / うた）
 * @param {string} division 参加部門（課題曲 / 自由曲）
 * @returns {Array} 1行分の配列
 * @private
 */
function buildSectionHeaderRow_(category, division) {
  var row = createEmptyRow_();
  row[TT_.ORDER] = category + '部門 ' + division + 'の部';
  row[TT_.PERF_MINUTES] = 0;
  row[TT_.INTERVAL] = 0;
  return row;
}

/**
 * 空のタイムテーブル行を生成する。
 *
 * @returns {Array} 空文字で埋められた配列
 * @private
 */
function createEmptyRow_() {
  var row = [];
  for (var i = 0; i < TIMETABLE_HEADERS_.length; i++) {
    row.push('');
  }
  return row;
}

/**
 * 演奏時間を分数で返す。
 *
 * @param {string} division 参加部門（課題曲 / 自由曲）
 * @param {*} rawPerformanceTime 生の演奏時間値
 * @returns {number} 分数
 * @private
 */
function getPerformanceMinutes_(division, rawPerformanceTime) {
  if (division === '課題曲') {
    return getKadaikyokuPerformanceMinutes_();
  }
  return parsePerformanceTime_(rawPerformanceTime);
}

/**
 * 課題曲の演奏時間を運営DBの「課題曲マスタ」から取得する。
 * 取得できない場合はフォールバック値（CONFIG.DEFAULT_PERFORMANCE_MINUTES_KADAIKYOKU）を返す。
 *
 * @returns {number} 分数
 * @private
 */
function getKadaikyokuPerformanceMinutes_() {
  try {
    var settings = getSettings();
    var dbId = settings['申し込み管理シートファイルID'];
    if (!dbId) {
      Logger.log('課題曲マスタ: 申し込み管理シートファイルIDが未設定。フォールバック値を使用。');
      return CONFIG.DEFAULT_PERFORMANCE_MINUTES_KADAIKYOKU;
    }

    var dbSs = SpreadsheetApp.openById(dbId);
    var kadaiSheet = dbSs.getSheetByName('課題曲マスタ');
    if (!kadaiSheet) {
      Logger.log('課題曲マスタ: シートが見つからない。フォールバック値を使用。');
      return CONFIG.DEFAULT_PERFORMANCE_MINUTES_KADAIKYOKU;
    }

    var lastRow = kadaiSheet.getLastRow();
    if (lastRow < 1) {
      Logger.log('課題曲マスタ: データなし。フォールバック値を使用。');
      return CONFIG.DEFAULT_PERFORMANCE_MINUTES_KADAIKYOKU;
    }

    var data = kadaiSheet.getRange(1, 1, lastRow, 2).getValues();
    for (var i = 0; i < data.length; i++) {
      var key = String(data[i][0] || '').trim();
      if (key === '演奏時間') {
        var value = data[i][1];
        var minutes = parsePerformanceTime_(value);
        Logger.log('課題曲マスタ: 演奏時間=' + value + ' → ' + minutes + '分');
        return minutes;
      }
    }

    Logger.log('課題曲マスタ: 「演奏時間」行が見つからない。フォールバック値を使用。');
    return CONFIG.DEFAULT_PERFORMANCE_MINUTES_KADAIKYOKU;

  } catch (e) {
    Logger.log('課題曲マスタ取得エラー: ' + e.message + '。フォールバック値を使用。');
    return CONFIG.DEFAULT_PERFORMANCE_MINUTES_KADAIKYOKU;
  }
}

/**
 * 配列をインプレースでシャッフルする（Fisher-Yates アルゴリズム）。
 *
 * @param {Array} array シャッフル対象の配列
 * @private
 */
function shuffleArray_(array) {
  for (var i = array.length - 1; i > 0; i--) {
    var j = Math.floor(Math.random() * (i + 1));
    var temp = array[i];
    array[i] = array[j];
    array[j] = temp;
  }
}

/**
 * タイムテーブルデータを 03_タイムテーブルシートに書き込む。
 *
 * @param {Array.<Array>} rows 行データの2次元配列
 * @private
 */
function writeTimetableSheet_(rows) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TIMETABLE);
  if (!sheet) {
    throw new Error(
      CONFIG.SHEET_NAMES.TIMETABLE + ' シートが見つかりません。\n' +
      'テンプレートからコピーした運営管理シートを使用してください。'
    );
  }

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow > 0) {
    sheet.getRange(
      1, 1, lastRow, Math.max(lastCol, TIMETABLE_HEADERS_.length)
    ).clear();
  }

  var colCount = TIMETABLE_HEADERS_.length;
  sheet.getRange(1, 1, 1, colCount).setValues([TIMETABLE_HEADERS_]);
  sheet.setFrozenRows(1);
  var headerRange = sheet.getRange(1, 1, 1, colCount);
  headerRange.setFontWeight('bold');

  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, colCount).setValues(rows);
  }

  sheet.setColumnWidth(1, 200);   // A: 演奏順
  sheet.setColumnWidth(2, 80);    // B: 受付時間
  sheet.setColumnWidth(3, 80);    // C: 開始時間
  sheet.setColumnWidth(4, 80);    // D: 終了時間
  sheet.setColumnWidth(5, 160);   // E: 受付番号
  sheet.setColumnWidth(6, 120);   // F: 氏名
  sheet.setColumnWidth(7, 100);   // G: 参加部門
  sheet.setColumnWidth(8, 80);    // H: 参加種別
  sheet.setColumnWidth(9, 140);   // I: コース
  sheet.setColumnWidth(10, 100);  // J: 演奏時間(分)
  sheet.setColumnWidth(11, 100);  // K: インターバル（分）
  sheet.setColumnWidth(12, 80);   // L: 休憩
  sheet.setColumnWidth(13, 150);  // M: 備考

  if (rows.length > 0) {
    sheet.getRange(2, TT_.START_TIME + 1, rows.length, 2)
         .setHorizontalAlignment('center');
  }
}

// ===========================================================================
// 時刻ユーティリティ
// ===========================================================================

/**
 * 時刻値をパースして Date オブジェクトを返す。
 *
 * @param {*} value 時刻値
 * @returns {Date|null}
 * @private
 */
function parseTimeValue_(value) {
  if (!value) return null;

  if (typeof value === 'object' && typeof value.getHours === 'function') {
    return new Date(1970, 0, 1, value.getHours(), value.getMinutes(), 0);
  }

  var s = String(value).trim();
  var match = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (match) {
    return new Date(1970, 0, 1, parseInt(match[1], 10), parseInt(match[2], 10), 0);
  }

  if (typeof value === 'number') {
    var totalMinutes = Math.round(value * 24 * 60);
    var h = Math.floor(totalMinutes / 60) % 24;
    var m = totalMinutes % 60;
    return new Date(1970, 0, 1, h, m, 0);
  }

  return null;
}

/**
 * 演奏時間値を分数に変換する。
 *
 * @param {*} value 演奏時間値
 * @returns {number} 分数
 * @private
 */
function parsePerformanceTime_(value) {
  if (!value) return 3;

  if (typeof value === 'object' && typeof value.getHours === 'function' && typeof value.getMinutes === 'function') {
    return value.getHours() * 60 + value.getMinutes() + (typeof value.getSeconds === 'function' ? value.getSeconds() / 60 : 0);
  }

  if (typeof value === 'number') {
    if (value < 1) {
      return Math.round(value * 24 * 60);
    }
    return value;
  }

  var s = String(value).trim();

  var match1 = s.match(/^(\d+):(\d{2})$/);
  if (match1) {
    return parseInt(match1[1], 10) + parseInt(match1[2], 10) / 60;
  }

  var match2 = s.match(/(\d+)分(?:(\d+)秒)?/);
  if (match2) {
    return parseInt(match2[1], 10) + (match2[2] ? parseInt(match2[2], 10) / 60 : 0);
  }

  return 3;
}

/**
 * Date に分を加算した新しい Date を返す。
 *
 * @param {Date} date 基準日時
 * @param {number} minutes 加算する分数
 * @returns {Date}
 * @private
 */
function addMinutes_(date, minutes) {
  if (!date || typeof date.getTime !== 'function') return null;
  return new Date(date.getTime() + minutes * 60 * 1000);
}

/**
 * Date を HH:MM 形式の文字列にフォーマットする。
 *
 * @param {Date} date 日時
 * @returns {string}
 * @private
 */
function formatTime_(date) {
  if (!date || typeof date.getHours !== 'function') return '';
  var h = date.getHours();
  var m = date.getMinutes();
  return String(h).padStart(2, '0') + ':' + String(m).padStart(2, '0');
}

// ===========================================================================
// ミニテスト関数（開発・検証用）
// ===========================================================================

function test_timetableDraft() {
  generateTimetableDraft();
  Logger.log('=== test_timetableDraft 完了 ===');
}

function test_recalculateTimetable() {
  recalculateTimetable();
  Logger.log('=== test_recalculateTimetable 完了 ===');
}

function test_parsePerformanceTime() {
  Logger.log('=== parsePerformanceTime_ テスト ===');
  Logger.log('3:30 → ' + parsePerformanceTime_('3:30') + '分');
  Logger.log('0:10 → ' + parsePerformanceTime_('0:10') + '分');
  Logger.log('5分 → ' + parsePerformanceTime_('5分') + '分');
  Logger.log('null → ' + parsePerformanceTime_(null) + '分（デフォルト）');
}

function test_parseTimeValue() {
  Logger.log('=== parseTimeValue_ テスト ===');
  var t1 = parseTimeValue_('9:30');
  Logger.log('9:30 → ' + (t1 ? formatTime_(t1) : 'null'));
  var t2 = parseTimeValue_('9:30:00');
  Logger.log('9:30:00 → ' + (t2 ? formatTime_(t2) : 'null'));
}

/**
 * デバッグ用: 参加者データと表示順マスタのキーを比較する
 * Apps Scriptエディタで実行してログを確認してください
 */
function test_debugTimetableMatching() {
  Logger.log('=== デバッグ: タイムテーブルマッチング ===');
  
  var displayOrderEntries = getDisplayOrderMaster();
  var result = getParticipants();
  var participants = result.participants;
  
  Logger.log('\n【表示順マスタのキー一覧】');
  var masterKeys = {};
  for (var d = 0; d < displayOrderEntries.length; d++) {
    var entry = displayOrderEntries[d];
    var key = entry.division + '|' + entry.category + '|' + entry.course;
    masterKeys[key] = true;
    Logger.log('  ' + key);
  }
  
  Logger.log('\n【参加者データのキー一覧】');
  var participantKeys = {};
  for (var i = 0; i < participants.length; i++) {
    var p = participants[i];
    if (p.division === '動画審査') continue;
    var key = p.division + '|' + p.category + '|' + p.course;
    if (!participantKeys[key]) {
      participantKeys[key] = 0;
    }
    participantKeys[key]++;
  }
  
  var pKeys = Object.keys(participantKeys);
  for (var j = 0; j < pKeys.length; j++) {
    var pk = pKeys[j];
    var matched = masterKeys[pk] ? '✓' : '✗';
    Logger.log('  ' + matched + ' ' + pk + ' (' + participantKeys[pk] + '名)');
  }
  
  Logger.log('\n【マッチしなかったキー】');
  for (var k = 0; k < pKeys.length; k++) {
    var uk = pKeys[k];
    if (!masterKeys[uk]) {
      Logger.log('  ' + uk + ' (' + participantKeys[uk] + '名)');
    }
  }
}
