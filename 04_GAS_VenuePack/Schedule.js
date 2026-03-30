/**
 * Schedule.js
 * 日程表生成機能
 *
 * 手順書との対応: Step 17e-2
 *
 * 機能:
 * - TEMPLATE_日程表をコピーして差し込み生成
 * - 03_タイムテーブルのデータを日程表形式に変換
 * - 差し込みフィールド: {{大会回数}}, {{会場名}}, {{コース数}}, {{開催日}}, {{ホール名}}
 *
 * テンプレート取得方法:
 * - 00_設定の「03_審査テンプレートフォルダID」からフォルダを開く
 * - フォルダ内の「TEMPLATE_日程表」という名前のファイルを検索
 * - コードにIDを直書きしないため、運営者がGASを編集する必要がない
 *
 * ■ ミニテスト手順
 *   テスト用運営管理シート（群馬県）で以下を実行:
 *
 *   1) 00_設定の「03_審査テンプレートフォルダID」が設定されていることを確認
 *   2) 03_タイムテーブルにデータがあることを確認
 *   3) メニュー > ミューズ > ④ 日程表を生成
 *   4) 以下を検証:
 *      - 会場フォルダに「{会場名}_日程表」ファイルが生成されていること
 *      - 差し込みフィールドが置換されていること
 *      - 03_タイムテーブルのデータが転記されていること
 */

/* eslint-disable no-unused-vars */

// ===========================================================================
// メイン機能: generateSchedule() -- 日程表生成
// ===========================================================================

/**
 * TEMPLATE_日程表をコピーし、03_タイムテーブルのデータを差し込んで日程表を生成する。
 *
 * 処理フロー:
 * 1. 00_設定から会場名・開催日・テンプレートフォルダIDを取得
 * 2. テンプレートフォルダから「TEMPLATE_日程表」を検索
 * 3. 運営DBの大会マスタから大会回数を取得
 * 4. 運営DBの会場マスタからホール名を取得
 * 5. 03_タイムテーブルからデータを取得
 * 6. TEMPLATE_日程表をコピー
 * 7. 差し込みフィールドを置換
 * 8. データ行を転記
 * 9. 会場フォルダに保存
 */
function generateSchedule() {
  var settings = getSettings();
  var venueName = settings['会場名'];
  var eventDate = settings['開催日'];
  var templateFolderId = settings['03_審査テンプレートフォルダID'];

  if (!venueName) {
    throw new Error(
      '会場名が設定されていません。\n' +
      '00_設定シートのB2セルに会場名を入力してください。'
    );
  }

  if (!templateFolderId) {
    throw new Error(
      'テンプレートフォルダIDが設定されていません。\n' +
      '00_設定シートに「03_審査テンプレートフォルダID」行を追加し、\n' +
      '02_テンプレフォルダのフォルダIDを入力してください。\n\n' +
      '【フォルダIDの取得方法】\n' +
      'Google Driveで02_テンプレフォルダを開き、\n' +
      'URLの folders/ の後ろの文字列がフォルダIDです。'
    );
  }

  // テンプレートフォルダから TEMPLATE_日程表 を検索
  var templateFile = findTemplateFile_(templateFolderId, CONFIG.TEMPLATE_NAMES.SCHEDULE);

  // 大会マスタから大会回数を取得
  var competitionData = getCompetitionData_();

  // 会場マスタからホール名・住所を取得
  var venueData = getVenueData_(venueName);

  // 03_タイムテーブルからデータを取得
  var timetableData = getTimetableData_();

  if (timetableData.rows.length === 0) {
    throw new Error(
      '03_タイムテーブルにデータがありません。\n' +
      '先に「タイムスケジュール下書き生成」を実行してください。'
    );
  }

  // コース数を算出（セクション見出し行・休憩行・成績発表行を除く）
  var courseCount = countUniqueCourses_(timetableData.rows);

  var newFileName = CONFIG.FILE_PREFIX.SCHEDULE + '_' + venueName + '_日程表';

  // 会場フォルダを取得または作成
  var venueFolder = getOrCreateVenueFolder_(venueName);

  // 既存ファイルがあれば削除
  deleteExistingFile_(venueFolder, newFileName);

  // テンプレートをコピー
  var newFile = templateFile.makeCopy(newFileName, venueFolder);
  var newSs = SpreadsheetApp.openById(newFile.getId());
  var sheet = newSs.getSheets()[0];

  // 差し込みフィールドを置換
  replaceSchedulePlaceholders_(sheet, {
    competitionNumber: competitionData.number,
    venueName: venueName,
    courseCount: courseCount,
    eventDate: formatEventDate_(eventDate),
    hallName: venueData.hallName,
  });

  // データ行を転記
  writeScheduleData_(sheet, timetableData.rows);

  Logger.log('日程表生成完了: ' + newFileName);

  return {
    fileName: newFileName,
    fileId: newFile.getId(),
    fileUrl: newFile.getUrl(),
  };
}

// ===========================================================================
// テンプレートファイル検索
// ===========================================================================

/**
 * テンプレートフォルダから指定名のファイルを検索する。
 *
 * @param {string} folderId テンプレートフォルダのID
 * @param {string} templateName テンプレートファイル名（例: 'TEMPLATE_日程表'）
 * @returns {GoogleAppsScript.Drive.File} テンプレートファイル
 * @throws {Error} フォルダが見つからない、またはテンプレートが見つからない場合
 * @private
 */
function findTemplateFile_(folderId, templateName) {
  var raw = String(folderId || '').trim();
  var id = extractDriveFileIdFromSetting_(raw) || raw;
  var folder;
  try {
    folder = DriveApp.getFolderById(id);
  } catch (e) {
    throw new Error(
      'テンプレートフォルダを開けませんでした。\n\n' +
      '【確認事項】\n' +
      '1. 00_設定の「03_審査テンプレートフォルダID」が正しいか確認してください\n' +
      '2. フォルダへのアクセス権限があるか確認してください\n\n' +
      '設定されている値: ' + raw + '\n' +
      '詳細: ' + e.message
    );
  }

  var files = folder.getFilesByName(templateName);
  if (!files.hasNext()) {
    throw new Error(
      'テンプレートフォルダ内に「' + templateName + '」が見つかりません。\n\n' +
      '【確認事項】\n' +
      '1. テンプレートフォルダに「' + templateName + '」ファイルが存在するか確認してください\n' +
      '2. ファイル名が完全に一致しているか確認してください（大文字小文字も区別されます）\n\n' +
      'フォルダ名: ' + folder.getName()
    );
  }

  return files.next();
}

// ===========================================================================
// データ取得ヘルパー
// ===========================================================================

/**
 * 運営DBの大会マスタからデータを取得する。
 *
 * @returns {{number: string}} 大会回数
 * @private
 */
function getCompetitionData_() {
  try {
    var data = getDbData(CONFIG.DB_SHEET_NAMES.COMPETITION);
    var result = { number: '' };

    for (var i = 1; i < data.length; i++) {
      var key = String(data[i][0] || '').trim();
      var value = data[i][1];
      if (key === '大会回数') {
        result.number = String(value || '').trim();
      }
    }

    if (!result.number) {
      Logger.log('WARNING: 大会マスタに大会回数が設定されていません');
      result.number = '8';
    }

    return result;
  } catch (e) {
    Logger.log('WARNING: 大会マスタの取得に失敗: ' + e.message);
    return { number: '8' };
  }
}

/**
 * 運営DBの会場マスタから指定会場のデータを取得する。
 *
 * @param {string} venueName 会場名
 * @returns {{hallName: string, address: string}} 会場データ
 * @private
 */
function getVenueData_(venueName) {
  try {
    var data = getDbData(CONFIG.DB_SHEET_NAMES.VENUE);
    var headers = data[0];

    // ヘッダーから列インデックスを特定
    var venueCol = -1;
    var hallCol = -1;
    var addressCol = -1;

    for (var h = 0; h < headers.length; h++) {
      var header = String(headers[h] || '').trim();
      if (header === '会場' || header === '会場名') venueCol = h;
      if (header === 'ホール名') hallCol = h;
      if (header === '住所') addressCol = h;
    }

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var rowVenue = venueCol >= 0 ? String(row[venueCol] || '').trim() : '';

      if (rowVenue === venueName) {
        return {
          hallName: hallCol >= 0 ? String(row[hallCol] || '').trim() : '',
          address: addressCol >= 0 ? String(row[addressCol] || '').trim() : '',
        };
      }
    }

    Logger.log('WARNING: 会場マスタに該当会場が見つかりません: ' + venueName);
    return { hallName: '', address: '' };
  } catch (e) {
    Logger.log('WARNING: 会場マスタの取得に失敗: ' + e.message);
    return { hallName: '', address: '' };
  }
}

/**
 * 03_タイムテーブルシートからデータを取得する。
 *
 * @returns {{headers: string[], rows: Array.<Array.<*>>}} ヘッダーとデータ行
 * @private
 */
function getTimetableData_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TIMETABLE);

  if (!sheet) {
    throw new Error(
      CONFIG.SHEET_NAMES.TIMETABLE + ' シートが見つかりません。'
    );
  }

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();

  if (lastRow <= 1 || lastCol === 0) {
    return { headers: [], rows: [] };
  }

  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var rows = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  return { headers: headers, rows: rows };
}

/**
 * タイムテーブルデータからユニークなコース数を算出する。
 *
 * @param {Array.<Array.<*>>} rows タイムテーブルのデータ行
 * @returns {number} コース数
 * @private
 */
function countUniqueCourses_(rows) {
  var courses = {};

  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var orderValue = String(row[TT_.ORDER] || '').trim();
    var course = String(row[TT_.COURSE] || '').trim();

    // セクション見出し行・休憩行・成績発表行はスキップ
    if (orderValue === '＜休憩＞' ||
        orderValue === '成績発表' ||
        !course) {
      continue;
    }

    // 受付番号がある行のみカウント
    var receptionNo = String(row[TT_.RECEPTION_NO] || '').trim();
    if (receptionNo) {
      var division = String(row[TT_.DIVISION] || '').trim();
      var category = String(row[TT_.CATEGORY] || '').trim();
      var key = division + '|' + category + '|' + course;
      courses[key] = true;
    }
  }

  return Object.keys(courses).length;
}

// ===========================================================================
// フォルダ・ファイル操作ヘルパー
// ===========================================================================

/**
 * 会場フォルダを取得または作成する。
 *
 * @param {string} venueName 会場名
 * @returns {GoogleAppsScript.Drive.Folder} 会場フォルダ
 * @private
 */
function getOrCreateVenueFolder_(venueName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ssFile = DriveApp.getFileById(ss.getId());
  var parentFolders = ssFile.getParents();

  var parentFolder;
  if (parentFolders.hasNext()) {
    parentFolder = parentFolders.next();
  } else {
    parentFolder = DriveApp.getRootFolder();
  }

  // 会場名のサブフォルダを探す
  var folders = parentFolder.getFoldersByName(venueName);
  if (folders.hasNext()) {
    return folders.next();
  }

  // なければ親フォルダをそのまま使用
  return parentFolder;
}

/**
 * 指定フォルダ内の同名ファイルを削除する。
 *
 * @param {GoogleAppsScript.Drive.Folder} folder フォルダ
 * @param {string} fileName ファイル名
 * @private
 */
function deleteExistingFile_(folder, fileName) {
  var files = folder.getFilesByName(fileName);
  while (files.hasNext()) {
    var file = files.next();
    file.setTrashed(true);
    Logger.log('既存ファイルを削除: ' + file.getName());
  }
}

// ===========================================================================
// 差し込み処理
// ===========================================================================

/**
 * 日程表の差し込みフィールドを置換する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet シート
 * @param {Object} data 差し込みデータ
 * @private
 */
function replaceSchedulePlaceholders_(sheet, data) {
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();

  if (lastRow === 0 || lastCol === 0) return;

  var range = sheet.getRange(1, 1, lastRow, lastCol);
  var values = range.getValues();

  for (var i = 0; i < values.length; i++) {
    for (var j = 0; j < values[i].length; j++) {
      var cellValue = String(values[i][j] || '');

      if (cellValue.indexOf('{{') >= 0) {
        cellValue = cellValue
          .replace(/\{\{大会回数\}\}/g, data.competitionNumber)
          .replace(/\{\{会場名\}\}/g, data.venueName)
          .replace(/\{\{コース数\}\}/g, String(data.courseCount))
          .replace(/\{\{開催日\}\}/g, data.eventDate)
          .replace(/\{\{ホール名\}\}/g, data.hallName);

        values[i][j] = cellValue;
      }
    }
  }

  range.setValues(values);
}

/**
 * 開催日をフォーマットする。
 *
 * @param {*} dateValue 日付値
 * @returns {string} フォーマット済み日付
 * @private
 */
function formatEventDate_(dateValue) {
  if (!dateValue) return '';

  if (typeof dateValue === 'object' && typeof dateValue.getFullYear === 'function') {
    var y = dateValue.getFullYear();
    var m = dateValue.getMonth() + 1;
    var d = dateValue.getDate();
    return y + '年' + m + '月' + d + '日';
  }

  var s = String(dateValue).trim();

  // yyyy/mm/dd or yyyy-mm-dd 形式
  var match = s.match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (match) {
    return match[1] + '年' + parseInt(match[2], 10) + '月' + parseInt(match[3], 10) + '日';
  }

  return s;
}

// ===========================================================================
// 時刻ユーティリティ
// ===========================================================================

/**
 * 時刻値をDateオブジェクトに変換する。
 * GASのセル値はDateオブジェクト、文字列、または数値（シリアル値）で返る。
 *
 * @param {*} timeValue 時刻値
 * @returns {Date|null} Dateオブジェクト or null
 * @private
 */
function toDate_(timeValue) {
  if (!timeValue && timeValue !== 0) return null;

  // Dateオブジェクトの場合
  if (typeof timeValue === 'object' && typeof timeValue.getHours === 'function') {
    return new Date(timeValue.getTime());
  }

  // 文字列の場合（HH:MM形式）
  if (typeof timeValue === 'string') {
    var match = timeValue.trim().match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
    if (match) {
      return new Date(1970, 0, 1, parseInt(match[1], 10), parseInt(match[2], 10));
    }
  }

  // 数値の場合（Excelシリアル値: 0.0〜1.0が1日を表す）
  if (typeof timeValue === 'number') {
    var totalMinutes = Math.round(timeValue * 24 * 60);
    var h = Math.floor(totalMinutes / 60) % 24;
    var m = totalMinutes % 60;
    return new Date(1970, 0, 1, h, m, 0);
  }

  return null;
}

/**
 * 時刻を5分単位で切り上げる。
 * 例: 9:31 → 9:35, 9:35 → 9:35, 11:29 → 11:30
 *
 * @param {Date|null} date Dateオブジェクト
 * @returns {Date|null} 切り上げ後のDateオブジェクト
 * @private
 */
function ceilTo5Min_(date) {
  if (!date || typeof date.getTime !== 'function') return null;
  var result = new Date(date.getTime());
  var minutes = result.getMinutes();
  var remainder = minutes % 5;
  if (remainder > 0) {
    result.setMinutes(minutes + (5 - remainder));
    result.setSeconds(0);
  }
  return result;
}

/**
 * DateオブジェクトをH:mm形式の文字列に変換する。
 *
 * @param {Date} date Dateオブジェクト
 * @returns {string} H:mm形式の文字列
 * @private
 */
function schedFormatTime_(date) {
  if (!date || typeof date.getHours !== 'function') return '';
  var h = date.getHours();
  var m = date.getMinutes();
  return h + ':' + String(m).padStart(2, '0');
}

// ===========================================================================
// タイムテーブル → 日程表 変換ロジック
// ===========================================================================

/**
 * タイムテーブルの行をコース集約した日程表形式に変換する。
 *
 * 変換手順:
 * 1. 休憩行でブロック分割
 * 2. 各ブロックの開始時刻 = 最初の受付時間 + 30分
 * 3. 各ブロックの終了時刻 = 次の休憩行の開始時刻（最終ブロックは成績発表の開始時刻）
 * 4. 連続する同一コースの参加者を1行に集約
 * 5. セクション見出し・休憩・成績発表はそのまま出力
 *
 * @param {Array.<Array.<*>>} timetableRows タイムテーブルのデータ行
 * @returns {Array.<Array.<string>>} 日程表出力行 [演奏順, 参加番号, 受付時間, 開始時間, 終了時間, 備考]
 * @private
 */
function aggregateTimetableForSchedule_(timetableRows) {
  // ── ステップ1: ブロック分割 ──
  var parsed = splitIntoBlocks_(timetableRows);
  var blocks = parsed.blocks;
  var breakRows = parsed.breakRows;
  var resultRow = parsed.resultRow;

  var outputRows = [];

  for (var b = 0; b < blocks.length; b++) {
    var block = blocks[b];

    // ── ステップ2: ブロック終了時刻算出 ──
    // 終了時刻 = 次の休憩行の開始時刻、または成績発表の開始時刻（5分切り上げ）
    var blockEndStr = '';
    if (b < breakRows.length) {
      var nextBreakStart = toDate_(breakRows[b][TT_.START_TIME]);
      blockEndStr = schedFormatTime_(ceilTo5Min_(nextBreakStart));
    } else if (resultRow) {
      var resultStart = toDate_(resultRow[TT_.START_TIME]);
      blockEndStr = schedFormatTime_(ceilTo5Min_(resultStart));
    } else {
      var lastEnd = getLastEndTime_(block);
      blockEndStr = schedFormatTime_(ceilTo5Min_(lastEnd));
    }

    // ── ステップ3: コース集約 ──
    var currentCourse = null;
    var currentSection = null;
    var courseOrders = [];
    var courseReceptionDate = null;

    for (var r = 0; r < block.length; r++) {
      var row = block[r];
      var rowType = classifyRow_(row);

      if (rowType === 'section') {
        flushCourseGroup_(outputRows, currentCourse, courseOrders, courseReceptionDate, blockEndStr);
        currentCourse = null;
        courseOrders = [];
        courseReceptionDate = null;
        currentSection = String(row[TT_.ORDER] || '').trim();
        outputRows.push([currentSection, '', '', '', '', '']);
        continue;
      }

      if (rowType !== 'participant') continue;

      var course = String(row[TT_.COURSE] || '').trim();
      var order = String(row[TT_.ORDER] || '').trim();

      if (course !== currentCourse) {
        flushCourseGroup_(outputRows, currentCourse, courseOrders, courseReceptionDate, blockEndStr);
        currentCourse = course;
        courseOrders = [order];
        courseReceptionDate = toDate_(row[TT_.RECEPTION_TIME]);
      } else {
        courseOrders.push(order);
      }
    }
    flushCourseGroup_(outputRows, currentCourse, courseOrders, courseReceptionDate, blockEndStr);

    // ── ステップ4: ブロック間の休憩行 ──
    if (b < breakRows.length) {
      var brk = breakRows[b];
      var breakStart = ceilTo5Min_(toDate_(brk[TT_.START_TIME]));
      var breakEnd = ceilTo5Min_(toDate_(brk[TT_.END_TIME]));
      outputRows.push([
        '＜休憩＞', '', '',
        schedFormatTime_(breakStart),
        schedFormatTime_(breakEnd),
        '',
      ]);
    }
  }

  // ── 成績発表行 ──
  if (resultRow) {
    var resStart = ceilTo5Min_(toDate_(resultRow[TT_.START_TIME]));
    var resEnd = ceilTo5Min_(toDate_(resultRow[TT_.END_TIME]));
    outputRows.push([
      '成績発表', '', '',
      schedFormatTime_(resStart),
      schedFormatTime_(resEnd),
      '',
    ]);
  }

  return outputRows;
}

/**
 * ブロック内の最後の参加者の終了時刻を取得する。
 *
 * @param {Array.<Array.<*>>} block ブロック内の行配列
 * @returns {Date|null}
 * @private
 */
function getLastEndTime_(block) {
  var lastEnd = null;
  for (var i = 0; i < block.length; i++) {
    if (classifyRow_(block[i]) !== 'participant') continue;
    var end = toDate_(block[i][TT_.END_TIME]);
    if (end) lastEnd = end;
  }
  return lastEnd;
}

/**
 * 日付に分を加算する。
 *
 * @param {Date|null} date 日付
 * @param {number} minutes 加算する分数
 * @returns {Date|null}
 * @private
 */
function schedAddMinutes_(date, minutes) {
  if (!date || typeof date.getTime !== 'function') return null;
  var result = new Date(date.getTime());
  result.setMinutes(result.getMinutes() + minutes);
  return result;
}

/**
 * タイムテーブル行を休憩行で分割し、ブロック配列にする。
 *
 * @param {Array.<Array.<*>>} rows タイムテーブルのデータ行
 * @returns {{blocks: Array.<Array.<Array.<*>>>, breakRows: Array.<Array.<*>>, resultRow: Array.<*>|null}}
 * @private
 */
function splitIntoBlocks_(rows) {
  var blocks = [];
  var breakRows = [];
  var resultRow = null;
  var currentBlock = [];

  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var orderValue = String(row[TT_.ORDER] || '').trim();

    if (orderValue === '＜休憩＞') {
      if (currentBlock.length > 0) {
        blocks.push(currentBlock);
        currentBlock = [];
      }
      breakRows.push(row);
      continue;
    }

    if (orderValue === '成績発表') {
      resultRow = row;
      continue;
    }

    currentBlock.push(row);
  }

  if (currentBlock.length > 0) {
    blocks.push(currentBlock);
  }

  return { blocks: blocks, breakRows: breakRows, resultRow: resultRow };
}

/**
 * タイムテーブル行の種別を判定する。
 *
 * @param {Array.<*>} row タイムテーブル行
 * @returns {string} 'section' | 'participant' | 'break' | 'result' | 'unknown'
 * @private
 */
function classifyRow_(row) {
  var orderValue = String(row[TT_.ORDER] || '').trim();
  if (orderValue === '＜休憩＞') return 'break';
  if (orderValue === '成績発表') return 'result';

  var receptionNo = String(row[TT_.RECEPTION_NO] || '').trim();
  if (receptionNo) return 'participant';

  if (orderValue) return 'section';

  return 'unknown';
}

/**
 * 蓄積されたコースグループを出力行に追加する。
 *
 * 開始時刻 = 受付時間 + 30分（5分切り上げ）
 * 終了時刻 = ブロック共通（休憩/成績発表の開始時刻）
 *
 * @param {Array.<Array.<string>>} outputRows 出力行配列（in-place追加）
 * @param {string|null} courseName コース名
 * @param {string[]} orders 演奏順の配列
 * @param {Date|null} receptionDate 受付時間（Dateオブジェクト）
 * @param {string} blockEnd ブロック終了時間
 * @private
 */
function flushCourseGroup_(outputRows, courseName, orders, receptionDate, blockEnd) {
  if (!courseName || orders.length === 0) return;

  var rangeStr;
  if (orders.length === 1) {
    rangeStr = orders[0];
  } else {
    rangeStr = orders[0] + '〜' + orders[orders.length - 1];
  }

  var receptionTimeStr = schedFormatTime_(ceilTo5Min_(receptionDate));
  var startTime = schedAddMinutes_(receptionDate, 30);
  var startTimeStr = schedFormatTime_(ceilTo5Min_(startTime));

  outputRows.push([
    courseName,       // A: コース名
    rangeStr,         // B: 参加番号の範囲
    receptionTimeStr, // C: 受付時間（5分切り上げ）
    startTimeStr,     // D: 開始時間（受付+30分、5分切り上げ）
    blockEnd,         // E: 終了時間（ブロック共通）
    '',               // F: 備考
  ]);
}

// ===========================================================================
// データ転記
// ===========================================================================

/**
 * 日程表シートにタイムテーブルデータを転記する。
 *
 * TEMPLATE_日程表の構造:
 * - A8:F8 = ヘッダー（演奏順/参加番号/受付時間/開始時間/終了時間/備考）
 * - A9:F38 = データ行（30行のプレースホルダ）
 * - A40:A46 = 注意事項
 * - A48:F51 = 事務局連絡先
 *
 * フッター（注意事項・事務局連絡先）を保持するため、
 * 行の挿入/削除でデータ領域のサイズを調整する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet 日程表シート
 * @param {Array.<Array.<*>>} timetableRows タイムテーブルのデータ行
 * @private
 */
function writeScheduleData_(sheet, timetableRows) {
  var DATA_START_ROW = 9;
  var DATA_COLS = 6;
  var TEMPLATE_DATA_ROWS = 30;

  var outputRows = aggregateTimetableForSchedule_(timetableRows);

  if (outputRows.length === 0) return;

  var needed = outputRows.length;

  // テンプレートのデータ領域（30行）とのサイズ差を調整し、フッターを保持する
  if (needed > TEMPLATE_DATA_ROWS) {
    sheet.insertRowsAfter(
      DATA_START_ROW + TEMPLATE_DATA_ROWS - 1,
      needed - TEMPLATE_DATA_ROWS
    );
  } else if (needed < TEMPLATE_DATA_ROWS) {
    sheet.deleteRows(
      DATA_START_ROW + needed,
      TEMPLATE_DATA_ROWS - needed
    );
  }

  // データ領域をクリアして書き込み（罫線は保持）
  var dataRange = sheet.getRange(DATA_START_ROW, 1, needed, DATA_COLS);
  dataRange.clearContent();
  dataRange.setValues(outputRows);

  // 時刻列（C:受付時間, D:開始時間, E:終了時間）のフォーマット
  sheet.getRange(DATA_START_ROW, 3, needed, 3).setNumberFormat('H:mm');

  // セクション見出し行（部門名）を太字にする
  applySectionBoldFormatting_(sheet, outputRows, DATA_START_ROW);
}

/**
 * セクション見出し行（「〜部門 〜の部」）を太字にする。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet シート
 * @param {Array.<Array.<string>>} outputRows 出力データ
 * @param {number} startRow データ開始行
 * @private
 */
function applySectionBoldFormatting_(sheet, outputRows, startRow) {
  for (var i = 0; i < outputRows.length; i++) {
    var cellValue = String(outputRows[i][0] || '');
    if (cellValue.indexOf('部門') >= 0 && cellValue.indexOf('の部') >= 0) {
      sheet.getRange(startRow + i, 1, 1, 6).setFontWeight('bold');
    }
  }
}

// ===========================================================================
// TT_ 定数の参照（Timetable.js で定義済み）
// ===========================================================================

// Timetable.js で定義されている TT_ 定数を参照
// var TT_ = {
//   ORDER:          0,   // A
//   RECEPTION_TIME: 1,   // B
//   START_TIME:     2,   // C
//   END_TIME:       3,   // D
//   RECEPTION_NO:   4,   // E
//   NAME:           5,   // F
//   DIVISION:       6,   // G
//   CATEGORY:       7,   // H
//   COURSE:         8,   // I
//   PERF_MINUTES:   9,   // J
//   INTERVAL:       10,  // K
//   BREAK:          11,  // L
//   REMARKS:        12,  // M
// };

// ===========================================================================
// ミニテスト関数（開発・検証用）
// ===========================================================================

function test_generateSchedule() {
  var result = generateSchedule();
  Logger.log('=== test_generateSchedule 完了 ===');
  Logger.log('ファイル名: ' + result.fileName);
  Logger.log('ファイルID: ' + result.fileId);
  Logger.log('URL: ' + result.fileUrl);
}

function test_getCompetitionData() {
  var data = getCompetitionData_();
  Logger.log('=== test_getCompetitionData ===');
  Logger.log('大会回数: ' + data.number);
}

function test_getVenueData() {
  var settings = getSettings();
  var data = getVenueData_(settings['会場名']);
  Logger.log('=== test_getVenueData ===');
  Logger.log('ホール名: ' + data.hallName);
  Logger.log('住所: ' + data.address);
}

function test_getTimetableData() {
  var data = getTimetableData_();
  Logger.log('=== test_getTimetableData ===');
  Logger.log('ヘッダー: ' + data.headers.join(', '));
  Logger.log('データ行数: ' + data.rows.length);
  if (data.rows.length > 0) {
    Logger.log('先頭行: ' + data.rows[0].join(', '));
  }
}
