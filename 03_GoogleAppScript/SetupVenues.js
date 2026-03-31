/**
 * SetupVenues.js
 * 全会場の運営管理シートを一括生成する
 *
 * 実行場所: {年度}年度/02_運営管理/00_申し込み管理シート
 * 手順書との対応: 10-4-1
 *
 * 処理フロー:
 *   1. 「設定」シートから各フォルダID・年度を取得
 *   2. 「会場マスタ」シートから会場名一覧を取得
 *   3. 03_審査テンプレート/ から「00_運営管理シート」を名前で検索
 *   4. 会場名に「動画」が含まれるかで振り分け:
 *      - 「動画」を含む → 30_動画審査フォルダ
 *      - それ以外 → 10_会場審査フォルダ
 *   5. 結果をダイアログで表示
 */

/* eslint-disable no-unused-vars */

/**
 * 全会場の運営管理シートを一括セットアップする。
 * カスタムメニュー「ミューズ管理」から呼び出される。
 *
 * 会場名に「動画」が含まれるかで、以下のフォルダに振り分ける:
 *   - 「動画」を含む → 30_動画審査フォルダ
 *   - それ以外 → 10_会場審査フォルダ
 */
function setupAllVenues() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // --- 1. 設定値の取得 ---
  var settingsSheet = ss.getSheetByName('設定');
  if (!settingsSheet) {
    ui.alert('エラー', '「設定」シートが見つかりません。\nシート名が正しいか確認してください。', ui.ButtonSet.OK);
    return;
  }

  var templateFolderRaw = getSettingValue_(settingsSheet, '03_審査テンプレートフォルダID');
  var venueFolderRaw    = getSettingValue_(settingsSheet, '10_会場審査フォルダID');
  var videoFolderRaw    = getSettingValue_(settingsSheet, '30_動画審査フォルダID');
  var templateFolderID = extractDriveFileIdFromSetting_(templateFolderRaw) || templateFolderRaw;
  var venueFolderID    = extractDriveFileIdFromSetting_(venueFolderRaw) || venueFolderRaw;
  var videoFolderID    = extractDriveFileIdFromSetting_(videoFolderRaw) || videoFolderRaw;
  var year             = getSettingValue_(settingsSheet, '年度');
  var dbId             = ss.getId();

  var missingKeys = [];
  if (!templateFolderRaw) missingKeys.push('03_審査テンプレートフォルダID');
  if (!venueFolderRaw)    missingKeys.push('10_会場審査フォルダID');
  if (!videoFolderRaw)    missingKeys.push('30_動画審査フォルダID');
  if (!year)             missingKeys.push('年度');

  if (missingKeys.length > 0) {
    ui.alert(
      'エラー',
      '「設定」シートに以下の値が入力されていません:\n・' + missingKeys.join('\n・') +
      '\n\n設定シートに値を入力してから再実行してください。',
      ui.ButtonSet.OK
    );
    return;
  }

  // --- 2. 会場マスタから会場名一覧を取得 ---
  var venueSheet = ss.getSheetByName('会場マスタ');
  if (!venueSheet) {
    ui.alert('エラー', '「会場マスタ」シートが見つかりません。', ui.ButtonSet.OK);
    return;
  }

  var lastRow = venueSheet.getLastRow();
  if (lastRow < 2) {
    ui.alert('エラー', '「会場マスタ」シートに会場データがありません。\n2行目以降にデータを入力してください。', ui.ButtonSet.OK);
    return;
  }

  var lastCol = venueSheet.getLastColumn();
  var headerRow = venueSheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var venueNameCol = findColumnIndex_(headerRow, ['会場名', '会場']);

  if (venueNameCol === -1) {
    ui.alert('エラー', '「会場マスタ」に「会場名」列が見つかりません。', ui.ButtonSet.OK);
    return;
  }

  var dataRange = venueSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  var venueList = [];
  var videoList = [];

  for (var i = 0; i < dataRange.length; i++) {
    var row = dataRange[i];
    var venueName = String(row[venueNameCol] || '').trim();

    if (!venueName) continue;

    if (venueName.indexOf('動画') >= 0) {
      videoList.push(venueName);
    } else {
      venueList.push(venueName);
    }
  }

  if (venueList.length === 0 && videoList.length === 0) {
    ui.alert('エラー', '「会場マスタ」に有効な会場データがありません。', ui.ButtonSet.OK);
    return;
  }

  // --- 3. テンプレートフォルダから 00_運営管理シート を取得 ---
  var templateFolder;
  try {
    templateFolder = DriveApp.getFolderById(templateFolderID);
  } catch (e) {
    ui.alert(
      'エラー',
      '03_審査テンプレートフォルダを開けませんでした。\n' +
      '設定シートの「03_審査テンプレートフォルダID」が正しいか確認してください。\n\n' +
      'フォルダID/URL: ' + templateFolderRaw + '\n詳細: ' + e.message,
      ui.ButtonSet.OK
    );
    return;
  }

  var templateFiles = templateFolder.getFilesByName('00_運営管理シート');
  if (!templateFiles.hasNext()) {
    ui.alert(
      'エラー',
      '03_審査テンプレートフォルダに「00_運営管理シート」が見つかりません。\n' +
      'テンプレートフォルダ内のファイル名を確認してください。',
      ui.ButtonSet.OK
    );
    return;
  }
  var templateFile = templateFiles.next();

  var venueFolder;
  try {
    venueFolder = DriveApp.getFolderById(venueFolderID);
  } catch (e) {
    ui.alert(
      'エラー',
      '10_会場審査フォルダを開けませんでした。\n' +
      '設定シートの「10_会場審査フォルダID」が正しいか確認してください。\n\n' +
      'フォルダID/URL: ' + venueFolderRaw + '\n詳細: ' + e.message,
      ui.ButtonSet.OK
    );
    return;
  }

  var videoFolder;
  try {
    videoFolder = DriveApp.getFolderById(videoFolderID);
  } catch (e) {
    ui.alert(
      'エラー',
      '30_動画審査フォルダを開けませんでした。\n' +
      '設定シートの「30_動画審査フォルダID」が正しいか確認してください。\n\n' +
      'フォルダID/URL: ' + videoFolderRaw + '\n詳細: ' + e.message,
      ui.ButtonSet.OK
    );
    return;
  }

  // --- 実行確認 ---
  var confirmMsg = '以下の運営管理シートを作成します:\n\n';
  if (venueList.length > 0) {
    confirmMsg += '【10_会場審査】' + venueList.length + '件\n';
    confirmMsg += venueList.map(function(v) { return '  ・' + v; }).join('\n') + '\n\n';
  }
  if (videoList.length > 0) {
    confirmMsg += '【30_動画審査】' + videoList.length + '件\n';
    confirmMsg += videoList.map(function(v) { return '  ・' + v; }).join('\n') + '\n\n';
  }
  confirmMsg += '実行しますか？';

  var confirm = ui.alert('全会場一括セットアップ', confirmMsg, ui.ButtonSet.OK_CANCEL);
  if (confirm !== ui.Button.OK) return;

  // --- 4. 会場ごとにフォルダ作成 → テンプレートコピー → 設定値入力 ---
  var results = [];
  var errors = [];
  var totalCount = venueList.length + videoList.length;
  var currentCount = 0;

  // 会場審査の処理
  for (var j = 0; j < venueList.length; j++) {
    currentCount++;
    var venueName = venueList[j];
    var result = setupSingleVenue_(
      ss, templateFile, venueFolder, venueName, year, dbId, templateFolderRaw, currentCount, totalCount
    );
    if (result.success) {
      results.push('✓ [会場] ' + venueName + ' → ' + result.fileName);
    } else if (result.skipped) {
      results.push('⚠ [会場] ' + venueName + ' → 既存ファイルあり（スキップ）');
    } else {
      errors.push('[会場] ' + venueName + ': ' + result.error);
    }
  }

  // 動画審査の処理
  for (var k = 0; k < videoList.length; k++) {
    currentCount++;
    var videoVenueName = videoList[k];
    var videoResult = setupSingleVenue_(
      ss, templateFile, videoFolder, videoVenueName, year, dbId, templateFolderRaw, currentCount, totalCount
    );
    if (videoResult.success) {
      results.push('✓ [動画] ' + videoVenueName + ' → ' + videoResult.fileName);
    } else if (videoResult.skipped) {
      results.push('⚠ [動画] ' + videoVenueName + ' → 既存ファイルあり（スキップ）');
    } else {
      errors.push('[動画] ' + videoVenueName + ': ' + videoResult.error);
    }
  }

  // --- 5. 結果表示 ---
  var msg = 'セットアップ完了:\n\n' + results.join('\n');
  if (errors.length > 0) {
    msg += '\n\n【エラー】\n' + errors.join('\n');
  }
  ui.alert('結果', msg, ui.ButtonSet.OK);
}

// ===========================================================================
// ヘルパー関数
// ===========================================================================

/**
 * 単一会場の運営管理シートをセットアップする。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss 申し込み管理シート
 * @param {GoogleAppsScript.Drive.File} templateFile テンプレートファイル
 * @param {GoogleAppsScript.Drive.Folder} parentFolder 保存先親フォルダ
 * @param {string} venueName 会場名
 * @param {string} year 年度
 * @param {string} dbId 申し込み管理シートのID
 * @param {string} templateFolderID テンプレートフォルダ（設定に記録する URL または ID）
 * @param {number} current 現在の処理番号
 * @param {number} total 全体の処理数
 * @returns {{success: boolean, skipped: boolean, fileName: string, error: string}}
 * @private
 */
function setupSingleVenue_(ss, templateFile, parentFolder, venueName, year, dbId, templateFolderID, current, total) {
  try {
    ss.toast(venueName + ' をセットアップ中… (' + current + '/' + total + ')', 'セットアップ', 30);

    var subFolder = getOrCreateSubFolder_(parentFolder, venueName);
    var fileName = '00_' + venueName + '_運営管理シート_' + year;

    var existingFiles = subFolder.getFilesByName(fileName);
    if (existingFiles.hasNext()) {
      return { success: false, skipped: true, fileName: fileName, error: '' };
    }

    var copy = templateFile.makeCopy(fileName, subFolder);
    var copySS = SpreadsheetApp.openById(copy.getId());
    var settSheet = copySS.getSheetByName('00_設定');

    if (settSheet) {
      setSettingValue_(settSheet, '会場名', venueName);
      setSettingValue_(settSheet, '申し込み管理シートファイルID', dbId);
      setSettingValue_(settSheet, '03_審査テンプレートフォルダID', templateFolderID);
    } else {
      return { success: false, skipped: false, fileName: fileName, error: 'コピー先に「00_設定」シートが見つかりません' };
    }

    return { success: true, skipped: false, fileName: fileName, error: '' };
  } catch (e) {
    Logger.log('setupSingleVenue_ エラー [' + venueName + ']: ' + e.message + '\n' + e.stack);
    return { success: false, skipped: false, fileName: '', error: e.message };
  }
}

/**
 * ヘッダー行から指定の列名を検索し、列インデックス（0-based）を返す。
 *
 * @param {Array.<*>} headerRow ヘッダー行の配列
 * @param {string[]} candidates 列名の候補リスト
 * @returns {number} 列インデックス（0-based）。見つからなければ -1
 * @private
 */
function findColumnIndex_(headerRow, candidates) {
  for (var i = 0; i < headerRow.length; i++) {
    var header = String(headerRow[i] || '').trim();
    for (var j = 0; j < candidates.length; j++) {
      if (header === candidates[j]) {
        return i;
      }
    }
  }
  return -1;
}

/**
 * 設定シート（A列=キー, B列=値）から指定キーの値を取得する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet 設定シート
 * @param {string} key 検索するキー名
 * @returns {string} 値（trim済み）。見つからなければ空文字
 * @private
 */
function getSettingValue_(sheet, key) {
  var lastRow = sheet.getLastRow();
  if (lastRow === 0) return '';

  var data = sheet.getRange(1, 1, lastRow, 2).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0] || '').trim() === key) {
      return String(data[i][1] || '').trim();
    }
  }
  return '';
}

/**
 * 設定セルの共有 URL または純 ID から Drive のファイル・フォルダ ID を取り出す。
 * @param {string} raw
 * @returns {string}
 * @private
 */
function extractDriveFileIdFromSetting_(raw) {
  var s = String(raw || '').trim();
  if (!s) return '';
  var patterns = [
    /\/forms\/d\/([a-zA-Z0-9_-]+)/i,
    /\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/i,
    /\/document\/d\/([a-zA-Z0-9_-]+)/i,
    /\/presentation\/d\/([a-zA-Z0-9_-]+)/i,
    /\/file\/d\/([a-zA-Z0-9_-]+)/i,
    /\/folders\/([a-zA-Z0-9_-]+)/i,
    /[?&]id=([a-zA-Z0-9_-]+)/i
  ];
  for (var i = 0; i < patterns.length; i++) {
    var m = s.match(patterns[i]);
    if (m) return m[1];
  }
  if (!/[\/]/.test(s) && /^[a-zA-Z0-9_-]+$/.test(s)) return s;
  return '';
}

/**
 * 設定シート（A列=キー, B列=値）の指定キーに値をセットする。
 * キーが見つからなければ何もしない。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet 設定シート
 * @param {string} key 書き込み先のキー名
 * @param {*} value 書き込む値
 * @private
 */
function setSettingValue_(sheet, key, value) {
  var lastRow = sheet.getLastRow();
  if (lastRow === 0) return;

  var keys = sheet.getRange(1, 1, lastRow, 1).getValues();
  for (var i = 0; i < keys.length; i++) {
    if (String(keys[i][0] || '').trim() === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
}

/**
 * 設定シート（A列=キー, B列=値）。キーがあれば B を更新、なければ行を追加する。
 * setSettingValue_ と同じ運用方針で、テンプレコピー直後にキー行が未作成の場合に使う。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet 設定シート
 * @param {string} key A列のキー名
 * @param {*} value B列に書く値
 */
function setSettingValueOrAppend_(sheet, key, value) {
  var lastRow = sheet.getLastRow();
  var data = lastRow >= 1 ? sheet.getRange(1, 1, lastRow, 2).getValues() : [];
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0] || '').trim() === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

/**
 * 「設定」シートに、対象フォームの編集用 URL を B 列へ記録する。
 * canonicalEditKey は「参加申込Form編集用URL」または「動画URL送信Form編集用URL」。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} formId フォーム ID
 * @param {string} [canonicalEditKey] 省略時は参加申込用キー
 */
function writeCopiedFormIdToSignupSettings_(ss, formId, canonicalEditKey) {
  var id = String(formId || '').trim();
  if (!id) return;
  var key = canonicalEditKey || '参加申込Form編集用URL';
  var sheet = ss.getSheetByName('設定');
  if (!sheet) {
    Logger.log('writeCopiedFormIdToSignupSettings_: 「設定」シートがありません。');
    return;
  }
  var editUrl = 'https://docs.google.com/forms/d/' + id + '/edit';
  setSettingValueOrAppend_(sheet, key, editUrl);
}

/**
 * 親フォルダ内に指定名のサブフォルダを取得する。
 * 存在しなければ新規作成する。
 *
 * @param {GoogleAppsScript.Drive.Folder} parentFolder 親フォルダ
 * @param {string} folderName サブフォルダ名
 * @returns {GoogleAppsScript.Drive.Folder} サブフォルダ
 * @private
 */
function getOrCreateSubFolder_(parentFolder, folderName) {
  var folders = parentFolder.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  }
  return parentFolder.createFolder(folderName);
}
