/**
 * ParticipantList.js
 * 参加者受付名簿・参加者名簿の生成機能
 *
 * 手順書との対応: Step 17f
 *
 * 機能:
 * - TEMPLATE_参加者受付名簿 をコピーして部門別に差し込み生成
 * - TEMPLATE_参加者名簿 をコピーして部門別に差し込み生成
 * - 03_タイムテーブルの演奏順に従って参加者をソート
 * - 差し込みフィールド: {{大会回数}}, {{会場名}}, {{参加部門}}, {{開催日}}, {{ホール名}}, {{住所}}
 *
 * テンプレート取得方法:
 * - 00_設定の「03_審査テンプレートフォルダID」からフォルダを開く
 * - フォルダ内の「TEMPLATE_参加者受付名簿」「TEMPLATE_参加者名簿」を名前で検索
 *
 * 生成ファイル:
 *   部門数（課題曲/自由曲）× 2種（受付名簿 + 詳細名簿）
 *   例: 群馬県_課題曲_参加者受付名簿, 群馬県_課題曲_参加者名簿,
 *       群馬県_自由曲_参加者受付名簿, 群馬県_自由曲_参加者名簿
 */

/* eslint-disable no-unused-vars */

// ===========================================================================
// テンプレートのデータ開始行（1-based）
// ===========================================================================
var PL_DATA_START_ROW_ = 12;

// ===========================================================================
// メイン機能: generateParticipantDocuments()
// ===========================================================================

/**
 * 参加者受付名簿と参加者名簿を部門別に生成する。
 *
 * @returns {{files: Array.<{name: string, url: string}>}} 生成ファイル一覧
 */
function generateParticipantDocuments() {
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
      '02_テンプレフォルダのフォルダIDを入力してください。'
    );
  }

  var receptionTemplate = findTemplateFile_(
    templateFolderId, CONFIG.TEMPLATE_NAMES.PARTICIPANT_LIST
  );
  var detailTemplate = findTemplateFile_(
    templateFolderId, CONFIG.TEMPLATE_NAMES.PARTICIPANT_DETAIL
  );

  var competitionData = getCompetitionData_();
  var venueData = getVenueData_(venueName);

  var result = getParticipants();
  var participants = result.participants;
  var headerMap = result.headerMap;

  if (participants.length === 0) {
    throw new Error(
      '01_参加者一覧にデータがありません。\n' +
      'IMPORTRANGEの許可とデータの存在を確認してください。'
    );
  }

  var sorted = sortByTimetableOrder_(participants);

  var divisions = groupByDivision_(sorted);
  var divisionKeys = Object.keys(divisions);

  if (divisionKeys.length === 0) {
    throw new Error('参加者データに部門情報がありません。');
  }

  var venueFolder = getOrCreateVenueFolder_(venueName);
  var createdFiles = [];

  var meta = {
    competitionNumber: competitionData.number,
    venueName: venueName,
    eventDate: formatEventDate_(eventDate),
    hallName: venueData.hallName,
    address: venueData.address,
  };

  for (var i = 0; i < divisionKeys.length; i++) {
    var division = divisionKeys[i];
    var members = divisions[division];

    showProgress(
      '参加者名簿生成中… (' + (i + 1) + '/' + divisionKeys.length + ') ' + division
    );

    var receptionFile = generateReceptionList_(
      receptionTemplate, venueFolder, members, division, meta, headerMap
    );
    createdFiles.push(receptionFile);

    var detailFile = generateDetailedList_(
      detailTemplate, venueFolder, members, division, meta, headerMap
    );
    createdFiles.push(detailFile);
  }

  Logger.log('参加者名簿生成完了: ' + createdFiles.length + '件');
  return { files: createdFiles };
}

/**
 * 参加者受付名簿のみを部門別に生成する。
 *
 * @returns {{files: Array.<{name: string, url: string}>}} 生成ファイル一覧
 */
function generateReceptionDocuments() {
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
      '02_テンプレフォルダのフォルダIDを入力してください。'
    );
  }

  var receptionTemplate = findTemplateFile_(
    templateFolderId, CONFIG.TEMPLATE_NAMES.PARTICIPANT_LIST
  );

  var competitionData = getCompetitionData_();
  var venueData = getVenueData_(venueName);

  var result = getParticipants();
  var participants = result.participants;
  var headerMap = result.headerMap;

  if (participants.length === 0) {
    throw new Error(
      '01_参加者一覧にデータがありません。\n' +
      'IMPORTRANGEの許可とデータの存在を確認してください。'
    );
  }

  var sorted = sortByTimetableOrder_(participants);

  var divisions = groupByDivision_(sorted);
  var divisionKeys = Object.keys(divisions);

  if (divisionKeys.length === 0) {
    throw new Error('参加者データに部門情報がありません。');
  }

  var venueFolder = getOrCreateVenueFolder_(venueName);
  var createdFiles = [];

  var meta = {
    competitionNumber: competitionData.number,
    venueName: venueName,
    eventDate: formatEventDate_(eventDate),
    hallName: venueData.hallName,
    address: venueData.address,
  };

  for (var i = 0; i < divisionKeys.length; i++) {
    var division = divisionKeys[i];
    var members = divisions[division];

    showProgress(
      '参加者受付名簿生成中… (' + (i + 1) + '/' + divisionKeys.length + ') ' + division
    );

    var receptionFile = generateReceptionList_(
      receptionTemplate, venueFolder, members, division, meta, headerMap
    );
    createdFiles.push(receptionFile);
  }

  Logger.log('参加者受付名簿生成完了: ' + createdFiles.length + '件');
  return { files: createdFiles };
}

/**
 * 参加者名簿のみを部門別に生成する。
 *
 * @returns {{files: Array.<{name: string, url: string}>}} 生成ファイル一覧
 */
function generateDetailedDocuments() {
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
      '02_テンプレフォルダのフォルダIDを入力してください。'
    );
  }

  var detailTemplate = findTemplateFile_(
    templateFolderId, CONFIG.TEMPLATE_NAMES.PARTICIPANT_DETAIL
  );

  var competitionData = getCompetitionData_();
  var venueData = getVenueData_(venueName);

  var result = getParticipants();
  var participants = result.participants;
  var headerMap = result.headerMap;

  if (participants.length === 0) {
    throw new Error(
      '01_参加者一覧にデータがありません。\n' +
      'IMPORTRANGEの許可とデータの存在を確認してください。'
    );
  }

  var sorted = sortByTimetableOrder_(participants);

  var divisions = groupByDivision_(sorted);
  var divisionKeys = Object.keys(divisions);

  if (divisionKeys.length === 0) {
    throw new Error('参加者データに部門情報がありません。');
  }

  var venueFolder = getOrCreateVenueFolder_(venueName);
  var createdFiles = [];

  var meta = {
    competitionNumber: competitionData.number,
    venueName: venueName,
    eventDate: formatEventDate_(eventDate),
    hallName: venueData.hallName,
    address: venueData.address,
  };

  for (var i = 0; i < divisionKeys.length; i++) {
    var division = divisionKeys[i];
    var members = divisions[division];

    showProgress(
      '参加者名簿生成中… (' + (i + 1) + '/' + divisionKeys.length + ') ' + division
    );

    var detailFile = generateDetailedList_(
      detailTemplate, venueFolder, members, division, meta, headerMap
    );
    createdFiles.push(detailFile);
  }

  Logger.log('参加者名簿生成完了: ' + createdFiles.length + '件');
  return { files: createdFiles };
}

// ===========================================================================
// 受付名簿の生成
// ===========================================================================

/**
 * TEMPLATE_参加者受付名簿をコピーし、差し込みフィールドを置換してデータを転記する。
 *
 * テンプレート列構成 (A11:D11):
 *   A: コース / B: 番号(演奏順) / C: 名前 / D: フリガナ
 *
 * 参加種別（カテゴリ）は各セクションの1行上に見出しとして記載する。
 * イメージ: 「うた部門」「ピアノ部門」のようにカテゴリごとにセクション分け
 *
 * @param {GoogleAppsScript.Drive.File} templateFile テンプレート
 * @param {GoogleAppsScript.Drive.Folder} venueFolder 保存先
 * @param {Object[]} members 参加者配列（ソート済み）
 * @param {string} division 部門名
 * @param {Object} meta 差し込みデータ
 * @param {Object} headerMap ヘッダーマップ
 * @returns {{name: string, url: string}}
 * @private
 */
function generateReceptionList_(templateFile, venueFolder, members, division, meta, headerMap) {
  var fileName = CONFIG.FILE_PREFIX.LIST_RECEPTION + '_' + meta.venueName + '_参加者受付名簿_' + division;

  deleteExistingFile_(venueFolder, fileName);

  var newFile = templateFile.makeCopy(fileName, venueFolder);
  var newSs = SpreadsheetApp.openById(newFile.getId());
  var sheet = newSs.getSheets()[0];

  replacePlaceholders_(sheet, {
    competitionNumber: meta.competitionNumber,
    venueName: meta.venueName,
    division: division,
    eventDate: meta.eventDate,
    hallName: meta.hallName,
    address: meta.address,
  });

  if (members.length > 0) {
    var categoryGroups = groupByCategory_(members);
    var categoryKeys = Object.keys(categoryGroups);

    var currentRow = PL_DATA_START_ROW_;
    var numCols = 4;

    for (var c = 0; c < categoryKeys.length; c++) {
      var category = categoryKeys[c];
      var categoryMembers = categoryGroups[category];

      ensureRows_(sheet, currentRow, categoryMembers.length + 2);

      sheet.getRange(currentRow, 1).setValue(category + '部門');
      sheet.getRange(currentRow, 1).setFontWeight('bold');
      currentRow++;

      var dataRows = [];
      for (var m = 0; m < categoryMembers.length; m++) {
        var p = categoryMembers[m];
        dataRows.push([
          p.course || '',
          p.orderValue || p.order || (m + 1),
          p.name || '',
          p.furigana || '',
        ]);
      }

      sheet.getRange(currentRow, 1, dataRows.length, numCols).setValues(dataRows);
      currentRow += dataRows.length;

      currentRow++;
    }
  }

  Logger.log('参加者受付名簿生成: ' + fileName);
  return { name: fileName, url: newFile.getUrl() };
}

// ===========================================================================
// 詳細名簿の生成
// ===========================================================================

/**
 * TEMPLATE_参加者名簿をコピーし、差し込みフィールドを置換してデータを転記する。
 *
 * テンプレート列構成 (A12:G12):
 *   A: コース / B: 番号(演奏順) / C: 名前 / D: フリガナ
 *   E: 緊急連絡先 / F: 学年 / G: 指導者
 *
 * @param {GoogleAppsScript.Drive.File} templateFile テンプレート
 * @param {GoogleAppsScript.Drive.Folder} venueFolder 保存先
 * @param {Object[]} members 参加者配列（ソート済み）
 * @param {string} division 部門名
 * @param {Object} meta 差し込みデータ
 * @param {Object} headerMap ヘッダーマップ
 * @returns {{name: string, url: string}}
 * @private
 */
function generateDetailedList_(templateFile, venueFolder, members, division, meta, headerMap) {
  var fileName = CONFIG.FILE_PREFIX.LIST_DETAIL + '_' + meta.venueName + '_参加者名簿_' + division;

  deleteExistingFile_(venueFolder, fileName);

  var newFile = templateFile.makeCopy(fileName, venueFolder);
  var newSs = SpreadsheetApp.openById(newFile.getId());
  var sheet = newSs.getSheets()[0];

  replacePlaceholders_(sheet, {
    competitionNumber: meta.competitionNumber,
    venueName: meta.venueName,
    division: division,
    eventDate: meta.eventDate,
    hallName: meta.hallName,
    address: meta.address,
  });

  if (members.length > 0) {
    var PC = CONFIG.PARTICIPANT_COLUMNS;
    var dataRows = [];
    for (var m = 0; m < members.length; m++) {
      var p = members[m];
      var phoneRaw = p.rawRow
        ? getValueFromRow(p.rawRow, headerMap, PC.PHONE, false)
        : '';
      var phone = formatPhoneNumber_(phoneRaw);
      var instructor = p.rawRow
        ? getValueFromRow(p.rawRow, headerMap, PC.INSTRUCTOR, false)
        : '';

      dataRows.push([
        p.course || '',
        p.orderValue || p.order || (m + 1),
        p.name || '',
        p.furigana || '',
        phone,
        p.grade || '',
        instructor || '',
      ]);
    }

    var startRow = PL_DATA_START_ROW_;
    var numCols = 7;

    ensureRows_(sheet, startRow, dataRows.length);
    sheet.getRange(startRow, 5, dataRows.length, 1).setNumberFormat('@');
    sheet.getRange(startRow, 1, dataRows.length, numCols).setValues(dataRows);
  }

  Logger.log('参加者名簿生成: ' + fileName);
  return { name: fileName, url: newFile.getUrl() };
}

// ===========================================================================
// ソート・グルーピング
// ===========================================================================

/**
 * 03_タイムテーブルの演奏順で参加者をソートする。
 * タイムテーブルに存在しない参加者は末尾に追加する。
 *
 * @param {Object[]} participants getParticipants() の結果
 * @returns {Object[]} ソート済み参加者配列（order プロパティ付き）
 * @private
 */
function sortByTimetableOrder_(participants) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TIMETABLE);

  var orderMap = {};
  if (sheet && sheet.getLastRow() > 1) {
    var lastRow = sheet.getLastRow();
    var data = sheet.getRange(2, 1, lastRow - 1, 13).getValues();
    var orderCounter = 0;

    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      var orderValue = String(row[0] || '').trim();
      var receptionNo = String(row[4] || '').trim();

      if (!receptionNo) continue;
      if (orderValue === '＜休憩＞' || orderValue === '成績発表') continue;

      orderCounter++;
      orderMap[receptionNo] = {
        order: orderCounter,
        orderValue: orderValue,
      };
    }
  }

  var sorted = [];
  for (var j = 0; j < participants.length; j++) {
    var p = participants[j];
    var entry = orderMap[p.receptionNo];
    var clone = {
      receptionNo: p.receptionNo,
      name:        p.name,
      furigana:    p.furigana,
      division:    p.division,
      category:    p.category,
      course:      p.course,
      venue:       p.venue,
      grade:       p.grade,
      rawRow:      p.rawRow,
      order:       entry ? entry.order : 9999,
      orderValue:  entry ? entry.orderValue : '',
    };
    sorted.push(clone);
  }

  sorted.sort(function(a, b) {
    return a.order - b.order;
  });

  return sorted;
}

/**
 * 参加者配列を部門（課題曲/自由曲）でグループ分けする。
 *
 * @param {Object[]} participants ソート済み参加者配列
 * @returns {Object.<string, Object[]>} 部門名 → 参加者配列
 * @private
 */
function groupByDivision_(participants) {
  var groups = {};
  var groupOrder = [];

  for (var i = 0; i < participants.length; i++) {
    var p = participants[i];
    var division = p.division;
    if (!division) continue;

    if (!groups[division]) {
      groups[division] = [];
      groupOrder.push(division);
    }
    groups[division].push(p);
  }

  var ordered = {};
  for (var j = 0; j < groupOrder.length; j++) {
    ordered[groupOrder[j]] = groups[groupOrder[j]];
  }
  return ordered;
}

/**
 * 参加者配列をカテゴリ（うた/ピアノ等）でグループ分けする。
 * 出現順を維持する。
 *
 * @param {Object[]} participants 参加者配列
 * @returns {Object.<string, Object[]>} カテゴリ名 → 参加者配列
 * @private
 */
function groupByCategory_(participants) {
  var groups = {};
  var groupOrder = [];

  for (var i = 0; i < participants.length; i++) {
    var p = participants[i];
    var category = p.category || '不明';

    if (!groups[category]) {
      groups[category] = [];
      groupOrder.push(category);
    }
    groups[category].push(p);
  }

  var ordered = {};
  for (var j = 0; j < groupOrder.length; j++) {
    ordered[groupOrder[j]] = groups[groupOrder[j]];
  }
  return ordered;
}

/**
 * 電話番号を文字列として整形する。
 * 先頭の0が消えないように文字列として扱う。
 *
 * @param {*} value 電話番号（数値または文字列）
 * @returns {string} 整形済み電話番号
 * @private
 */
function formatPhoneNumber_(value) {
  if (value === null || value === undefined || value === '') {
    return '';
  }
  var s = String(value).trim();
  // 全角数字 → 半角（IMPORTRANGE 等で混在しうる）
  s = s.replace(/[０-９]/g, function (ch) {
    return String.fromCharCode(ch.charCodeAt(0) - 0xff10 + 0x30);
  });
  var digits = s.replace(/\D/g, '');
  if (!digits) return '';
  if (digits.charAt(0) === '0') return digits;
  // 先頭0が数値セルで落ちた 9桁・10桁を補完（日本の電話の一般的パターン）
  if (digits.length === 9 || digits.length === 10) {
    return '0' + digits;
  }
  return digits;
}

// ===========================================================================
// 差し込みフィールド置換
// ===========================================================================

/**
 * シート全体の差し込みフィールドを置換する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet シート
 * @param {Object} data 差し込みデータ
 * @private
 */
function replacePlaceholders_(sheet, data) {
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
          .replace(/\{\{大会回数\}\}/g, data.competitionNumber || '')
          .replace(/\{\{会場名\}\}/g, data.venueName || '')
          .replace(/\{\{参加部門\}\}/g, data.division || '')
          .replace(/\{\{開催日\}\}/g, data.eventDate || '')
          .replace(/\{\{ホール名\}\}/g, data.hallName || '')
          .replace(/\{\{住所\}\}/g, data.address || '');

        values[i][j] = cellValue;
      }
    }
  }

  range.setValues(values);
}

// ===========================================================================
// シートヘルパー
// ===========================================================================

/**
 * シートに必要な行数を確保する。
 * テンプレートのデータ行数が足りない場合に行を追加する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet シート
 * @param {number} startRow データ開始行（1-based）
 * @param {number} dataCount データ行数
 * @private
 */
function ensureRows_(sheet, startRow, dataCount) {
  var requiredLastRow = startRow + dataCount - 1;
  var currentMaxRow = sheet.getMaxRows();

  if (requiredLastRow > currentMaxRow) {
    sheet.insertRowsAfter(currentMaxRow, requiredLastRow - currentMaxRow);
  }
}

// ===========================================================================
// 指導者名簿生成
// ===========================================================================

/**
 * 指導者名簿を生成する。
 *
 * 処理フロー:
 *   1. 07_指導者一覧シートから指導者データを取得
 *   2. TEMPLATE_指導者名簿をコピーして差し込み
 *   3. 会場フォルダに保存
 *
 * 07_指導者一覧シートの列構成:
 *   A: 受付番号 / B: 動画受付番号 / C: 申込者区分 / D: 氏名（漢字）
 *   E: 氏名（フリガナ） / F: 電話番号 / G: 郵便番号 / H: 住所 / I: メールアドレス
 *
 * @returns {{fileName: string, fileUrl: string, instructorCount: number}}
 */
function generateInstructorListInternal_() {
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
      '02_テンプレフォルダのフォルダIDを入力してください。'
    );
  }

  // テンプレートファイルを取得
  var instructorTemplate = findTemplateFile_(
    templateFolderId, CONFIG.TEMPLATE_NAMES.INSTRUCTOR_LIST
  );

  var competitionData = getCompetitionData_();
  var venueData = getVenueData_(venueName);

  // 07_指導者一覧シートからデータを取得
  var instructors = getInstructorsFromSheet_();

  if (instructors.length === 0) {
    throw new Error(
      '07_指導者一覧にデータがありません。\n' +
      'IMPORTRANGEの許可とデータの存在を確認してください。'
    );
  }

  // 会場フォルダを取得
  var venueFolder = getOrCreateVenueFolder_(venueName);

  // ファイル名
  var fileName = CONFIG.FILE_PREFIX.LIST_INSTRUCTOR + '_' + venueName + '_指導者名簿';

  // 既存ファイルを削除
  deleteExistingFile_(venueFolder, fileName);

  // テンプレートをコピー
  var newFile = instructorTemplate.makeCopy(fileName, venueFolder);
  var newSs = SpreadsheetApp.openById(newFile.getId());
  var sheet = newSs.getSheets()[0];

  // 差し込みフィールドを置換
  var meta = {
    competitionNumber: competitionData.number,
    venueName: venueName,
    eventDate: formatEventDate_(eventDate),
    hallName: venueData.hallName,
    address: venueData.address,
  };
  replacePlaceholders_(sheet, meta);

  // データ行を作成
  // テンプレート列構成: A-B列=指導者（結合）, C-D列=電話番号（結合）
  // A列に指導者名、C列に電話番号を出力
  var dataRows = [];
  for (var i = 0; i < instructors.length; i++) {
    var inst = instructors[i];
    dataRows.push([
      inst.name,    // A列
      '',           // B列（結合セルのため空）
      inst.phone,   // C列
    ]);
  }

  // データ書き込み
  var startRow = PL_DATA_START_ROW_;
  var numCols = 3;

  ensureRows_(sheet, startRow, dataRows.length);
  // 先に C 列を文字列表示にし、setValues で 0 始まりが数値化されないようにする
  sheet.getRange(startRow, 3, dataRows.length, 1).setNumberFormat('@');
  sheet.getRange(startRow, 1, dataRows.length, numCols).setValues(dataRows);

  Logger.log('指導者名簿生成完了: ' + fileName + ' (' + instructors.length + '名)');

  return {
    fileName: fileName,
    fileUrl: newFile.getUrl(),
    instructorCount: instructors.length,
  };
}

/**
 * 07_指導者一覧シートから指導者データを取得する。
 *
 * 列構成:
 *   A: 受付番号 / B: 動画受付番号 / C: 申込者区分 / D: 氏名（漢字）
 *   E: 氏名（フリガナ） / F: 電話番号 / G: 郵便番号 / H: 住所 / I: メールアドレス
 *
 * @returns {Array.<{name: string, phone: string}>} 指導者データ配列
 * @private
 */
function getInstructorsFromSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.INSTRUCTORS);

  if (!sheet) {
    throw new Error(
      CONFIG.SHEET_NAMES.INSTRUCTORS + ' シートが見つかりません。\n' +
      '運営管理シートに「07_指導者一覧」シートを追加してください。'
    );
  }

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return [];
  }

  // ヘッダー行を取得して列インデックスを特定
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var nameCol = -1;
  var phoneCol = -1;

  for (var h = 0; h < headers.length; h++) {
    var header = String(headers[h] || '').trim();
    if (header === '氏名（漢字）' || header === '氏名' || header === '指導者名') {
      nameCol = h;
    }
    if (header === '電話番号') {
      phoneCol = h;
    }
  }

  // ヘッダーが見つからない場合はデフォルト位置を使用
  // D列(3) = 氏名（漢字）, F列(5) = 電話番号
  if (nameCol === -1) nameCol = 3;
  if (phoneCol === -1) phoneCol = 5;

  var data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  var instructors = [];
  var seenInstructorKeys = {};

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var name = String(row[nameCol] || '').trim();
    var phone = formatPhoneNumber_(row[phoneCol]);

    // 氏名が空の行はスキップ
    if (!name) continue;

    // 【修正場所】指導者名簿生成の重複排除。
    // 07_指導者一覧に同じ指導者が複数行ある場合、氏名+電話番号が同じ行は1件だけ出力する。
    // 同姓同名でも電話番号が違う場合は別人の可能性があるため残す。
    var instructorKey = name + '|' + phone;
    if (seenInstructorKeys[instructorKey]) continue;
    seenInstructorKeys[instructorKey] = true;

    instructors.push({
      name: name,
      phone: phone,
    });
  }

  return instructors;
}
