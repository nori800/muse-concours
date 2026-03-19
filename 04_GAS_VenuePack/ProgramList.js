/**
 * ProgramList.js
 * 演奏曲目リスト生成機能
 *
 * 手順書との対応: Step 17o
 *
 * 機能:
 * - TEMPLATE_演奏曲目 をコピーして部門別に差し込み生成
 * - 03_タイムテーブルの演奏順に従って参加者をソート
 * - 自由曲の部のみ生成（課題曲は曲名固定のため不要）
 * - 差し込みフィールド: {{大会回数}}, {{会場名}}, {{参加部門}}
 *
 * テンプレート取得方法:
 * - 00_設定の「03_審査テンプレートフォルダID」からフォルダを開く
 * - フォルダ内の「TEMPLATE_演奏曲目」を名前で検索
 *
 * 生成ファイル:
 *   自由曲の部門数（ピアノ/うた）× 1ファイル
 *   例: 群馬県_演奏曲目_自由曲_ピアノ, 群馬県_演奏曲目_自由曲_うた
 */

/* eslint-disable no-unused-vars */

// ===========================================================================
// テンプレートのデータ開始行（1-based）
// ===========================================================================
var PROG_DATA_START_ROW_ = 8;

// ===========================================================================
// メイン機能: generateProgramListInternal_()
// ===========================================================================

/**
 * 演奏曲目リストを部門・種別ごとに生成する。
 *
 * @returns {{files: Array.<{name: string, url: string}>}} 生成ファイル一覧
 */
function generateProgramListInternal_() {
  var settings = getSettings();
  var venueName = settings['会場名'];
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

  var programTemplate = findTemplateFile_(
    templateFolderId, CONFIG.TEMPLATE_NAMES.PROGRAM
  );

  var competitionData = getCompetitionData_();

  var result = getParticipants();
  var participants = result.participants;
  var headerMap = result.headerMap;

  if (participants.length === 0) {
    throw new Error(
      '01_参加者一覧にデータがありません。\n' +
      'IMPORTRANGEの許可とデータの存在を確認してください。'
    );
  }

  var sorted = sortByTimetableOrderForProgram_(participants);

  // 自由曲のみフィルタ（課題曲は曲名固定のため不要）
  var jiyukyokuOnly = [];
  for (var i = 0; i < sorted.length; i++) {
    if (sorted[i].division === '自由曲') {
      jiyukyokuOnly.push(sorted[i]);
    }
  }

  if (jiyukyokuOnly.length === 0) {
    throw new Error(
      '自由曲の参加者がいません。\n' +
      '演奏曲目リストは自由曲の部のみ生成されます。'
    );
  }

  // 種別（ピアノ/うた）でグループ分け
  var categoryGroups = groupByCategoryForProgram_(jiyukyokuOnly);
  var categoryKeys = Object.keys(categoryGroups);

  if (categoryKeys.length === 0) {
    throw new Error('参加者データに種別情報がありません。');
  }

  var venueFolder = getOrCreateVenueFolder_(venueName);
  var createdFiles = [];

  var meta = {
    competitionNumber: competitionData.number,
    venueName: venueName,
  };

  for (var c = 0; c < categoryKeys.length; c++) {
    var category = categoryKeys[c];
    var members = categoryGroups[category];

    showProgress(
      '演奏曲目リスト生成中… (' + (c + 1) + '/' + categoryKeys.length + ') 自由曲 ' + category
    );

    var file = generateProgramFile_(
      programTemplate, venueFolder, members, category, meta, headerMap
    );
    createdFiles.push(file);
  }

  Logger.log('演奏曲目リスト生成完了: ' + createdFiles.length + '件');
  return { files: createdFiles };
}

// ===========================================================================
// 演奏曲目リストの生成
// ===========================================================================

/**
 * TEMPLATE_演奏曲目をコピーし、差し込みフィールドを置換してデータを転記する。
 *
 * テンプレート列構成 (A7:F7):
 *   A: 番号(演奏順) / B: 学年 / C: コース / D: 曲名 / E: 作曲者
 *
 * @param {GoogleAppsScript.Drive.File} templateFile テンプレート
 * @param {GoogleAppsScript.Drive.Folder} venueFolder 保存先
 * @param {Object[]} members 参加者配列（ソート済み）
 * @param {string} category 種別名（ピアノ/うた）
 * @param {Object} meta 差し込みデータ
 * @param {Object} headerMap ヘッダーマップ
 * @returns {{name: string, url: string}}
 * @private
 */
function generateProgramFile_(templateFile, venueFolder, members, category, meta, headerMap) {
  var fileName = CONFIG.FILE_PREFIX.LIST_PROGRAM + '_' + meta.venueName + '_演奏曲目_' + category;

  deleteExistingFile_(venueFolder, fileName);

  var newFile = templateFile.makeCopy(fileName, venueFolder);
  var newSs = SpreadsheetApp.openById(newFile.getId());
  var sheet = newSs.getSheets()[0];

  replaceProgramPlaceholders_(sheet, {
    competitionNumber: meta.competitionNumber,
    venueName: meta.venueName,
    division: '自由曲',
  });

  if (members.length > 0) {
    var PC = CONFIG.PARTICIPANT_COLUMNS;
    var dataRows = [];

    for (var m = 0; m < members.length; m++) {
      var p = members[m];

      var song = p.rawRow
        ? getValueFromRow(p.rawRow, headerMap, PC.SONG, false)
        : '';
      var composer = p.rawRow
        ? getValueFromRow(p.rawRow, headerMap, PC.COMPOSER, false)
        : '';

      dataRows.push([
        p.orderValue || p.order || (m + 1),
        p.grade || '',
        p.course || '',
        song || '',
        composer || '',
      ]);
    }

    var startRow = PROG_DATA_START_ROW_;
    var numCols = 5;

    ensureProgramRows_(sheet, startRow, dataRows.length);
    sheet.getRange(startRow, 1, dataRows.length, numCols).setValues(dataRows);
  }

  Logger.log('演奏曲目リスト生成: ' + fileName);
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
function sortByTimetableOrderForProgram_(participants) {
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
 * 参加者配列を種別（ピアノ/うた）でグループ分けする。
 * 出現順を維持する。
 *
 * @param {Object[]} participants 参加者配列
 * @returns {Object.<string, Object[]>} 種別名 → 参加者配列
 * @private
 */
function groupByCategoryForProgram_(participants) {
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
function replaceProgramPlaceholders_(sheet, data) {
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
          .replace(/\{\{参加部門\}\}/g, data.division || '');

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
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet シート
 * @param {number} startRow データ開始行（1-based）
 * @param {number} dataCount データ行数
 * @private
 */
function ensureProgramRows_(sheet, startRow, dataCount) {
  var requiredLastRow = startRow + dataCount - 1;
  var currentMaxRow = sheet.getMaxRows();

  if (requiredLastRow > currentMaxRow) {
    sheet.insertRowsAfter(currentMaxRow, requiredLastRow - currentMaxRow);
  }
}
