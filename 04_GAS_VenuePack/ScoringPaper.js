/**
 * ScoringPaper.js
 * 審査員用採点用紙生成機能
 *
 * 手順書との対応: Step 17g
 *
 * 機能:
 * - 02_審査員一覧の審査員ごとに1ファイルを生成
 * - ファイル内にはタイムテーブルの演奏順ごとに1シート
 * - TEMPLATEシートをコピーし、差し込みフィールドを置換
 *
 * テンプレート構造 (TEMPLATE_審査員用採点用紙):
 *   - 「TEMPLATE」シートを1枚持つ
 *   - A1: 第{{大会回数}}回 日本ミューズ音楽コンクール {{会場名}}会場
 *   - A2: 審査員 {{審査員名}} 先生
 *   - A3: {{参加部門}} / B3: {{参加種別}} / C3: {{コース}}
 *   - A10-A12: {{採点項目1〜3}}
 *   - C10-C12: {{加減点範囲1〜3}}
 *   - E14: 基準点 {{基準点}}
 *
 * ■ ミニテスト手順
 *   テスト用運営管理シート（群馬県）で以下を実行:
 *
 *   1) 00_設定の「03_審査テンプレートフォルダID」が設定されていることを確認
 *   2) 02_審査員一覧に審査員名が入力されていることを確認
 *   3) 03_タイムテーブルにデータがあることを確認
 *   4) メニュー > ミューズ > 審査員用採点用紙を生成
 *   5) 以下を検証:
 *      - 審査員数分のファイルが生成されていること
 *      - 各ファイルに演奏順の数だけシートがあること
 *      - 差し込みフィールドが全て置換されていること
 */

/* eslint-disable no-unused-vars */

// ===========================================================================
// メイン機能: generateScoringPaper()
// ===========================================================================

/**
 * 審査員用採点用紙を生成する。
 *
 * パフォーマンス最適化版:
 * 1. 正本ファイルを1つ作成（審査員名以外の差し込みを完了）
 * 2. 正本を審査員数分コピー
 * 3. 各ファイルで審査員名のみ置換
 * 4. 正本を削除
 *
 * これにより、シートコピー回数が「参加者数 × 審査員数」から「参加者数」に削減される。
 *
 * @returns {{files: Array.<{name: string, url: string}>}} 生成ファイル情報
 */
function generateScoringPaper() {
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

  var judgeNames = getJudgeNames();
  var participants = getParticipantsFromTimetable_();

  if (participants.length === 0) {
    throw new Error(
      '03_タイムテーブルに参加者データがありません。\n' +
      '先に「タイムスケジュール下書き生成」を実行してください。'
    );
  }

  var rules = getScoringRules();
  var competitionData = getCompetitionData_();
  var templateFile = findTemplateFile_(templateFolderId, CONFIG.TEMPLATE_NAMES.SCORING_PAPER);
  var venueFolder = getOrCreateVenueFolder_(venueName);

  // Phase 1: 正本ファイルを作成（審査員名は {{審査員名}} のまま）
  showProgress('正本ファイルを作成中…', 30);
  var masterFileName = '_MASTER_採点用紙_' + venueName;
  deleteExistingFile_(venueFolder, masterFileName);

  var masterFile = templateFile.makeCopy(masterFileName, venueFolder);
  var masterSs = SpreadsheetApp.openById(masterFile.getId());

  buildScoringPaperSheets_(masterSs, participants, rules, {
    competitionNumber: competitionData.number,
    venueName: venueName,
    judgeName: '{{審査員名}}',  // プレースホルダーのまま
  });

  // Phase 2: 正本を審査員数分コピーし、審査員名のみ置換
  var createdFiles = [];
  for (var j = 0; j < judgeNames.length; j++) {
    var judgeName = judgeNames[j];
    var fileName = CONFIG.FILE_PREFIX.SCORING_PAPER + '_' + venueName + '_審査員用採点用紙_' + judgeName;

    showProgress(
      '審査員用ファイルをコピー中… (' + (j + 1) + '/' + judgeNames.length + ') ' + judgeName,
      30
    );

    deleteExistingFile_(venueFolder, fileName);

    var newFile = masterFile.makeCopy(fileName, venueFolder);
    var ss = SpreadsheetApp.openById(newFile.getId());

    // 全シートで審査員名のみ置換
    replaceJudgeNameInAllSheets_(ss, judgeName);

    createdFiles.push({
      name: fileName,
      url: newFile.getUrl(),
    });
  }

  // Phase 3: 正本ファイルを削除
  masterFile.setTrashed(true);

  Logger.log('審査員用採点用紙生成完了: ' + createdFiles.length + ' ファイル');

  return { files: createdFiles };
}

/**
 * スプレッドシート内の全シートで {{審査員名}} を置換する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss スプレッドシート
 * @param {string} judgeName 審査員名
 * @private
 */
function replaceJudgeNameInAllSheets_(ss, judgeName) {
  var sheets = ss.getSheets();
  var placeholder = '{{審査員名}}';

  for (var i = 0; i < sheets.length; i++) {
    var sheet = sheets[i];
    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    if (lastRow === 0 || lastCol === 0) continue;

    var range = sheet.getRange(1, 1, lastRow, lastCol);
    var values = range.getValues();
    var changed = false;

    for (var r = 0; r < values.length; r++) {
      for (var c = 0; c < values[r].length; c++) {
        var cellValue = values[r][c];
        if (cellValue === '' || cellValue === null || cellValue === undefined) continue;

        var cellStr = String(cellValue);
        if (cellStr.indexOf(placeholder) >= 0) {
          values[r][c] = cellStr.split(placeholder).join(judgeName);
          changed = true;
        }
      }
    }

    if (changed) {
      range.setValues(values);
    }
  }
}

// ===========================================================================
// シート生成ロジック
// ===========================================================================

/**
 * 1つの採点用紙ファイル内に演奏順ごとのシートを生成する。
 *
 * パフォーマンス最適化:
 * - 全シートを先にコピーしてから、一括で置換処理を行う
 * - シート並び替えを効率化
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss スプレッドシート
 * @param {Object[]} participants 参加者配列（getParticipantsFromTimetable_の結果）
 * @param {Object[]} rules 採点ルール配列（getScoringRulesの結果）
 * @param {Object} meta メタ情報 {competitionNumber, venueName, judgeName}
 * @private
 */
function buildScoringPaperSheets_(ss, participants, rules, meta) {
  var templateSheet = ss.getSheetByName('TEMPLATE');
  if (!templateSheet) {
    throw new Error(
      'TEMPLATE_審査員用採点用紙に「TEMPLATE」シートが見つかりません。\n' +
      'テンプレートファイルに「TEMPLATE」という名前のシートが必要です。'
    );
  }

  // Phase 1: 全シートを一括コピー（シート名と参加者情報を記録）
  var sheetDataList = [];
  for (var i = 0; i < participants.length; i++) {
    var p = participants[i];

    // リサイタル部門はスキップ（採点用紙不要）
    if (p.division === 'リサイタル') {
      continue;
    }

    var sheetName = String(p.order);
    var newSheet = templateSheet.copyTo(ss);
    newSheet.setName(sheetName);

    var rule = findScoringRuleFlexible_(rules, p.division, p.category, p.course);
    var replacements = buildReplacements_(p, rule, meta);

    sheetDataList.push({
      sheet: newSheet,
      replacements: replacements,
      order: p.order,
    });
  }

  // Phase 2: TEMPLATEシートを削除（先に削除して処理対象から外す）
  ss.deleteSheet(templateSheet);

  // Phase 3: 全シートの置換処理を一括実行
  for (var j = 0; j < sheetDataList.length; j++) {
    replacePaperPlaceholders_(sheetDataList[j].sheet, sheetDataList[j].replacements);
  }

  // Phase 4: シートを演奏順（数値）で並び替え（最適化版）
  sortSheetsByOrderOptimized_(ss, sheetDataList);
}

/**
 * プレースホルダー置換用のマッピングを構築する。
 *
 * @param {Object} participant 参加者オブジェクト
 * @param {Object|null} rule 採点ルール（見つからない場合null）
 * @param {Object} meta メタ情報
 * @returns {Object.<string, string>} プレースホルダー → 置換値
 * @private
 */
function buildReplacements_(participant, rule, meta) {
  var items = rule ? rule.scoringItems : [];
  var ranges = rule ? rule.scoreRanges : [];

  return {
    '{{大会回数}}': meta.competitionNumber || '',
    '{{会場名}}':   meta.venueName || '',
    '{{審査員名}}': meta.judgeName || '',
    '{{演奏順}}':   participant.order || '',
    '{{参加部門}}': participant.division || '',
    '{{参加種別}}': participant.category || '',
    '{{コース}}':   participant.course || '',
    '{{採点項目1}}': items[0] || '',
    '{{採点項目2}}': items[1] || '',
    '{{採点項目3}}': items[2] || '',
    '{{加減点範囲1}}': ranges[0] || '',
    '{{加減点範囲2}}': ranges[1] || '',
    '{{加減点範囲3}}': ranges[2] || '',
    '{{基準点}}':     rule ? String(rule.baseScore) : '',
  };
}

/**
 * シート内の全セルからプレースホルダーを検索・置換する。
 *
 * パフォーマンス最適化:
 * - プレースホルダーのキー配列を事前に作成
 * - 文字列結合を最小化
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet シート
 * @param {Object.<string, string>} replacements プレースホルダー → 置換値
 * @private
 */
function replacePaperPlaceholders_(sheet, replacements) {
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow === 0 || lastCol === 0) return;

  var range = sheet.getRange(1, 1, lastRow, lastCol);
  var values = range.getValues();
  var changed = false;

  // キー配列を事前に作成（ループ内で毎回 Object.keys を呼ばない）
  var keys = Object.keys(replacements);
  var keyCount = keys.length;

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    for (var j = 0; j < row.length; j++) {
      var cellValue = row[j];
      if (cellValue === '' || cellValue === null || cellValue === undefined) continue;

      var cellStr = String(cellValue);
      if (cellStr.indexOf('{{') < 0) continue;

      var newValue = cellStr;
      for (var k = 0; k < keyCount; k++) {
        var key = keys[k];
        if (newValue.indexOf(key) >= 0) {
          newValue = newValue.split(key).join(replacements[key]);
        }
      }

      if (newValue !== cellStr) {
        values[i][j] = newValue;
        changed = true;
      }
    }
  }

  if (changed) {
    range.setValues(values);
  }
}

// ===========================================================================
// 採点ルール検索（柔軟マッチング）
// ===========================================================================

/**
 * 採点ルールを柔軟に検索する。
 *
 * 検索順:
 * 1. 完全一致（division + category + course）
 * 2. category無視（division + course）-- リサイタル部門等で参加種別が空の場合
 * 3. マッチなし → null
 *
 * @param {Object[]} rules getScoringRules() の結果
 * @param {string} division 参加部門
 * @param {string} category 参加種別
 * @param {string} course コース名
 * @returns {Object|null} ルールオブジェクト
 * @private
 */
function findScoringRuleFlexible_(rules, division, category, course) {
  var exact = findScoringRule(rules, division, category, course);
  if (exact) return exact;

  if (!category) {
    for (var i = 0; i < rules.length; i++) {
      var r = rules[i];
      if (r.division === division && r.course === course) {
        return r;
      }
    }
  }

  return null;
}

// ===========================================================================
// シート並び替え
// ===========================================================================

/**
 * スプレッドシート内のシートを演奏順（数値）で昇順に並び替える。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss スプレッドシート
 * @private
 * @deprecated sortSheetsByOrderOptimized_ を使用してください
 */
function sortSheetsByOrder_(ss) {
  var sheets = ss.getSheets();

  var indices = [];
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName();
    var num = parseInt(name, 10);
    indices.push({
      sheet: sheets[i],
      order: isNaN(num) ? 9999 : num,
    });
  }

  indices.sort(function(a, b) { return a.order - b.order; });

  for (var j = 0; j < indices.length; j++) {
    ss.setActiveSheet(indices[j].sheet);
    ss.moveActiveSheet(j + 1);
  }
}

/**
 * シートを演奏順で並び替える（最適化版）。
 *
 * 既にシート情報を持っている場合は再取得せずに並び替える。
 * setActiveSheet を使わず、直接 moveActiveSheet を呼び出す。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss スプレッドシート
 * @param {Array.<{sheet: GoogleAppsScript.Spreadsheet.Sheet, order: number}>} sheetDataList シート情報配列
 * @private
 */
function sortSheetsByOrderOptimized_(ss, sheetDataList) {
  // 演奏順でソート
  sheetDataList.sort(function(a, b) { return a.order - b.order; });

  // 並び替え実行
  for (var i = 0; i < sheetDataList.length; i++) {
    var sheet = sheetDataList[i].sheet;
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(i + 1);
  }
}

// ===========================================================================
// ミニテスト関数（開発・検証用）
// ===========================================================================

function test_generateScoringPaper() {
  var result = generateScoringPaper();
  Logger.log('=== test_generateScoringPaper 完了 ===');
  Logger.log('生成ファイル数: ' + result.files.length);
  for (var i = 0; i < result.files.length; i++) {
    Logger.log('  ' + result.files[i].name + ' -> ' + result.files[i].url);
  }
}
