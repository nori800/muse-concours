/**
 * VideoScoringPaper.js
 * 動画審査用採点用紙生成機能
 *
 * 【既存機能との違い】
 * - 既存の ScoringPaper.js は「03_タイムテーブル」から参加者を取得
 * - 本ファイルは「01_参加者一覧」から動画審査参加者を直接取得
 * - 新規差し込み項目「{{動画受付番号}}」に対応
 *
 * 機能:
 * - 02_審査員一覧の審査員ごとに1ファイルを生成
 * - ファイル内には動画審査参加者ごとに1シート
 * - TEMPLATEシートをコピーし、差し込みフィールドを置換
 *
 * テンプレート構造 (TEMPLATE_審査員用採点用紙_動画審査用):
 *   - 「TEMPLATE」シートを1枚持つ
 *   - 差し込みフィールド:
 *     {{大会回数}}, {{会場名}}, {{審査員名}}, {{動画受付番号}},
 *     {{参加部門}}, {{参加種別}}, {{コース}},
 *     {{採点項目1〜3}}, {{加減点範囲1〜3}}, {{基準点}}
 *
 * ■ ミニテスト手順
 *   テスト用運営管理シート（群馬県）で以下を実行:
 *
 *   1) 00_設定の「03_審査テンプレートフォルダID」が設定されていることを確認
 *   2) 02_審査員一覧に審査員名が入力されていることを確認
 *   3) 01_参加者一覧に動画審査参加者データがあることを確認
 *   4) メニュー > ミューズ > 動画審査用採点用紙を生成
 *   5) 以下を検証:
 *      - 審査員数分のファイルが生成されていること
 *      - 各ファイルに動画審査参加者の数だけシートがあること
 *      - 差し込みフィールドが全て置換されていること
 *      - {{動画受付番号}}が正しく置換されていること
 */

/* eslint-disable no-unused-vars */

// ===========================================================================
// メイン機能: generateVideoScoringPaper()
// ===========================================================================

/**
 * 動画審査用採点用紙を生成する。
 *
 * 処理フロー:
 * 1. 設定・審査員名・参加者一覧（動画審査のみ）・採点ルール・大会データを取得
 * 2. 審査員ごとにループ:
 *    a. テンプレートファイルをコピー
 *    b. ファイル内の「TEMPLATE」シートを参加者ごとにコピー
 *    c. コピーしたシートの名前を動画受付番号に変更
 *    d. 差し込みフィールドを置換
 *    e. 元の「TEMPLATE」シートを削除
 *
 * @returns {{files: Array.<{name: string, url: string}>}} 生成ファイル情報
 */
function generateVideoScoringPaper() {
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
  var participants = getVideoParticipantsFromList_();

  if (participants.length === 0) {
    throw new Error(
      '01_参加者一覧に動画審査の参加者データがありません。\n' +
      '「審査・部門」列に「動画審査」を含む参加者が存在するか確認してください。'
    );
  }

  var rules = getScoringRules();
  var competitionData = getCompetitionData_();
  var templateFile = findTemplateFile_(templateFolderId, CONFIG.TEMPLATE_NAMES.VIDEO_SCORING_PAPER);
  var venueFolder = getOrCreateVenueFolder_(venueName);

  var createdFiles = [];

  for (var j = 0; j < judgeNames.length; j++) {
    var judgeName = judgeNames[j];
    var fileName = CONFIG.FILE_PREFIX.SCORING_PAPER + '_' + venueName + '_審査員用採点用紙_動画_' + judgeName;

    showProgress(
      '動画審査用採点用紙を生成中… (' + (j + 1) + '/' + judgeNames.length + ') ' + judgeName,
      30
    );

    deleteExistingFile_(venueFolder, fileName);

    var newFile = templateFile.makeCopy(fileName, venueFolder);
    var ss = SpreadsheetApp.openById(newFile.getId());

    buildVideoScoringPaperSheets_(ss, participants, rules, {
      competitionNumber: competitionData.number,
      venueName: venueName,
      judgeName: judgeName,
    });

    createdFiles.push({
      name: fileName,
      url: newFile.getUrl(),
    });
  }

  Logger.log('動画審査用採点用紙生成完了: ' + createdFiles.length + ' ファイル');

  return { files: createdFiles };
}

// ===========================================================================
// 参加者データ取得（01_参加者一覧から動画審査のみ）
// ===========================================================================

/**
 * 01_参加者一覧から動画審査の参加者データを取得する。
 *
 * タイムテーブルは使用せず、01_参加者一覧から直接取得する。
 * 「審査・部門」列が「動画審査」を含む参加者のみを抽出する。
 *
 * @returns {Object[]} 参加者オブジェクトの配列
 * @private
 */
function getVideoParticipantsFromList_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.PARTICIPANTS);

  if (!sheet) {
    throw new Error(
      CONFIG.SHEET_NAMES.PARTICIPANTS + ' シートが見つかりません。' +
      'テンプレートからコピーした運営管理シートを使用してください。'
    );
  }

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) {
    return [];
  }

  var headerMap = buildHeaderMap(sheet);
  var allData = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  var PC = CONFIG.PARTICIPANT_COLUMNS;

  var participants = [];
  for (var i = 0; i < allData.length; i++) {
    var row = allData[i];
    var receptionNo = getValueFromRow(row, headerMap, PC.RECEPTION_NO, false);
    if (!receptionNo) continue;

    // 審査・部門を取得してパース
    var rawDivision = getValueFromRow(row, headerMap, PC.DIVISION, false);
    var division = parseDivision(rawDivision);

    // 動画審査のみ抽出
    if (division !== '動画審査') continue;

    // 動画受付番号を取得
    var videoReceptionNo = getVideoReceptionNo_(row, headerMap);

    // コース列をパース
    var rawCourse = getValueFromRow(row, headerMap, PC.COURSE, false);
    var parsed = parseCourseColumn(rawCourse);

    // 参加種別列が独立している場合はそちらを優先
    var categoryDirect = getValueFromRow(row, headerMap, PC.CATEGORY, false);
    var category = categoryDirect || parsed.category;
    category = normalizeCategory(category);
    var course = parsed.course;

    participants.push({
      receptionNo:      receptionNo,
      videoReceptionNo: videoReceptionNo,
      name:             getValueFromRow(row, headerMap, PC.NAME, false),
      furigana:         getValueFromRow(row, headerMap, PC.FURIGANA, false),
      division:         division,
      category:         category,
      course:           course,
    });
  }

  // 動画受付番号でソート（空欄は末尾）
  participants.sort(function(a, b) {
    var aNum = a.videoReceptionNo || '';
    var bNum = b.videoReceptionNo || '';
    if (aNum === '' && bNum === '') return 0;
    if (aNum === '') return 1;
    if (bNum === '') return -1;
    return aNum.localeCompare(bNum, 'ja', { numeric: true });
  });

  return participants;
}

/**
 * 行データから動画受付番号を取得する。
 *
 * @param {Array.<*>} row データ行（0-based配列）
 * @param {Map.<string, number>} headerMap ヘッダーマップ
 * @returns {string} 動画受付番号（trim済み）
 * @private
 */
function getVideoReceptionNo_(row, headerMap) {
  var candidates = ['動画受付番号'];
  var col = getColByName(headerMap, candidates, false);
  if (!col) return '';
  return String(row[col - 1] || '').trim();
}

// ===========================================================================
// シート生成ロジック
// ===========================================================================

/**
 * 1つの動画審査用採点用紙ファイル内に参加者ごとのシートを生成する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss スプレッドシート
 * @param {Object[]} participants 参加者配列（getVideoParticipantsFromList_の結果）
 * @param {Object[]} rules 採点ルール配列（getScoringRulesの結果）
 * @param {Object} meta メタ情報 {competitionNumber, venueName, judgeName}
 * @private
 */
function buildVideoScoringPaperSheets_(ss, participants, rules, meta) {
  var templateSheet = ss.getSheetByName('TEMPLATE');
  if (!templateSheet) {
    throw new Error(
      'TEMPLATE_審査員用採点用紙_動画審査用に「TEMPLATE」シートが見つかりません。\n' +
      'テンプレートファイルに「TEMPLATE」という名前のシートが必要です。'
    );
  }

  for (var i = 0; i < participants.length; i++) {
    var p = participants[i];

    // リサイタル部門はスキップ（採点用紙不要）
    if (p.division === 'リサイタル') {
      continue;
    }

    // シート名は動画受付番号（空欄の場合は受付番号を使用）
    var sheetName = p.videoReceptionNo || p.receptionNo || String(i + 1);

    var newSheet = templateSheet.copyTo(ss);
    newSheet.setName(sheetName);

    var rule = findVideoScoringRuleFlexible_(rules, p.division, p.category, p.course);

    var replacements = buildVideoReplacements_(p, rule, meta);
    replaceVideoPaperPlaceholders_(newSheet, replacements);
  }

  ss.deleteSheet(templateSheet);

  // シートを動画受付番号で並び替え
  sortVideoSheetsByOrder_(ss);
}

/**
 * 動画審査用のプレースホルダー置換用マッピングを構築する。
 *
 * @param {Object} participant 参加者オブジェクト
 * @param {Object|null} rule 採点ルール（見つからない場合null）
 * @param {Object} meta メタ情報
 * @returns {Object.<string, string>} プレースホルダー → 置換値
 * @private
 */
function buildVideoReplacements_(participant, rule, meta) {
  var items = rule ? rule.scoringItems : [];
  var ranges = rule ? rule.scoreRanges : [];

  return {
    '{{大会回数}}':     meta.competitionNumber || '',
    '{{会場名}}':       meta.venueName || '',
    '{{審査員名}}':     meta.judgeName || '',
    '{{動画受付番号}}': participant.videoReceptionNo || '',
    '{{参加部門}}':     participant.division || '',
    '{{参加種別}}':     participant.category || '',
    '{{コース}}':       participant.course || '',
    '{{採点項目1}}':    items[0] || '',
    '{{採点項目2}}':    items[1] || '',
    '{{採点項目3}}':    items[2] || '',
    '{{加減点範囲1}}':  ranges[0] || '',
    '{{加減点範囲2}}':  ranges[1] || '',
    '{{加減点範囲3}}':  ranges[2] || '',
    '{{基準点}}':       rule ? String(rule.baseScore) : '',
  };
}

/**
 * シート内の全セルからプレースホルダーを検索・置換する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet シート
 * @param {Object.<string, string>} replacements プレースホルダー → 置換値
 * @private
 */
function replaceVideoPaperPlaceholders_(sheet, replacements) {
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow === 0 || lastCol === 0) return;

  var range = sheet.getRange(1, 1, lastRow, lastCol);
  var values = range.getValues();
  var changed = false;

  for (var i = 0; i < values.length; i++) {
    for (var j = 0; j < values[i].length; j++) {
      var cellValue = String(values[i][j] || '');
      if (cellValue.indexOf('{{') < 0) continue;

      var newValue = cellValue;
      var keys = Object.keys(replacements);
      for (var k = 0; k < keys.length; k++) {
        if (newValue.indexOf(keys[k]) >= 0) {
          newValue = newValue.split(keys[k]).join(replacements[keys[k]]);
        }
      }

      if (newValue !== cellValue) {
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
 * 動画審査用の採点ルールを柔軟に検索する。
 *
 * 検索順:
 * 1. 完全一致（division + category + course）
 * 2. category無視（division + course）
 * 3. マッチなし → null（警告ログ出力）
 *
 * @param {Object[]} rules getScoringRules() の結果
 * @param {string} division 参加部門
 * @param {string} category 参加種別
 * @param {string} course コース名
 * @returns {Object|null} ルールオブジェクト
 * @private
 */
function findVideoScoringRuleFlexible_(rules, division, category, course) {
  var exact = findScoringRule(rules, division, category, course);
  if (exact) return exact;

  // category無視でマッチを試みる
  for (var i = 0; i < rules.length; i++) {
    var r = rules[i];
    if (r.division === division && r.course === course) {
      return r;
    }
  }

  // 動画審査の場合、部門名が異なる可能性があるため、コースのみでマッチを試みる
  for (var j = 0; j < rules.length; j++) {
    var r2 = rules[j];
    if (r2.course === course) {
      Logger.log(
        'WARNING: 動画審査用採点ルール - 部門不一致でコースのみマッチ: ' +
        division + '/' + category + '/' + course + ' → ' +
        r2.division + '/' + r2.category + '/' + r2.course
      );
      return r2;
    }
  }

  Logger.log(
    'WARNING: 動画審査用採点ルールが見つかりません: ' +
    division + '/' + category + '/' + course
  );
  return null;
}

// ===========================================================================
// シート並び替え
// ===========================================================================

/**
 * スプレッドシート内のシートを動画受付番号で昇順に並び替える。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss スプレッドシート
 * @private
 */
function sortVideoSheetsByOrder_(ss) {
  var sheets = ss.getSheets();

  var indices = [];
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName();
    // 数値部分を抽出してソート（V001 → 1, V002 → 2 等）
    var numMatch = name.match(/\d+/);
    var num = numMatch ? parseInt(numMatch[0], 10) : 9999;
    indices.push({
      sheet: sheets[i],
      order: num,
      name: name,
    });
  }

  indices.sort(function(a, b) {
    if (a.order !== b.order) return a.order - b.order;
    return a.name.localeCompare(b.name, 'ja', { numeric: true });
  });

  for (var j = 0; j < indices.length; j++) {
    ss.setActiveSheet(indices[j].sheet);
    ss.moveActiveSheet(j + 1);
  }
}

// ===========================================================================
// ミニテスト関数（開発・検証用）
// ===========================================================================

function test_generateVideoScoringPaper() {
  var result = generateVideoScoringPaper();
  Logger.log('=== test_generateVideoScoringPaper 完了 ===');
  Logger.log('生成ファイル数: ' + result.files.length);
  for (var i = 0; i < result.files.length; i++) {
    Logger.log('  ' + result.files[i].name + ' -> ' + result.files[i].url);
  }
}

function test_getVideoParticipantsFromList() {
  var participants = getVideoParticipantsFromList_();
  Logger.log('=== test_getVideoParticipantsFromList 完了 ===');
  Logger.log('動画審査参加者数: ' + participants.length);
  for (var i = 0; i < Math.min(5, participants.length); i++) {
    var p = participants[i];
    Logger.log(
      '  ' + p.videoReceptionNo + ' / ' + p.receptionNo + ' / ' +
      p.name + ' / ' + p.division + ' / ' + p.category + ' / ' + p.course
    );
  }
}
