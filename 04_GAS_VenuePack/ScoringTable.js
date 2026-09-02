/**
 * ScoringTable.js
 * 採点表ファイル生成（TEMPLATE_採点表 → コース別ファイル）
 *
 * コースグループごとに TEMPLATE_採点表 をコピーし、
 * 3シート（点数入力 / 演奏順 / 順位順）をセットアップする。
 *
 * 依存:
 *   - Config.js: CONFIG.TEMPLATE_NAMES.SCORING_TABLE, CONFIG.DB_SHEET_NAMES.AWARD_NAMES
 *   - Utils.js: getSettings(), getParticipants(), getJudgeNames(), getDbData()
 *   - ScoringSheets.js: getParticipantsFromTimetable_(), groupParticipantsFromTimetable_()
 *   - Schedule.js: findTemplateFile_(), getOrCreateVenueFolder_(), deleteExistingFile_()
 *   - Timetable.js: TT_ 定数
 */

/* eslint-disable no-unused-vars */

// ===========================================================================
// 書式定数
// ===========================================================================

var ST_STYLE_ = {
  HEADER_BG:       '#4D4D4D',
  HEADER_FG:       '#FFFFFF',
  ROW_EVEN:        '#F2F2F2',
  ROW_ODD:         '#FFFFFF',
  BORDER_COLOR:    '#CCCCCC',
  TITLE_FONT_SIZE: 12,
  // 順位順シート「賞」「確定賞」列の主従を見た目で区別するための色
  AWARD_REF_BG:       '#EEEEEE', // D列（紙面用・参照）: 薄いグレー = 入力欄ではない
  FINAL_AWARD_EMPTY_BG: '#F4CCCC', // 確定賞が未入力の行: 薄い赤 = 選び忘れ警告
};

/**
 * 確定賞列を賞ごとに色分けするための色マップ。
 *
 * 賞名マスタの実データは「賞」が付かない表記（金・銀・銅・奨励・敢闘）で、
 * プルダウンにもその表記のまま入る。判定は前方一致（whenTextStartsWith）にして
 * 「金」でも「金賞」でもどちらでも拾えるようにする。
 *
 * 配列の並び順 = 条件付き書式ルールの優先順位。前方一致は短い賞名ほど他の賞名と
 * 誤って被る可能性があるため、念のため長い賞名から先に評価されるよう並べる
 * （今の賞名同士は互いに前方一致で衝突しないが、将来賞名が増えたときの事故防止）。
 *
 * @private
 */
var ST_AWARD_COLORS_ = [
  { prefix: '該当なし', bg: '#EAD1DC' }, // 薄い紫
  { prefix: '奨励',     bg: '#CFE2F3' }, // 薄い青
  { prefix: '敢闘',     bg: '#D9EAD3' }, // 薄い緑
  { prefix: '金',       bg: '#FFF2CC' }, // 薄い金
  { prefix: '銀',       bg: '#EFEFEF' }, // 薄いグレー
  { prefix: '銅',       bg: '#F9CB9C' }, // 薄いオレンジ寄りの茶
];

// ===========================================================================
// メイン関数
// ===========================================================================

/**
 * コース別の採点表ファイルを生成する。
 *
 * @returns {{files: Array.<{name: string, url: string}>}} 生成されたファイル一覧
 */
function generateScoringTables() {
  var settings = getSettings();
  var templateFolderId = settings['03_審査テンプレートフォルダID'];
  if (!templateFolderId) {
    throw new Error(
      '00_設定に「03_審査テンプレートフォルダID」が設定されていません。\n' +
      'テンプレートフォルダのIDを設定してください。'
    );
  }

  var participants = getParticipantsFromTimetable_();
  if (participants.length === 0) {
    throw new Error(
      '03_タイムテーブルに参加者データがありません。\n' +
      '先に「タイムスケジュール下書き生成」を実行してください。'
    );
  }

  var furiganaMap = buildFuriganaMap_();
  var judgeNames = getJudgeNames();
  var awardText = buildAwardText_();
  var groups = groupParticipantsFromTimetable_(participants);

  var templateFile = findTemplateFile_(templateFolderId, CONFIG.TEMPLATE_NAMES.SCORING_TABLE);
  var venueName = settings['会場名'] || '未設定';
  var venueFolder = getOrCreateVenueFolder_(venueName);

  var createdFiles = [];
  var newlyCreatedSheets = {}; // ファイル名 -> 新規作成したシート名の配列
  var groupKeys = Object.keys(groups);

  for (var gi = 0; gi < groupKeys.length; gi++) {
    var group = groups[groupKeys[gi]];
    var division = group.division;
    var category = group.category;
    var course   = group.course;
    var members  = group.members;

    // リサイタル部門はスキップ（採点表不要）
    if (division === 'リサイタル') {
      Logger.log('リサイタル部門をスキップ: ' + course);
      continue;
    }

    showProgress(
      '採点表生成中… (' + (gi + 1) + '/' + groupKeys.length + ') ' +
      division + ' ' + course
    );

    var fileName = CONFIG.FILE_PREFIX.SCORING_TABLE + '_' + venueName + '_採点表_' + division + '_' + category + '_' + course;
    deleteExistingFile_(venueFolder, fileName);

    var newFile = templateFile.makeCopy(fileName, venueFolder);
    var newSs = SpreadsheetApp.openById(newFile.getId());

    var titleText = category + ' ' + division + ' ' + course;

    var membersWithFurigana = [];
    for (var m = 0; m < members.length; m++) {
      membersWithFurigana.push({
        order:       members[m].order,
        receptionNo: members[m].receptionNo,
        name:        furiganaMap[members[m].receptionNo] || members[m].name,
      });
    }

    var createdSheets = [];
    setupScoreInputSheet_(newSs, titleText, membersWithFurigana, judgeNames, createdSheets);
    setupPerformanceOrderSheet_(newSs, titleText, membersWithFurigana, judgeNames, awardText, createdSheets);
    setupRankOrderSheet_(newSs, titleText, membersWithFurigana, judgeNames, awardText, createdSheets);

    if (createdSheets.length > 0) {
      newlyCreatedSheets[fileName] = createdSheets;
    }

    createdFiles.push({
      name:     fileName,
      url:      newFile.getUrl(),
      id:       newFile.getId(),
      division: division,
      category: category,
      course:   course,
    });
  }

  writeScoringFileList_(createdFiles);

  Logger.log('採点表ファイル生成完了: ' + createdFiles.length + '件');
  return { files: createdFiles, newlyCreatedSheets: newlyCreatedSheets };
}

/**
 * 動画審査用のコース別採点表ファイルを生成する。
 *
 * generateScoringTables() と同じ3シート構成（点数入力/演奏順/順位順）を生成する。
 * データソースのみ異なる: タイムテーブルではなく 01_参加者一覧 の動画審査参加者を使用。
 *
 * @returns {{files: Array.<{name: string, url: string}>}} 生成されたファイル一覧
 */
function generateVideoScoringTables() {
  var settings = getSettings();
  var templateFolderId = settings['03_審査テンプレートフォルダID'];
  if (!templateFolderId) {
    throw new Error(
      '00_設定に「03_審査テンプレートフォルダID」が設定されていません。\n' +
      'テンプレートフォルダのIDを設定してください。'
    );
  }

  var participants = getVideoParticipantsFromList_();
  if (participants.length === 0) {
    throw new Error(
      '01_参加者一覧に動画審査の参加者データがありません。\n' +
      '参加者データを確認してください。'
    );
  }

  var normalizedParticipants = [];
  for (var p = 0; p < participants.length; p++) {
    var vp = participants[p];
    normalizedParticipants.push({
      order:       vp.videoReceptionNo || vp.receptionNo,
      receptionNo: vp.receptionNo,
      name:        vp.furigana || vp.name,
      division:    vp.division,
      category:    vp.category,
      course:      vp.course,
    });
  }

  var judgeNames = getJudgeNames();
  var awardText = buildAwardText_();
  var groups = groupParticipantsFromTimetable_(normalizedParticipants);

  var templateFile = findTemplateFile_(templateFolderId, CONFIG.TEMPLATE_NAMES.SCORING_TABLE);
  var venueName = settings['会場名'] || '未設定';
  var venueFolder = getOrCreateVenueFolder_(venueName);

  var createdFiles = [];
  var newlyCreatedSheets = {};
  var groupKeys = Object.keys(groups);

  for (var gi = 0; gi < groupKeys.length; gi++) {
    var group = groups[groupKeys[gi]];
    var division = group.division;
    var category = group.category;
    var course   = group.course;
    var members  = group.members;

    showProgress(
      '動画審査用採点表生成中… (' + (gi + 1) + '/' + groupKeys.length + ') ' +
      division + ' ' + course
    );

    var fileName = CONFIG.FILE_PREFIX.SCORING_TABLE + '_' + venueName + '_採点表_動画_' + category + '_' + course;
    deleteExistingFile_(venueFolder, fileName);

    var newFile = templateFile.makeCopy(fileName, venueFolder);
    var newSs = SpreadsheetApp.openById(newFile.getId());

    var titleText = '動画審査 ' + category + ' ' + course;

    var createdSheets = [];
    setupScoreInputSheet_(newSs, titleText, members, judgeNames, createdSheets);
    setupPerformanceOrderSheet_(newSs, titleText, members, judgeNames, awardText, createdSheets);
    setupRankOrderSheet_(newSs, titleText, members, judgeNames, awardText, createdSheets);

    if (createdSheets.length > 0) {
      newlyCreatedSheets[fileName] = createdSheets;
    }

    createdFiles.push({
      name:     fileName,
      url:      newFile.getUrl(),
      id:       newFile.getId(),
      division: division,
      category: category,
      course:   course,
    });
  }

  writeScoringFileList_(createdFiles);

  Logger.log('動画審査用採点表ファイル生成完了: ' + createdFiles.length + '件');
  return { files: createdFiles, newlyCreatedSheets: newlyCreatedSheets };
}

// ===========================================================================
// 採点ファイル一覧の書き込み
// ===========================================================================

/**
 * 生成した採点ファイルの情報を 05_採点ファイル一覧 シートに記録する。
 * シートが存在しない場合は自動作成する。既存データはクリアして書き直す。
 *
 * @param {Array.<{name: string, url: string, id: string, division: string, category: string, course: string}>} files
 * @private
 */
function writeScoringFileList_(files) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = CONFIG.SHEET_NAMES.SCORING_FILE_LIST;
  var sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    Logger.log(sheetName + ' シートを新規作成しました');
  }

  sheet.clear();

  var headers = ['ファイル名', 'ファイルID', 'URL', '参加部門', '参加種別', 'コース', '生成日時'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');

  if (files.length === 0) return;

  var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  var rows = [];
  for (var i = 0; i < files.length; i++) {
    var f = files[i];
    rows.push([f.name, f.id, f.url, f.division, f.category, f.course, now]);
  }

  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
}

// ===========================================================================
// データ取得ヘルパー
// ===========================================================================

/**
 * 01_参加者一覧から受付番号→フリガナのルックアップマップを構築する。
 *
 * @returns {Object.<string, string>} { receptionNo: furigana }
 * @private
 */
function buildFuriganaMap_() {
  var result = getParticipants();
  var map = {};
  for (var i = 0; i < result.participants.length; i++) {
    var p = result.participants[i];
    if (p.receptionNo && p.furigana) {
      map[p.receptionNo] = p.furigana;
    }
  }
  return map;
}

/**
 * 運営DBの賞名マスタA列から賞名を取得し、余白付きテキストに整形する。
 *
 * 賞名マスタの構造:
 *   A1 = "賞名"（ヘッダー、スキップ）
 *   A2 = "金"
 *   A3 = "銀" ...
 *
 * @returns {string} "金　　銀　　銅　　奨励　　敢闘" のような余白付きテキスト
 * @private
 */
function buildAwardText_() {
  var names = getAwardNames_();
  if (names.length === 0) return '';
  return names.join('　　');
}

/**
 * 運営DBの賞名マスタA列から賞名の配列を取得する。
 *
 * 賞名マスタの構造:
 *   A1 = "賞名"（ヘッダー、スキップ）
 *   A2 = "金"
 *   A3 = "銀" ...
 *
 * buildAwardText_() の紙用テキストとは別に、「確定賞」プルダウンの
 * 選択肢リストとして使う。
 *
 * @returns {string[]} 賞名の配列（例: ["金", "銀", "銅", "奨励", "敢闘"]）
 * @private
 */
function getAwardNames_() {
  var data = getDbData(CONFIG.DB_SHEET_NAMES.AWARD_NAMES);
  var names = [];
  for (var i = 1; i < data.length; i++) {
    var val = String(data[i][0] || '').trim();
    if (val) names.push(val);
  }
  return names;
}

// ===========================================================================
// 列レター変換ユーティリティ
// ===========================================================================

/**
 * 列番号(1-based)を列レター(A, B, ..., Z, AA, ...)に変換する。
 * @private
 */
function stColToLetter_(col) {
  var letter = '';
  var n = col;
  while (n > 0) {
    n--;
    letter = String.fromCharCode(65 + (n % 26)) + letter;
    n = Math.floor(n / 26);
  }
  return letter;
}

// ===========================================================================
// 点数入力シート
// ===========================================================================

/**
 * 「点数入力」シートをセットアップする。
 *
 * 列構成:
 *   A: 演奏 / B: 名前 / C〜: 審査員名 / 合計点数 / 平均 / 順位
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss スプレッドシート
 * @param {string} titleText タイトルテキスト
 * @param {Object[]} members 参加者配列 [{order, receptionNo, name}]
 * @param {string[]} judgeNames 審査員名配列
 * @private
 */
function setupScoreInputSheet_(ss, titleText, members, judgeNames, createdSheets) {
  var sheetName = '点数入力';
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName, 0);
    if (createdSheets) createdSheets.push(sheetName);
  }
  sheet.clear();

  var numJudges = judgeNames.length;
  var numMembers = members.length;

  var COL_ORDER       = 1;
  var COL_NAME        = 2;
  var COL_JUDGE_START = 3;
  var COL_JUDGE_END   = COL_JUDGE_START + numJudges - 1;
  var COL_TOTAL       = COL_JUDGE_END + 1;
  var COL_AVERAGE     = COL_TOTAL + 1;
  var COL_RANK        = COL_AVERAGE + 1;
  var TOTAL_COLS      = COL_RANK;

  var TITLE_ROW  = 1;
  var HEADER_ROW = 2;
  var DATA_START = 3;
  var DATA_END   = DATA_START + numMembers - 1;

  var judgeStartLetter = stColToLetter_(COL_JUDGE_START);
  var judgeEndLetter   = stColToLetter_(COL_JUDGE_END);
  var averageLetter    = stColToLetter_(COL_AVERAGE);

  // タイトル行
  sheet.getRange(TITLE_ROW, 1).setValue(titleText);

  // ヘッダー行
  var headers = ['演奏', '名前'];
  for (var j = 0; j < numJudges; j++) {
    headers.push(judgeNames[j]);
  }
  headers.push('合計点数', '平均', '順位');
  sheet.getRange(HEADER_ROW, 1, 1, TOTAL_COLS).setValues([headers]);

  // データ行
  if (numMembers > 0) {
    var dataRows = [];
    for (var m = 0; m < numMembers; m++) {
      var member = members[m];
      var rowNum = DATA_START + m;
      var dataRow = new Array(TOTAL_COLS);

      dataRow[COL_ORDER - 1] = member.order;
      dataRow[COL_NAME - 1]  = member.name;

      for (var jj = 0; jj < numJudges; jj++) {
        dataRow[COL_JUDGE_START - 1 + jj] = '';
      }

      dataRow[COL_TOTAL - 1]   = '=SUM(' + judgeStartLetter + rowNum + ':' + judgeEndLetter + rowNum + ')';
      dataRow[COL_AVERAGE - 1] = '=IFERROR(AVERAGE(' + judgeStartLetter + rowNum + ':' + judgeEndLetter + rowNum + '),"")';
      dataRow[COL_RANK - 1]    = '=IFERROR(RANK(' + averageLetter + rowNum +
                                  ',$' + averageLetter + '$' + DATA_START + ':$' + averageLetter + '$' + DATA_END + '),"")';
      dataRows.push(dataRow);
    }

    sheet.getRange(DATA_START, 1, numMembers, TOTAL_COLS).setValues(dataRows);

    // 審査員列: 数値書式
    if (numJudges > 0) {
      sheet.getRange(DATA_START, COL_JUDGE_START, numMembers, numJudges).setNumberFormat('0');
    }
    // 平均列: 小数第2位
    sheet.getRange(DATA_START, COL_AVERAGE, numMembers, 1).setNumberFormat('0.00');
  }

  // 列幅
  sheet.setColumnWidth(COL_ORDER, 60);
  sheet.setColumnWidth(COL_NAME, 140);
  for (var jk = 0; jk < numJudges; jk++) {
    sheet.setColumnWidth(COL_JUDGE_START + jk, 100);
  }
  sheet.setColumnWidth(COL_TOTAL, 80);
  sheet.setColumnWidth(COL_AVERAGE, 70);
  sheet.setColumnWidth(COL_RANK, 55);

  // 共通書式
  applyCommonFormatting_(sheet, TITLE_ROW, HEADER_ROW, DATA_START, numMembers, TOTAL_COLS);
  sheet.setFrozenRows(HEADER_ROW);

  // 統計情報（データ行の5行下）
  if (numMembers > 0) {
    var statsStartRow = DATA_END + 5;
    var nameLetter = stColToLetter_(COL_NAME);

    var statsData = [
      ['人数',   '=COUNTA(' + nameLetter + DATA_START + ':' + nameLetter + DATA_END + ')'],
      ['平均点', '=IFERROR(AVERAGE(' + averageLetter + DATA_START + ':' + averageLetter + DATA_END + '),"")'],
      ['最高点', '=IFERROR(MAX(' + averageLetter + DATA_START + ':' + averageLetter + DATA_END + '),"")'],
      ['最低点', '=IFERROR(MIN(' + averageLetter + DATA_START + ':' + averageLetter + DATA_END + '),"")'],
    ];
    sheet.getRange(statsStartRow, 1, statsData.length, 2).setValues(statsData);

    // 統計行ラベルを太字に
    sheet.getRange(statsStartRow, 1, statsData.length, 1).setFontWeight('bold');
    // 統計値の書式（小数第2位）
    sheet.getRange(statsStartRow + 1, 2, 3, 1).setNumberFormat('0.00');
  }
}

// ===========================================================================
// 演奏順シート
// ===========================================================================

/**
 * 「演奏順」シートをセットアップする。
 *
 * 列構成:
 *   A: 番号 / B: 名前 / C: 賞 / D〜: 審査員名 / 平均 / 合計
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss スプレッドシート
 * @param {string} titleText タイトルテキスト
 * @param {Object[]} members 参加者配列
 * @param {string[]} judgeNames 審査員名配列
 * @param {string} awardText 賞テキスト
 * @private
 */
function setupPerformanceOrderSheet_(ss, titleText, members, judgeNames, awardText, createdSheets) {
  var sheetName = '演奏順';
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName, 1);
    if (createdSheets) createdSheets.push(sheetName);
  }
  sheet.clear();

  var numJudges = judgeNames.length;
  var numMembers = members.length;

  var COL_NUMBER      = 1;
  var COL_NAME        = 2;
  var COL_AWARD       = 3;
  var COL_JUDGE_START = 4;
  var COL_JUDGE_END   = COL_JUDGE_START + numJudges - 1;
  var COL_AVERAGE     = COL_JUDGE_END + 1;
  var COL_TOTAL       = COL_AVERAGE + 1;
  var TOTAL_COLS      = COL_TOTAL;

  var TITLE_ROW  = 1;
  var HEADER_ROW = 2;
  var DATA_START = 3;

  // 点数入力シートの列レター（参照元）
  var srcJudgeStart = stColToLetter_(3);  // 点数入力のC列 = 審査員1
  var srcTotalLetter   = stColToLetter_(3 + numJudges);     // 合計点数
  var srcAverageLetter = stColToLetter_(3 + numJudges + 1); // 平均

  // タイトル行
  sheet.getRange(TITLE_ROW, 1).setValue(titleText);

  // ヘッダー行
  var headers = ['番号', '名前', '賞'];
  for (var j = 0; j < numJudges; j++) {
    headers.push(judgeNames[j]);
  }
  headers.push('平均', '合計');
  sheet.getRange(HEADER_ROW, 1, 1, TOTAL_COLS).setValues([headers]);

  // データ行（数式）
  if (numMembers > 0) {
    var dataRows = [];
    for (var m = 0; m < numMembers; m++) {
      var srcRow = DATA_START + m;
      var dataRow = new Array(TOTAL_COLS);

      dataRow[COL_NUMBER - 1] = "='点数入力'!A" + srcRow;
      dataRow[COL_NAME - 1]   = "='点数入力'!B" + srcRow;
      dataRow[COL_AWARD - 1]  = awardText;

      for (var jj = 0; jj < numJudges; jj++) {
        var srcJudgeLetter = stColToLetter_(3 + jj);
        dataRow[COL_JUDGE_START - 1 + jj] = "='点数入力'!" + srcJudgeLetter + srcRow;
      }

      dataRow[COL_AVERAGE - 1] = "='点数入力'!" + srcAverageLetter + srcRow;
      dataRow[COL_TOTAL - 1]   = "='点数入力'!" + srcTotalLetter + srcRow;

      dataRows.push(dataRow);
    }

    sheet.getRange(DATA_START, 1, numMembers, TOTAL_COLS).setValues(dataRows);

    // 数値書式
    if (numJudges > 0) {
      sheet.getRange(DATA_START, COL_JUDGE_START, numMembers, numJudges).setNumberFormat('0');
    }
    sheet.getRange(DATA_START, COL_AVERAGE, numMembers, 1).setNumberFormat('0.00');
    sheet.getRange(DATA_START, COL_TOTAL, numMembers, 1).setNumberFormat('0');
  }

  // 列幅
  sheet.setColumnWidth(COL_NUMBER, 60);
  sheet.setColumnWidth(COL_NAME, 140);
  sheet.setColumnWidth(COL_AWARD, 230);
  for (var jk = 0; jk < numJudges; jk++) {
    sheet.setColumnWidth(COL_JUDGE_START + jk, 100);
  }
  sheet.setColumnWidth(COL_AVERAGE, 70);
  sheet.setColumnWidth(COL_TOTAL, 80);

  // 共通書式
  applyCommonFormatting_(sheet, TITLE_ROW, HEADER_ROW, DATA_START, numMembers, TOTAL_COLS);
  sheet.setFrozenRows(HEADER_ROW);

  // 賞列: 左右・上下中央揃え
  if (numMembers > 0) {
    sheet.getRange(DATA_START, COL_AWARD, numMembers, 1)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
  }
}

// ===========================================================================
// 順位順シート
// ===========================================================================

/**
 * 「順位順」シートをセットアップする。
 *
 * 列構成:
 *   A: 順位 / B: 番号 / C: 名前 / D: 賞 / E〜: 審査員名 / 平均 / 合計 / 確定賞
 *
 * 合計点数の高い順に自動ソートされる（INDEX+SORT パターン）。
 *
 * D列「賞（紙面用・参照）」は紙に刷って審査員が丸をつけるための一覧テキスト（従来どおり）。
 * 末尾の「確定賞」列は運営が結果を確定させるためのプルダウン（賞名マスタ + 空欄）で、
 * こちらが本当の入力欄。D列との主従が見た目で逆に見えないよう、D列は薄いグレー、
 * 確定賞列は薄い緑の背景にして区別する。既存の列位置に影響しないよう、挿入ではなく末尾に追加する。
 *
 * UI/UX対応（つばきレビュー差し戻し分）:
 *   - 確定賞が空欄の行は条件付き書式で薄い赤にして選び忘れに気づけるようにする
 *   - タイトル行の右側に「確定賞 未入力◯件」をCOUNTBLANK数式で表示する
 *   - 列固定は不可（タイトル行が全列マージのため）。
 *     審査員が多い部門でも右端の確定賞列までの視線移動を減らす
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss スプレッドシート
 * @param {string} titleText タイトルテキスト
 * @param {Object[]} members 参加者配列
 * @param {string[]} judgeNames 審査員名配列
 * @param {string} awardText 賞テキスト
 * @private
 */
function setupRankOrderSheet_(ss, titleText, members, judgeNames, awardText, createdSheets) {
  var sheetName = '順位順';
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName, 2);
    if (createdSheets) createdSheets.push(sheetName);
  }
  sheet.clear();

  var numJudges = judgeNames.length;
  var numMembers = members.length;

  var COL_RANK        = 1;
  var COL_NUMBER      = 2;
  var COL_NAME        = 3;
  var COL_AWARD       = 4;
  var COL_JUDGE_START = 5;
  var COL_JUDGE_END   = COL_JUDGE_START + numJudges - 1;
  var COL_AVERAGE     = COL_JUDGE_END + 1;
  var COL_TOTAL       = COL_AVERAGE + 1;
  var COL_FINAL_AWARD = COL_TOTAL + 1; // 確定賞（プルダウン）。既存列は動かさず末尾に追加
  var TOTAL_COLS      = COL_FINAL_AWARD;

  var TITLE_ROW  = 1;
  var HEADER_ROW = 2;
  var DATA_START = 3;
  var DATA_END   = DATA_START + numMembers - 1;

  // 点数入力シートのソートキー列番号（SORT関数内でのオフセット）
  // 点数入力シートの範囲 A{DATA_START}:{lastCol}{DATA_END} をまるごとソートする
  // 点数入力の列: A=1, B=2, C〜=3〜(審査員), 合計=3+numJudges, 平均=4+numJudges, 順位=5+numJudges
  var srcTotalCol = 3 + numJudges;    // 合計列
  var srcAverageCol = 4 + numJudges;  // 平均列でソート（RANK関数と同じ基準）

  // 点数入力シートの範囲文字列
  var srcLastCol = stColToLetter_(2 + numJudges + 2); // A〜順位列まで
  var srcRange = "'点数入力'!$A$" + DATA_START + ':$' + srcLastCol + '$' + DATA_END;

  // タイトル行
  sheet.getRange(TITLE_ROW, 1).setValue(titleText);

  // ヘッダー行
  // D列は紙に刷って審査員が丸をつける一覧（参照用）で、確定賞（末尾列）が
  // 本当の入力欄。見た目の主従が逆転しないよう、ヘッダー名で区別を明示する
  var headers = ['順位', '番号', '名前', '賞（紙面用・参照）'];
  for (var j = 0; j < numJudges; j++) {
    headers.push(judgeNames[j]);
  }
  headers.push('平均', '合計', '確定賞');
  sheet.getRange(HEADER_ROW, 1, 1, TOTAL_COLS).setValues([headers]);

  // データ行（INDEX+SORT数式）
  if (numMembers > 0) {
    var dataRows = [];
    for (var m = 0; m < numMembers; m++) {
      var rowIdx = m + 1; // SORT結果の何行目か（1-based）
      var dataRow = new Array(TOTAL_COLS);

      // A: 順位 = 単純連番
      dataRow[COL_RANK - 1] = '=IFERROR(IF(INDEX(SORT(' + srcRange + ',' + srcAverageCol + ',FALSE),' + rowIdx + ',1)="","",ROW()-2),"")';

      // B: 番号 = 点数入力のA列（演奏順）
      dataRow[COL_NUMBER - 1] = '=IFERROR(INDEX(SORT(' + srcRange + ',' + srcAverageCol + ',FALSE),' + rowIdx + ',1),"")';

      // C: 名前 = 点数入力のB列
      dataRow[COL_NAME - 1] = '=IFERROR(INDEX(SORT(' + srcRange + ',' + srcAverageCol + ',FALSE),' + rowIdx + ',2),"")';

      // D: 賞 = 静的テキスト
      dataRow[COL_AWARD - 1] = awardText;

      // E〜: 審査員列
      for (var jj = 0; jj < numJudges; jj++) {
        var srcColIdx = 3 + jj; // 点数入力のC列=3, D列=4, ...
        dataRow[COL_JUDGE_START - 1 + jj] = '=IFERROR(INDEX(SORT(' + srcRange + ',' + srcAverageCol + ',FALSE),' + rowIdx + ',' + srcColIdx + '),"")';
      }

      // 平均
      dataRow[COL_AVERAGE - 1] = '=IFERROR(INDEX(SORT(' + srcRange + ',' + srcAverageCol + ',FALSE),' + rowIdx + ',' + srcAverageCol + '),"")';

      // 合計
      dataRow[COL_TOTAL - 1] = '=IFERROR(INDEX(SORT(' + srcRange + ',' + srcAverageCol + ',FALSE),' + rowIdx + ',' + srcTotalCol + '),"")';

      // 確定賞: 初期値は空欄（未確定）。運営がプルダウンで選択する
      dataRow[COL_FINAL_AWARD - 1] = '';

      dataRows.push(dataRow);
    }

    sheet.getRange(DATA_START, 1, numMembers, TOTAL_COLS).setValues(dataRows);

    // 数値書式
    if (numJudges > 0) {
      sheet.getRange(DATA_START, COL_JUDGE_START, numMembers, numJudges).setNumberFormat('0');
    }
    sheet.getRange(DATA_START, COL_AVERAGE, numMembers, 1).setNumberFormat('0.00');
    sheet.getRange(DATA_START, COL_TOTAL, numMembers, 1).setNumberFormat('0');

    // 確定賞列: プルダウン（賞名マスタ + 空欄）。手打ちによる表記ゆれ事故を防ぐため
    // 「リストの値のみ許可」にする
    var awardNames = getAwardNames_();
    // 空欄（未受賞・未確定）を残しつつ、賞名の後ろに「該当なし」を追加する。
    // 「該当なし」を選べば、未入力（空欄=薄い赤）と区別して「受賞なしで確認済み」を表せる
    var pulldownValues = [''].concat(awardNames).concat(['該当なし']);
    var awardRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(pulldownValues, true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange(DATA_START, COL_FINAL_AWARD, numMembers, 1).setDataValidation(awardRule);
  }

  // 列幅
  sheet.setColumnWidth(COL_RANK, 55);
  sheet.setColumnWidth(COL_NUMBER, 60);
  sheet.setColumnWidth(COL_NAME, 140);
  sheet.setColumnWidth(COL_AWARD, 230);
  for (var jk = 0; jk < numJudges; jk++) {
    sheet.setColumnWidth(COL_JUDGE_START + jk, 100);
  }
  sheet.setColumnWidth(COL_AVERAGE, 70);
  sheet.setColumnWidth(COL_TOTAL, 80);
  sheet.setColumnWidth(COL_FINAL_AWARD, 130); // 「敢闘賞」等3文字が見切れない幅を確保

  // 共通書式
  applyCommonFormatting_(sheet, TITLE_ROW, HEADER_ROW, DATA_START, numMembers, TOTAL_COLS);
  sheet.setFrozenRows(HEADER_ROW);
  // 【列固定は入れられない】A〜D列を setFrozenColumns() で固定したかったが、
  // タイトル行を applyCommonFormatting_() が全列マージしているため
  // 「結合されたセルの一部だけを含む列を固定することはできません」で失敗する。
  // タイトル行のマージを解くと他シートと見た目が揃わなくなるため、列固定は見送る。

  if (numMembers > 0) {
    // 賞列（D列・参照用）: 左右・上下中央揃え + 薄いグレー背景。
    // 「ここは参照するだけで入力欄ではない」と見た目で分かるようにする
    sheet.getRange(DATA_START, COL_AWARD, numMembers, 1)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBackground(ST_STYLE_.AWARD_REF_BG);
    sheet.getRange(HEADER_ROW, COL_AWARD, 1, 1).setBackground(ST_STYLE_.HEADER_BG);

    // 確定賞列（末尾・本当の入力欄）: 左右・上下中央揃えのみ。
    // ベタ塗りの背景色は敷かない（賞ごとの色分けと衝突するため）。
    // 「ここに入力する」という視覚的な合図は、未選択時の薄い赤（条件付き書式）が兼ねる
    sheet.getRange(DATA_START, COL_FINAL_AWARD, numMembers, 1)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sheet.getRange(HEADER_ROW, COL_FINAL_AWARD, 1, 1).setBackground(ST_STYLE_.HEADER_BG);

    // 確定賞列の条件付き書式:
    //   1. 空欄 → 薄い赤（選び忘れ防止）
    //   2. 賞ごとの色分け（前方一致。ST_AWARD_COLORS_ の並び順 = 優先順位）
    // ルールは配列の先頭にあるものほど優先される（Google Sheetsの仕様）ため、
    // 空欄チェックを先頭に置く
    var finalAwardRange = sheet.getRange(DATA_START, COL_FINAL_AWARD, numMembers, 1);
    var awardCfRules = [];
    awardCfRules.push(
      SpreadsheetApp.newConditionalFormatRule()
        .whenCellEmpty()
        .setBackground(ST_STYLE_.FINAL_AWARD_EMPTY_BG)
        .setRanges([finalAwardRange])
        .build()
    );
    for (var ac = 0; ac < ST_AWARD_COLORS_.length; ac++) {
      var colorDef = ST_AWARD_COLORS_[ac];
      awardCfRules.push(
        SpreadsheetApp.newConditionalFormatRule()
          .whenTextStartsWith(colorDef.prefix)
          .setBackground(colorDef.bg)
          .setRanges([finalAwardRange])
          .build()
      );
    }
    sheet.setConditionalFormatRules(awardCfRules);

    // タイトル行の右側（合計より右かつ確定賞列よりさらに右）に未入力件数を表示。
    // 全員分埋まれば0件になるので、それを見れば入力漏れがないか確認できる
    var finalAwardLetter = stColToLetter_(COL_FINAL_AWARD);
    var uninputLabelCol = COL_FINAL_AWARD + 2;
    var uninputFormula = '="確定賞 未入力"&COUNTBLANK(' +
      finalAwardLetter + DATA_START + ':' + finalAwardLetter + DATA_END + ')&"件"';
    sheet.getRange(TITLE_ROW, uninputLabelCol).setValue(uninputFormula);
    sheet.getRange(TITLE_ROW, uninputLabelCol)
      .setFontWeight('bold')
      .setFontColor('#CC0000');
    sheet.setColumnWidth(uninputLabelCol, 160);
  }
}

// ===========================================================================
// 共通書式設定
// ===========================================================================

/**
 * タイトル行・ヘッダー行・データ行に共通書式を適用する。
 *
 * - タイトル: 太字、フォントサイズ12pt
 * - ヘッダー: 濃グレー背景、白文字、太字、中央揃え
 * - データ行: 白と薄グレーの交互色、薄グレー罫線
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet シート
 * @param {number} titleRow タイトル行
 * @param {number} headerRow ヘッダー行
 * @param {number} dataStart データ開始行
 * @param {number} numRows データ行数
 * @param {number} numCols 列数
 * @private
 */
function applyCommonFormatting_(sheet, titleRow, headerRow, dataStart, numRows, numCols) {
  // タイトル行
  var titleRange = sheet.getRange(titleRow, 1, 1, numCols);
  titleRange.setFontWeight('bold');
  titleRange.setFontSize(ST_STYLE_.TITLE_FONT_SIZE);
  sheet.getRange(titleRow, 1, 1, numCols).merge();

  // ヘッダー行
  var headerRange = sheet.getRange(headerRow, 1, 1, numCols);
  headerRange.setBackground(ST_STYLE_.HEADER_BG);
  headerRange.setFontColor(ST_STYLE_.HEADER_FG);
  headerRange.setFontWeight('bold');
  headerRange.setHorizontalAlignment('center');

  if (numRows === 0) return;

  // データ行の交互色
  for (var r = 0; r < numRows; r++) {
    var rowRange = sheet.getRange(dataStart + r, 1, 1, numCols);
    if (r % 2 === 0) {
      rowRange.setBackground(ST_STYLE_.ROW_ODD);
    } else {
      rowRange.setBackground(ST_STYLE_.ROW_EVEN);
    }
  }

  // 罫線（ヘッダー + データ全体）
  var borderRange = sheet.getRange(headerRow, 1, 1 + numRows, numCols);
  borderRange.setBorder(
    true, true, true, true, true, true,
    ST_STYLE_.BORDER_COLOR, SpreadsheetApp.BorderStyle.SOLID
  );

  // データ列の中央揃え（番号・順位系）
  sheet.getRange(dataStart, 1, numRows, 1).setHorizontalAlignment('center');
}
