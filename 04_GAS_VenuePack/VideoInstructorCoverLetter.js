/**
 * VideoInstructorCoverLetter.js
 * 動画審査指導者宛送付状生成機能
 *
 * 機能:
 * - 08_生徒・指導者紐付け一覧から指導者ごとに生徒をグルーピング
 * - TEMPLATE_動画審査指導者宛_送付状（Google Docs）を指導者ごとにコピー
 * - 差し込みフィールドを置換して送付状を生成
 *
 * 差し込みフィールド:
 *   {{大会回数}} - 運営DB > 大会マスタから取得
 *   {{審査回数}} - 00_設定 > 審査回数から取得
 *   {{指導者}}   - 指導者名
 *   {{受賞者一覧}} - 指導者に紐づく生徒一覧（氏名、動画受付番号、賞名）
 *
 * 依存:
 *   - Config.js: CONFIG.SHEET_NAMES, CONFIG.TEMPLATE_NAMES
 *   - Schedule.js: findTemplateFile_(), getOrCreateVenueFolder_(), deleteExistingFile_(),
 *                  getCompetitionData_()
 *   - Utils.js: getSettings(), buildHeaderMap(), getColByName(), showProgress()
 */

/* eslint-disable no-unused-vars */

// ===========================================================================
// メイン関数
// ===========================================================================

/**
 * 動画審査指導者宛送付状を生成する。
 *
 * 処理フロー:
 *   1. 00_設定からテンプレートフォルダID、審査回数を取得
 *   2. 運営DBの大会マスタから大会回数を取得
 *   3. 08_生徒・指導者紐付け一覧から生徒データを取得
 *   4. 指導者ごとにグルーピング
 *   5. 指導者ごとにテンプレートをコピーして差し込み
 *   6. 会場フォルダに保存
 *
 * @returns {{files: Array.<{name: string, url: string, studentCount: number}>, totalStudents: number}}
 */
function generateVideoInstructorCoverLetters() {
  var settings = getSettings();
  var templateFolderId = settings['03_審査テンプレートフォルダID'];
  var venueName = settings['会場名'];

  if (!templateFolderId) {
    throw new Error(
      'テンプレートフォルダIDが設定されていません。\n' +
      '00_設定シートに「03_審査テンプレートフォルダID」行を追加し、\n' +
      '02_テンプレフォルダのフォルダIDを入力してください。'
    );
  }

  // 審査回数を取得（00_設定 > 会場名から数字を抽出）
  // 例: "動画審査（第3期）" → "3"
  var videoTerm = extractVideoTermFromVenueName_(venueName);
  if (!videoTerm) {
    Logger.log('WARNING: 会場名から審査回数を抽出できませんでした: ' + venueName);
  }

  // 大会回数を取得（運営DB > 大会マスタから）
  var competitionData = getCompetitionData_();
  var competitionNumber = competitionData.number;

  // テンプレートファイル（Google Docs）を取得
  var templateFile = findTemplateFile_(
    templateFolderId, CONFIG.TEMPLATE_NAMES.VIDEO_INSTRUCTOR_COVER_LETTER
  );

  // 08_生徒・指導者紐付け一覧から生徒データを取得
  var studentData = getStudentInstructorData_();

  if (studentData.length === 0) {
    throw new Error(
      CONFIG.SHEET_NAMES.STUDENT_INSTRUCTOR_LIST + ' にデータがありません。\n' +
      'シートにデータを入力してください。'
    );
  }

  // 指導者ごとにグルーピング
  var instructorGroups = groupByInstructor_(studentData);
  var instructorNames = Object.keys(instructorGroups);

  if (instructorNames.length === 0) {
    throw new Error(
      '指導者データが見つかりません。\n' +
      CONFIG.SHEET_NAMES.STUDENT_INSTRUCTOR_LIST + ' の「指導者名」列を確認してください。'
    );
  }

  // 会場フォルダを取得（動画審査用のため、親フォルダを使用）
  var outputFolder = getOutputFolderForCoverLetter_();

  // 実行日の和暦日付を取得
  var todayDateWareki = formatTodayAsWareki_();

  var createdFiles = [];
  var totalStudents = 0;

  for (var i = 0; i < instructorNames.length; i++) {
    var instructorName = instructorNames[i];
    var students = instructorGroups[instructorName];

    showProgress(
      '送付状生成中… (' + (i + 1) + '/' + instructorNames.length + ') ' + instructorName,
      30
    );

    var fileName = CONFIG.FILE_PREFIX.AWARD_LETTER + '_' + venueName + '_送付状_' + instructorName;

    // 既存ファイルを削除
    deleteExistingFile_(outputFolder, fileName);

    // テンプレートをコピー
    var newFile = templateFile.makeCopy(fileName, outputFolder);
    var doc = DocumentApp.openById(newFile.getId());
    var body = doc.getBody();

    // 受賞者一覧テキストを生成
    var awardListText = buildAwardListText_(students);

    // 差し込みフィールドを置換
    replaceCoverLetterPlaceholders_(body, {
      competitionNumber: competitionNumber,
      videoTerm: videoTerm,
      instructorName: instructorName,
      awardListText: awardListText,
      todayDateWareki: todayDateWareki,
    });

    // ドキュメントを保存
    doc.saveAndClose();

    Logger.log('送付状生成: ' + fileName + ' (' + students.length + '名)');

    createdFiles.push({
      name: fileName,
      url: newFile.getUrl(),
      studentCount: students.length,
    });

    totalStudents += students.length;
  }

  Logger.log('=== 動画審査指導者宛送付状生成完了 ===');
  Logger.log('指導者数: ' + instructorNames.length);
  Logger.log('生徒総数: ' + totalStudents);

  return {
    files: createdFiles,
    totalStudents: totalStudents,
  };
}

// ===========================================================================
// データ取得
// ===========================================================================

/**
 * 08_生徒・指導者紐付け一覧シートから生徒データを取得する。
 *
 * 取得項目:
 *   - 氏名（漢字）または 氏名
 *   - 動画受付番号
 *   - 指導者名
 *
 * @returns {Array.<{name: string, videoReceptionNo: string, instructorName: string}>}
 * @private
 */
function getStudentInstructorData_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.STUDENT_INSTRUCTOR_LIST);

  if (!sheet) {
    throw new Error(
      CONFIG.SHEET_NAMES.STUDENT_INSTRUCTOR_LIST + ' シートが見つかりません。\n' +
      '運営管理シートに「08_生徒・指導者紐付け一覧」シートを作成してください。'
    );
  }

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();

  if (lastRow <= 1 || lastCol === 0) {
    return [];
  }

  var headerMap = buildHeaderMap(sheet);
  var data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  // 列名候補
  var nameCandidates = ['参加者氏名', '氏名（漢字）', '氏名', '名前', '生徒名'];
  var videoNoCandidates = ['動画受付番号'];
  var instructorCandidates = ['指導者名', '指導者'];

  var students = [];

  for (var i = 0; i < data.length; i++) {
    var row = data[i];

    var name = getValueFromRowByHeaderMap_(row, headerMap, nameCandidates);
    var videoReceptionNo = getValueFromRowByHeaderMap_(row, headerMap, videoNoCandidates);
    var instructorName = getValueFromRowByHeaderMap_(row, headerMap, instructorCandidates);

    // 氏名が空の行はスキップ
    if (!name) continue;

    // 指導者名が空の場合は「指導者不明」としてグルーピング
    if (!instructorName) {
      instructorName = '指導者不明';
    }

    students.push({
      name: name,
      videoReceptionNo: videoReceptionNo || '',
      instructorName: instructorName,
    });
  }

  return students;
}

/**
 * ヘッダーマップとデータ行から、候補名の列の値を取得する。
 *
 * @param {Array.<*>} row データ行（0-based配列）
 * @param {Map.<string, number>} headerMap ヘッダーマップ
 * @param {string[]} candidates 列名候補
 * @returns {string} 値（trim済み）
 * @private
 */
function getValueFromRowByHeaderMap_(row, headerMap, candidates) {
  var col = getColByName(headerMap, candidates, false);
  if (!col) return '';
  return String(row[col - 1] || '').trim();
}

/**
 * 会場名から審査回数（動画審査時期）を抽出する。
 *
 * 入力例:
 *   "動画審査（第3期）" → "3"
 *   "動画審査（第4期）" → "4"
 *   "第4期" → "4"
 *   "4" → "4"
 *
 * @param {*} venueName 会場名
 * @returns {string} 審査回数（数字のみ）
 * @private
 */
function extractVideoTermFromVenueName_(venueName) {
  if (!venueName) return '';

  var s = String(venueName).trim();

  // 「第X期」形式から数字を抽出
  var match = s.match(/第(\d+)期/);
  if (match) {
    return match[1];
  }

  // 数字のみの場合はそのまま
  if (/^\d+$/.test(s)) {
    return s;
  }

  return '';
}

// ===========================================================================
// グルーピング
// ===========================================================================

/**
 * 生徒データを指導者ごとにグルーピングする。
 *
 * @param {Array.<{name: string, videoReceptionNo: string, instructorName: string}>} students
 * @returns {Object.<string, Array.<{name: string, videoReceptionNo: string, instructorName: string}>>}
 * @private
 */
function groupByInstructor_(students) {
  var groups = {};

  for (var i = 0; i < students.length; i++) {
    var student = students[i];
    var instructor = student.instructorName;

    if (!groups[instructor]) {
      groups[instructor] = [];
    }
    groups[instructor].push(student);
  }

  return groups;
}

// ===========================================================================
// 出力フォルダ
// ===========================================================================

/**
 * 送付状の出力先フォルダを取得する。
 * 運営管理シートの親フォルダを使用する。
 *
 * @returns {GoogleAppsScript.Drive.Folder}
 * @private
 */
function getOutputFolderForCoverLetter_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ssFile = DriveApp.getFileById(ss.getId());
  var parentFolders = ssFile.getParents();

  if (parentFolders.hasNext()) {
    return parentFolders.next();
  }

  return DriveApp.getRootFolder();
}

// ===========================================================================
// 受賞者一覧テキスト生成
// ===========================================================================

/**
 * 受賞者一覧テキストを生成する。
 *
 * 出力形式:
 *   山田花子さん（25D4K-0001）　賞名
 *   佐藤一郎さん（25D4K-0002）　賞名
 *
 * @param {Array.<{name: string, videoReceptionNo: string}>} students
 * @returns {string} 受賞者一覧テキスト
 * @private
 */
function buildAwardListText_(students) {
  var lines = [];

  for (var i = 0; i < students.length; i++) {
    var student = students[i];
    var name = student.name;
    var videoNo = student.videoReceptionNo || '番号なし';

    // 賞名は現時点でデータ未整備のため固定文字列
    var awardName = '賞名';

    // 形式: 山田花子さん（25D4K-0001）　賞名
    var line = name + 'さん（' + videoNo + '）　' + awardName;
    lines.push(line);
  }

  return lines.join('\n');
}

// ===========================================================================
// 差し込み処理
// ===========================================================================

/**
 * 送付状の差し込みフィールドを置換する。
 *
 * @param {GoogleAppsScript.Document.Body} body ドキュメント本文
 * @param {Object} data 差し込みデータ
 * @private
 */
function replaceCoverLetterPlaceholders_(body, data) {
  body.replaceText('\\{\\{大会回数\\}\\}', data.competitionNumber || '');
  body.replaceText('\\{\\{審査回数\\}\\}', data.videoTerm || '');
  body.replaceText('\\{\\{指導者\\}\\}', data.instructorName || '');
  body.replaceText('\\{\\{受賞者一覧\\}\\}', data.awardListText || '');
  body.replaceText('\\{\\{日付\\}\\}', data.todayDateWareki || '');
}

/**
 * 実行日の日付を和暦形式でフォーマットする。
 *
 * @returns {string} 和暦日付（例: "令和7年3月14日"）
 * @private
 */
function formatTodayAsWareki_() {
  var today = new Date();
  var year = today.getFullYear();
  var month = today.getMonth() + 1;
  var day = today.getDate();

  // 和暦変換（令和は2019年5月1日から）
  var warekiYear;
  if (year >= 2019) {
    warekiYear = year - 2018;
    return '令和' + warekiYear + '年' + month + '月' + day + '日';
  } else if (year >= 1989) {
    warekiYear = year - 1988;
    return '平成' + warekiYear + '年' + month + '月' + day + '日';
  } else {
    // 昭和以前はそのまま西暦で返す
    return year + '年' + month + '月' + day + '日';
  }
}

// ===========================================================================
// ミニテスト関数（開発・検証用）
// ===========================================================================

function test_generateVideoInstructorCoverLetters() {
  var result = generateVideoInstructorCoverLetters();
  Logger.log('=== test_generateVideoInstructorCoverLetters 完了 ===');
  Logger.log('生成ファイル数: ' + result.files.length);
  Logger.log('生徒総数: ' + result.totalStudents);
  for (var i = 0; i < result.files.length; i++) {
    var f = result.files[i];
    Logger.log('  ' + f.name + ' (' + f.studentCount + '名) -> ' + f.url);
  }
}

function test_getStudentInstructorData() {
  var data = getStudentInstructorData_();
  Logger.log('=== test_getStudentInstructorData 完了 ===');
  Logger.log('生徒数: ' + data.length);
  for (var i = 0; i < Math.min(5, data.length); i++) {
    var s = data[i];
    Logger.log('  ' + s.name + ' / ' + s.videoReceptionNo + ' / ' + s.instructorName);
  }
}

function test_groupByInstructor() {
  var data = getStudentInstructorData_();
  var groups = groupByInstructor_(data);
  var instructors = Object.keys(groups);
  Logger.log('=== test_groupByInstructor 完了 ===');
  Logger.log('指導者数: ' + instructors.length);
  for (var i = 0; i < instructors.length; i++) {
    var name = instructors[i];
    Logger.log('  ' + name + ': ' + groups[name].length + '名');
  }
}
