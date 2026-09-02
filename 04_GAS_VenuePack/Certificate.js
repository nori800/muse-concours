/**
 * Certificate.js
 * 表彰状データ集約 + 賞状ファイル生成
 *
 * 機能1: collectScoringResults()
 *   05_採点ファイル一覧に記録された各採点ファイルの「順位順」シートから
 *   受賞者データを読み取り、06_表彰状データに集約転記する。
 *
 * 機能2: generateCertificateDocsInternal_()
 *   01_参加者一覧から全参加者を取得し、TEMPLATE_表彰状（Google Docs）を
 *   コピーして差し込み、1ファイルに全参加者分の賞状を生成する。
 *
 * 機能3: generateCertificateDocsInPerformanceOrder_()
 *   01_参加者一覧から全参加者を取得し、03_タイムテーブルの演奏順で並べ替えて
 *   19_表彰状_賞名なし（賞名だけ空欄のテンプレート）に差し込む。
 *   事前印刷用（当日、賞が決まったら賞名だけ差し込む運用の前段）。
 *
 * 依存:
 *   - Config.js: CONFIG.SHEET_NAMES, CONFIG.AWARD_OPTIONS, CONFIG.TEMPLATE_NAMES
 *   - ScoringSheets.js: getParticipantsFromTimetable_() （演奏順→受付番号ルックアップ用）
 *   - Schedule.js: findTemplateFile_(), getOrCreateVenueFolder_(), deleteExistingFile_(),
 *                  getCompetitionData_(), formatEventDate_()
 *   - Utils.js: getParticipants(), getSettings(), getValueFromRow()
 */

/* eslint-disable no-unused-vars */

// ===========================================================================
// メイン関数
// ===========================================================================

/**
 * 全採点ファイルから受賞者データを収集し、06_表彰状データに転記する。
 *
 * 処理フロー:
 *   1. 05_採点ファイル一覧 からファイルID + メタデータを取得
 *   2. 03_タイムテーブル から演奏順→受付番号ルックアップを構築
 *   3. 00_設定 から会場名・開催日を取得
 *   4. 各ファイルの「順位順」シートから賞が入力済みの行を抽出
 *   5. 06_表彰状データ をクリア（ヘッダー保持）して転記
 *
 * @returns {{fileCount: number, awardCount: number, skippedFiles: string[]}}
 */
function collectScoringResults() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // --- 05_採点ファイル一覧を読み取り ---
  var fileListSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SCORING_FILE_LIST);
  if (!fileListSheet) {
    throw new Error(
      CONFIG.SHEET_NAMES.SCORING_FILE_LIST + ' シートが見つかりません。\n' +
      '先に「採点表を生成」を実行してください。'
    );
  }

  var fileListData = readScoringFileList_(fileListSheet);
  if (fileListData.length === 0) {
    throw new Error(
      CONFIG.SHEET_NAMES.SCORING_FILE_LIST + ' にデータがありません。\n' +
      '先に「採点表を生成」を実行してください。'
    );
  }

  // --- 演奏順→受付番号ルックアップを構築 ---
  var orderToReceptionNo = buildOrderLookup_();

  // --- 00_設定から会場名・開催日を取得 ---
  var settings = getSettings();
  var venueName = settings['会場名'] || '';
  var eventDate = settings['開催日'] || '';

  // --- 有効な賞の一覧（「該当なし」を除く） ---
  var validAwards = {};
  for (var a = 0; a < CONFIG.AWARD_OPTIONS.length; a++) {
    if (CONFIG.AWARD_OPTIONS[a] !== '該当なし') {
      validAwards[CONFIG.AWARD_OPTIONS[a]] = true;
    }
  }

  // --- 各採点ファイルを開いて受賞者を収集 ---
  var allResults = [];
  var skippedFiles = [];
  var processedCount = 0;

  for (var i = 0; i < fileListData.length; i++) {
    var entry = fileListData[i];

    showProgress(
      '表彰状データ収集中… (' + (i + 1) + '/' + fileListData.length + ') ' +
      entry.name
    );

    try {
      var extSs = SpreadsheetApp.openById(entry.fileId);
      var rankSheet = extSs.getSheetByName('順位順');

      if (!rankSheet) {
        skippedFiles.push(entry.name + '（「順位順」シートなし）');
        continue;
      }

      var rows = extractAwardRows_(rankSheet, entry, validAwards, orderToReceptionNo, venueName, eventDate);
      for (var r = 0; r < rows.length; r++) {
        allResults.push(rows[r]);
      }
      processedCount++;

    } catch (e) {
      skippedFiles.push(entry.name + '（' + e.message + '）');
      Logger.log('ファイル読み取りエラー [' + entry.name + ']: ' + e.message);
    }
  }

  // --- 06_表彰状データに転記 ---
  writeCertificateData_(ss, allResults);

  Logger.log('表彰状データ更新完了: ファイル=' + processedCount + ', 受賞者=' + allResults.length);

  return {
    fileCount:    processedCount,
    awardCount:   allResults.length,
    skippedFiles: skippedFiles,
  };
}

// ===========================================================================
// 内部ヘルパー関数
// ===========================================================================

/**
 * 05_採点ファイル一覧シートからデータを読み取る。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @returns {Array.<{name: string, fileId: string, url: string, division: string, category: string, course: string}>}
 * @private
 */
function readScoringFileList_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var data = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  var entries = [];

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var fileId = String(row[1] || '').trim();
    if (!fileId) continue;

    entries.push({
      name:     String(row[0] || '').trim(),
      fileId:   fileId,
      url:      String(row[2] || '').trim(),
      division: String(row[3] || '').trim(),
      category: String(row[4] || '').trim(),
      course:   String(row[5] || '').trim(),
    });
  }

  return entries;
}

/**
 * 03_タイムテーブルから演奏順→受付番号のルックアップマップを構築する。
 *
 * @returns {Object.<string, string>} { "1": "MUSE-2026-000039", "2": "MUSE-2026-000046", ... }
 * @private
 */
function buildOrderLookup_() {
  var participants = getParticipantsFromTimetable_();
  var lookup = {};

  for (var i = 0; i < participants.length; i++) {
    var p = participants[i];
    if (p.order) {
      lookup[String(p.order)] = p.receptionNo;
    }
  }

  return lookup;
}

/**
 * 賞名マスタの表記（例: "金"）と CONFIG.AWARD_OPTIONS の正式表記
 * （例: "金賞"）のズレを吸収する。
 *
 * 運営DBの賞名マスタは「賞」を付けない運用（金・銀・銅・奨励・敢闘）だが、
 * CONFIG.AWARD_OPTIONS と 06_表彰状データ・読み上げ紙は「賞」付きの正式表記
 * （金賞・銀賞・銅賞・奨励賞・敢闘賞）を前提にしている。ここで表記を統一しないと
 * 完全一致判定に外れて該当者が警告なしに脱落するため、判定・書き込みの両方で
 * 必ずこの関数を通す。
 *
 * - 前後の空白（半角・全角）を除去する
 * - 「該当なし」はそのまま返す（賞を付けない特別値のため）
 * - 末尾が「賞」で終わっていなければ「賞」を補う（「金」→「金賞」、「金賞」→「金賞」）
 *
 * @param {*} raw 賞名マスタ・確定賞列・D列などから読んだ生の値
 * @returns {string} 正規化後の賞名（空文字なら未入力）
 * @private
 */
function normalizeAwardName_(raw) {
  var s = String(raw || '').replace(/^[\s\u3000]+|[\s\u3000]+$/g, '');
  if (!s) return '';
  if (s === '該当なし') return s;
  if (s.charAt(s.length - 1) !== '賞') {
    s = s + '賞';
  }
  return s;
}

/**
 * 順位順シートから有効な賞が入力された行を抽出する。
 *
 * 順位順シートの列構造:
 *   A=順位, B=番号(演奏順), C=名前, D=賞（紙用の一覧テキスト）,
 *   E〜=審査員..., 平均, 合計, 確定賞（プルダウン、末尾追加）
 *   データ開始行: 3（1行目=タイトル、2行目=ヘッダー）
 *
 * 賞の読み取りは「確定賞」列をヘッダー名で探して優先的に使う。
 * 終了済み会場で既に生成された採点ファイルには「確定賞」列が無いため、
 * 見つからない場合は従来どおりD列（賞）にフォールバックする。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} rankSheet
 * @param {{division: string, course: string}} entry ファイルメタデータ
 * @param {Object.<string, boolean>} validAwards 有効な賞名のセット
 * @param {Object.<string, string>} orderToReceptionNo 演奏順→受付番号
 * @param {string} venueName 会場名
 * @param {string} eventDate 開催日
 * @returns {Array.<string[]>} 06_表彰状データ用の行配列
 * @private
 */
function extractAwardRows_(rankSheet, entry, validAwards, orderToReceptionNo, venueName, eventDate) {
  var DATA_START  = 3;
  var HEADER_ROW  = 2;
  var COL_AWARD_D = 4; // D列（賞）: 従来のフォールバック先
  var lastRow = rankSheet.getLastRow();
  var lastCol = rankSheet.getLastColumn();
  Logger.log('extractAwardRows_: ファイル=' + entry.name + ', lastRow=' + lastRow);
  if (lastRow < DATA_START) {
    Logger.log('extractAwardRows_: データ行なし（lastRow < DATA_START）');
    return [];
  }

  // 「確定賞」列をヘッダー名で探す。見つからなければD列（賞）にフォールバック
  var finalAwardCol = 0;
  if (lastCol >= 1) {
    var headerRow = rankSheet.getRange(HEADER_ROW, 1, 1, lastCol).getValues()[0];
    for (var h = 0; h < headerRow.length; h++) {
      if (String(headerRow[h] || '').trim() === '確定賞') {
        finalAwardCol = h + 1; // 1-based
        break;
      }
    }
  }
  var awardCol = finalAwardCol || COL_AWARD_D;
  Logger.log('extractAwardRows_: 賞の参照列=' + awardCol + (finalAwardCol ? '（確定賞列）' : '（D列フォールバック）'));

  var numRows = lastRow - DATA_START + 1;
  var readCols = Math.max(3, awardCol); // A〜C（順位・番号・名前）は必須、賞列まで含めて読む
  var data = rankSheet.getRange(DATA_START, 1, numRows, readCols).getValues();
  var results = [];

  Logger.log('extractAwardRows_: 読み取り行数=' + numRows);

  for (var i = 0; i < data.length; i++) {
    var rank  = data[i][0];
    var order = String(data[i][1] || '').trim();
    var name  = String(data[i][2] || '').trim();
    var award = normalizeAwardName_(data[i][awardCol - 1]);

    Logger.log('extractAwardRows_: row=' + i + ', rank=' + rank + ', order=' + order + ', name=' + name + ', award=[' + award + ']');

    if (!name || !award) {
      Logger.log('extractAwardRows_: スキップ（name or award が空）');
      continue;
    }
    if (!validAwards[award]) {
      Logger.log('extractAwardRows_: スキップ（award が有効な賞でない: [' + award + ']）');
      continue;
    }

    var receptionNo = orderToReceptionNo[order] || '';
    Logger.log('extractAwardRows_: 採用！ receptionNo=' + receptionNo);

    results.push([
      receptionNo,
      name,
      entry.division,
      entry.course,
      rank,
      award,
      venueName,
      eventDate,
    ]);
  }

  Logger.log('extractAwardRows_: 結果件数=' + results.length);
  return results;
}

/**
 * 06_表彰状データシートをクリアして受賞者データを転記する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {Array.<string[]>} rows
 * @private
 */
function writeCertificateData_(ss, rows) {
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.CERTIFICATE_DATA);
  if (!sheet) {
    throw new Error(
      CONFIG.SHEET_NAMES.CERTIFICATE_DATA + ' シートが見つかりません。\n' +
      '運営管理シートに「06_表彰状データ」シートを作成してください。'
    );
  }

  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 8).clearContent();
  }

  if (rows.length === 0) {
    Logger.log('受賞者データなし: 06_表彰状データは空のままです');
    return;
  }

  sheet.getRange(2, 1, rows.length, 8).setValues(rows);
}

// ===========================================================================
// 賞状ファイル生成（Google Docs）
// ===========================================================================

/**
 * 01_参加者一覧の全参加者について、賞状ファイル（Google Docs）を生成する。
 * 1ファイルに全参加者分の賞状をまとめる。
 *
 * 処理フロー:
 *   1. 00_設定から会場名・開催日・テンプレートフォルダIDを取得
 *   2. TEMPLATE_表彰状をコピーして出力ファイルを作成
 *   3. テンプレートの本文要素を保存
 *   4. 1人目: 出力ファイルの差し込みフィールドを置換
 *   5. 2人目以降: テンプレート要素をコピーして追加、差し込み置換
 *   6. 会場フォルダに保存
 *
 * @returns {{fileName: string, fileUrl: string, participantCount: number}}
 */
function generateCertificateDocsInternal_() {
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

  // テンプレートファイル（Google Docs）を取得
  var templateFile = findTemplateFile_(
    templateFolderId, CONFIG.TEMPLATE_NAMES.CERTIFICATE
  );

  // 大会データを取得
  var competitionData = getCompetitionData_();

  // 参加者一覧を取得
  var result = getParticipants();
  var participants = result.participants;

  if (participants.length === 0) {
    throw new Error(
      '01_参加者一覧にデータがありません。\n' +
      'IMPORTRANGEの許可とデータの存在を確認してください。'
    );
  }

  // 動画審査を除外
  var targetParticipants = [];
  for (var i = 0; i < participants.length; i++) {
    if (participants[i].division !== '動画審査') {
      targetParticipants.push(participants[i]);
    }
  }

  if (targetParticipants.length === 0) {
    throw new Error('対象となる参加者がいません（動画審査のみ）。');
  }

  // 会場フォルダを取得
  var venueFolder = getOrCreateVenueFolder_(venueName);

  // ファイル名
  var fileName = CONFIG.FILE_PREFIX.AWARD + '_' + venueName + '_賞状_全参加者';

  // 既存ファイルを削除
  deleteExistingFile_(venueFolder, fileName);

  // テンプレートを開いて本文要素を取得（コピー元として使用）
  var templateDoc = DocumentApp.openById(templateFile.getId());
  var templateBody = templateDoc.getBody();

  // テンプレートをコピーして出力ファイルを作成
  var newFile = templateFile.makeCopy(fileName, venueFolder);
  var outputDoc = DocumentApp.openById(newFile.getId());
  var outputBody = outputDoc.getBody();

  // 差し込みデータの準備
  var formattedDate = formatCertificateDate_(eventDate);

  // 1人目の差し込み
  showProgress('賞状生成中… (1/' + targetParticipants.length + ')');
  replaceCertificatePlaceholders_(outputBody, {
    name: targetParticipants[0].name,
    division: targetParticipants[0].division,
    category: targetParticipants[0].category,
    course: targetParticipants[0].course,
    competitionNumber: competitionData.number,
    eventDate: formattedDate,
  });

  // 2人目以降を追加
  for (var p = 1; p < targetParticipants.length; p++) {
    showProgress('賞状生成中… (' + (p + 1) + '/' + targetParticipants.length + ')');

    var participant = targetParticipants[p];

    // 改ページを追加
    outputBody.appendPageBreak();

    // テンプレートの全要素をコピーして追加
    copyBodyElements_(templateBody, outputBody);

    // 追加した部分の差し込みフィールドを置換
    replaceCertificatePlaceholders_(outputBody, {
      name: participant.name,
      division: participant.division,
      category: participant.category,
      course: participant.course,
      competitionNumber: competitionData.number,
      eventDate: formattedDate,
    });
  }

  // ドキュメントを保存
  outputDoc.saveAndClose();

  Logger.log('賞状ファイル生成完了: ' + fileName + ' (' + targetParticipants.length + '名)');

  return {
    fileName: fileName,
    fileUrl: newFile.getUrl(),
    participantCount: targetParticipants.length,
  };
}

/**
 * 全角数字を半角数字に変換する。
 *
 * 演奏順は通常GASが1から自動採番するため半角のはずだが、
 * 当日スタッフが手で並べ替えて打ち直す可能性があるための保険。
 *
 * @param {string} s
 * @returns {string}
 * @private
 */
function normalizeFullWidthDigits_(s) {
  return String(s || '').replace(/[０-９]/g, function(ch) {
    return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0);
  });
}

/**
 * 03_タイムテーブルから「受付番号→演奏順」の逆引きルックアップを構築する。
 *
 * buildOrderLookup_()（演奏順→受付番号）とは逆方向。
 * 演奏順ソートのために使う。
 *
 * 【前提】受付番号がユニークであること。同じ受付番号が複数行にあると
 * 後勝ちで上書きされ、先の行の演奏順が失われる。
 *
 * @returns {Object.<string, string>} { "MUSE-2026-000039": "1", ... }
 * @private
 */
function buildReceptionNoToOrderLookup_() {
  var participants = getParticipantsFromTimetable_();
  var lookup = {};

  for (var i = 0; i < participants.length; i++) {
    var p = participants[i];
    if (p.receptionNo && p.order) {
      lookup[p.receptionNo] = p.order;
    }
  }

  return lookup;
}

/**
 * 01_参加者一覧の全参加者について、演奏順・賞名なしの賞状ファイル（Google Docs）を生成する。
 *
 * 事前印刷用: 賞名だけを空欄にした賞状を演奏順に並べて生成する。
 * 当日、受賞が決まったら紙に賞名だけを手書き（または別途差し込み）する運用。
 *
 * 処理フロー:
 *   1. 00_設定から会場名・開催日・テンプレートフォルダIDを取得
 *   2. 01_参加者一覧から全参加者を取得し、動画審査を除外
 *   3. 03_タイムテーブルから受付番号→演奏順の逆引きを作り、演奏順でソート
 *      （演奏順が引けない参加者は落とさず末尾にまとめる）
 *   4. 19_表彰状_賞名なし をコピーして差し込み（賞名は空のまま）
 *   5. 会場フォルダに保存
 *
 * @returns {{fileName: string, fileUrl: string, participantCount: number,
 *            unmatchedParticipants: Array.<{name: string, receptionNo: string}>}}
 */
function generateCertificateDocsInPerformanceOrder_() {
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

  // テンプレートファイル（Google Docs）を取得
  var templateFile = findTemplateFile_(
    templateFolderId, CONFIG.TEMPLATE_NAMES.CERTIFICATE_NO_AWARD
  );

  // 大会データを取得
  var competitionData = getCompetitionData_();

  // 参加者一覧を取得
  var result = getParticipants();
  var participants = result.participants;

  if (participants.length === 0) {
    throw new Error(
      '01_参加者一覧にデータがありません。\n' +
      'IMPORTRANGEの許可とデータの存在を確認してください。'
    );
  }

  // 動画審査を除外
  var targetParticipants = [];
  for (var i = 0; i < participants.length; i++) {
    if (participants[i].division !== '動画審査') {
      targetParticipants.push(participants[i]);
    }
  }

  if (targetParticipants.length === 0) {
    throw new Error('対象となる参加者がいません（動画審査のみ）。');
  }

  // 受付番号→演奏順の逆引きを構築
  var receptionNoToOrder = buildReceptionNoToOrderLookup_();

  // 演奏順が引けた参加者と引けなかった参加者に分ける
  var matched = [];
  var unmatched = [];
  for (var m = 0; m < targetParticipants.length; m++) {
    var participant = targetParticipants[m];
    var order = receptionNoToOrder[participant.receptionNo];
    if (order) {
      matched.push({ participant: participant, order: order });
    } else {
      unmatched.push(participant);
    }
  }

  // 演奏順の昇順でソート（演奏順は文字列で入っているため数値として比較。
  // 全角数字が混じっていても比較できるよう半角に正規化してから変換する）
  matched.sort(function(a, b) {
    return Number(normalizeFullWidthDigits_(a.order)) - Number(normalizeFullWidthDigits_(b.order));
  });

  // 演奏順が引けなかった参加者は末尾にまとめる（落とさない）
  var orderedParticipants = matched.map(function(m) { return m.participant; });
  for (var u = 0; u < unmatched.length; u++) {
    orderedParticipants.push(unmatched[u]);
  }

  // 演奏順が引けなかった参加者をログに記録（当日「1人足りない」を防ぐため）
  var unmatchedParticipants = unmatched.map(function(p) {
    return { name: p.name, receptionNo: p.receptionNo };
  });
  if (unmatchedParticipants.length > 0) {
    var unmatchedList = unmatchedParticipants.map(function(p) {
      return p.receptionNo + ' ' + p.name;
    }).join(', ');
    Logger.log(
      '演奏順が引けなかった参加者（末尾に配置）: ' + unmatchedList + '\n' +
      '03_タイムテーブルに該当する演奏順の記載がないか確認してください。'
    );
  }

  // 会場フォルダを取得
  var venueFolder = getOrCreateVenueFolder_(venueName);

  // ファイル名
  var fileName = CONFIG.FILE_PREFIX.AWARD + '_' + venueName + '_賞状_演奏順_賞名なし';

  // 既存ファイルを削除
  deleteExistingFile_(venueFolder, fileName);

  // テンプレートを開いて本文要素を取得（コピー元として使用）
  var templateDoc = DocumentApp.openById(templateFile.getId());
  var templateBody = templateDoc.getBody();

  // テンプレートをコピーして出力ファイルを作成
  var newFile = templateFile.makeCopy(fileName, venueFolder);
  var outputDoc = DocumentApp.openById(newFile.getId());
  var outputBody = outputDoc.getBody();

  // 差し込みデータの準備
  var formattedDate = formatCertificateDate_(eventDate);

  // 1人目の差し込み（賞名は渡さない＝空欄のまま）
  showProgress('賞状生成中（演奏順・賞名なし）… (1/' + orderedParticipants.length + ')');
  replaceCertificatePlaceholders_(outputBody, {
    name: orderedParticipants[0].name,
    division: orderedParticipants[0].division,
    category: orderedParticipants[0].category,
    course: orderedParticipants[0].course,
    competitionNumber: competitionData.number,
    eventDate: formattedDate,
  });

  // 2人目以降を追加
  for (var p = 1; p < orderedParticipants.length; p++) {
    showProgress('賞状生成中（演奏順・賞名なし）… (' + (p + 1) + '/' + orderedParticipants.length + ')');

    var target = orderedParticipants[p];

    // 改ページを追加
    outputBody.appendPageBreak();

    // テンプレートの全要素をコピーして追加
    copyBodyElements_(templateBody, outputBody);

    // 追加した部分の差し込みフィールドを置換（賞名は渡さない＝空欄のまま）
    replaceCertificatePlaceholders_(outputBody, {
      name: target.name,
      division: target.division,
      category: target.category,
      course: target.course,
      competitionNumber: competitionData.number,
      eventDate: formattedDate,
    });
  }

  // ドキュメントを保存
  outputDoc.saveAndClose();

  Logger.log(
    '賞状ファイル生成完了（演奏順・賞名なし）: ' + fileName +
    ' (' + orderedParticipants.length + '名, 演奏順不明=' + unmatchedParticipants.length + '名)'
  );

  return {
    fileName: fileName,
    fileUrl: newFile.getUrl(),
    participantCount: orderedParticipants.length,
    unmatchedParticipants: unmatchedParticipants,
  };
}

/**
 * テンプレートの本文要素を出力ドキュメントにコピーする。
 * 書式、画像、表などを保持してコピーする。
 *
 * @param {GoogleAppsScript.Document.Body} sourceBody コピー元の本文
 * @param {GoogleAppsScript.Document.Body} targetBody コピー先の本文
 * @private
 */
function copyBodyElements_(sourceBody, targetBody) {
  var numChildren = sourceBody.getNumChildren();

  for (var i = 0; i < numChildren; i++) {
    var element = sourceBody.getChild(i);
    var type = element.getType();

    if (type === DocumentApp.ElementType.PARAGRAPH) {
      var para = element.asParagraph();
      var newPara = targetBody.appendParagraph(para.copy());
      copyParagraphAttributes_(para, newPara);

    } else if (type === DocumentApp.ElementType.TABLE) {
      var table = element.asTable();
      targetBody.appendTable(table.copy());

    } else if (type === DocumentApp.ElementType.LIST_ITEM) {
      var listItem = element.asListItem();
      targetBody.appendListItem(listItem.copy());

    } else if (type === DocumentApp.ElementType.INLINE_IMAGE) {
      var image = element.asInlineImage();
      targetBody.appendImage(image.getBlob());
    }
  }
}

/**
 * 段落の属性をコピーする。
 *
 * @param {GoogleAppsScript.Document.Paragraph} source コピー元
 * @param {GoogleAppsScript.Document.Paragraph} target コピー先
 * @private
 */
function copyParagraphAttributes_(source, target) {
  try {
    target.setAlignment(source.getAlignment());
    target.setLineSpacing(source.getLineSpacing());
    target.setSpacingBefore(source.getSpacingBefore());
    target.setSpacingAfter(source.getSpacingAfter());
  } catch (e) {
    // 属性コピーに失敗しても続行
    Logger.log('段落属性コピー警告: ' + e.message);
  }
}

/**
 * 開催日を賞状用にフォーマットする。
 * 「令和8年」部分はテンプレートに含まれているため、月日のみ返す。
 *
 * @param {*} dateValue 日付値
 * @returns {string} フォーマット済み日付（例: "3月15日"）
 * @private
 */
function formatCertificateDate_(dateValue) {
  if (!dateValue) return '';

  var date;

  // Date オブジェクトの場合
  if (typeof dateValue === 'object' && typeof dateValue.getMonth === 'function') {
    date = dateValue;
  }
  // 文字列の場合
  else if (typeof dateValue === 'string') {
    var s = String(dateValue).trim();
    // YYYY/MM/DD または YYYY-MM-DD 形式
    var match = s.match(/(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/);
    if (match) {
      date = new Date(parseInt(match[1], 10), parseInt(match[2], 10) - 1, parseInt(match[3], 10));
    } else {
      return s;
    }
  }
  // 数値（Excel シリアル値）の場合
  else if (typeof dateValue === 'number') {
    date = new Date((dateValue - 25569) * 86400 * 1000);
  }
  else {
    return String(dateValue);
  }

  var month = date.getMonth() + 1;
  var day = date.getDate();

  return month + '月' + day + '日';
}

/**
 * Google Docs の本文内の差し込みフィールドを置換する。
 *
 * @param {GoogleAppsScript.Document.Body} body ドキュメント本文
 * @param {Object} data 差し込みデータ
 * @private
 */
function replaceCertificatePlaceholders_(body, data) {
  body.replaceText('\\{\\{氏名\\}\\}', data.name || '');
  body.replaceText('\\{\\{参加部門\\}\\}', data.division || '');
  body.replaceText('\\{\\{参加種別\\}\\}', data.category || '');
  body.replaceText('\\{\\{コース\\}\\}', data.course || '');
  body.replaceText('\\{\\{大会回数\\}\\}', data.competitionNumber || '');
  // 日付は複数のプレースホルダー名に対応
  body.replaceText('\\{\\{日付\\}\\}', data.eventDate || '');
  body.replaceText('\\{\\{開催日\\}\\}', data.eventDate || '');
  body.replaceText('\\{\\{賞名\\}\\}', data.award || '');
}

// ===========================================================================
// 動画審査用賞状ファイル生成
// ===========================================================================

/**
 * 動画審査用賞状の {{参加種別}} のみに使用する（会場審査の category＝ピアノ/うたとは別ルール）。
 * 01_参加者一覧の「曲目」列（CONFIG.PARTICIPANT_COLUMNS.SONG）に「課題曲」が含まれるとき「課題曲」、
 * それ以外（空含む）は「自由曲」。
 *
 * @param {Array<*>} row 01_参加者一覧のデータ行
 * @param {Map.<string, number>} headerMap buildHeaderMap の戻り値
 * @returns {string} 「課題曲」または「自由曲」
 * @private
 */
function getVideoCertificateCategoryFromSongColumn_(row, headerMap) {
  var raw = getValueFromRow(row, headerMap, CONFIG.PARTICIPANT_COLUMNS.SONG, false);
  var s = String(raw || '').trim();
  if (s.indexOf('課題曲') >= 0) {
    return '課題曲';
  }
  return '自由曲';
}

/**
 * 01_参加者一覧の動画審査参加者について、賞状ファイル（Google Docs）を生成する。
 * 1ファイルに全参加者分の賞状をまとめる。
 *
 * 【通常の賞状生成との違い】
 * - テンプレート: TEMPLATE_表彰状_動画審査用 を使用
 * - 対象: 動画審査の参加者のみ
 * - 出力ファイル名: {会場名}_賞状_動画審査用
 *
 * @returns {{fileName: string, fileUrl: string, participantCount: number}}
 */
function generateVideoCertificateDocsInternal_() {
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

  // 動画審査用テンプレートファイル（Google Docs）を取得
  var templateFile = findTemplateFile_(
    templateFolderId, CONFIG.TEMPLATE_NAMES.VIDEO_CERTIFICATE
  );

  // 大会データを取得
  var competitionData = getCompetitionData_();

  // 参加者一覧を取得（動画賞状の {{参加種別}} は「曲目」列から判定するため headerMap を使う）
  var result = getParticipants();
  var participants = result.participants;
  var headerMap = result.headerMap;

  if (participants.length === 0) {
    throw new Error(
      '01_参加者一覧にデータがありません。\n' +
      'IMPORTRANGEの許可とデータの存在を確認してください。'
    );
  }

  // 動画審査のみ抽出（通常の賞状生成とは逆のフィルタ）
  var targetParticipants = [];
  for (var i = 0; i < participants.length; i++) {
    if (participants[i].division === '動画審査') {
      targetParticipants.push(participants[i]);
    }
  }

  if (targetParticipants.length === 0) {
    throw new Error(
      '動画審査の参加者がいません。\n' +
      '01_参加者一覧に「審査・部門」が「動画審査」の参加者が存在するか確認してください。'
    );
  }

  // 会場フォルダを取得
  var venueFolder = getOrCreateVenueFolder_(venueName);

  // ファイル名（動画審査用）
  var fileName = CONFIG.FILE_PREFIX.AWARD + '_' + venueName + '_賞状_動画';

  // 既存ファイルを削除
  deleteExistingFile_(venueFolder, fileName);

  // テンプレートを開いて本文要素を取得（コピー元として使用）
  var templateDoc = DocumentApp.openById(templateFile.getId());
  var templateBody = templateDoc.getBody();

  // テンプレートをコピーして出力ファイルを作成
  var newFile = templateFile.makeCopy(fileName, venueFolder);
  var outputDoc = DocumentApp.openById(newFile.getId());
  var outputBody = outputDoc.getBody();

  // 差し込みデータの準備
  var formattedDate = formatCertificateDate_(eventDate);

  // 1人目の差し込み
  showProgress('動画審査用賞状生成中… (1/' + targetParticipants.length + ')');
  replaceCertificatePlaceholders_(outputBody, {
    name: targetParticipants[0].name,
    division: targetParticipants[0].division,
    category: getVideoCertificateCategoryFromSongColumn_(targetParticipants[0].rawRow, headerMap),
    course: targetParticipants[0].course,
    competitionNumber: competitionData.number,
    eventDate: formattedDate,
  });

  // 2人目以降を追加
  for (var p = 1; p < targetParticipants.length; p++) {
    showProgress('動画審査用賞状生成中… (' + (p + 1) + '/' + targetParticipants.length + ')');

    var participant = targetParticipants[p];

    // 改ページを追加
    outputBody.appendPageBreak();

    // テンプレートの全要素をコピーして追加
    copyBodyElements_(templateBody, outputBody);

    // 追加した部分の差し込みフィールドを置換
    replaceCertificatePlaceholders_(outputBody, {
      name: participant.name,
      division: participant.division,
      category: getVideoCertificateCategoryFromSongColumn_(participant.rawRow, headerMap),
      course: participant.course,
      competitionNumber: competitionData.number,
      eventDate: formattedDate,
    });
  }

  // ドキュメントを保存
  outputDoc.saveAndClose();

  Logger.log('動画審査用賞状ファイル生成完了: ' + fileName + ' (' + targetParticipants.length + '名)');

  return {
    fileName: fileName,
    fileUrl: newFile.getUrl(),
    participantCount: targetParticipants.length,
  };
}
