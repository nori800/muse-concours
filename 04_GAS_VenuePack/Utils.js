/**
 * Utils.js
 * 共通ユーティリティ関数
 *
 * 手順書との対応: Step 17c
 *
 * ■ ミニテスト手順（Apps Script エディタで実行）
 *
 * 1) getSettings() テスト:
 *    function test_getSettings() { Logger.log(JSON.stringify(getSettings())); }
 *    → 00_設定の全キー・値が辞書で表示されること。
 *
 * 2) getDbData('採点ルールマスタ') テスト:
 *    function test_getDbData() {
 *      var d = getDbData('採点ルールマスタ');
 *      Logger.log('行数: ' + d.length);          // 50（ヘッダー1 + データ49）
 *      Logger.log('ヘッダー: ' + d[0].join(', '));
 *    }
 *
 * 3) assertEnvironment() テスト:
 *    function test_assertEnvironment() { assertEnvironment(); Logger.log('OK'); }
 *    → 正常時は 'OK'。シートをリネームして実行するとエラーが出ること。
 */

/* eslint-disable no-unused-vars */

// ===========================================================================
// 設定値の取得
// ===========================================================================

/**
 * 00_設定シートから設定値を辞書として取得する。
 * A列のラベルをキー、B列の値をバリューとする。
 * キーは trim 済み、完全一致で参照される。
 *
 * @returns {Object.<string, *>} 設定値の辞書
 */
function getSettings() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SETTINGS);
  if (!sheet) {
    throw new Error(
      CONFIG.SHEET_NAMES.SETTINGS + ' シートが見つかりません。' +
      'テンプレートからコピーした運営管理シートを使用してください。'
    );
  }

  var data = sheet.getRange(CONFIG.SETTINGS_RANGE).getValues();
  var settings = {};
  for (var i = 0; i < data.length; i++) {
    var key = String(data[i][0] || '').trim();
    if (key) {
      settings[key] = data[i][1];
    }
  }
  return settings;
}

/**
 * 00_設定の共有 URL または純 ID から Drive のファイル・フォルダ ID を取り出す。
 * @param {string} raw
 * @returns {string}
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
 * 運営DBのスプレッドシートオブジェクトを返す。
 * 00_設定 の「申し込み管理シートファイルID」で openById する。
 *
 * @returns {GoogleAppsScript.Spreadsheet.Spreadsheet} 運営DBスプレッドシート
 */
function getDbSpreadsheet() {
  var settings = getSettings();
  var dbIdRaw = String(settings['申し込み管理シートファイルID'] || '').trim();
  var dbId = extractDriveFileIdFromSetting_(dbIdRaw) || dbIdRaw;
  if (!dbId) {
    throw new Error(
      '申し込み管理シートファイルID が設定されていません。' +
      '00_設定シートに申し込み管理シートのスプレッドシートIDを入力してください。'
    );
  }
  try {
    return SpreadsheetApp.openById(dbId);
  } catch (e) {
    throw new Error(
      '運営DBを開けませんでした（ID: ' + dbId + '）。' +
      'IDが正しいか確認してください。URL内の /d/ と /edit の間の文字列がIDです。\n' +
      '詳細: ' + e.message
    );
  }
}

/**
 * 運営DBから指定シートの全データを2次元配列で返す。
 * 1行目がヘッダー、2行目以降がデータ。
 *
 * @param {string} sheetName 運営DB内のシート名
 * @returns {Array.<Array.<*>>} 2次元配列（ヘッダー含む）
 */
function getDbData(sheetName) {
  var db = getDbSpreadsheet();
  var sheet = db.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(
      '運営DBに「' + sheetName + '」シートが見つかりません。' +
      '運営DB内のシート名が手順書の記載と一致しているか確認してください。'
    );
  }
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow === 0 || lastCol === 0) {
    throw new Error(
      '運営DBの「' + sheetName + '」シートにデータがありません。' +
      'マスター手順書に従いデータを入力してください。'
    );
  }
  return sheet.getRange(1, 1, lastRow, lastCol).getValues();
}

// ===========================================================================
// 環境チェック
// ===========================================================================

/**
 * 必須シートが全て存在するか検査する。
 * 不足している場合は、シート名を含むエラーメッセージで throw する。
 */
function assertEnvironment() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var requiredSheets = [
    CONFIG.SHEET_NAMES.SETTINGS,
    CONFIG.SHEET_NAMES.PARTICIPANTS,
    CONFIG.SHEET_NAMES.JUDGES,
    CONFIG.SHEET_NAMES.TIMETABLE,
    CONFIG.SHEET_NAMES.DISPLAY_ORDER_MASTER,
    CONFIG.SHEET_NAMES.CERTIFICATE_DATA,
  ];

  var missing = [];
  for (var i = 0; i < requiredSheets.length; i++) {
    if (!ss.getSheetByName(requiredSheets[i])) {
      missing.push(requiredSheets[i]);
    }
  }
  if (missing.length > 0) {
    throw new Error(
      '以下のシートが見つかりません:\n・' + missing.join('\n・') +
      '\nテンプレートからコピーした運営管理シートを使用してください。'
    );
  }
}

// ===========================================================================
// ヘッダーマップ（列の自動検出）
// ===========================================================================

/**
 * シートの1行目からヘッダー名→列番号(1-based)のMapを構築する。
 * Common.js の buildHeaderMap_() と同等パターン。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet 対象シート
 * @returns {Map.<string, number>} ヘッダー名 → 列番号(1-based)
 */
function buildHeaderMap(sheet) {
  var lastCol = sheet.getLastColumn();
  if (lastCol === 0) return new Map();
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var map = new Map();
  for (var i = 0; i < headers.length; i++) {
    var key = String(headers[i] || '').trim();
    if (key) {
      map.set(key, i + 1);
    }
  }
  return map;
}

/**
 * 候補名リストから最初に見つかった列番号(1-based)を返す。
 * Common.js の getColByCandidates_() と同等パターン。
 *
 * @param {Map.<string, number>} headerMap buildHeaderMap() の戻り値
 * @param {string[]} candidates 列名の候補リスト（優先順）
 * @param {boolean} [required=false] true の場合、見つからなければ throw
 * @returns {number|null} 列番号(1-based) or null
 */
function getColByName(headerMap, candidates, required) {
  for (var i = 0; i < candidates.length; i++) {
    var col = headerMap.get(String(candidates[i]).trim());
    if (col) return col;
  }
  if (required) {
    throw new Error(
      '必要な列が見つかりません: ' + candidates.join(' / ') + '\n' +
      'シートのヘッダー行（1行目）を確認してください。'
    );
  }
  return null;
}

/**
 * ヘッダーマップとデータ行から、候補名の列の値を取得する。
 *
 * @param {Array.<*>} row データ行（0-based配列）
 * @param {Map.<string, number>} headerMap ヘッダーマップ
 * @param {string[]} candidates 列名候補
 * @param {boolean} [required=false] 必須かどうか
 * @returns {string} 値（trim済み）
 */
function getValueFromRow(row, headerMap, candidates, required) {
  var col = getColByName(headerMap, candidates, required);
  if (!col) return '';
  return String(row[col - 1] || '').trim();
}

// ===========================================================================
// 採点ルールマスタ関連
// ===========================================================================

/**
 * ルールマスタ・タイムテーブル間の不可視空白差を除く。
 * @param {*} v
 * @returns {string}
 */
function normalizeRuleCellText_(v) {
  return String(v || '')
    .trim()
    .replace(/\u00a0/g, '')
    .replace(/\u3000/g, '');
}

/**
 * 採点ルールマスタの全ルールをオブジェクト配列で返す。
 * 有効なルール（K列 = TRUE）のみ返す。
 *
 * @returns {Object[]} ルールオブジェクトの配列
 */
function getScoringRules() {
  var data = getDbData(CONFIG.DB_SHEET_NAMES.SCORING_RULES);
  var RC = CONFIG.RULE_COLS;
  var rules = [];

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var active = row[RC.ACTIVE];
    if (active !== true && String(active).toUpperCase() !== 'TRUE') {
      continue;
    }
    rules.push({
      ruleId:        String(row[RC.RULE_ID] || '').trim(),
      division:      normalizeRuleCellText_(row[RC.DIVISION]),
      category:      normalizeRuleCellText_(row[RC.CATEGORY]),
      course:        normalizeRuleCellText_(row[RC.COURSE]),
      scoringMethod: String(row[RC.SCORING_METHOD] || '').trim(),
      baseScore:     Number(row[RC.BASE_SCORE]) || 0,
      scoringItems:  String(row[RC.SCORING_ITEMS] || '').split(',').map(function(s) { return s.trim(); }),
      scoreRanges:   String(row[RC.SCORE_RANGES] || '').split(',').map(function(s) { return s.trim(); }),
      displayOrder:  Number(row[RC.DISPLAY_ORDER]) || 999,
      templateType:  String(row[RC.TEMPLATE_TYPE] || '').trim(),
    });
  }

  if (rules.length === 0) {
    throw new Error(
      '採点ルールマスタに有効なルールがありません（K列=TRUEの行が0件）。' +
      '運営DBの「' + CONFIG.DB_SHEET_NAMES.SCORING_RULES + '」シートを確認してください。'
    );
  }
  return rules;
}

/**
 * 部門・種別・コースに一致するルールを検索する。
 * 一致しない場合は null を返す。
 *
 * @param {Object[]} rules getScoringRules() の戻り値
 * @param {string} division 参加部門（課題曲 / 自由曲）
 * @param {string} category 参加種別（ピアノ / うた）
 * @param {string} course コース名（幼児Aコース 等）
 * @returns {Object|null} ルールオブジェクト or null
 */
function findScoringRule(rules, division, category, course) {
  var d = String(division || '').trim();
  var c = String(category || '').trim();
  var co = String(course || '').trim();
  for (var i = 0; i < rules.length; i++) {
    var r = rules[i];
    if (
      String(r.division || '').trim() === d &&
      String(r.category || '').trim() === c &&
      String(r.course || '').trim() === co
    ) {
      return r;
    }
  }
  return null;
}

// ===========================================================================
// 表示順マスタの取得
// ===========================================================================

/**
 * 04_表示順マスタシートからコース表示順データを取得する。
 * 表示順（E列）の昇順でソートして返す。
 *
 * シート構成:
 *   A: ルールID, B: 参加部門, C: 参加種別, D: コース, E: 表示順
 *
 * @returns {Array.<{ruleId: string, division: string, category: string, course: string, displayOrder: number}>}
 */
function getDisplayOrderMaster() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.DISPLAY_ORDER_MASTER);
  if (!sheet) {
    throw new Error(
      CONFIG.SHEET_NAMES.DISPLAY_ORDER_MASTER + ' シートが見つかりません。\n' +
      '運営管理シートに「04_表示順マスタ」シートを作成してください。'
    );
  }

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    throw new Error(
      '04_表示順マスタにデータがありません。\n' +
      '運営DBの採点ルールマスタからA~D列をIMPORTRANGEで取り込み、E列に表示順を入力してください。'
    );
  }

  var lastCol = sheet.getLastColumn();
  var data = sheet.getRange(2, 1, lastRow - 1, Math.max(lastCol, 5)).getValues();
  var entries = [];

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var ruleId = String(row[0] || '').trim();
    if (!ruleId) continue;

    var displayOrder = Number(row[4]);
    if (!displayOrder || displayOrder <= 0) continue;

    entries.push({
      ruleId:       ruleId,
      division:     String(row[1] || '').trim(),
      category:     String(row[2] || '').trim(),
      course:       String(row[3] || '').trim(),
      displayOrder: displayOrder,
    });
  }

  if (entries.length === 0) {
    throw new Error(
      '04_表示順マスタに有効なデータがありません。\n' +
      'E列（表示順）に1以上の連番を入力してください。'
    );
  }

  entries.sort(function(a, b) {
    return a.displayOrder - b.displayOrder;
  });

  return entries;
}

// ===========================================================================
// パーサー（名簿データの変換）
// ===========================================================================

/**
 * 名簿の「審査・部門」列の値から参加部門名を抽出する。
 *
 * 対応パターン:
 *   '【a】演奏審査（課題曲の部）' → '課題曲'
 *   '【b】演奏審査（自由曲の部）' → '自由曲'
 *   '【a】演奏審査_課題曲_ピアノ' → '課題曲'（新フォーム・アンダースコア）
 *   '【c】演奏審査_自由曲_うた'   → '自由曲'
 *   '【f】動画審査_課題曲_ピアノ' → '動画審査'
 *   '【c】動画審査の部'           → '動画審査'
 *   '【d】リサイタルの部'         → 'リサイタル'
 *   '【a】課題曲の部'             → '課題曲'  (旧形式も対応)
 *   '課題曲'                      → '課題曲'
 *   'リサイタル'                  → 'リサイタル'
 *
 * @param {string} rawValue 審査・部門の生データ
 * @returns {string} 参加部門名（課題曲 / 自由曲 / 動画審査 / リサイタル 等）
 */
function parseDivision(rawValue) {
  var s = String(rawValue || '').trim();
  if (!s) return '';

  // 【x】 を除去
  s = s.replace(/【[a-zA-Zａ-ｚＡ-Ｚ]】/g, '').trim();

  // 「演奏審査（○○の部）」形式から○○を抽出（正本マッピング後の従来表記）
  var match = s.match(/演奏審査[（(](.+?)の部[）)]/);
  if (match) {
    return match[1].trim();
  }

  // 動画審査（アンダースコア形式は「演奏審査」と誤爆しないよう先に判定）
  if (s.indexOf('動画審査') >= 0) {
    return '動画審査';
  }

  // 新フォーム: 演奏審査_課題曲_* / 演奏審査_自由曲_*
  if (s.indexOf('演奏審査_課題曲') >= 0) {
    return '課題曲';
  }
  if (s.indexOf('演奏審査_自由曲') >= 0) {
    return '自由曲';
  }

  // 「リサイタルの部」→「リサイタル」
  if (s.indexOf('リサイタル') >= 0) {
    return 'リサイタル';
  }

  // 「○○の部」形式から○○を抽出（旧形式対応）
  s = s.replace(/の部$/g, '').trim();

  return s;
}

/**
 * 審査・部門の生データから、末尾 _ピアノ / _うた で参加種別（ピアノ／うた）を推定する。
 * 名簿の「参加種別」列が空のときの補完用（新フォームの1問に部門+楽器が含まれる場合）。
 *
 * @param {string} rawValue 審査・部門の生データ
 * @returns {string} ピアノ / うた / 空
 */
function parseInstrumentCategoryFromDivisionRaw_(rawValue) {
  var s = String(rawValue || '').trim();
  if (!s) return '';
  s = s.replace(/【[a-zA-Zａ-ｚＡ-Ｚ]】/g, '').trim();
  if (!s) return '';

  var parts = s.split('_');
  var last = parts[parts.length - 1];
  if (last === 'ピアノ') return 'ピアノ';
  if (last === 'うた') return 'うた';

  return '';
}

/**
 * 名簿のコース列の値から参加種別とコース名を分割する。
 *
 * パターン:
 *   'ピアノ 幼児Aコース'  → { category: 'ピアノ', course: '幼児Aコース' }
 *   'うた 幼児コース'      → { category: 'うた',   course: '幼児コース' }
 *   '幼児Aコース'         → { category: '',       course: '幼児Aコース' }
 *
 * 先頭が「ピアノ」「うた」の場合は種別として分離し、残りをコース名とする。
 * どちらでもない場合は category を空文字にして全体をコース名とする。
 *
 * @param {string} rawValue コース列の生データ
 * @returns {{category: string, course: string}}
 */
function parseCourseColumn(rawValue) {
  var s = String(rawValue || '').trim();
  if (!s) return { category: '', course: '' };

  var knownCategories = ['ピアノ', 'うた', 'リサイタル'];
  for (var i = 0; i < knownCategories.length; i++) {
    var prefix = knownCategories[i];
    if (s.indexOf(prefix) === 0) {
      var rest = s.substring(prefix.length).trim();
      if (rest) {
        return { category: prefix, course: rest };
      }
    }
  }

  // 半角/全角スペースで分割を試みる
  var parts = s.split(/[\s　]+/);
  if (parts.length >= 2) {
    return { category: parts[0], course: parts.slice(1).join(' ') };
  }

  return { category: '', course: s };
}

/**
 * 参加種別を正規化する。
 *
 * 名簿の種別列（例: 「ピアノ部門」「うた部門」）を
 * 採点ルールマスタの形式（「ピアノ」「うた」）に変換する。
 *
 * 対応パターン:
 *   'ピアノ部門' → 'ピアノ'
 *   'うた部門'   → 'うた'
 *   'ピアノ'     → 'ピアノ'  (そのまま)
 *   'うた'       → 'うた'    (そのまま)
 *
 * @param {string} rawCategory 種別の生データ
 * @returns {string} 正規化された種別名
 */
function normalizeCategory(rawCategory) {
  var s = String(rawCategory || '').trim();
  if (!s) return '';

  // 「部門」サフィックスを除去
  s = s.replace(/部門$/g, '').trim();

  return s;
}

// ===========================================================================
// UI ヘルパー
// ===========================================================================

/**
 * ユーザーに進捗メッセージを表示する（トースト通知）。
 *
 * @param {string} message 表示するメッセージ
 * @param {number} [duration=5] 表示秒数
 */
function showProgress(message, duration) {
  SpreadsheetApp.getActiveSpreadsheet().toast(
    message,
    'ミューズ',
    duration || 5
  );
}

// ===========================================================================
// 審査員一覧の取得
// ===========================================================================

/**
 * 02_審査員一覧シートから審査員名の配列を返す。
 * 空行はスキップする。
 *
 * @returns {string[]} 審査員名の配列
 */
function getJudgeNames() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.JUDGES);
  if (!sheet) {
    throw new Error(
      CONFIG.SHEET_NAMES.JUDGES + ' シートが見つかりません。' +
      'テンプレートからコピーした運営管理シートを使用してください。'
    );
  }

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    throw new Error(
      '02_審査員一覧にデータがありません。' +
      '審査員名をA2セル以降に入力してから実行してください。'
    );
  }

  var headerMap = buildHeaderMap(sheet);
  var nameCol = getColByName(headerMap, CONFIG.JUDGE_COLUMNS.NAME, false);

  // ヘッダーが見つからない場合はA列を審査員名として扱う
  if (!nameCol) {
    nameCol = 1;
  }

  var data = sheet.getRange(2, nameCol, lastRow - 1, 1).getValues();
  var names = [];
  for (var i = 0; i < data.length; i++) {
    var name = String(data[i][0] || '').trim();
    if (name) {
      names.push(name);
    }
  }

  if (names.length === 0) {
    throw new Error(
      '02_審査員一覧に審査員名が入力されていません。' +
      '審査員名を入力してから実行してください。'
    );
  }
  return names;
}

// ===========================================================================
// 参加者一覧の取得
// ===========================================================================

/**
 * 01_参加者一覧シートから参加者データをオブジェクト配列で返す。
 * ヘッダー名で列を自動検出する。
 *
 * @returns {{
 *   headerMap: Map.<string, number>,
 *   participants: Array.<{
 *     receptionNo: string,
 *     name: string,
 *     furigana: string,
 *     division: string,
 *     category: string,
 *     course: string,
 *     venue: string,
 *     performanceTime: string,
 *     grade: string,
 *     rawRow: Array.<*>
 *   }>
 * }}
 */
function getParticipants() {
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
    throw new Error(
      '01_参加者一覧にデータがありません。' +
      '以下を確認してください:\n' +
      '1) 00_設定の「会場名」と「申し込み管理シートファイルID」が正しいか\n' +
      '2) IMPORTRANGE の許可（「アクセスを許可」）を実行したか\n' +
      '3) 運営DBの名簿｜生徒に該当会場のデータがあるか'
    );
  }

  var headerMap = buildHeaderMap(sheet);
  var allData = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  var PC = CONFIG.PARTICIPANT_COLUMNS;

  var participants = [];
  for (var i = 0; i < allData.length; i++) {
    var row = allData[i];
    var receptionNo = getValueFromRow(row, headerMap, PC.RECEPTION_NO, false);
    if (!receptionNo) continue;

    var rawDivision = getValueFromRow(row, headerMap, PC.DIVISION, false);
    var division = parseDivision(rawDivision);

    // コース列: 「ピアノ 幼児Aコース」→ category + course に分割
    var rawCourse = getValueFromRow(row, headerMap, PC.COURSE, false);
    var parsed = parseCourseColumn(rawCourse);

    // 参加種別列が独立している場合はそちらを優先。無ければ審査・部門末尾 _ピアノ/_うた を補完
    var categoryDirect = getValueFromRow(row, headerMap, PC.CATEGORY, false);
    var categoryFromDivision = parseInstrumentCategoryFromDivisionRaw_(rawDivision);
    var category = categoryDirect || categoryFromDivision || parsed.category;
    // 種別を正規化（「ピアノ部門」→「ピアノ」）
    category = normalizeCategory(category);
    var course = parsed.course;

    participants.push({
      receptionNo:     receptionNo,
      name:            getValueFromRow(row, headerMap, PC.NAME, false),
      furigana:        getValueFromRow(row, headerMap, PC.FURIGANA, false),
      division:        division,
      category:        category,
      course:          course,
      venue:           getValueFromRow(row, headerMap, PC.VENUE, false),
      performanceTime: getValueFromRow(row, headerMap, PC.PERFORMANCE, false),
      grade:           getValueFromRow(row, headerMap, PC.GRADE, false),
      rawRow:          row,
    });
  }

  return {
    headerMap: headerMap,
    participants: participants,
  };
}

// ===========================================================================
// ミニテスト関数（開発・検証用）
// Apps Script エディタで直接実行して動作確認に使用する。
// ===========================================================================

/**
 * テスト1: getSettings() の動作確認
 * 前提: 00_設定の「会場名」と「申し込み管理シートファイルID」が入力済み
 * 期待: 設定値が辞書としてログに表示される
 */
function test_getSettings() {
  var s = getSettings();
  Logger.log('=== getSettings() 結果 ===');
  Logger.log(JSON.stringify(s, null, 2));
  Logger.log('会場名: ' + s['会場名']);
  Logger.log('申し込み管理シートファイルID: ' + s['申し込み管理シートファイルID']);
}

/**
 * テスト2: getDbData('採点ルールマスタ') の動作確認
 * 前提: 00_設定の「申し込み管理シートファイルID」が正しい
 * 期待: 行数=50(ヘッダー1+データ49), ヘッダー先頭が 'ルールID'
 */
function test_getDbData() {
  var data = getDbData('採点ルールマスタ');
  Logger.log('=== getDbData("採点ルールマスタ") 結果 ===');
  Logger.log('行数: ' + data.length + '（期待値: 50）');
  Logger.log('ヘッダー: ' + data[0].join(', '));
  Logger.log('先頭データ: ' + data[1].join(', '));
}

/**
 * テスト3: assertEnvironment() の動作確認
 * 前提: 運営管理シートに必須シートが全て存在する
 * 期待: 正常時は 'OK' がログに出力。シートが不足していればエラー。
 */
function test_assertEnvironment() {
  assertEnvironment();
  Logger.log('=== assertEnvironment() 結果: OK ===');
}

/**
 * テスト4: getScoringRules() の動作確認
 * 前提: 運営DBの採点ルールマスタにデータがある
 * 期待: 有効なルール数(49件)がログに表示される
 */
function test_getScoringRules() {
  var rules = getScoringRules();
  Logger.log('=== getScoringRules() 結果 ===');
  Logger.log('有効ルール数: ' + rules.length + '（期待値: 49）');
  Logger.log('先頭ルール: ' + JSON.stringify(rules[0], null, 2));
}

/**
 * テスト5: parseDivision / parseCourseColumn / normalizeCategory の動作確認
 * 期待: パース結果がログに表示される
 */
function test_parsers() {
  Logger.log('=== parseDivision テスト ===');
  Logger.log('【a】演奏審査（課題曲の部） → ' + parseDivision('【a】演奏審査（課題曲の部）'));
  Logger.log('【b】演奏審査（自由曲の部） → ' + parseDivision('【b】演奏審査（自由曲の部）'));
  Logger.log('【c】動画審査の部 → ' + parseDivision('【c】動画審査の部'));
  Logger.log('【a】課題曲の部 → ' + parseDivision('【a】課題曲の部'));
  Logger.log('課題曲 → ' + parseDivision('課題曲'));
  Logger.log('【a】演奏審査_課題曲_ピアノ → ' + parseDivision('【a】演奏審査_課題曲_ピアノ'));
  Logger.log('【h】動画審査_自由曲_うた → ' + parseDivision('【h】動画審査_自由曲_うた'));
  Logger.log('種別推定(_ピアノ) → ' + parseInstrumentCategoryFromDivisionRaw_('【a】演奏審査_課題曲_ピアノ'));

  Logger.log('=== normalizeCategory テスト ===');
  Logger.log('ピアノ部門 → ' + normalizeCategory('ピアノ部門'));
  Logger.log('うた部門 → ' + normalizeCategory('うた部門'));
  Logger.log('ピアノ → ' + normalizeCategory('ピアノ'));

  Logger.log('=== parseCourseColumn テスト ===');
  var r1 = parseCourseColumn('ピアノ 幼児Aコース');
  Logger.log('ピアノ 幼児Aコース → category=' + r1.category + ', course=' + r1.course);
  var r2 = parseCourseColumn('うた 幼児コース');
  Logger.log('うた 幼児コース → category=' + r2.category + ', course=' + r2.course);
  var r3 = parseCourseColumn('幼児Aコース');
  Logger.log('幼児Aコース → category=' + r3.category + ', course=' + r3.course);
}
