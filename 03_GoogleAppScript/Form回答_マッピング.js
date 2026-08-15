/**
 * 新規フォーム（一次回答シート）→ 正本「Form回答_正本」への行マッピング
 *
 * - 参加部門（選択）の 【a】〜【i】 を、正本では VenuePack の parseDivision が解釈できる
 *   従来表記（例: 【a】演奏審査（課題曲の部））へ正規化（ブロック a〜e に対応）
 * - 新フォームのブロック列（a.〜i.）を、旧ブロック列（a.〜e.）へ振り分け
 * - syncFormSubmitRowToCanonicalSheet_(e) はフォーム送信時に受付番号処理の前に呼ぶ想定
 */

var FORM_CANONICAL_SHEET_NAME = "Form回答_正本";

/**
 * 正本のヘッダー行（順序固定）
 * （ユーザー定義どおり）
 */
var FORM_CANONICAL_HEADERS = [
  "タイムスタンプ", "申込者区分", "性（漢字）", "名（漢字）", "セイ（フリガナ）", "メイ（フリガナ）",
  "電話番号（ハイフンなし）", "郵便番号（ハイフンなし・7桁）", "住所（都道府県から）", "メールアドレス",
  "メールアドレス（確認用）", "参加部門（選択）", "a.参加種別", "a.参加会場", "a.学年", "a.コース",
  "a.性（漢字）", "a.名（漢字）", "a.セイ（フリガナ）", "a.メイ（フリガナ）", "a.生年月日（8桁）",
  "a.郵便番号（ハイフンなし・7桁）", "a.住所（都道府県から）", "a.電話番号（ハイフンなし）",
  "b.参加種別", "b.参加会場", "b.学年", "b.コース", "b.曲名", "b.作曲者", "b.演奏時間（分:秒）",
  "b.性（漢字）", "b.名（漢字）", "b.セイ（フリガナ）", "b.メイ（フリガナ）", "b.生年月日（8桁）",
  "b.郵便番号（ハイフンなし・7桁）", "b.住所（都道府県から）", "b.電話番号（ハイフンなし）",
  "c.参加種別", "c.参加会場", "c.学年", "c.コース", "c.曲目", "c.作曲者", "c.演奏時間（分:秒）", "c.性（漢字）",
  "c.名（漢字）", "c.セイ（フリガナ）", "c.メイ（フリガナ）", "c.生年月日（YYYYMMDD）",
  "c.郵便番号（ハイフンなし・7桁）", "c.住所（都道府県から）", "c.電話番号（ハイフンなし）",
  "d.動画審査時期", "d.参加種別", "d.学年", "d.コース", "d.性（漢字）", "d.名（漢字）", "d.セイ（フリガナ）",
  "d.メイ（フリガナ）", "d.生年月日（YYYYMMDD）", "d.郵便番号（ハイフンなし・7桁）", "d.住所（都道府県から）",
  "d.電話番号（ハイフンなし）", "e.動画審査時期", "e.参加種別", "e.学年", "e.コース", "e.曲目",
  "e.作曲者", "e.演奏時間（分:秒）", "e.性（漢字）", "e.名（漢字）", "e.セイ（フリガナ）", "e.メイ（フリガナ）",
  "e.生年月日（YYYYMMDD）", "e.郵便番号（ハイフンなし・7桁）", "e.住所（都道府県から）", "e.電話番号（ハイフンなし）",
  "受付番号", "動画受付番号"
];

/**
 * 参加部門先頭の 【a】〜【i】 → 正本で使う 【a】〜【e】 への対応（先頭括弧のみ置換）
 * typeField: 補完する「参加種別」列（a/b/c/d/e のいずれか1列）
 */
var FORM_DIVISION_ROUTE = {
  a: { targetBracket: "a", sourcePrefix: "a", targetPrefix: "a", typeField: "a.参加種別", typeValue: "ピアノ部門" },
  b: { targetBracket: "a", sourcePrefix: "b", targetPrefix: "a", typeField: "a.参加種別", typeValue: "うた部門" },
  c: { targetBracket: "b", sourcePrefix: "c", targetPrefix: "b", typeField: "b.参加種別", typeValue: "ピアノ部門" },
  d: { targetBracket: "b", sourcePrefix: "d", targetPrefix: "b", typeField: "b.参加種別", typeValue: "うた部門" },
  e: { targetBracket: "c", sourcePrefix: "e", targetPrefix: "c", typeField: "c.参加種別", recitalKindFromForm: true },
  f: { targetBracket: "d", sourcePrefix: "f", targetPrefix: "d", typeField: "d.参加種別", typeValue: "ピアノ部門" },
  g: { targetBracket: "d", sourcePrefix: "g", targetPrefix: "d", typeField: "d.参加種別", typeValue: "うた部門" },
  h: { targetBracket: "e", sourcePrefix: "h", targetPrefix: "e", typeField: "e.参加種別", typeValue: "ピアノ部門" },
  i: { targetBracket: "e", sourcePrefix: "i", targetPrefix: "e", typeField: "e.参加種別", typeValue: "うた部門" }
};

var FORM_SHARED_HEADER_NAMES = [
  "タイムスタンプ", "申込者区分", "性（漢字）", "名（漢字）", "セイ（フリガナ）", "メイ（フリガナ）",
  "電話番号（ハイフンなし）", "郵便番号（ハイフンなし・7桁）", "住所（都道府県から）", "メールアドレス",
  "メールアドレス（確認用）"
];

/** 同一 onFormSubmit 実行内で、一次の回答行 → 正本の行 を記録（名簿・入金が参照） */
var canonicalRowCacheForSubmit_ = null;

/**
 * フォーム送信イベントの「どのシートの何行目か」を一意にするキー（採番キャッシュと同一形式）
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 * @return {string|null}
 */
function getFormSubmitSourceRowCacheKey_(e) {
  if (!e || !e.range) return null;
  return String(e.range.getSheet().getSheetId()) + ":" + String(e.range.getRow());
}

/**
 * A列タイムスタンプの一致（Date のミリ秒比較を含む）
 * @param {*} a
 * @param {*} b
 * @return {boolean}
 */
function cellTimestampsLikelyEqual_(a, b) {
  if (a instanceof Date && b instanceof Date) {
    return a.getTime() === b.getTime();
  }
  return String(a) === String(b);
}

/**
 * sync 完了後に呼び、転記系が正本の行番号を引けるようにする
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} row 1-based
 */
function registerCanonicalRowForSubmit_(e, sheet, row) {
  if (!e || !e.range || !sheet || row < 1) return;
  var key = getFormSubmitSourceRowCacheKey_(e);
  if (!key) return;
  canonicalRowCacheForSubmit_ = { key: key, sheet: sheet, row: row };
}

/**
 * 名簿・入金などが参照する「正本のシートと行」。
 * 1) Form自動転記_受付番号 の receiptSyncCacheForSubmit_（採番直後・最優先）
 * 2) registerCanonicalRowForSubmit_ のキャッシュ
 * 3) 正本シートへの直接フォーム送信
 * 4) タイムスタンプ（A列）照合
 *
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 * @return {{ sheet: GoogleAppsScript.Spreadsheet.Sheet, row: number } | null}
 */
function resolveCanonicalSourceRowForFollowup_(e) {
  if (!e || !e.range) {
    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("resolve", "中止（e.range なし）", null);
    }
    return null;
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var evSheet = e.range.getSheet();
  var evRow = e.range.getRow();
  var cacheKey = getFormSubmitSourceRowCacheKey_(e);
  if (!cacheKey) {
    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("resolve", "中止（cacheKey なし）", null);
    }
    return null;
  }

  if (typeof formSubmitTraceLog_ === "function") {
    formSubmitTraceLog_("resolve", "検索開始", {
      cacheKey: cacheKey,
      evSheet: evSheet.getName(),
      evRow: evRow,
    });
  }

  // 採番処理が同一実行内でセットするキャッシュ（キー形式を getFormSubmitSourceRowCacheKey_ に統一）
  if (typeof receiptSyncCacheForSubmit_ !== "undefined" && receiptSyncCacheForSubmit_ && receiptSyncCacheForSubmit_.key === cacheKey) {
    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("resolve", "ヒット: receiptSyncCacheForSubmit_", { row: receiptSyncCacheForSubmit_.row });
    }
    return { sheet: receiptSyncCacheForSubmit_.sheet, row: receiptSyncCacheForSubmit_.row };
  }

  if (canonicalRowCacheForSubmit_ && canonicalRowCacheForSubmit_.key === cacheKey) {
    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("resolve", "ヒット: canonicalRowCacheForSubmit_", { row: canonicalRowCacheForSubmit_.row });
    }
    return { sheet: canonicalRowCacheForSubmit_.sheet, row: canonicalRowCacheForSubmit_.row };
  }

  if (String(evSheet.getName()) === FORM_CANONICAL_SHEET_NAME) {
    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("resolve", "ヒット: 正本シート直接", { row: evRow });
    }
    return { sheet: evSheet, row: evRow };
  }

  var canon = ss.getSheetByName(FORM_CANONICAL_SHEET_NAME);
  if (!canon || canon.getLastRow() <= 1) {
    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("resolve", "失敗（正本なし／データなし）", { lastRow: canon ? canon.getLastRow() : null });
    }
    return null;
  }

  var ts = evSheet.getRange(evRow, 1).getValue();
  var lastRow = canon.getLastRow();
  if (cellTimestampsLikelyEqual_(canon.getRange(lastRow, 1).getValue(), ts)) {
    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("resolve", "ヒット: タイムスタンプ＝正本最終行", { row: lastRow });
    }
    return { sheet: canon, row: lastRow };
  }
  var scanFrom = Math.max(2, lastRow - 50);
  for (var r = lastRow; r >= scanFrom; r--) {
    if (cellTimestampsLikelyEqual_(canon.getRange(r, 1).getValue(), ts)) {
      if (typeof formSubmitTraceLog_ === "function") {
        formSubmitTraceLog_("resolve", "ヒット: タイムスタンプ走査", { row: r });
      }
      return { sheet: canon, row: r };
    }
  }
  if (typeof formSubmitTraceLog_ === "function") {
    formSubmitTraceLog_("resolve", "失敗（タイムスタンプ不一致）", { tsSample: String(ts) });
  }
  return null;
}

/**
 * フォーム送信イベントから、正本シートの対象行を用意する。
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 * @return {{ sheet: GoogleAppsScript.Spreadsheet.Sheet, row: number } | null}
 */
function syncFormSubmitRowToCanonicalSheet_(e) {
  if (!e || !e.range) return null;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var srcSheet = e.range.getSheet();
  var srcRow = e.range.getRow();
  if (srcRow <= 1) return null;

  var lastCol = srcSheet.getLastColumn();
  var headers = srcSheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var values = srcSheet.getRange(srcRow, 1, 1, lastCol).getValues()[0];

  // 正本が既に旧列定義でフォーム直結している場合はマッピングせずその行を採番
  if (String(srcSheet.getName()) === FORM_CANONICAL_SHEET_NAME && isCanonicalFormResponseHeaderRow_(headers)) {
    var r1 = { sheet: srcSheet, row: srcRow };
    registerCanonicalRowForSubmit_(e, r1.sheet, r1.row);
    return r1;
  }

  if (!isNewFormHeaderRow_(headers)) {
    throw new Error(
      "一次シートのヘッダーが新フォーム想定と一致しません（f.動画審査時期 等）。正本へのマッピングを見直してください。"
    );
  }

  var rowVals = buildCanonicalRowFromNewForm_(headers, values);
  var canonSheet = ensureDstSheetAndHeaders_(ss, FORM_CANONICAL_SHEET_NAME, FORM_CANONICAL_HEADERS);

  var n = FORM_CANONICAL_HEADERS.length;

  if (String(srcSheet.getName()) === FORM_CANONICAL_SHEET_NAME) {
    // 電話番号は「@ 書式を当ててから書く」。順序が逆だと先頭0が落ちる（2026-08-13 修正）
    applyTextFormatToPhoneColumnsOnRow_(canonSheet, srcRow);
    canonSheet.getRange(srcRow, 1, 1, n).setValues([rowVals]);
    applyDurationFormatToCanonicalRow_(canonSheet, srcRow);
    var r2 = { sheet: canonSheet, row: srcRow };
    registerCanonicalRowForSubmit_(e, r2.sheet, r2.row);
    return r2;
  }

  // appendRow だと書式適用が後追いになり先頭0が落ちるため、行を確保してから書式→値の順で書く。
  // 呼び出し元（issueReceiptNumbersOnFormSubmit_）のドキュメントロック内である前提。
  var appendedRow = canonSheet.getLastRow() + 1;
  if (appendedRow > canonSheet.getMaxRows()) {
    canonSheet.insertRowsAfter(canonSheet.getMaxRows(), 1);
  }
  applyTextFormatToPhoneColumnsOnRow_(canonSheet, appendedRow);
  canonSheet.getRange(appendedRow, 1, 1, n).setValues([rowVals]);
  applyDurationFormatToCanonicalRow_(canonSheet, appendedRow);
  var r3 = { sheet: canonSheet, row: appendedRow };
  registerCanonicalRowForSubmit_(e, r3.sheet, r3.row);
  return r3;
}

/**
 * 正本テンプレート列（a.参加種別 あり・新フォームの f 列なし）
 * @param {string[]} headers
 * @return {boolean}
 */
function isCanonicalFormResponseHeaderRow_(headers) {
  var set = {};
  for (var i = 0; i < headers.length; i++) {
    set[String(headers[i] || "").trim()] = true;
  }
  return set["a.参加種別"] === true && set["f.動画審査時期"] !== true;
}

/**
 * @param {string[]} headers
 * @return {boolean}
 */
function isNewFormHeaderRow_(headers) {
  var set = {};
  for (var i = 0; i < headers.length; i++) {
    set[String(headers[i] || "").trim()] = true;
  }
  return set["f.動画審査時期"] === true && set["参加部門（選択）"] === true;
}

/**
 * @param {string[]} sourceHeaders
 * @param {any[]} sourceRow
 * @return {any[]}
 */
function buildCanonicalRowFromNewForm_(sourceHeaders, sourceRow) {
  var sourceMap = buildHeaderIndexMap_(sourceHeaders);
  var canonLen = FORM_CANONICAL_HEADERS.length;
  var out = [];
  for (var i = 0; i < canonLen; i++) {
    out.push("");
  }

  for (var s = 0; s < FORM_SHARED_HEADER_NAMES.length; s++) {
    var name = FORM_SHARED_HEADER_NAMES[s];
    var ci = indexOfHeader_(FORM_CANONICAL_HEADERS, name);
    var si = sourceMap[name];
    if (ci >= 0 && si !== undefined) {
      out[ci] = sourceRow[si];
    }
  }

  var rawDivision = String(sourceMap["参加部門（選択）"] !== undefined ? sourceRow[sourceMap["参加部門（選択）"]] : "").trim();
  var divKey = extractDivisionBracketKey_(rawDivision);
  if (!divKey || !FORM_DIVISION_ROUTE[divKey]) {
    throw new Error("参加部門（選択）から 【a】〜【i】 を判定できませんでした: " + rawDivision);
  }

  var route = FORM_DIVISION_ROUTE[divKey];
  var canonIdx = buildHeaderIndexMap_(FORM_CANONICAL_HEADERS);

  applyRouteBlockToOutput_(out, canonIdx, sourceMap, sourceRow, route, rawDivision);

  applyPhoneNormalizationToCanonicalRow_(out);
  applyDurationLikePlainTextForCanonicalRow_(out);
  return out;
}

/**
 * 正本1行の「演奏時間」列に [m]:ss 表示形式を付ける（値は durationLikeValueForSheetWrite_ の日端数数値）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} row 1-based
 */
function applyDurationFormatToCanonicalRow_(sheet, row) {
  if (typeof trySetRangeDurationMinuteSecondFormatBestEffort_ !== "function") return;
  var lastCol = sheet.getLastColumn();
  if (lastCol < 1 || row < 1) return;
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  for (var c = 0; c < headers.length; c++) {
    if (String(headers[c] || "").indexOf("演奏時間") >= 0) {
      trySetRangeDurationMinuteSecondFormatBestEffort_(sheet.getRange(row, c + 1));
    }
  }
}

/**
 * 正本の「演奏時間」列を日の端数（秒/86400）で書く（下流でテキスト ' による詰まりを避ける）
 * @param {any[]} out
 */
function applyDurationLikePlainTextForCanonicalRow_(out) {
  if (typeof durationLikeValueForSheetWrite_ !== "function") return;
  for (var i = 0; i < FORM_CANONICAL_HEADERS.length && i < out.length; i++) {
    if (String(FORM_CANONICAL_HEADERS[i]).indexOf("演奏時間") >= 0) {
      out[i] = durationLikeValueForSheetWrite_(out[i]);
    }
  }
}

/**
 * スプレッドシートが数値化した電話番号（先頭0欠落）を、桁だけの文字列に直して先頭0を補う
 * @param {any} raw
 * @return {string}
 */
function normalizePhoneDigitsLeadingZero_(raw) {
  if (raw === null || raw === undefined || raw === "") return "";
  var s = String(raw).trim();
  if (s === "") return "";
  var digits = s.replace(/\D/g, "");
  if (digits.length === 0) return s;
  if (digits.length >= 9 && digits.length <= 11 && digits.charAt(0) !== "0") {
    digits = "0" + digits;
  }
  return digits;
}

/**
 * @param {any[]} out 正本1行
 */
function applyPhoneNormalizationToCanonicalRow_(out) {
  for (var i = 0; i < FORM_CANONICAL_HEADERS.length; i++) {
    var h = FORM_CANONICAL_HEADERS[i];
    if (String(h).indexOf("電話番号") >= 0) {
      out[i] = normalizePhoneDigitsLeadingZero_(out[i]);
    }
  }
}

/**
 * 電話列を文字列表示にし、再び数値化されにくくする
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} row 1-based
 */
function applyTextFormatToPhoneColumnsOnRow_(sheet, row) {
  var lastCol = sheet.getLastColumn();
  if (lastCol < 1 || row < 1) return;
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  for (var c = 0; c < headers.length; c++) {
    if (String(headers[c] || "").indexOf("電話番号") >= 0) {
      sheet.getRange(row, c + 1).setNumberFormat("@");
    }
  }
}

/**
 * @param {any[]} out
 * @param {Object} canonIdx ヘッダー名→0-based index
 * @param {Object} sourceMap
 * @param {any[]} sourceRow
 * @param {Object} route
 * @param {string} rawDivision
 */
function applyRouteBlockToOutput_(out, canonIdx, sourceMap, sourceRow, route, rawDivision) {
  var targetBracket = route.targetBracket;
  var sourcePrefix = route.sourcePrefix;
  var targetPrefix = route.targetPrefix;

  var divCanon = canonIdx["参加部門（選択）"];
  if (divCanon !== undefined) {
    out[divCanon] = canonicalParticipationDivisionText_(route, rawDivision);
  }

  var typeCols = ["a.参加種別", "b.参加種別", "c.参加種別", "d.参加種別", "e.参加種別"];
  for (var t = 0; t < typeCols.length; t++) {
    var tc = canonIdx[typeCols[t]];
    if (tc !== undefined) out[tc] = "";
  }

  if (route.recitalKindFromForm && route.typeField) {
    var tri = canonIdx[route.typeField];
    if (tri !== undefined) out[tri] = resolveRecitalKindFromRawDivision_(rawDivision);
  } else if (route.typeField && route.typeValue !== null && route.typeValue !== undefined) {
    var ti = canonIdx[route.typeField];
    if (ti !== undefined) out[ti] = route.typeValue;
  }

  for (var h = 0; h < FORM_CANONICAL_HEADERS.length; h++) {
    var canonName = FORM_CANONICAL_HEADERS[h];
    if (!canonName.startsWith(targetPrefix + ".")) continue;
    if (typeCols.indexOf(canonName) >= 0) continue;

    var suffix = canonName.slice(targetPrefix.length + 1);
    var sourceName = sourcePrefix + "." + suffix;

    var alias = tryHeaderAliasForBlock_(targetPrefix, sourcePrefix, canonName, sourceName);
    if (alias) sourceName = alias;

    var v = "";
    if (sourceMap[sourceName] !== undefined) {
      v = sourceRow[sourceMap[sourceName]];
    }
    out[h] = v;
  }
}

/**
 * ブロック固有の列名ゆれ（曲名↔曲目 等）
 */
function tryHeaderAliasForBlock_(targetPrefix, sourcePrefix, canonName, sourceName) {
  if (targetPrefix === "b" && canonName === "b.曲名") {
    if (sourcePrefix === "c") return "c.曲名";
    if (sourcePrefix === "d") return "d.曲名";
  }
  return null;
}

/**
 * フォームの参加部門生値（例: 【e】リサイタル_ピアノ）からリサイタル「参加種別」を決める。
 * @param {string} rawDivision
 * @return {string}
 */
function resolveRecitalKindFromRawDivision_(rawDivision) {
  var s = String(rawDivision || "");
  if (/_うた/.test(s)) return "うた部門";
  if (/_ピアノ/.test(s)) return "ピアノ部門";
  return "ピアノ部門";
}

/**
 * 正本「参加部門（選択）」に書く文言（名簿→VenuePack の parseDivision と整合）
 * targetBracket: a=課題曲ブロック, b=自由曲, c=リサイタル, d/e=動画（受付番号ロジック用の 【d】【e】）
 * @param {{ targetBracket: string }} route FORM_DIVISION_ROUTE の1要素
 * @param {string} rawDivision フォームの参加部門の生値（フォールバック用）
 * @return {string}
 */
function canonicalParticipationDivisionText_(route, rawDivision) {
  var tb = route && route.targetBracket ? String(route.targetBracket) : "";
  if (tb === "a") return "【a】演奏審査（課題曲の部）";
  if (tb === "b") return "【b】演奏審査（自由曲の部）";
  if (tb === "c") return "【c】リサイタル部門";
  if (tb === "d") return "【d】動画審査の部";
  if (tb === "e") return "【e】動画審査の部";
  return normalizeDivisionLeadingBracket_(rawDivision, tb || "a");
}

/**
 * @param {string} raw
 * @param {string} targetBracket a〜e の1文字
 * @return {string}
 */
function normalizeDivisionLeadingBracket_(raw, targetBracket) {
  var s = String(raw || "").trim();
  return s.replace(/^【[a-i]】/, "【" + targetBracket + "】");
}

/**
 * @param {string} raw
 * @return {string|null} a〜i の1文字
 */
function extractDivisionBracketKey_(raw) {
  var m = String(raw || "").trim().match(/^【([a-i])】/);
  return m ? m[1] : null;
}

/**
 * @param {string[]} headers
 * @return {Object} ヘッダー名 → 0-based 列インデックス
 */
function buildHeaderIndexMap_(headers) {
  var map = {};
  for (var i = 0; i < headers.length; i++) {
    var k = String(headers[i] || "").trim();
    if (k) map[k] = i;
  }
  return map;
}

/**
 * @param {string[]} arr
 * @param {string} name
 * @return {number} 0-based index or -1
 */
function indexOfHeader_(arr, name) {
  for (var i = 0; i < arr.length; i++) {
    if (String(arr[i] || "").trim() === name) return i;
  }
  return -1;
}
