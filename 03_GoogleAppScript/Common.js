/**
 * 共通ユーティリティ関数
 * 
 * 各転記スクリプトから呼び出される共通処理を集約。
 * 特定の CONFIG オブジェクトに依存せず、引数によって動作を制御します。
 */

/**
 * 年度セットアップ成功時に記録。「最後にセットアップを実行したアカウント」だけが
 * onFormSubmit の本処理（採番・転記・メール）を行う（他ユーザーのトリガーは GAS から削除不可のため）。
 * 未設定のときは従来どおりゲートしない。
 */
var MUSE_FORM_SUBMIT_DESIGNATED_EMAIL_KEY_ = 'MUSE_FORM_SUBMIT_DESIGNATED_EMAIL';

/**
 * @return {boolean} 本処理を続けてよいとき true。ゲート未使用または現在の実行ユーザーが指定担当のとき。
 */
function museFormSubmitShouldRunForCurrentUser_() {
  var props = PropertiesService.getScriptProperties();
  var designated = String(props.getProperty(MUSE_FORM_SUBMIT_DESIGNATED_EMAIL_KEY_) || '').trim().toLowerCase();
  if (!designated) {
    return true;
  }
  var me = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  if (!me) {
    return true;
  }
  return me === designated;
}

/**
 * 年度セットアップでトリガー確保に成功したあとに呼ぶ。最後に実行したユーザーを正とする。
 */
function museRememberFormSubmitDesignatedUserFromSetup_() {
  var email = String(Session.getEffectiveUser().getEmail() || '').trim();
  if (!email) {
    return;
  }
  PropertiesService.getScriptProperties().setProperty(MUSE_FORM_SUBMIT_DESIGNATED_EMAIL_KEY_, email);
}

/**
 * フォーム送信チェーンの追跡用（実行ログで確認）
 * @param {string} tag 例: "名簿|生徒", "resolve"
 * @param {string} message
 * @param {Object} [meta] JSON.stringify 可能なら出力
 */
function formSubmitTraceLog_(tag, message, meta) {
  var extra = "";
  if (meta !== undefined && meta !== null) {
    try {
      extra = typeof meta === "string" ? meta : JSON.stringify(meta);
    } catch (e) {
      extra = String(meta);
    }
  }
  Logger.log("[FormSubmit:" + tag + "] " + message + (extra ? " | " + extra : ""));
}

/**
 * セルをプレーンテキスト表示にしたいときのベストエフォート。
 * Google スプレッドシートの「列の型」が付いた列では setNumberFormat が拒否されるため握りつぶす。
 * @param {GoogleAppsScript.Spreadsheet.Range} range
 */
function trySetRangePlainTextFormatBestEffort_(range) {
  try {
    range.setNumberFormat("@");
  } catch (err) {
    formSubmitTraceLog_("format", "setNumberFormat(@) をスキップ（型付き列など）: " + err.message, null);
  }
}

/**
 * 演奏時間セル用。日の端数（秒/86400）を [m]:ss で見せる。型付き列では失敗しうる。
 * @param {GoogleAppsScript.Spreadsheet.Range} range
 */
function trySetRangeDurationMinuteSecondFormatBestEffort_(range) {
  try {
    range.setNumberFormat("[m]:ss");
  } catch (err) {
    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("format", "setNumberFormat([m]:ss) をスキップ: " + err.message, null);
    }
  }
}

/**
 * 採番スクリプト（受付番号/動画受付番号）を先に走らせる
 * ※ onFormSubmit は Common.js で「採番＋メール」用のエントリにも使うため、採番本体は issueReceiptNumbersOnFormSubmit_ を直呼びする。
 */
function runReceiptNumberIssuerIfExists_(e) {
  try {
    if (typeof issueReceiptNumbersOnFormSubmit_ === "function") {
      issueReceiptNumbersOnFormSubmit_(e);
      SpreadsheetApp.flush();
    }
  } catch (err) {
    throw new Error("採番処理（issueReceiptNumbersOnFormSubmit_）の実行に失敗しました: " + err.message);
  }
}

/**
 * フォーム送信時（インストール型トリガーの唯一のエントリ）
 *
 * GAS のドキュメントロックは同一実行内では再入可能（再取得はno-op）のため、
 * 各転記関数が内部で取得するロックは問題なく動作する。
 *
 * 実行順:
 *   1) 受付番号・動画受付番号の採番
 *   2) 名簿｜生徒 へ転記
 *   3) 名簿｜指導者 へ転記
 *   4) 入金確認 へ転記
 *   5) 申込完了メール送信
 */
function onFormSubmit(e) {
  if (typeof formSubmitTraceLog_ === "function") {
    formSubmitTraceLog_("onFormSubmit", "chain-start", {
      sheet: e && e.range ? e.range.getSheet().getName() : null,
      row: e && e.range ? e.range.getRow() : null,
    });
  }

  if (typeof museFormSubmitShouldRunForCurrentUser_ === "function" && !museFormSubmitShouldRunForCurrentUser_()) {
    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("onFormSubmit", "skip-not-designated-runner", {
        effectiveUser: Session.getEffectiveUser().getEmail(),
      });
    }
    return;
  }

  // 1) 採番（他の転記関数の前に必ず実行）
  issueReceiptNumbersOnFormSubmit_(e);
  SpreadsheetApp.flush();

  // 2) 名簿｜生徒
  try {
    if (typeof onFormSubmitToStudentRoster === "function") onFormSubmitToStudentRoster(e);
  } catch (err) {
    formSubmitTraceLog_("名簿|生徒", "転記エラー: " + err.message, err.stack || null);
  }

  // 3) 名簿｜指導者
  try {
    if (typeof onFormSubmitToTeacherRoster === "function") onFormSubmitToTeacherRoster(e);
  } catch (err) {
    formSubmitTraceLog_("名簿|指導者", "転記エラー: " + err.message, err.stack || null);
  }

  // 4) 入金確認
  try {
    if (typeof onFormSubmitToPaymentSheet === "function") onFormSubmitToPaymentSheet(e);
  } catch (err) {
    formSubmitTraceLog_("入金確認", "転記エラー: " + err.message, err.stack || null);
  }

  // 5) 申込完了メール（データ処理完了後に送信）
  try {
    if (typeof sendApplicationCompleteEmailOnFormSubmit_ === "function") {
      sendApplicationCompleteEmailOnFormSubmit_(e);
    }
  } catch (err) {
    formSubmitTraceLog_("メール", "送信エラー: " + err.message, err.stack || null);
    notifyOfficeOfMailFailure_(e, err);
  }
}

/**
 * 申込完了メールの送信に失敗したことを事務局へ知らせる。
 * ログだけだと誰も見ないため（申込者に届いていないのに気づけない）、
 * スクリプト実行ユーザーのアドレスへ通知する。
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 * @param {Error} err
 */
function notifyOfficeOfMailFailure_(e, err) {
  try {
    var to = String(Session.getEffectiveUser().getEmail() || '').trim();
    if (!to) return;

    var where = '不明';
    try {
      if (e && e.range) {
        where = e.range.getSheet().getName() + ' の ' + e.range.getRow() + ' 行目';
      }
    } catch (eRange) {
      where = '不明（range 取得不可）';
    }

    var lines = [
      '申込完了メールの自動送信に失敗しました。申込者へ確認メールが届いていません。',
      '',
      '発生日時: ' + new Date(),
      '対象行  : ' + where,
      'エラー  : ' + (err && err.message ? err.message : String(err)),
      '',
      '申込データ自体はシートに記録されています。内容を確認のうえ、手動で連絡してください。'
    ];

    GmailApp.sendEmail(to, '【要対応】申込完了メールの自動送信に失敗しました', lines.join('\n'));
  } catch (notifyErr) {
    if (typeof formSubmitTraceLog_ === 'function') {
      formSubmitTraceLog_('メール', '失敗通知の送信にも失敗: ' + notifyErr.message, null);
    }
  }
}

/**
 * 出力先シートの存在確認とヘッダーの準備。
 * 型付き列を持つシートでは setValues/setFrozenRows が失敗する場合があるため、
 * ヘッダーが既に一致していれば上書きしない。
 */
function ensureDstSheetAndHeaders_(ss, sheetName, headers) {
  let dst = ss.getSheetByName(sheetName);
  if (!dst) dst = ss.insertSheet(sheetName);

  const lastCol = Math.max(dst.getLastColumn(), headers.length);
  const current = (lastCol > 0)
    ? dst.getRange(1, 1, 1, lastCol).getValues()[0].map(function(v) { return String(v || "").trim(); })
    : [];
  const isAllBlank = current.every(function(v) { return v === ""; });

  var headersMatch = !isAllBlank && headers.every(function(h, i) {
    return (current[i] || "") === String(h || "").trim();
  });

  if (headersMatch) {
    return dst;
  }

  try {
    dst.getRange(1, 1, 1, headers.length).setValues([headers]);
    SpreadsheetApp.flush();
    dst.setFrozenRows(1);
    if (isAllBlank) {
      dst.autoResizeColumns(1, headers.length);
    }
  } catch (err) {
    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("ensureDstSheet", "ヘッダー書き込み失敗（型付き列の可能性）: " + err.message,
        { sheetName: sheetName });
    }
  }
  return dst;
}

/**
 * シートのヘッダー名と列番号のマップを作成
 */
function buildHeaderMap_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return new Map();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = new Map();
  headers.forEach((h, i) => {
    const key = String(h || "").trim();
    if (key) map.set(key, i + 1); // 1-based
  });
  return map;
}

/**
 * 候補リストの中から存在する列番号を返す
 */
function getColByCandidates_(headerMap, candidates, required) {
  for (const name of candidates) {
    const col = headerMap.get(String(name).trim());
    if (col) return col;
  }
  if (required) throw new Error(`必要な列が見つかりません：${candidates.join(" / ")}`);
  return null;
}

/**
 * 候補リストの中から値を取得する
 */
function getValueByCandidates_(sheet, row, headerMap, candidates, required) {
  if (!candidates || candidates.length === 0) {
    if (required) throw new Error("必要な列候補が空です。");
    return "";
  }
  const col = getColByCandidates_(headerMap, candidates, required);
  if (!col) return "";
  return stringifySheetValue_(sheet.getRange(row, col).getValue());
}

/**
 * 演奏時間列専用：getDisplayValue を先に見て「0:40:00」を40秒などに直してから文字列化する。
 */
function getDurationValueByCandidates_(sheet, row, headerMap, candidates, required) {
  if (!candidates || candidates.length === 0) {
    if (required) throw new Error("必要な列候補が空です。");
    return "";
  }
  const col = getColByCandidates_(headerMap, candidates, required);
  if (!col) return "";
  const range = sheet.getRange(row, col);
  const dv = String(range.getDisplayValue() || "").trim();
  var fromDisplay = parseDurationDisplayStringToTotalSeconds_(dv);
  if (fromDisplay !== null) return formatTotalSecondsAsMinuteSecond_(fromDisplay);
  var raw = range.getValue();
  if (typeof raw === "number" && raw >= 0 && raw < 1 && raw === raw) {
    return formatTotalSecondsAsMinuteSecond_(Math.round(raw * 86400));
  }
  if (typeof raw === "number" && raw >= 1 && raw === Math.floor(raw) && raw < 864000) {
    return formatTotalSecondsAsMinuteSecond_(Math.floor(raw));
  }
  return stringifySheetValue_(raw);
}

/**
 * 総秒数を演奏時間表示「分:秒」（1:00＝1分0秒）にする。
 */
function formatTotalSecondsAsMinuteSecond_(totalSec) {
  if (totalSec < 0 || totalSec !== totalSec) totalSec = 0;
  totalSec = Math.floor(totalSec);
  var mm = Math.floor(totalSec / 60);
  var ss = totalSec % 60;
  return mm + ":" + String(ss).padStart(2, "0");
}

/**
 * 表示文字列（2桁区切りの分:秒 または 時:分:秒）から総秒数を得る。解釈できなければ null。
 * フォームの「0:40」（40秒）がシートで 0:40:00＝40分扱いになるため、
 * 「0:MM:00」かつ MM≥2 は MM を秒として扱う（0:01:00 は 1分＝60秒）。
 */
function parseDurationDisplayStringToTotalSeconds_(s) {
  if (s === null || s === undefined) return null;
  s = String(s).trim();
  if (!s) return null;

  var m2 = /^(\d{1,4}):(\d{2})$/.exec(s);
  if (m2) {
    var M = parseInt(m2[1], 10);
    var S = parseInt(m2[2], 10);
    if (S >= 60) return null;
    return M * 60 + S;
  }

  var m3 = /^(\d{1,3}):(\d{2}):(\d{2})$/.exec(s);
  if (m3) {
    var a = parseInt(m3[1], 10);
    var b = parseInt(m3[2], 10);
    var c = parseInt(m3[3], 10);
    if (a === 0 && c === 0) {
      if (b === 0) return 0;
      if (b === 1) return 60;
      if (b >= 2 && b <= 59) return b;
    }
    return a * 3600 + b * 60 + c;
  }

  return null;
}

/**
 * 演奏時間を総秒数に統一する（書き込み・読み取りの共通土台）。
 * 数値は「日の端数」（秒/86400）または総秒の整数として解釈する。
 * @param {*} v
 * @return {number|null}
 */
function durationLikeToTotalSeconds_(v) {
  if (v === null || v === undefined) return null;
  if (typeof v === "number" && !isNaN(v)) {
    if (v >= 0 && v < 1) return Math.round(v * 86400);
    if (v >= 1 && v === Math.floor(v) && v < 864000) return Math.floor(v);
    return null;
  }
  if (typeof v === "string") {
    var t = String(v).trim();
    if (!t) return null;
    if (t.charAt(0) === "'") t = t.substring(1).trim();
    var p = parseDurationDisplayStringToTotalSeconds_(t);
    if (p !== null) return p;
    var loose = /^(\d{1,4}):(\d{1,2})$/.exec(t);
    if (loose) {
      var M = parseInt(loose[1], 10);
      var S = parseInt(loose[2], 10);
      if (S < 60) return M * 60 + S;
    }
    return null;
  }
  if (v instanceof Date) {
    var y = v.getFullYear();
    if (y === 1899 || y === 1900) {
      var h = v.getHours();
      var m = v.getMinutes();
      var sec = v.getSeconds();
      if (h === 0 && sec === 0) {
        if (m === 0) return 0;
        if (m === 1) return 60;
        if (m >= 2 && m <= 59) return m;
        return m * 60;
      }
      return h * 3600 + m * 60 + sec;
    }
  }
  return null;
}

/**
 * 演奏時間など「分:秒」相当の値を表示用文字列にする（読み取り用）。
 * シートが時刻型で Date になっている場合は 1899/1900 基準。
 * 注意: 「0:40」が 0時間40分0秒として格納されると従来は40分相当になるため、
 * 時・秒が0で分のみのときは運用上「分:秒」の秒が分欄に誤格納されたものとして補正する。
 */
function durationLikeToDisplayString_(v) {
  if (v === null || v === undefined) return "";
  if (typeof v === "number" && !isNaN(v)) {
    if (v >= 0 && v < 1) return formatTotalSecondsAsMinuteSecond_(Math.round(v * 86400));
    if (v >= 1 && v === Math.floor(v) && v < 864000) {
      return formatTotalSecondsAsMinuteSecond_(Math.floor(v));
    }
  }
  if (typeof v === "string") {
    var parsed = parseDurationDisplayStringToTotalSeconds_(v);
    if (parsed !== null) return formatTotalSecondsAsMinuteSecond_(parsed);
    return v.trim();
  }
  if (v instanceof Date) {
    var tsDate = durationLikeToTotalSeconds_(v);
    if (tsDate !== null) return formatTotalSecondsAsMinuteSecond_(tsDate);
  }
  return String(v).trim();
}

/**
 * setValues 用：演奏時間を「日の端数」（秒/86400）の数値で書き、表示は [m]:ss に任せる。
 * 先頭 ' のテキストは下流（数式・別処理）で詰まりやすいため使わない。
 * 「該当なし」など数値化できない文言はそのまま文字列で返す。
 */
function durationLikeValueForSheetWrite_(v) {
  if (v === null || v === undefined) return "";
  if (typeof v === "string") {
    var sRaw = v.trim();
    if (!sRaw) return "";
    var t = sRaw.charAt(0) === "'" ? sRaw.substring(1).trim() : sRaw;
    if (t !== "" && !/^[\d':.\s\-]+$/.test(t)) {
      return sRaw;
    }
  }
  var secs = durationLikeToTotalSeconds_(v);
  if (secs !== null && secs >= 0 && secs < 864000) {
    return secs / 86400;
  }
  return durationLikeToDisplayString_(v);
}

/**
 * セル値を文字列化する。
 * 「演奏時間（分:秒）」などがシート上で時刻として解釈され Date になる場合、
 * 経過時間を「分:秒」（0:40＝40秒、1:00＝1分0秒）に直す。
 */
function stringifySheetValue_(v) {
  if (v === null || v === undefined) return "";
  if (v instanceof Date) {
    var y = v.getFullYear();
    if (y === 1899 || y === 1900) return durationLikeToDisplayString_(v);
  }
  return String(v).trim();
}

/**
 * 受付番号による二重登録チェック
 */
function alreadyExistsByReception_(dstSheet, reception) {
  const lastRow = dstSheet.getLastRow();
  if (lastRow <= 1) return false;

  const finder = dstSheet
    .getRange(2, 1, lastRow - 1, 1)
    .createTextFinder(reception)
    .matchEntireCell(true);

  return !!finder.findNext();
}

/**
 * 氏名の結合
 */
function joinName_(last, first, separator) {
  return [String(last || "").trim(), String(first || "").trim()]
    .filter(Boolean)
    .join(separator);
}

/**
 * 安全な関数呼び出し
 */
function safeCall(fn, fallback) {
  try {
    const v = fn();
    return v === undefined || v === null ? fallback : v;
  } catch (e) {
    return fallback;
  }
}
