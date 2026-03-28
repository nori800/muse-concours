/**
 * フォーム送信ログ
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
 * フォーム送信時の入口（動画URL・楽譜提出フォーム用）
 *
 * 重要: 関数名を onFormSubmit にしないこと。
 * onFormSubmit は「簡易トリガー」として動き、GmailApp は使えないためメール送信が失敗する。
 * メニュー「動画提出メール」→「フォーム送信トリガーをインストール」で
 * 本関数向けのインストール型トリガーを1回作成すること。
 */
function onVideoFormSubmit(e) {
  formSubmitTraceLog_("onVideoFormSubmit", "start", {
    sheet: e && e.range ? e.range.getSheet().getName() : null,
    row: e && e.range ? e.range.getRow() : null
  });

  try {
    appendVideoUrlFormToMeiboSheet_(e);
    formSubmitTraceLog_("meibo", "ok");
  } catch (meiboErr) {
    formSubmitTraceLog_(
      "meibo",
      "error: " + meiboErr.message,
      meiboErr.stack || null
    );
  }

  try {
    sendApplicationCompleteEmailOnFormSubmit_(e);
    formSubmitTraceLog_("mail", "sent");
  } catch (err) {
    formSubmitTraceLog_("mail", "error: " + err.message, err.stack || null);
    throw err;
  }
}

/**
 * スプレッドシートの「フォーム送信時」インストール型トリガーを onVideoFormSubmit に付与する（初回のみ）。
 * スプレッドシートを開いた状態で、メニューから実行するか、エディタから1回実行。
 */
function ensureVideoFormSubmitTrigger() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error("スプレッドシートを開いた状態で実行してください。");
  }
  var fn = "onVideoFormSubmit";
  var triggers = ScriptApp.getProjectTriggers();
  var i;
  for (i = 0; i < triggers.length; i++) {
    var t = triggers[i];
    if (
      t.getHandlerFunction() === fn &&
      t.getEventType() === ScriptApp.EventType.ON_FORM_SUBMIT
    ) {
      try {
        SpreadsheetApp.getUi().alert(
          "既にインストール型トリガーがあります。\n関数: " + fn
        );
      } catch (e0) {
        Logger.log("ensureVideoFormSubmitTrigger: 既存トリガーあり " + fn);
      }
      return;
    }
  }
  ScriptApp.newTrigger(fn).forSpreadsheet(ss).onFormSubmit().create();
  var msg =
    "インストール型トリガーを作成しました。\n関数: " +
    fn +
    "\n\n初回は権限の承認が必要です。旧「onFormSubmit」トリガーが残っていれば削除してください。";
  try {
    SpreadsheetApp.getUi().alert(msg);
  } catch (e1) {
    Logger.log("ensureVideoFormSubmitTrigger: " + msg);
  }
}

/**
 * 安全な関数呼び出し
 * 他ファイルで使っていなければ削除可
 */
function safeCall(fn, fallback) {
  try {
    const v = fn();
    return v === undefined || v === null ? fallback : v;
  } catch (e) {
    return fallback;
  }
}

/**
 * 設定シートの A列キー比較用（半角 | と全角 ｜ の差で行が一致しないのを防ぐ）
 */
function normalizeSettingKeyForLookup_(s) {
  return String(s || "")
    .trim()
    .replace(/\u3000/g, " ")
    .replace(/\|/g, "\uFF5C");
}

/**
 * 設定シート（A列=項目名, B列=値）から指定キーと一致する行の B を返す。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string} key A列の項目名（trim 一致。｜と|は同一視）
 * @returns {string}
 */
function getSettingValue_(sheet, key) {
  var lastRow = sheet.getLastRow();
  if (lastRow === 0) return "";

  var data = sheet.getRange(1, 1, lastRow, 2).getValues();
  var want = normalizeSettingKeyForLookup_(key);
  var i;
  for (i = 0; i < data.length; i++) {
    if (normalizeSettingKeyForLookup_(data[i][0]) === want) {
      return String(data[i][1] || "").trim();
    }
  }
  return "";
}