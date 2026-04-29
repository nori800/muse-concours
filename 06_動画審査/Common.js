/**
 * 動画受付のセットアップ（または ensureVideoFormSubmitTrigger）成功時に記録。
 * 複数アカウントに onFormSubmit トリガーが残ると二重実行になるため、最後にセットアップしたユーザーのみ本処理する。
 * 未設定のときはゲートしない（従来どおり）。
 */
var MUSE_FORM_SUBMIT_DESIGNATED_EMAIL_KEY_ = 'MUSE_FORM_SUBMIT_DESIGNATED_EMAIL';

/**
 * @return {boolean} 本処理を続けてよいとき true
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
 * トリガー確保後に呼ぶ。最後に実行したユーザーを正とする。
 */
function museRememberFormSubmitDesignatedUserFromSetup_() {
  var email = String(Session.getEffectiveUser().getEmail() || '').trim();
  if (!email) {
    return;
  }
  PropertiesService.getScriptProperties().setProperty(MUSE_FORM_SUBMIT_DESIGNATED_EMAIL_KEY_, email);
}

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
 * メニュー「セットアップ」→「動画受付のセットアップ」で登録する自動処理設定により
 * 本関数向けのインストール型トリガーを1回作成すること。
 */
function onVideoFormSubmit(e) {
  formSubmitTraceLog_("onVideoFormSubmit", "start", {
    sheet: e && e.range ? e.range.getSheet().getName() : null,
    row: e && e.range ? e.range.getRow() : null
  });

  if (typeof museFormSubmitShouldRunForCurrentUser_ === "function" && !museFormSubmitShouldRunForCurrentUser_()) {
    formSubmitTraceLog_("onVideoFormSubmit", "skip-not-designated-runner", {
      effectiveUser: Session.getEffectiveUser().getEmail()
    });
    return;
  }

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
 * フォーム送信時の自動処理設定（完了メール等）を登録する。通常は「動画受付のセットアップ」から呼ぶ。
 * @param {boolean} [opt_silent] true のときダイアログなし（統合セットアップ用）
 * @returns {{ created: boolean, existed: boolean }}
 */
function ensureVideoFormSubmitTrigger(opt_silent) {
  var silent = Boolean(opt_silent);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error("スプレッドシートを開いた状態で実行してください。");
  }
  var fn = "onVideoFormSubmit";
  var ssId = ss.getId();
  var triggers = ScriptApp.getProjectTriggers();
  var i;
  for (i = 0; i < triggers.length; i++) {
    var t = triggers[i];
    if (t.getHandlerFunction() !== fn) continue;
    if (t.getEventType() !== ScriptApp.EventType.ON_FORM_SUBMIT) continue;
    var sid = t.getTriggerSourceId();
    if (sid && String(sid) === String(ssId)) {
      if (typeof museRememberFormSubmitDesignatedUserFromSetup_ === "function") {
        museRememberFormSubmitDesignatedUserFromSetup_();
      }
      if (!silent) {
        try {
          SpreadsheetApp.getUi().alert(
            "確認",
            "自動処理設定（フォーム送信時）は、すでに登録されています。\nこのアカウントを「自動応答の担当」として記録しました。",
            SpreadsheetApp.getUi().ButtonSet.OK
          );
        } catch (e0) {
          Logger.log("ensureVideoFormSubmitTrigger: 既存の自動処理設定あり handler=" + fn);
        }
      }
      return { created: false, existed: true };
    }
  }
  ScriptApp.newTrigger(fn).forSpreadsheet(ss).onFormSubmit().create();
  if (typeof museRememberFormSubmitDesignatedUserFromSetup_ === "function") {
    museRememberFormSubmitDesignatedUserFromSetup_();
  }
  var msg =
    "自動処理設定（フォーム送信時）を新規登録しました。\n初回は権限の承認が求められることがあります。\n簡易トリガー用の「onFormSubmit」が残っていれば、重複実行を避けるため削除してください。";
  Logger.log("ensureVideoFormSubmitTrigger: handler=" + fn + " 作成済み");
  if (!silent) {
    try {
      SpreadsheetApp.getUi().alert("完了", msg, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e1) {
      Logger.log("ensureVideoFormSubmitTrigger: " + msg);
    }
  }
  return { created: true, existed: false };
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

/**
 * 設定シート（A=キー, B=値）。キーがあれば B を更新、なければ行追加。
 * キー照合は normalizeSettingKeyForLookup_ と同じ（｜と|の揺れを吸収）。
 */
function setSettingValueOrAppendToSheet_(sheet, key, value) {
  var lastRow = sheet.getLastRow();
  var data = lastRow >= 1 ? sheet.getRange(1, 1, lastRow, 2).getValues() : [];
  var want = normalizeSettingKeyForLookup_(key);
  var i;
  for (i = 0; i < data.length; i++) {
    if (normalizeSettingKeyForLookup_(data[i][0]) === want) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

/**
 * B 列が HYPERLINK / リッチテキストのみで getValues が空でも URL を取得する。
 * A 列キーは normalizeSettingKeyForLookup_ と同じ規則で一致させる。
 */
function readSettingBUrlLikeValue_(sheet, key) {
  var v = getSettingValue_(sheet, key);
  if (v) return String(v).trim();
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return "";
  var want = normalizeSettingKeyForLookup_(key);
  var data = sheet.getRange(1, 1, lastRow, 2).getValues();
  var i;
  for (i = 0; i < data.length; i++) {
    if (normalizeSettingKeyForLookup_(data[i][0]) !== want) continue;
    var cell = sheet.getRange(i + 1, 2);
    try {
      var rt = cell.getRichTextValue();
      if (rt) {
        var runs = rt.getRuns();
        var j;
        for (j = 0; j < runs.length; j++) {
          var link = runs[j].getLinkUrl();
          if (link) return String(link).trim();
        }
      }
    } catch (e0) {}
    var disp = String(cell.getDisplayValue() || "").trim();
    if (disp && disp.indexOf("http") === 0) return disp;
    return String(cell.getValue() || "").trim();
  }
  return "";
}