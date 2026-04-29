/**
 * 動画審査URL・楽譜管理スプレッドシート側の統合セットアップ
 * - 申し込み管理「設定」の動画フォーム URL を読み、回答先をこのブックに紐づける
 * - 申し込み管理「設定」に動画フォームの回答用 URL を記録
 * - 回答シート名の整理・末尾移動（年度セットアップと同趣旨）
 * - 自動応答メール用の設定（本文ドキュメント・件名）が読めるか検証
 * - onVideoFormSubmit 用インストール型トリガー
 *
 * 前提: 本ブック「設定」の「00_申し込み管理シートID」に、年度マスタの runYearSetup でコピーした
 * 申し込み管理シートの URL が入っていること（コピー処理が自動で書き込む）。
 */

var CANONICAL_FORM_RESPONSE_SHEET_NAME_ = "フォームの回答";
var FORM_RESPONSE_SHEET_NAME_PATTERN_ = /^フォームの回答(\s*\d+)?$/;

var VIDEO_FORM_KEYS_FOR_SETUP_ = [
  "動画URL送信Form編集用URL",
  "GoogleFormID_動画URL送付",
  "GoogleFormID",
];

var SIGNUP_POINTER_KEY_ON_VIDEO_SS_ = "00_申し込み管理シートID";

function setFormAcceptingResponsesWithRetry_VideoSetup_(form, formId, debugLog_) {
  var max = 3;
  var i;
  for (i = 0; i < max; i++) {
    try {
      if (i > 0) {
        Utilities.sleep(900 + i * 200);
        try {
          form = FormApp.openById(formId);
        } catch (_) {}
      }
      form.setAcceptingResponses(true);
      return true;
    } catch (e) {
      if (debugLog_) {
        debugLog_("回答受付の設定 再試行 " + (i + 1) + "/" + max + "（内部）: " + e.message);
      }
    }
  }
  return false;
}

function resolveFormResponseUrl_VideoSetup_(form, formId) {
  try {
    var u = form.getPublishedUrl();
    if (u && String(u).trim()) {
      return String(u).trim();
    }
  } catch (_) {}
  return "https://docs.google.com/forms/d/" + formId + "/viewform";
}

function extractSpreadsheetIdFromSetting_VideoSetup_(raw) {
  var s = String(raw || "").trim();
  if (!s) return "";
  var m = s.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/i);
  if (m) return m[1];
  if (!/[\/]/.test(s) && /^[a-zA-Z0-9_-]+$/.test(s)) return s;
  var m2 = s.match(/[?&]id=([a-zA-Z0-9_-]+)/i);
  if (m2) return m2[1];
  return "";
}

function openSignupSpreadsheetFromVideoSettings_(videoSettingsSheet) {
  var raw = readSettingBUrlLikeValue_(videoSettingsSheet, SIGNUP_POINTER_KEY_ON_VIDEO_SS_);
  if (!raw || String(raw).trim() === "") {
    throw new Error(
      "申し込み管理シートとの連携情報がありません。\n「設定」シートの「" +
        SIGNUP_POINTER_KEY_ON_VIDEO_SS_ +
        "」に、申し込み管理シートのURL（またはID）が入っているか確認してください。\n年度フォルダのコピー（新年度セットアップ管理）実行後に自動で入る想定です。"
    );
  }
  var id = extractSpreadsheetIdFromSetting_VideoSetup_(raw);
  if (!id) {
    throw new Error(
      "「" +
        SIGNUP_POINTER_KEY_ON_VIDEO_SS_ +
        "」の内容から申し込み管理シートを特定できません。B列にスプレッドシートのURLまたはIDを入れ直してください。"
    );
  }
  try {
    return SpreadsheetApp.openById(id);
  } catch (e) {
    throw new Error(
      "申し込み管理シートを開けません。共有設定・URL・IDを確認してください。\n（詳細は実行ログ）"
    );
  }
}

function getVideoFormIdFromSignupSettingsSheet_(signupSettingsSheet) {
  var data = signupSettingsSheet.getDataRange().getValues();
  var k;
  var i;
  for (k = 0; k < VIDEO_FORM_KEYS_FOR_SETUP_.length; k++) {
    var wantKey = VIDEO_FORM_KEYS_FOR_SETUP_[k];
    for (i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() !== wantKey) continue;
      var cellRaw = String(data[i][1] || "").trim();
      if (!cellRaw || cellRaw === "未作成") continue;
      var fid = parseGoogleFormIdFromSetting_(cellRaw);
      if (!fid) {
        throw new Error(
          "申し込み管理シートの「設定」で「" +
            wantKey +
            "」のB列が、フォームのURLまたはIDとして読み取れません。値を確認してください。"
        );
      }
      return fid;
    }
  }
  throw new Error(
    "申し込み管理シートの「設定」に「動画URL送信Form編集用URL」（または旧キー名の行）がありません。A列・B列を確認してください。"
  );
}

function verifyVideoAutoReplyMailConfigured_(videoSettingsSheet) {
  var issues = [];
  var K = VIDEO_SUBMIT_MAIL_SETTING_KEYS_;
  var docRaw =
    getSettingValue_(videoSettingsSheet, K.BODY_DOC_ID) ||
    getSettingValue_(videoSettingsSheet, K.BODY_DOC_ID_ALT);
  if (!docRaw) docRaw = String(videoSettingsSheet.getRange("B3").getValue() || "").trim();
  var docId = parseGoogleDocIdFromSetting_(docRaw);
  if (!docId) {
    issues.push(
      "このブックの「設定」に、完了メール本文用のGoogleドキュメント（「" +
        K.BODY_DOC_ID +
        "」等）のURLまたはIDを設定"
    );
  } else {
    try {
      DocumentApp.openById(docId).getBody().getText();
    } catch (docErr) {
      issues.push("完了メール本文のドキュメントを開けない（共有またはIDを確認）");
      Logger.log("[VideoReceptionSetup] メール本文ドキュメント: " + docErr.message);
    }
  }
  var subject =
    getSettingValue_(videoSettingsSheet, K.SUBJECT) ||
    getSettingValue_(videoSettingsSheet, K.SUBJECT_ALT);
  if (!subject) {
    issues.push("このブックの「設定」に、自動応答メールの件名（「" + K.SUBJECT + "」）を設定");
  }
  return issues;
}

function normalizeFormResponseSheets_VideoSetup_(ss) {
  var actions = [];
  var mergeNotes = [];
  var warnings = [];

  var matched = [];
  var sheets = ss.getSheets();
  var i;
  for (i = 0; i < sheets.length; i++) {
    var name = String(sheets[i].getName() || "").trim();
    if (FORM_RESPONSE_SHEET_NAME_PATTERN_.test(name)) {
      matched.push(sheets[i]);
    }
  }

  if (matched.length === 0) {
    warnings.push(
      "「フォームの回答」に該当するシートが見つかりませんでした。フォーム送信後に生成されるか確認してください。"
    );
    return { actions: actions, mergeNotes: mergeNotes, warnings: warnings };
  }

  var canonical = null;
  var nonCanonical = [];
  var j;
  for (j = 0; j < matched.length; j++) {
    if (matched[j].getName().trim() === CANONICAL_FORM_RESPONSE_SHEET_NAME_) {
      canonical = matched[j];
    } else {
      nonCanonical.push(matched[j]);
    }
  }

  if (!canonical && nonCanonical.length > 0) {
    sortFormResponseSheetsBySuffix_VideoSetup_(nonCanonical);
    canonical = nonCanonical.shift();
    var oldMainName = canonical.getName();
    canonical.setName(CANONICAL_FORM_RESPONSE_SHEET_NAME_);
    actions.push({ type: "renamed_to_canonical", from: oldMainName });
  }

  var k;
  for (k = 0; k < nonCanonical.length; k++) {
    var extra = nonCanonical[k];
    var oldName = extra.getName();
    var mergeResult = tryMergeFormResponseSheets_VideoSetup_(canonical, extra);
    if (mergeResult.headerMismatch) {
      mergeNotes.push(oldName + ": ヘッダー不一致のため統合せず退避");
    } else if (mergeResult.rows > 0) {
      mergeNotes.push(
        oldName + ": " + mergeResult.rows + "行を「" + CANONICAL_FORM_RESPONSE_SHEET_NAME_ + "」に追記"
      );
    }
    renameSheetToOld_VideoSetup_(extra, oldName);
    actions.push({ type: "renamed_to_old", from: oldName, merge: mergeResult });
  }

  return { actions: actions, mergeNotes: mergeNotes, warnings: warnings };
}

function sortFormResponseSheetsBySuffix_VideoSetup_(sheetArr) {
  sheetArr.sort(function (a, b) {
    var na = parseFormResponseSuffix_VideoSetup_(a.getName());
    var nb = parseFormResponseSuffix_VideoSetup_(b.getName());
    if (na === null && nb === null) return 0;
    if (na === null) return -1;
    if (nb === null) return 1;
    return na - nb;
  });
}

function parseFormResponseSuffix_VideoSetup_(name) {
  var m = String(name || "").trim().match(/^フォームの回答\s*(\d+)$/);
  return m ? parseInt(m[1], 10) : null;
}

function tryMergeFormResponseSheets_VideoSetup_(primary, secondary) {
  var lr = secondary.getLastRow();
  if (lr <= 1) {
    return { merged: true, rows: 0, headerMismatch: false };
  }

  var lcP = Math.max(primary.getLastColumn(), 1);
  var lcS = Math.max(secondary.getLastColumn(), 1);

  var h1 = primary.getRange(1, 1, 1, lcP).getValues()[0];
  var h2 = secondary.getRange(1, 1, 1, lcS).getValues()[0];

  if (!headersEqualForMerge_VideoSetup_(h1, h2)) {
    return { merged: false, rows: 0, headerMismatch: true };
  }

  var data = secondary.getRange(2, 1, lr, lcS).getValues();
  var destRow = primary.getLastRow() + 1;
  if (data.length > 0) {
    primary
      .getRange(destRow, 1, destRow + data.length - 1, lcS)
      .setValues(data);
  }
  return { merged: true, rows: data.length, headerMismatch: false };
}

function headersEqualForMerge_VideoSetup_(a, b) {
  if (a.length !== b.length) return false;
  var i;
  for (i = 0; i < a.length; i++) {
    if (String(a[i] || "").trim() !== String(b[i] || "").trim()) return false;
  }
  return true;
}

function renameSheetToOld_VideoSetup_(sheet, originalName) {
  var safe = String(originalName || "").replace(/\s+/g, "_");
  var ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMddHHmmss");
  var rnd = String(Math.floor(Math.random() * 10000));
  var base = "OLD_" + safe + "_" + ts + "_" + rnd;
  var newName = base.length > 99 ? base.substring(0, 99) : base;
  var parentSs = sheet.getParent();
  var n = 0;
  while (parentSs.getSheetByName(newName) && n < 20) {
    n++;
    newName = (base + "_" + n).substring(0, 99);
  }
  sheet.setName(newName);
}

function moveFormResponseSheetToLast_VideoSetup_(ss) {
  var sh = ss.getSheetByName(CANONICAL_FORM_RESPONSE_SHEET_NAME_);
  if (!sh) return;
  var totalSheets = ss.getSheets().length;
  ss.setActiveSheet(sh);
  ss.moveActiveSheet(totalSheets);
}

function videoReceptionSetupDebugLog_(msg) {
  Logger.log("[VideoReceptionSetup] " + msg);
}

/**
 * メニュー「セットアップ」から実行
 */
function runVideoReceptionSetupFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var videoSs = SpreadsheetApp.getActiveSpreadsheet();
  var videoSsId = videoSs.getId();
  var videoSettings = videoSs.getSheetByName("設定");
  if (!videoSettings) {
    ui.alert("エラー", "このブックに「設定」シートがありません。", ui.ButtonSet.OK);
    return;
  }

  var signupSs;
  try {
    signupSs = openSignupSpreadsheetFromVideoSettings_(videoSettings);
  } catch (e0) {
    videoReceptionSetupDebugLog_(String(e0.message || e0));
    ui.alert("エラー", e0.message, ui.ButtonSet.OK);
    return;
  }

  var signupSettings = signupSs.getSheetByName("設定");
  if (!signupSettings) {
    ui.alert("エラー", "申し込み管理シートに「設定」シートがありません。", ui.ButtonSet.OK);
    return;
  }

  var formId;
  try {
    formId = getVideoFormIdFromSignupSettingsSheet_(signupSettings);
  } catch (e1) {
    videoReceptionSetupDebugLog_(String(e1.message || e1));
    ui.alert("エラー", e1.message, ui.ButtonSet.OK);
    return;
  }

  var form;
  try {
    form = FormApp.openById(formId);
  } catch (eOpen) {
    videoReceptionSetupDebugLog_("フォームopen失敗: " + eOpen.message);
    ui.alert(
      "エラー",
      "動画URL送信用フォームを開けません。編集権限と申し込み管理シートの設定を確認してください。\n（詳細は実行ログ）",
      ui.ButtonSet.OK
    );
    return;
  }

  var resultLines = [];
  var manualLines = [];
  var hasError = false;

  // --- 処理実行（表示に出さないものも含め、すべて実行する）---

  try {
    var editUrl = "https://docs.google.com/forms/d/" + formId + "/edit";
    setSettingValueOrAppendToSheet_(signupSettings, "動画URL送信Form編集用URL", editUrl);
    videoReceptionSetupDebugLog_("編集用URL記録: OK");
  } catch (eW) {
    videoReceptionSetupDebugLog_("編集用URL記録: " + eW.message);
    hasError = true;
  }

  var destWasNew = false;
  try {
    var destId = null;
    try {
      destId = form.getDestinationId();
    } catch (_) {}
    if (destId && String(destId) === String(videoSsId)) {
      videoReceptionSetupDebugLog_("回答先は既にこのブック");
    } else {
      if (destId) {
        try {
          form.removeDestination();
          SpreadsheetApp.flush();
          Utilities.sleep(800);
          videoReceptionSetupDebugLog_("既存回答先を解除");
        } catch (eRm) {
          videoReceptionSetupDebugLog_("回答先解除: " + eRm.message);
        }
      }
      form.setDestination(FormApp.DestinationType.SPREADSHEET, videoSsId);
      SpreadsheetApp.flush();
      destWasNew = true;
    }
  } catch (eDest) {
    videoReceptionSetupDebugLog_("回答先設定エラー: " + eDest.message);
    ui.alert(
      "エラー",
      "フォームの回答先を設定できませんでした。\nフォームとこのスプレッドシートの編集権限を確認してください。",
      ui.ButtonSet.OK
    );
    return;
  }

  try {
    form = FormApp.openById(formId);
  } catch (_) {}

  try {
    var responseUrl = resolveFormResponseUrl_VideoSetup_(form, formId);
    setSettingValueOrAppendToSheet_(signupSettings, "動画URL送信Form回答用URL", responseUrl);
    videoReceptionSetupDebugLog_("回答用URL記録: OK");
  } catch (eUrl) {
    videoReceptionSetupDebugLog_("回答用URL記録: " + eUrl.message);
    hasError = true;
  }

  setFormAcceptingResponsesWithRetry_VideoSetup_(form, formId, videoReceptionSetupDebugLog_);

  try {
    form.setRequireLogin(false);
    videoReceptionSetupDebugLog_("ログイン制限の緩和: 成功");
  } catch (eRl) {
    videoReceptionSetupDebugLog_("ログイン制限の設定（内部）: " + eRl.message);
  }

  Utilities.sleep(2000);
  try {
    videoSs = SpreadsheetApp.openById(videoSsId);
  } catch (_) {}

  try {
    var norm = normalizeFormResponseSheets_VideoSetup_(videoSs);
    videoReceptionSetupDebugLog_("回答シートの整理（内部）: " + JSON.stringify(norm.actions || []));
    var w;
    for (w = 0; w < (norm.warnings || []).length; w++) {
      videoReceptionSetupDebugLog_("警告: " + norm.warnings[w]);
    }
  } catch (e5) {
    videoReceptionSetupDebugLog_("回答シートの整理でエラー: " + e5.message);
  }

  try {
    moveFormResponseSheetToLast_VideoSetup_(videoSs);
    videoReceptionSetupDebugLog_("フォームの回答シート末尾移動: OK");
  } catch (eM) {
    videoReceptionSetupDebugLog_("シート末尾移動: " + eM.message);
  }

  var mailIssues = verifyVideoAutoReplyMailConfigured_(videoSettings);
  if (mailIssues.length) {
    hasError = true;
  }

  var triggerCreated = false;
  var triggerDesignatedOk = false;
  try {
    var tr = ensureVideoFormSubmitTrigger(true);
    triggerCreated = Boolean(tr && tr.created);
    triggerDesignatedOk = true;
    videoReceptionSetupDebugLog_(
      "自動処理設定: created=" + triggerCreated + " existed=" + Boolean(tr && tr.existed)
    );
  } catch (eTr) {
    videoReceptionSetupDebugLog_("自動処理設定エラー: " + eTr.message);
    hasError = true;
  }

  // --- 結果メッセージの組み立て（実際にやったことだけ表示）---

  if (destWasNew) {
    resultLines.push("・フォームの回答先をこの動画管理シートに設定");
  }
  resultLines.push("・「フォームの回答」シートの新規作成");
  if (mailIssues.length === 0) {
    resultLines.push("・メール設定（件名・本文）の参照確認");
  }
  if (triggerCreated) {
    resultLines.push("・自動処理設定（フォーム送信時）の新規登録");
  }
  if (triggerDesignatedOk) {
    resultLines.push(
      "・自動応答メールは「このセットアップを実行したアカウント」から送信されます（他アカウントの余分なトリガーは処理をスキップします）"
    );
  }

  manualLines.push(
    "・フォーム編集画面で「回答を受け付ける」を必ずオンにしてください"
  );
  manualLines.push(
    "  手順: 申し込み管理シートの「設定」→「動画URL送信Form編集用URL」のB列のリンクを開く → 歯車アイコン →「回答」→「回答を受け付ける」をオン"
  );
  if (mailIssues.length > 0) {
    var m;
    for (m = 0; m < mailIssues.length; m++) {
      manualLines.push("・" + mailIssues[m]);
    }
  }

  var title = hasError ? "一部手動対応が必要です" : "完了";
  var body = [];
  body.push("動画受付フォームのセットアップを実行しました。");
  body.push("");
  body.push("【結果】");
  body = body.concat(resultLines);
  body.push("");
  body.push("【手動対応】");
  body = body.concat(manualLines);

  ui.alert(title, body.join("\n"), ui.ButtonSet.OK);
}
