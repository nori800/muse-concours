/**
 * 年度セットアップ（コピー直後に実行）
 *
 * 処理順:
 *   0) 設定シートに GoogleFormID を記録
 *   1) フォームの回答先をこのスプレッドシートに設定
 *   2) onFormSubmit トリガーを作成（冪等）
 *   3) 回答用 URL を設定シートに必ず記録 → フォームを回答受付中（公開相当）に再試行付きで設定
 *   4) 回答シート名を「フォームの回答」に正規化
 *   5) 回答シートをスプレッドシートの最後に移動
 *
 * 手動実行: メニュー「ミューズ管理」→「年度セットアップ（フォーム紐づけ・シート整理）」
 */

/** 正規の回答シート名（他スクリプトの「フォームの回答」と一致させる） */
var CANONICAL_FORM_RESPONSE_SHEET_NAME = 'フォームの回答';

/** フォーム回答シートに該当する名前（OLD_ 退避済みは除外） */
var FORM_RESPONSE_SHEET_NAME_PATTERN = /^フォームの回答(\s*\d+)?$/;

/** onFormSubmit のハンドラ（Common.js） */
var POST_COPY_FORM_SUBMIT_HANDLER = 'onFormSubmit';

/**
 * setDestination 直後などで失敗しやすいため、再オープンしつき複数回試行する。
 * @param {GoogleAppsScript.Forms.Form} form
 * @param {string} formId
 * @param {function(string)} log_
 * @return {boolean} いずれかの試行で例外なく完了したら true
 */
function setFormAcceptingResponsesWithRetry_(form, formId, log_) {
  var max = 3;
  for (var i = 0; i < max; i++) {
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
      if (log_) log_('setAcceptingResponses 試行 ' + (i + 1) + '/' + max + ': ' + e.message);
    }
  }
  return false;
}

/**
 * @param {string} formId GoogleフォームのID
 * @param {string} opSsId 運営管理スプレッドシートのID
 * @returns {{ success: boolean, summary: string, detail: Object }}
 */
function postCopySetup(formId, opSsId) {
  var detail = {
    destinationSkipped: false,
    sheetsNormalized: [],
    triggerSkipped: false,
    errors: [],
    sheetWarnings: [],
    formAcceptingResponsesOk: false,
  };

  function log_(msg) {
    Logger.log('[' + new Date().toISOString() + '] ' + msg);
  }

  formId = String(formId || '').trim();
  opSsId = String(opSsId || '').trim();

  if (!formId) {
    throw new Error('postCopySetup: formId が空です。設定シートの GoogleFormID を確認してください。');
  }
  if (!opSsId) {
    throw new Error('postCopySetup: opSsId が空です。運営管理スプレッドシートのIDを渡してください。');
  }

  var ss;
  try {
    ss = SpreadsheetApp.openById(opSsId);
  } catch (e1) {
    throw new Error(
      'スプレッドシートを開けませんでした（opSsId=' + opSsId +
      '）。IDの誤り、または編集権限を確認してください。 詳細: ' + e1.message
    );
  }

  var form;
  try {
    form = FormApp.openById(formId);
  } catch (e2) {
    throw new Error(
      'フォームを開けませんでした（formId=' + formId +
      '）。IDの誤り、またはフォームの編集権限を確認してください。 詳細: ' + e2.message
    );
  }

  // --- 0) 設定シートにフォーム ID を記録
  try {
    writeCopiedFormIdToSignupSettings_(ss, formId);
    log_('設定シートの GoogleFormID に formId を記録しました。');
  } catch (eW) {
    log_('GoogleFormID の記録に失敗（続行）: ' + eW.message);
  }

  // --- 1) 回答先をこのスプレッドシートに設定
  try {
    var destId = null;
    try { destId = form.getDestinationId(); } catch (_) {}

    if (destId && String(destId) === opSsId) {
      detail.destinationSkipped = true;
      log_('回答先スプレッドシートは既に opSsId と一致。スキップ。');
    } else {
      if (destId) {
        try {
          form.removeDestination();
          SpreadsheetApp.flush();
          Utilities.sleep(800);
          log_('既存の回答先を解除しました。');
        } catch (eRm) {
          log_('removeDestination: ' + eRm.message + '（このまま setDestination を試行します）');
        }
      }
      form.setDestination(FormApp.DestinationType.SPREADSHEET, opSsId);
      SpreadsheetApp.flush();
      log_('フォームの回答先を opSsId に設定しました。');
    }
  } catch (e3) {
    throw new Error(
      '回答先の設定に失敗しました（formId=' + formId + ', opSsId=' + opSsId + '）。\n' +
      '考えられる原因:\n' +
      '  ・フォームの編集権限がない（閲覧のみ）\n' +
      '  ・スプレッドシートへの編集権限がない\n' +
      '手動で設定する場合:\n' +
      '  フォーム編集画面 →「回答」タブ →「スプレッドシートにリンク」→ このスプレッドシートを選択\n' +
      '詳細: ' + e3.message
    );
  }

  // --- 2) トリガー（最初に確保）
  try {
    var tr = ensureOnFormSubmitTrigger_(opSsId, POST_COPY_FORM_SUBMIT_HANDLER);
    detail.triggerCreated = tr.created;
    detail.triggerSkipped = !tr.created;
    log_(tr.created ? 'onFormSubmit トリガーを作成しました。' : 'onFormSubmit トリガーは既に存在。スキップ。');
  } catch (e6) {
    var tmsg = 'トリガー設定に失敗: ' + e6.message;
    detail.errors.push(tmsg);
    log_(tmsg);
  }

  // --- 3) 回答用 URL 記録（必ず先に実行）＋ 公開設定はベストエフォート
  // setAcceptingResponses は「非公開」や組織制限フォームで例外になることがあり、
  // 同じ try 内に URL 記録を置くと URL まで書けなくなるため処理を分離する。
  var settingSheet = ss.getSheetByName('設定');
  if (settingSheet) {
    try {
      var responseUrl = resolveFormResponseUrl_(form, formId);
      setSettingValueOrAppend_(settingSheet, 'Form回答用URL', responseUrl);
      log_('Form回答用URL を設定シートに記録しました: ' + responseUrl);
    } catch (eUrl) {
      log_('Form回答用URL の記録に失敗: ' + eUrl.message);
    }
  } else {
    log_('「設定」シートが無いため Form回答用URL を記録できませんでした。');
  }

  // 回答先変更直後は状態が遅れることがあるため再オープンしてから公開（回答受付）を試す
  try {
    form = FormApp.openById(formId);
  } catch (_) {}
  detail.formAcceptingResponsesOk = setFormAcceptingResponsesWithRetry_(form, formId, log_);
  if (detail.formAcceptingResponsesOk) {
    log_('フォームを回答受付中（公開相当）に設定しました。');
  } else {
    log_(
      'setAcceptingResponses が自動で有効化できませんでした。フォーム編集画面で「回答を受け付ける」を手動でオンにしてください。'
    );
  }

  try {
    form.setRequireLogin(false);
    log_('フォームをログイン不要（制限なし）に設定しました。');
  } catch (eRl) {
    log_('setRequireLogin スキップ（組織の「ログインしたユーザーに限定」等の場合は変更できません）: ' + eRl.message);
  }

  // リンク直後にシートが遅延生成される場合があるため待機＋再オープン
  Utilities.sleep(2000);
  try { ss = SpreadsheetApp.openById(opSsId); } catch (_) {}

  // --- 4) 回答シート名の正規化
  try {
    var normResult = normalizeFormResponseSheets_(ss);
    detail.sheetsNormalized = normResult.actions || [];
    detail.mergeNotes = normResult.mergeNotes || [];
    detail.sheetWarnings = normResult.warnings || [];
    (normResult.warnings || []).forEach(function (w) { log_('警告: ' + w); });
    log_('シート正規化: ' + JSON.stringify(normResult.actions));
  } catch (e5) {
    var wmsg = 'シート正規化でエラー（手動確認推奨）: ' + e5.message;
    detail.errors.push(wmsg);
    log_(wmsg);
  }

  // --- 5) フォームの回答シートを最後に移動
  try {
    moveFormResponseSheetToLast_(ss);
    log_('「フォームの回答」シートを最後に移動しました。');
  } catch (eM) {
    log_('シート移動に失敗（続行）: ' + eM.message);
  }

  var success = detail.errors.length === 0;
  var summary = success
    ? '年度セットアップ完了（回答先・トリガー・シート整理）'
    : '年度セットアップは一部完了。要確認あり';

  if (detail.formAcceptingResponsesOk) {
    summary += '\n\n・フォームは「回答を受け付ける」状態に自動設定しました（公開して受付開始）。';
  } else {
    summary += '\n\n【手動：フォーム公開】\n';
    summary += '「設定」シート →「GoogleFormID」行のB列（青いリンク）をクリック\n';
    summary += '→ フォーム編集が開く\n';
    summary += '→ 上部「設定」（歯車）→「回答」タブ →「このフォームは回答を受け付けています」をオン\n';
    summary += '（組織制限等で自動設定できなかった場合のみ上記をお願いします）';
  }

  return { success: success, summary: summary, detail: detail };
}

/**
 * メニューから実行。設定シートの GoogleFormID とアクティブなスプレッドシートIDを使用。
 */
function runPostCopySetupFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var formId;
  try {
    formId = getFormIdFromSettings_(ss);
  } catch (e) {
    ui.alert('エラー', 'GoogleFormID を取得できません: ' + e.message, ui.ButtonSet.OK);
    return;
  }
  if (!formId) {
    ui.alert('エラー', '設定シートに GoogleFormID が入力されていません。', ui.ButtonSet.OK);
    return;
  }
  var opSsId = ss.getId();
  try {
    var result = postCopySetup(formId, opSsId);
    ui.alert(
      result.success ? '完了' : '完了（要確認）',
      result.summary,
      ui.ButtonSet.OK
    );
  } catch (err) {
    ui.alert('エラー', err.message, ui.ButtonSet.OK);
  }
}

// === シート正規化 ===

function normalizeFormResponseSheets_(ss) {
  var actions = [];
  var mergeNotes = [];
  var warnings = [];

  var matched = [];
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var name = String(sheets[i].getName() || '').trim();
    if (FORM_RESPONSE_SHEET_NAME_PATTERN.test(name)) {
      matched.push(sheets[i]);
    }
  }

  if (matched.length === 0) {
    warnings.push('「フォームの回答」に該当するシートが見つかりませんでした。フォーム送信で生成されるか確認してください。');
    return { actions: actions, mergeNotes: mergeNotes, warnings: warnings };
  }

  var canonical = null;
  var nonCanonical = [];
  for (var j = 0; j < matched.length; j++) {
    if (matched[j].getName().trim() === CANONICAL_FORM_RESPONSE_SHEET_NAME) {
      canonical = matched[j];
    } else {
      nonCanonical.push(matched[j]);
    }
  }

  if (!canonical && nonCanonical.length > 0) {
    sortFormResponseSheetsBySuffix_(nonCanonical);
    canonical = nonCanonical.shift();
    var oldMainName = canonical.getName();
    canonical.setName(CANONICAL_FORM_RESPONSE_SHEET_NAME);
    actions.push({ type: 'renamed_to_canonical', from: oldMainName });
  }

  for (var k = 0; k < nonCanonical.length; k++) {
    var extra = nonCanonical[k];
    var oldName = extra.getName();
    var mergeResult = tryMergeFormResponseSheets_(canonical, extra);
    if (mergeResult.headerMismatch) {
      mergeNotes.push(oldName + ': ヘッダー不一致のため統合せず退避');
    } else if (mergeResult.rows > 0) {
      mergeNotes.push(oldName + ': ' + mergeResult.rows + '行を「' + CANONICAL_FORM_RESPONSE_SHEET_NAME + '」に追記');
    }
    renameSheetToOld_(extra, oldName);
    actions.push({ type: 'renamed_to_old', from: oldName, merge: mergeResult });
  }

  return { actions: actions, mergeNotes: mergeNotes, warnings: warnings };
}

function sortFormResponseSheetsBySuffix_(sheetArr) {
  sheetArr.sort(function (a, b) {
    var na = parseFormResponseSuffix_(a.getName());
    var nb = parseFormResponseSuffix_(b.getName());
    if (na === null && nb === null) return 0;
    if (na === null) return -1;
    if (nb === null) return 1;
    return na - nb;
  });
}

function parseFormResponseSuffix_(name) {
  var m = String(name || '').trim().match(/^フォームの回答\s*(\d+)$/);
  return m ? parseInt(m[1], 10) : null;
}

function tryMergeFormResponseSheets_(primary, secondary) {
  var lr = secondary.getLastRow();
  if (lr <= 1) {
    return { merged: true, rows: 0, headerMismatch: false };
  }

  var lcP = Math.max(primary.getLastColumn(), 1);
  var lcS = Math.max(secondary.getLastColumn(), 1);

  var h1 = primary.getRange(1, 1, 1, lcP).getValues()[0];
  var h2 = secondary.getRange(1, 1, 1, lcS).getValues()[0];

  if (!headersEqualForMerge_(h1, h2)) {
    return { merged: false, rows: 0, headerMismatch: true };
  }

  var dataRows = lr - 1;
  var data = secondary.getRange(2, 1, dataRows, lcS).getValues();
  var destRow = primary.getLastRow() + 1;
  primary.getRange(destRow, 1, data.length, lcS).setValues(data);
  return { merged: true, rows: data.length, headerMismatch: false };
}

function headersEqualForMerge_(a, b) {
  if (a.length !== b.length) return false;
  for (var i = 0; i < a.length; i++) {
    if (String(a[i] || '').trim() !== String(b[i] || '').trim()) return false;
  }
  return true;
}

function renameSheetToOld_(sheet, originalName) {
  var safe = String(originalName || '').replace(/\s+/g, '_');
  var ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMddHHmmss');
  var rnd = String(Math.floor(Math.random() * 10000));
  var base = 'OLD_' + safe + '_' + ts + '_' + rnd;
  var newName = base.length > 99 ? base.substring(0, 99) : base;
  var ss = sheet.getParent();
  var n = 0;
  while (ss.getSheetByName(newName) && n < 20) {
    n++;
    newName = (base + '_' + n).substring(0, 99);
  }
  sheet.setName(newName);
}

// === シート移動 ===

function moveFormResponseSheetToLast_(ss) {
  var sheet = ss.getSheetByName(CANONICAL_FORM_RESPONSE_SHEET_NAME);
  if (!sheet) return;
  var totalSheets = ss.getSheets().length;
  ss.setActiveSheet(sheet);
  ss.moveActiveSheet(totalSheets);
}

// === トリガー ===

function ensureOnFormSubmitTrigger_(opSsId, handlerName) {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    var t = triggers[i];
    if (t.getEventType() !== ScriptApp.EventType.ON_FORM_SUBMIT) continue;
    if (t.getHandlerFunction() !== handlerName) continue;
    var sid = t.getTriggerSourceId();
    if (sid && String(sid) === String(opSsId)) {
      return { created: false };
    }
  }
  ScriptApp.newTrigger(handlerName).forSpreadsheet(opSsId).onFormSubmit().create();
  return { created: true };
}

/**
 * 回答者が入力するフォームの URL。
 * Form#getPublishedUrl() を優先（通常は /forms/d/{id}/viewform の短い形式）。
 * 非公開状態などで取得できない場合は formId から組み立てる。
 */
function resolveFormResponseUrl_(form, formId) {
  try {
    var u = form.getPublishedUrl();
    if (u && String(u).trim()) {
      return String(u).trim();
    }
  } catch (_) {}
  return 'https://docs.google.com/forms/d/' + formId + '/viewform';
}
