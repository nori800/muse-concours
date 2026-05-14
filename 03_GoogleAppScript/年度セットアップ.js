/**
 * 年度セットアップ（コピー直後に実行）
 *
 * 処理順:
 *   0) 設定シートに「参加申込Form編集用URL」または「動画URL送信Form編集用URL」を記録
 *   1) フォームの回答先をこのスプレッドシートに設定
 *   2) onFormSubmit トリガーを作成（冪等）＋スクリプトプロパティに「最後にセットアップしたユーザー」を記録
 *      （複数アカウントにトリガーが残ると二重実行になるため、onFormSubmit はそのユーザーのみ本処理）
 *   3) 「参加申込Form回答用URL」または「動画URL送信Form回答用URL」を記録 → 公開はベストエフォート
 *   4) 参加申込モード時、動画送信フォームが別行で設定されていれば「動画URL送信Form回答用URL」も記録
 *   5) 回答シート名を「フォームの回答」に正規化
 *   6) 回答シートをスプレッドシートの最後に移動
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
 * @param {Object} [options]
 * @param {string} [options.canonicalEditKey] 設定に書く編集用URL行のキー
 * @param {string} [options.mode] 'entry' | 'video'
 * @returns {{ success: boolean, summary: string, detail: Object }}
 */
function postCopySetup(formId, opSsId, options) {
  options = options || {};
  var canonicalEditKey = options.canonicalEditKey || '参加申込Form編集用URL';
  var mode = options.mode || 'entry';

  var detail = {
    destinationSkipped: false,
    sheetsNormalized: [],
    triggerSkipped: false,
    designatedRunnerRecorded: false,
    errors: [],
    sheetWarnings: [],
    formAcceptingResponsesOk: false,
    setRequireLoginFailed: false,
  };

  function log_(msg) {
    Logger.log('[' + new Date().toISOString() + '] ' + msg);
  }

  formId = String(formId || '').trim();
  opSsId = String(opSsId || '').trim();

  if (!formId) {
    throw new Error('postCopySetup: formId が空です。設定シートの「参加申込Form編集用URL」等を確認してください。');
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

  // --- 0) 設定シートにフォーム編集用 URL を記録
  try {
    writeCopiedFormIdToSignupSettings_(ss, formId, canonicalEditKey);
    log_('設定シートの「' + canonicalEditKey + '」に編集用 URL を記録しました。');
  } catch (eW) {
    log_('編集用 URL の記録に失敗（続行）: ' + eW.message);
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
    if (typeof museRememberFormSubmitDesignatedUserFromSetup_ === 'function') {
      museRememberFormSubmitDesignatedUserFromSetup_();
      detail.designatedRunnerRecorded = true;
      log_('フォーム自動処理の正アカウント（最終セットアップ実行者）を記録しました: ' + Session.getEffectiveUser().getEmail());
    }
  } catch (e6) {
    var tmsg = 'トリガー設定に失敗: ' + e6.message;
    detail.errors.push(tmsg);
    log_(tmsg);
  }

  // --- 3) 回答用 URL 記録（必ず先に実行）＋ 公開設定はベストエフォート
  // setAcceptingResponses は「非公開」や組織制限フォームで例外になることがあり、
  // 同じ try 内に URL 記録を置くと URL まで書けなくなるため処理を分離する。
  var settingSheet = ss.getSheetByName('設定');
  var responseUrlKey =
    mode === 'video' ? '動画URL送信Form回答用URL' : '参加申込Form回答用URL';
  if (settingSheet) {
    try {
      var responseUrl = resolveFormResponseUrl_(form, formId);
      setSettingValueOrAppend_(settingSheet, responseUrlKey, responseUrl);
      log_('「' + responseUrlKey + '」を設定シートに記録しました: ' + responseUrl);
    } catch (eUrl) {
      log_('「' + responseUrlKey + '」の記録に失敗: ' + eUrl.message);
    }
    if (mode === 'entry') {
      SpreadsheetApp.flush();
      recordStandaloneVideoFormResponseUrl_(settingSheet, log_);
    }
  } else {
    log_('「設定」シートが無いため回答用 URL を記録できませんでした。');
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
    detail.setRequireLoginFailed = true;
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

  // 参加申込セットアップ後、動画フォームの公開状態が整ってから回答用URLを再取得する
  if (mode === 'entry') {
    try {
      var shFinal = ss.getSheetByName('設定');
      if (shFinal) {
        recordStandaloneVideoFormResponseUrl_(shFinal, log_);
      }
    } catch (eVidLate) {
      log_('終了時の動画URL送信Form回答用URL 追記に失敗: ' + eVidLate.message);
    }
  }

  var success = detail.errors.length === 0;
  var summary = buildPostCopySetupOperatorSummary_(detail, mode);
  var summaryTitle = buildPostCopySetupOperatorTitle_(success, detail);

  return { success: success, summary: summary, summaryTitle: summaryTitle, detail: detail };
}

/**
 * 申し込み管理シート「年度セットアップ」完了ダイアログの見出し
 */
function buildPostCopySetupOperatorTitle_(success, detail) {
  if (!success) {
    return '完了（要確認）';
  }
  if (detail.errors && detail.errors.length > 0) {
    return '一部手動対応が必要です';
  }
  return '完了';
}

/**
 * 申し込み管理シート向け・運用担当者表示用サマリ（内部ログは Logger のみ）
 */
function buildPostCopySetupOperatorSummary_(detail, mode) {
  var editKey = mode === 'video' ? '動画URL送信Form編集用URL' : '参加申込Form編集用URL';
  var lead =
    mode === 'video'
      ? '動画URL送信用フォームのセットアップを実行しました。'
      : '参加申込フォームのセットアップを実行しました。';

  var result = [];
  if (!detail.destinationSkipped) {
    result.push('・フォームの回答先をこの申し込み管理シートに設定');
  }
  result.push('・「フォームの回答」シートの新規作成');
  if (detail.triggerCreated) {
    result.push('・自動処理設定（フォーム送信時）の新規登録');
  }
  if (detail.designatedRunnerRecorded) {
    result.push('・フォーム自動処理（採番・転記・メール）は「このセットアップを実行したアカウント」のみが担当になります');
  }

  var manual = [];
  manual.push(
    '・フォーム編集画面で「回答を受け付ける」を必ずオンにしてください'
  );
  manual.push(
    '  手順: この申し込み管理シートの「設定」→「' +
      editKey +
      '」のB列のリンクを開く → 歯車アイコン →「回答」→「回答を受け付ける」をオン'
  );
  if (detail.errors && detail.errors.length > 0) {
    manual.push('・処理中にエラーあり。実行ログと権限・共有を確認してください。');
  }

  var lines = [];
  lines.push(lead);
  lines.push('');
  lines.push('【結果】');
  lines = lines.concat(result);
  lines.push('');
  lines.push('【手動対応】');
  lines = lines.concat(manual);

  return lines.join('\n');
}

/** 年度セットアップ: 参加申込キー（優先） */
var ENTRY_FORM_KEYS_FOR_POSTCOPY_ = ['参加申込Form編集用URL', 'GoogleFormID'];
/** 動画管理ブックのみ等: 参加申込行が無いとき */
var VIDEO_FORM_KEYS_FOR_POSTCOPY_ = ['動画URL送信Form編集用URL', 'GoogleFormID_動画URL送付'];

/**
 * @param {Array<Array<*>>} data
 * @param {string[]} keys
 * @returns {{ id: string, matchedKey: string }|null}
 */
function findFirstFormIdInSettingsData_(data, keys) {
  for (var k = 0; k < keys.length; k++) {
    var wantKey = keys[k];
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() !== wantKey) continue;
      var raw = String(data[i][1] || '').trim();
      if (!raw || raw === '未作成') continue;
      var id = parseGoogleFormIdFromSetting_(raw);
      if (id) return { id: id, matchedKey: wantKey };
    }
  }
  return null;
}

/**
 * メニュー「年度セットアップ」用。参加申込行があれば常に優先、なければ動画送信フォーム。
 * （Form項目取得.js は参加申込のみ扱うため、本関数はこのファイルに置く）
 *
 * @returns {{ id: string, canonicalEditKey: string, mode: string }}
 */
function getFormIdAndEditRowKey_(ss) {
  var sheet = ss.getSheetByName('設定');
  if (!sheet) {
    throw new Error('「設定」シートが見つかりません。');
  }
  var data = sheet.getDataRange().getValues();
  var hit = findFirstFormIdInSettingsData_(data, ENTRY_FORM_KEYS_FOR_POSTCOPY_);
  if (hit) {
    return { id: hit.id, canonicalEditKey: '参加申込Form編集用URL', mode: 'entry' };
  }
  hit = findFirstFormIdInSettingsData_(data, VIDEO_FORM_KEYS_FOR_POSTCOPY_);
  if (hit) {
    return { id: hit.id, canonicalEditKey: '動画URL送信Form編集用URL', mode: 'video' };
  }
  throw new Error(
    '設定シートに「参加申込Form編集用URL」または「動画URL送信Form編集用URL」' +
      '（旧: GoogleFormID / GoogleFormID_動画URL送付）のいずれも見つかりません。\n' +
      'A列にキー、B列にフォームのURLまたはIDを入力してください。'
  );
}

/**
 * メニューから実行。設定シートのフォーム設定とアクティブなスプレッドシートIDを使用。
 */
function runPostCopySetupFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var meta;
  try {
    meta = getFormIdAndEditRowKey_(ss);
  } catch (e) {
    ui.alert('エラー', 'フォーム設定を取得できません: ' + e.message, ui.ButtonSet.OK);
    return;
  }
  if (!meta || !meta.id) {
    ui.alert('エラー', '設定シートにフォームの編集用URL（またはID）が入力されていません。', ui.ButtonSet.OK);
    return;
  }
  var opSsId = ss.getId();
  try {
    var result = postCopySetup(meta.id, opSsId, {
      canonicalEditKey: meta.canonicalEditKey,
      mode: meta.mode,
    });
    var title = result.summaryTitle || (result.success ? '完了' : '完了（要確認）');
    ui.alert(title, result.summary, ui.ButtonSet.OK);
  } catch (err) {
    ui.alert('エラー', err.message, ui.ButtonSet.OK);
  }
}

/**
 * 旧名称互換: 過去のメニュー/手順書で参照されている可能性があるため残す。
 * 正式名称は runPostCopySetupFromMenu。
 */
function runPostCopySetupForMmMenu() {
  return runPostCopySetupFromMenu();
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
  var toDelete = [];
  for (var i = 0; i < triggers.length; i++) {
    var t = triggers[i];
    if (t.getEventType() !== ScriptApp.EventType.ON_FORM_SUBMIT) continue;
    if (t.getHandlerFunction() !== handlerName) continue;
    var sid = t.getTriggerSourceId();
    if (sid && String(sid) === String(opSsId)) {
      toDelete.push(t);
    }
  }

  // 古い承認状態・壊れたトリガーを避けるため、同一ユーザー分は毎回張り直す。
  for (var j = 0; j < toDelete.length; j++) {
    ScriptApp.deleteTrigger(toDelete[j]);
  }
  ScriptApp.newTrigger(handlerName).forSpreadsheet(opSsId).onFormSubmit().create();
  return { created: true, recreated: toDelete.length > 0, replacedCount: toDelete.length };
}

/**
 * 参加申込セットアップ実行中に、同じ「設定」にある動画送信フォームの回答用 URL だけ別途記録する。
 * 回答先の紐づけやトリガーは触らない（参加申込フォーム用の postCopySetup 本体とは独立）。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} settingSheet
 * @param {function(string)} log_
 */
/**
 * B列がハイパーリンクのみ等で getValues が空になる場合に備え、表示値・リッチテキストのリンクも試す。
 */
function readSettingsUrlLikeValue_(sheet, key) {
  var v = getSettingValue_(sheet, key);
  if (v) return v;
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return '';
  var data = sheet.getRange(1, 1, lastRow, 2).getValues();
  var i;
  for (i = 0; i < data.length; i++) {
    if (String(data[i][0] || '').trim() !== key) continue;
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
    var disp = String(cell.getDisplayValue() || '').trim();
    if (disp && disp.indexOf('http') === 0) return disp;
    return String(cell.getValue() || '').trim();
  }
  return '';
}

function recordStandaloneVideoFormResponseUrl_(settingSheet, log_) {
  if (!settingSheet) return;
  var raw = readSettingsUrlLikeValue_(settingSheet, '動画URL送信Form編集用URL');
  if (!raw) raw = readSettingsUrlLikeValue_(settingSheet, 'GoogleFormID_動画URL送付');
  if (!raw || raw === '未作成') {
    if (log_) log_('動画送信フォームの編集用URL行が空のため、動画URL送信Form回答用URL はスキップ');
    return;
  }
  var vid = parseGoogleFormIdFromSetting_(raw);
  if (!vid) {
    if (log_) {
      log_(
        '動画フォームIDを解釈できず、動画URL送信Form回答用URL はスキップ（B列の値: ' +
          (raw.length > 100 ? raw.substring(0, 100) + '…' : raw) +
          '）'
      );
    }
    return;
  }
  try {
    var vForm = FormApp.openById(vid);
    setFormAcceptingResponsesWithRetry_(vForm, vid, log_);
    try {
      vForm = FormApp.openById(vid);
    } catch (eRe) {}
    var vUrl = resolveFormResponseUrl_(vForm, vid);
    setSettingValueOrAppend_(settingSheet, '動画URL送信Form回答用URL', vUrl);
    if (log_) log_('「動画URL送信Form回答用URL」を設定シートに記録しました: ' + vUrl);
  } catch (e) {
    if (log_) log_('動画URL送信Form回答用URL の記録に失敗: ' + e.message);
  }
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
