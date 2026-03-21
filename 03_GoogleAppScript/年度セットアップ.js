/**
 * 年度セットアップ（コピー直後に実行）
 *
 * - 「設定」シートの GoogleFormID に formId を記録（SetupVenues と同様 setSettingValueOrAppend_）
 * - フォームの回答先を運営管理スプレッドシートに設定（冪等）
 * - 回答シート名を「フォームの回答」に正規化（増殖分は OLD_… に退避。削除はしない）
 * - onFormSubmit インストール型トリガーを1件だけ確保（冪等）
 * - 詳細は Logger.log のみ
 *
 * 手動実行: メニュー「ミューズ管理」→「年度セットアップ（フォーム紐づけ・シート整理）」
 * または postCopySetup(formId, opSsId) を GAS エディタから実行（引数は実値）
 */

/** 正規の回答シート名（他スクリプトの「フォームの回答」と一致させる） */
var CANONICAL_FORM_RESPONSE_SHEET_NAME = 'フォームの回答';

/** フォーム回答シートに該当する名前（OLD_ 退避済みは除外） */
var FORM_RESPONSE_SHEET_NAME_PATTERN = /^フォームの回答(\s*\d+)?$/;

/** onFormSubmit のハンドラ（Common.js） */
var POST_COPY_FORM_SUBMIT_HANDLER = 'onFormSubmit';

/**
 * テンプレコピー後などに呼び出す。
 *
 * @param {string} formId GoogleフォームのID
 * @param {string} opSsId 運営管理スプレッドシートのID（このスクリプトがバインド先と一致していること）
 * @returns {{ success: boolean, summary: string, detail: Object }}
 */
function postCopySetup(formId, opSsId) {
  var detail = {
    destinationSkipped: false,
    sheetsNormalized: [],
    triggerSkipped: false,
    errors: [],
    sheetWarnings: [],
  };
  var logs = [];

  function log_(msg) {
    var line = '[' + new Date().toISOString() + '] ' + msg;
    Logger.log(line);
    logs.push(line);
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
      'スプレッドシートを開けませんでした（opSsId=' +
        opSsId +
        '）。IDの誤り、または編集権限を確認してください。 詳細: ' +
        e1.message
    );
  }

  var form;
  try {
    form = FormApp.openById(formId);
  } catch (e2) {
    throw new Error(
      'フォームを開けませんでした（formId=' +
        formId +
        '）。IDの誤り、またはフォームの編集権限を確認してください。 詳細: ' +
        e2.message
    );
  }

  // --- 0) 設定シートにフォーム ID を記録（テンプレコピー後と同じ方針）
  try {
    writeCopiedFormIdToSignupSettings_(ss, formId);
    log_('設定シートの GoogleFormID に formId を記録しました。');
  } catch (eW) {
    log_('GoogleFormID の記録に失敗（続行）: ' + eW.message);
  }

  // --- 1) 回答先をこのスプレッドシートに設定
  try {
    // コピー直後のフォームは回答先が無いことがある（getDestinationId が例外を投げる）
    var destId = null;
    try {
      destId = form.getDestinationId();
    } catch (_noDestErr) {
      // 回答先が未設定 → destId = null のまま進む
    }

    if (destId && String(destId) === opSsId) {
      detail.destinationSkipped = true;
      log_('回答先スプレッドシートは既に opSsId と一致。スキップ。');
    } else {
      // 別のスプレッドシートに紐づいていたら一度解除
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

  // リンク直後にシートが遅延生成される場合があるため短い待機＋再オープン
  Utilities.sleep(1500);
  try {
    ss = SpreadsheetApp.openById(opSsId);
  } catch (e4) {
    log_('再オープン失敗（続行）: ' + e4.message);
  }

  // --- 2) 回答シート名の正規化 ---
  try {
    var normResult = normalizeFormResponseSheets_(ss);
    detail.sheetsNormalized = normResult.actions || [];
    detail.mergeNotes = normResult.mergeNotes || [];
    detail.sheetWarnings = normResult.warnings || [];
    (normResult.warnings || []).forEach(function (w) {
      log_('警告: ' + w);
    });
    log_('シート正規化: ' + JSON.stringify(normResult.actions));
  } catch (e5) {
    var wmsg = 'シート正規化でエラー（手動確認推奨）: ' + e5.message;
    detail.errors.push(wmsg);
    log_(wmsg);
  }

  // --- 3) トリガー ---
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

  var success = detail.errors.length === 0;
  var summary = success
    ? '年度セットアップ完了（回答先・シート名・トリガー）'
    : '年度セットアップは一部完了。要確認あり（実行ログを確認）';

  return {
    success: success,
    summary: summary,
    detail: detail,
  };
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
      result.summary + '\n\n詳細は「表示」→「ログ」で確認してください。',
      ui.ButtonSet.OK
    );
  } catch (err) {
    ui.alert('エラー', err.message, ui.ButtonSet.OK);
  }
}

// --- シート正規化 ---

/**
 * @returns {{ actions: Array, mergeNotes: Array, warnings: Array }}
 */
function normalizeFormResponseSheets_(ss) {
  var actions = [];
  var mergeNotes = [];
  var warnings = [];

  var matched = [];
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    var name = String(sh.getName() || '').trim();
    if (FORM_RESPONSE_SHEET_NAME_PATTERN.test(name)) {
      matched.push(sh);
    }
  }

  if (matched.length === 0) {
    warnings.push('「フォームの回答」に該当するシートが見つかりませんでした。フォーム送信で生成されるか確認してください。');
    return { actions: actions, mergeNotes: mergeNotes, warnings: warnings };
  }

  var canonical = null;
  var nonCanonical = [];
  for (var j = 0; j < matched.length; j++) {
    var m = matched[j];
    if (m.getName().trim() === CANONICAL_FORM_RESPONSE_SHEET_NAME) {
      canonical = m;
    } else {
      nonCanonical.push(m);
    }
  }

  if (canonical) {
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

  // 正規名のシートが無い → 1枚だけなら名称変更、複数なら先頭を正規名にし残りを退避
  if (nonCanonical.length === 0) {
    return { actions: actions, mergeNotes: mergeNotes, warnings: warnings };
  }

  sortFormResponseSheetsBySuffix_(nonCanonical);
  var main = nonCanonical[0];
  var oldMainName = main.getName();
  main.setName(CANONICAL_FORM_RESPONSE_SHEET_NAME);
  actions.push({ type: 'renamed_to_canonical', from: oldMainName });
  canonical = main;

  for (var n = 1; n < nonCanonical.length; n++) {
    var ex = nonCanonical[n];
    var on = ex.getName();
    var mr = tryMergeFormResponseSheets_(canonical, ex);
    if (mr.headerMismatch) {
      mergeNotes.push(on + ': ヘッダー不一致のため統合せず退避');
    } else if (mr.rows > 0) {
      mergeNotes.push(on + ': ' + mr.rows + '行を「' + CANONICAL_FORM_RESPONSE_SHEET_NAME + '」に追記');
    }
    renameSheetToOld_(ex, on);
    actions.push({ type: 'renamed_to_old', from: on, merge: mr });
  }

  return { actions: actions, mergeNotes: mergeNotes, warnings: warnings };
}

function sortFormResponseSheetsBySuffix_(sheetArr) {
  sheetArr.sort(function (a, b) {
    var na = parseFormResponseSuffix_(a.getName());
    var nb = parseFormResponseSuffix_(b.getName());
    if (na === null && nb === null) return 0;
    if (na === null) return 1;
    if (nb === null) return -1;
    return na - nb;
  });
}

/** 「フォームの回答 12」→ 12。無ければ null */
function parseFormResponseSuffix_(name) {
  var m = String(name || '').trim().match(/^フォームの回答\s*(\d+)$/);
  if (m) return parseInt(m[1], 10);
  return null;
}

function tryMergeFormResponseSheets_(primary, secondary) {
  var lr = secondary.getLastRow();
  if (lr <= 1) {
    return { merged: true, rows: 0, headerMismatch: false };
  }

  var lcP = primary.getLastColumn();
  var lcS = secondary.getLastColumn();
  if (lcP < 1) lcP = 1;
  if (lcS < 1) lcS = 1;

  var maxCol = Math.max(lcP, lcS);
  var h1 = primary.getRange(1, 1, 1, lcP).getValues()[0];
  var h2 = secondary.getRange(1, 1, 1, lcS).getValues()[0];

  if (!headersEqualForMerge_(h1, h2)) {
    return { merged: false, rows: 0, headerMismatch: true };
  }

  var data = secondary.getRange(2, 1, lr, lcS).getValues();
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

// --- トリガー ---

/**
 * @returns {{ created: boolean }}
 */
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

