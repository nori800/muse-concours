/**
 * お問い合わせフォーム送信時の自動返信メール
 *
 * 想定: スプレッドシートに紐づいた Google フォームの回答が 1 行追加されたタイミングで送信。
 * 本文は Google ドキュメント（プレーンテキスト化）をテンプレートとし、{{項目名}} および {{お問い合わせ一覧}} を置換します。
 *
 * 初回セットアップ:
 *   1) スプレッドシートに「設定」シートを用意し、下記キー（A列）と値（B列）を入れる（またはコード内デフォルトを使用）。
 *   2) clasp push 後、GAS エディタで setupInquiryFormSubmitTriggerOnce を 1 回実行（インストール型 onFormSubmit を作成）。
 *
 * 設定シートのキー例:
 *   - お問い合わせ｜自動応答メール本文ファイルID … Google ドキュメント ID（未設定時は DEFAULT_INQUIRY_DOC_ID_）
 *   - お問い合わせ｜自動応答メール件名 … 件名（未設定時は DEFAULT_INQUIRY_SUBJECT_）
 * 互換用セル: B2=件名, B3=本文ドキュメント ID（キーが無いときのフォールバック）
 *
 * Google ドキュメントに書くプレースホルダー例:
 *   {{お問い合わせ一覧}} … 全項目を「項目名：値」形式で列挙
 *   {{メールアドレス}} … フォームの項目名と一致させる（他項目も同様に {{項目名}}）
 *
 * clasp（.clasp.json の scriptId）:
 *   ここには「Apps Script のプロジェクトの設定」に表示されるスクリプト ID を入れます（スプレッドシート URL の /d/〜 の ID とは別です）。
 *   手順: 対象スプレッドシート → 拡張機能 → Apps Script → 左の歯車「プロジェクトの設定」→「スクリプト ID」をコピーし、.clasp.json の scriptId に貼り付け。
 *   その後: cd 07_お問合せ && clasp login（初回） && clasp push
 *
 * 補足（お預かりした 54 文字の ID）:
 *   先頭 44 文字「1V2abeAqNGKB9kaoAjnQ4K15j0irVuXW5ZvFUor3gI5X」がスプレッドシート ID の形です。末尾「cDRfH9gncS」が別の文字列と連結されていないかご確認ください。
 *   clasp push が「Invalid script key」「invalid argument」となる場合は、scriptId がスクリプト ID になっていない可能性が高いです。
 */

/** 設定が空のときの本文テンプレート（ドキュメント）ID */
var DEFAULT_INQUIRY_DOC_ID_ = '1uTEMVbVYQj3g0WsbmNAsFlo6GdYIDD5S8tZrfPrF4i0';

/** 設定が空のときの件名 */
var DEFAULT_INQUIRY_SUBJECT_ = '【ミューズ事務局】お問い合わせを受け付けました';

var MAIL_SENDER_DISPLAY_NAME_ = 'ミューズ事務局';

/** Bcc（本番で使うときはアドレスを入れ、USE_BCC_ON_SEND を true に） */
var BCC_MAIL_ADDRESS_1_ = '';
var BCC_MAIL_ADDRESS_2_ = '';
var USE_BCC_ON_SEND_ = false;

/**
 * インストール型トリガー用エントリ（フォーム送信時）
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 */
function onFormSubmit(e) {
  try {
    sendInquiryAutoReplyEmail_(e);
  } catch (err) {
    Logger.log('[お問い合わせ自動応答] エラー: ' + err.message);
    if (err.stack) Logger.log(err.stack);
  }
}

/**
 * スプレッドシートに「フォーム送信時」のインストール型トリガーを 1 本だけ用意する（手動で 1 回実行）
 */
function setupInquiryFormSubmitTriggerOnce() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var fn = 'onFormSubmit';
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === fn) {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger(fn).forSpreadsheet(ss).onFormSubmit().create();
  Logger.log('インストール型 onFormSubmit トリガーを作成しました（重複は削除済み）。');
}

/**
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 */
function sendInquiryAutoReplyEmail_(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settingSheet = ss.getSheetByName('設定');
  var docId = '';
  var subject = '';
  if (settingSheet) {
    docId = getSettingValue_(settingSheet, 'お問い合わせ｜自動応答メール本文ファイルID');
    if (!docId) docId = String(settingSheet.getRange('B3').getValue() || '').trim();
    subject = getSettingValue_(settingSheet, 'お問い合わせ｜自動応答メール件名');
    if (!subject) subject = String(settingSheet.getRange('B2').getValue() || '').trim();
  }
  if (!docId) docId = DEFAULT_INQUIRY_DOC_ID_;
  if (!subject) subject = DEFAULT_INQUIRY_SUBJECT_;

  var values = buildMergedValuesForInquiryEmail_(e);
  var to = resolveInquiryReplyTo_(values);
  if (!to) {
    throw new Error('返信先メールが取得できません。フォームに「メールアドレス」等の項目があるか確認してください。');
  }

  var body = DocumentApp.openById(docId).getBody().getText();
  var summary = buildInquirySummaryBlock_(values);
  var replacements = { お問い合わせ一覧: summary };
  for (var key in values) {
    if (Object.prototype.hasOwnProperty.call(values, key)) {
      replacements[key] = getValue_(values, key);
    }
  }
  body = applyTemplateReplacements_(body, replacements);
  subject = applyTemplateReplacements_(subject, replacements);

  var sendOptions = { name: MAIL_SENDER_DISPLAY_NAME_ };
  if (USE_BCC_ON_SEND_) {
    var bccList = [BCC_MAIL_ADDRESS_1_, BCC_MAIL_ADDRESS_2_]
      .map(function (a) {
        return String(a || '').trim();
      })
      .filter(function (a) {
        return a;
      });
    if (bccList.length) sendOptions.bcc = bccList.join(',');
  }

  GmailApp.sendEmail(to, subject, body, sendOptions);
}

/**
 * namedValues に、回答シートの該当行（ヘッダー付き）をマージしてメール用に揃える
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 * @returns {Object<string, string[]>}
 */
function buildMergedValuesForInquiryEmail_(e) {
  var named = {};
  if (e && e.namedValues) {
    for (var key in e.namedValues) {
      if (Object.prototype.hasOwnProperty.call(e.namedValues, key)) {
        named[key] = e.namedValues[key];
      }
    }
  }
  var sheet = null;
  var row = null;
  if (e && e.range) {
    sheet = e.range.getSheet();
    row = e.range.getRow();
  }
  if (!sheet || !row || row <= 1) return named;

  var lastCol = sheet.getLastColumn();
  if (!lastCol) return named;
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var rowVals = sheet.getRange(row, 1, 1, lastCol).getValues()[0];
  var tz = Session.getScriptTimeZone() || 'Asia/Tokyo';

  for (var i = 0; i < lastCol && i < headers.length; i++) {
    var h = String(headers[i] || '').trim();
    if (!h) continue;
    var v = rowVals[i];
    if (v === '' || v === null || v === undefined) continue;
    var cellStr = '';
    if (v instanceof Date) {
      cellStr = Utilities.formatDate(v, tz, 'yyyy/MM/dd HH:mm:ss');
    } else {
      cellStr = String(v).trim();
    }
    if (!cellStr) continue;
    named[h] = [cellStr];
  }
  return named;
}

/**
 * @param {Object<string, string[]>} values
 * @returns {string}
 */
function buildInquirySummaryBlock_(values) {
  var keys = Object.keys(values).sort(function (a, b) {
    return a.localeCompare(b, 'ja');
  });
  var lines = [];
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    var v = getValue_(values, k);
    if (v !== '') lines.push(k + '：' + v);
  }
  return lines.join('\n');
}

/**
 * @param {Object<string, string[]>} values
 * @returns {string}
 */
function resolveInquiryReplyTo_(values) {
  var preferred = [
    'メールアドレス',
    'メール',
    'Eメール',
    'Email',
    'email',
    '連絡先メール',
    '返信先メールアドレス',
  ];
  for (var i = 0; i < preferred.length; i++) {
    var v = getValue_(values, preferred[i]);
    if (v) return v;
  }
  for (var key in values) {
    if (!Object.prototype.hasOwnProperty.call(values, key)) continue;
    if (/メール|mail/i.test(key)) {
      var got = getValue_(values, key);
      if (got) return got;
    }
  }
  return '';
}

/**
 * @param {string} text
 * @param {Object<string, string>} map キー → 置換後（{{キー}} に使う）
 * @returns {string}
 */
function applyTemplateReplacements_(text, map) {
  var out = String(text || '');
  var keys = Object.keys(map).sort(function (a, b) {
    return b.length - a.length;
  });
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    var pattern = new RegExp('{{' + escapeRegExp_(k) + '}}', 'g');
    out = out.replace(pattern, map[k] == null ? '' : String(map[k]));
  }
  return out;
}

/**
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string} key
 * @returns {string}
 */
function getSettingValue_(sheet, key) {
  var lastRow = sheet.getLastRow();
  if (lastRow === 0) return '';
  var data = sheet.getRange(1, 1, lastRow, 2).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0] || '').trim() === key) {
      return String(data[i][1] || '').trim();
    }
  }
  return '';
}

/**
 * @param {Object<string, string[]>} values
 * @param {string} key
 * @returns {string}
 */
function getValue_(values, key) {
  return values[key] && values[key][0] ? String(values[key][0]).trim() : '';
}

/**
 * @param {string} text
 * @returns {string}
 */
function escapeRegExp_(text) {
  return String(text).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
