/**
 * お問い合わせフォーム送信時の自動返信メール
 *
 * 想定: スプレッドシートに紐づいた Google フォームの回答が 1 行追加されたタイミングで送信。
 * 本文は Google ドキュメント（プレーンテキスト化）をテンプレートとし、{{項目名}} および {{お問い合わせ一覧}} を置換します。
 *
 * 送信元について:
 *   自動返信メールの実際の送信元（Gmail の From）は、「セットアップを実行した Google アカウント」です。
 *   担当者に渡すときは、その方がスプレッドシートを開き、メニューからセットアップすると、その方の ID で送られます。
 *
 * 初回セットアップ:
 *   1) 本文用の Google ドキュメントを用意し、雛形を貼り付け（下記「本文の取得元」参照）。DEFAULT またはスクリプトプロパティで ID を指定。
 *   2) clasp push 後、このスプレッドシートを開き、メニュー「お問い合わせ自動返信」→「このアカウントでセットアップ」を実行（初回のみ各種権限の承認）。
 *      従来どおり GAS エディタから setupInquiryFormSubmitTriggerOnce を実行しても同じです。
 *
 * 「設定」シートが無い場合:
 *   本文・件名は次の優先順で決まります。
 *   (A) スプレッドシートに「設定」シートがあり、キーまたは B2/B3 に値がある → それを使用
 *   (B) 無い／空のとき → スクリプトプロパティ（プロジェクトの設定 → スクリプトのプロパティ）
 *       - INQUIRY_AUTO_REPLY_DOC_ID … 本文テンプレの Google ドキュメント ID または共有 URL
 *       - INQUIRY_AUTO_REPLY_SUBJECT … 件名（空なら次へ）
 *   (C) まだ空 → コード先頭の DEFAULT_INQUIRY_DOC_ID_ / DEFAULT_INQUIRY_SUBJECT_
 *   運用例: 設定シートを作らないなら、(C) の DEFAULT に自分のドキュメント ID を書くか、(B) でプロパティに入れる。
 *
 * 設定シートを使う場合のキー例（任意）:
 *   - お問い合わせ｜自動応答メール本文ファイルID … Google ドキュメント ID
 *   - お問い合わせ｜自動応答メール件名 … 件名
 * 互換用セル: B2=件名, B3=本文ドキュメント ID（キーが無いときのフォールバック）
 *
 * Google ドキュメントに書くプレースホルダー例:
 *   {{お問い合わせ一覧}} … 全項目を「項目名：値」形式で列挙（回答シートの列順＝フォームの並びに近い）
 *   {{メールアドレス}} … フォームの項目名と一致させる（他項目も同様に {{項目名}}）
 *
 * ドキュメント本文の例（プレーン。実際のフォーム項目名に合わせて {{…}} を増減）:
 *
 *   お問い合わせを受け付けいたしました。
 *
 *   送信内容にお間違いないか、再度ご確認ください。
 *   訂正等が必要な場合は、本メールに返信するか、再度お問い合わせフォームよりご連絡ください。
 *
 *   ━━━━━━━━━━━━━━━━━━
 *   ■お問い合わせ内容
 *   ━━━━━━━━━━━━━━━━━━
 *   {{お問い合わせ一覧}}
 *
 *   日本音楽演奏協会（日本ミューズ音楽コンクール事務局）
 *   〒105-0013　東京都港区浜松町２丁目２番１５号
 *   　浜松町ダイヤビル２Ｆ
 *   TEL : 03-6721-728
 *
 * コピペ用の全文雛形: 同フォルダの「お問い合わせ_自動応答メール_雛形_コピペ用.txt」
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

/** 設定シート・スクリプトプロパティが空のときの本文テンプレート（ドキュメント）ID（自分の文書 ID に差し替え） */
var DEFAULT_INQUIRY_DOC_ID_ = '12IsNbHCQ-hOiUw4r7cwJiXUmt-pDIWcJ84RDJlsBuLg';

/** 設定が空のときの件名 */
var DEFAULT_INQUIRY_SUBJECT_ = '【ミューズ事務局】お問い合わせを受け付けました';

var MAIL_SENDER_DISPLAY_NAME_ = 'ミューズ事務局';

/**
 * setupInquiryFormSubmitTriggerOnce 成功時に記録。複数アカウントにトリガーが残ると二重送信になるため、
 * 最後にセットアップを実行したユーザーのみ onFormSubmit の本処理を行う。未設定のときはゲートしない。
 */
var MUSE_FORM_SUBMIT_DESIGNATED_EMAIL_KEY_ = 'MUSE_FORM_SUBMIT_DESIGNATED_EMAIL';

/**
 * @return {boolean}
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

function museRememberFormSubmitDesignatedUserFromSetup_() {
  var email = String(Session.getEffectiveUser().getEmail() || '').trim();
  if (!email) {
    return;
  }
  PropertiesService.getScriptProperties().setProperty(MUSE_FORM_SUBMIT_DESIGNATED_EMAIL_KEY_, email);
}

/** Bcc（本番で使うときはアドレスを入れ、USE_BCC_ON_SEND を true に） */
var BCC_MAIL_ADDRESS_1_ = 'yohaku.office2025@gmail.com';
var BCC_MAIL_ADDRESS_2_ = 'nihonmuse@gmail.com';
var USE_BCC_ON_SEND_ = true;

/** スプレッドシート上のカスタムメニュー名 */
var INQUIRY_MENU_NAME_ = 'お問い合わせ自動返信';

/**
 * スプレッドシートを開いたときにメニューを表示（担当者はここからセットアップ）
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu(INQUIRY_MENU_NAME_)
      .addItem('このアカウントでセットアップ（送信用）', 'runSetupInquiryAutoReplyFromMenu')
      .addSeparator()
      .addItem('送信元について…', 'showInquiryAutoReplySenderHelp_')
      .addToUi();
  } catch (ignore) {
    // 閲覧のみ等でメニューを出せない場合は何もしない
  }
}

/**
 * メニューから呼ぶ。インストール型 onFormSubmit を「今このアカウント」で登録し、
 * 以降の自動返信はこのアカウントの Gmail から送信される。
 */
function runSetupInquiryAutoReplyFromMenu() {
  try {
    setupInquiryFormSubmitTriggerOnce();
    var email = String(Session.getEffectiveUser().getEmail() || '').trim() || '（メール取得不可）';
    SpreadsheetApp.getUi().alert(
      'セットアップ完了',
      'このスプレッドシート用の「フォーム送信時」トリガーを、このアカウントに登録しました。\n\n' +
        '【送信元】\n' +
        '自動返信メールは、次の Gmail アカウントから送信されます。\n' +
        '　' +
        email +
        '\n\n' +
        '表示名は「' +
        MAIL_SENDER_DISPLAY_NAME_ +
        '」のままです（中身の送信元は上記アカウント）。\n\n' +
        '別の方に引き継ぐ場合は、その方の Google でこのシートを開き、同じメニューからセットアップし直してください。',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (err) {
    SpreadsheetApp.getUi().alert(
      'セットアップできませんでした',
      String(err && err.message ? err.message : err),
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}

/**
 * 送信元の説明（メニュー用）
 */
function showInquiryAutoReplySenderHelp_() {
  SpreadsheetApp.getUi().alert(
    '送信元について',
    '・フォーム送信のたびに動くのは「インストール型トリガー」です。\n' +
      '・トリガーを登録した人の権限でスクリプトが動くため、メールもその人の Gmail から送られます。\n' +
      '・「このアカウントでセットアップ」を実行したアカウントが、いまの送信担当です。\n' +
      '・開発用アカウントで試したあと本番担当に切り替える場合は、担当者のログインで同じメニューを実行してください。',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * インストール型トリガー用エントリ（フォーム送信時）
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 */
function onFormSubmit(e) {
  if (!museFormSubmitShouldRunForCurrentUser_()) {
    Logger.log(
      '[お問い合わせ自動応答] skip-not-designated-runner effectiveUser=' +
        Session.getEffectiveUser().getEmail()
    );
    return;
  }
  try {
    sendInquiryAutoReplyEmail_(e);
  } catch (err) {
    Logger.log('[お問い合わせ自動応答] エラー: ' + err.message);
    if (err.stack) Logger.log(err.stack);
  }
}

/**
 * スプレッドシートに「フォーム送信時」のインストール型トリガーを 1 本だけ用意する。
 * メニュー「このアカウントでセットアップ」またはエディタから手動実行。実行したユーザーの Gmail が送信元になる。
 */
function setupInquiryFormSubmitTriggerOnce() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('スプレッドシートを開いた状態で実行してください。');
  }
  var fn = 'onFormSubmit';
  var ssId = ss.getId();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() !== fn) return;
    if (t.getEventType() !== ScriptApp.EventType.ON_FORM_SUBMIT) return;
    var sid = t.getTriggerSourceId();
    if (sid && String(sid) === String(ssId)) {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger(fn).forSpreadsheet(ss).onFormSubmit().create();
  museRememberFormSubmitDesignatedUserFromSetup_();
  Logger.log(
    'インストール型 onFormSubmit トリガーを作成しました（このブックの重複は削除済み）。担当アカウントを記録しました: ' +
      Session.getEffectiveUser().getEmail()
  );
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
  if (!docId || !subject) {
    var sp = PropertiesService.getScriptProperties();
    if (!docId) docId = String(sp.getProperty('INQUIRY_AUTO_REPLY_DOC_ID') || '').trim();
    if (!subject) subject = String(sp.getProperty('INQUIRY_AUTO_REPLY_SUBJECT') || '').trim();
  }
  docId = parseGoogleDocIdFromSetting_(docId) || docId;
  if (!docId) docId = DEFAULT_INQUIRY_DOC_ID_;
  if (!subject) subject = DEFAULT_INQUIRY_SUBJECT_;

  var values = buildMergedValuesForInquiryEmail_(e);
  var to = resolveInquiryReplyTo_(values);
  if (!to) {
    throw new Error('返信先メールが取得できません。フォームに「メールアドレス」等の項目があるか確認してください。');
  }

  var headerOrder = getResponseSheetHeaderOrder_(e);
  var body = DocumentApp.openById(docId).getBody().getText();
  var summary = buildInquirySummaryBlock_(values, headerOrder);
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
 * 設定セル（共有 URL または純 ID）から Google ドキュメントのファイル ID を取り出す。
 * @param {string} raw
 * @returns {string}
 */
function parseGoogleDocIdFromSetting_(raw) {
  var s = String(raw || '').trim();
  if (!s) return '';
  var m = s.match(/\/document\/d\/([a-zA-Z0-9_-]+)/i);
  if (m) return m[1];
  if (!/[\/]/.test(s) && /^[a-zA-Z0-9_-]+$/.test(s)) return s;
  return '';
}

/**
 * 回答シート1行目のヘッダー順（フォーム連携時は質問の並びに近い）
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 * @returns {string[]}
 */
function getResponseSheetHeaderOrder_(e) {
  if (!e || !e.range) return [];
  var sh = e.range.getSheet();
  var lastCol = sh.getLastColumn();
  if (!lastCol) return [];
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var out = [];
  for (var i = 0; i < headers.length; i++) {
    var h = String(headers[i] || '').trim();
    if (h) out.push(h);
  }
  return out;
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
 * 受付データを「項目名：値」で列挙。headerOrder があるときはシート列順、無いときは五十音順。
 * @param {Object<string, string[]>} values
 * @param {string[]} [headerOrder]
 * @returns {string}
 */
function buildInquirySummaryBlock_(values, headerOrder) {
  var lines = [];
  var seen = {};
  var order = headerOrder && headerOrder.length ? headerOrder : null;
  if (order) {
    for (var i = 0; i < order.length; i++) {
      var k = order[i];
      if (!k || !Object.prototype.hasOwnProperty.call(values, k)) continue;
      var v = getValue_(values, k);
      if (v === '') continue;
      lines.push(k + '：' + v);
      seen[k] = true;
    }
  }
  var keys = Object.keys(values).sort(function (a, b) {
    return a.localeCompare(b, 'ja');
  });
  for (var j = 0; j < keys.length; j++) {
    var kk = keys[j];
    if (order && seen[kk]) continue;
    var vv = getValue_(values, kk);
    if (vv === '') continue;
    lines.push(kk + '：' + vv);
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
  var arr = values[key];
  if (!arr || !arr.length) return '';
  var parts = [];
  for (var i = 0; i < arr.length; i++) {
    var s = String(arr[i] == null ? '' : arr[i]).trim();
    if (s) parts.push(s);
  }
  return parts.join('、');
}

/**
 * @param {string} text
 * @returns {string}
 */
function escapeRegExp_(text) {
  return String(text).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
