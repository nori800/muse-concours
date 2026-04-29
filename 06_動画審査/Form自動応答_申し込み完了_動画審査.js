/**
 * 動画審査URL受付 完了メール
 * docId は設定シートの A列「項目名」行を優先し、無ければ B3 をフォールバック。
 * subject は設定シートの A列「自動応答メール件名（動画審査URL提出時）」を参照。
 */
var VIDEO_SUBMIT_MAIL_SETTING_KEYS_ = {
  /** Google ドキュメント（本文）のファイルID — 参加申込の 50_… に揃えた名前 */
  BODY_DOC_ID: "51_動画審査URL_楽譜提供｜自動応答メール本文ファイルID",
  /** 旧テンプレ向け別名（B列にファイルIDを入れていた行） */
  BODY_DOC_ID_ALT: "51_動画審査URL_楽譜提供｜自動応答メール本文",
  /** 動画提出フォーム専用の件名（設定シートA列の正式キー） */
  SUBJECT: "自動応答メール件名（動画審査URL提出時）",
  /** 旧キー互換 */
  SUBJECT_ALT: "自動応答メール件名（動画URL・楽譜提出時）",
};

/** Bcc（本番で使うときはアドレスを入れ、USE_BCC_ON_SEND_ を true に） */
var BCC_MAIL_ADDRESS_1_ = 'yohaku.office2025@gmail.com';
var BCC_MAIL_ADDRESS_2_ = '';
var USE_BCC_ON_SEND_ = true;

/**
 * 設定セルの値から GoogleドキュメントのファイルIDを取り出す。
 * 共有URL（…/document/d/{id}/…）または ID のみ。
 */
function parseGoogleDocIdFromSetting_(raw) {
  var s = String(raw || "").trim();
  if (!s) return "";
  var m = s.match(/\/document\/d\/([a-zA-Z0-9_-]+)/);
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]+$/.test(s)) return s;
  return "";
}

function sendApplicationCompleteEmailOnFormSubmit_(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingSheet = ss.getSheetByName("設定");
  if (!settingSheet) {
    throw new Error("「設定」シートが見つかりません。");
  }

  const K = VIDEO_SUBMIT_MAIL_SETTING_KEYS_;
  let docIdRaw = getSettingValue_(settingSheet, K.BODY_DOC_ID);
  if (!docIdRaw) docIdRaw = getSettingValue_(settingSheet, K.BODY_DOC_ID_ALT);
  if (!docIdRaw) docIdRaw = String(settingSheet.getRange("B3").getValue() || "").trim();
  let docId = parseGoogleDocIdFromSetting_(docIdRaw);

  let subject = getSettingValue_(settingSheet, K.SUBJECT);
  if (!subject) subject = getSettingValue_(settingSheet, K.SUBJECT_ALT);

  if (!docId) {
    throw new Error(
      "メール本文用の Googleドキュメント ID が解釈できません。B列（またはB3）には次のいずれかを入れてください：\n" +
        "・ドキュメントのファイルIDのみ（英数字とハイフン）\n" +
        "・またはブラウザのアドレス欄の共有URL（…/document/d/ここがID/…）\n" +
        "※スプレッドシートやフォームのURLでは開けません。必ず「Googleドキュメント」にしてください。\n" +
        "参照した設定キー: " +
        K.BODY_DOC_ID +
        " / " +
        K.BODY_DOC_ID_ALT
    );
  }
  if (!subject) {
    throw new Error(
      "メール件名が取得できません。設定シートの A列に次のいずれかを追加し B列に件名を入力するか、B4 に直接入力してください：\n" +
        "・" +
        K.SUBJECT +
        "\n・" +
        K.SUBJECT_ALT
    );
  }

  const values = buildMergedValuesForEmail_(e);

  const to = getResolvedEmailForVideoForm_(values);
  if (!to) {
    throw new Error(
      "送信先メールアドレスが取得できません。「フォームの回答 1」等の回答シートに「メールアドレス」列があり、送信行にメールが入っているか確認してください。"
    );
  }

  let body;
  try {
    body = DocumentApp.openById(docId).getBody().getText();
  } catch (docErr) {
    throw new Error(
      "メール本文の Googleドキュメントを開けませんでした（ID: " +
        docId +
        "）。\n" +
        "【確認】1) 本文テンプレが「Googleドキュメント」であること 2) 削除されていないこと 3) スクリプト実行アカウントに「閲覧者」以上で共有されていること\n" +
        "元のエラー: " +
        docErr.message
    );
  }

  const replacements = {
    "指導者情報": buildVideoSubmissionLeaderInfo_(values),
    "参加内容一覧": buildVideoSubmissionParticipantInfo_(values),
    "確認情報": buildVideoSubmissionConfirmationInfo_(values),
    "動画受付番号行": buildVideoMovieNoLine_(values)
  };

  for (const key in replacements) {
    const pattern = new RegExp("{{" + escapeRegExp_(key) + "}}", "g");
    body = body.replace(pattern, replacements[key]);
  }

  var sendOptions = {
    name: "ミューズ事務局"
  };
  if (USE_BCC_ON_SEND_) {
    var bccList = [BCC_MAIL_ADDRESS_1_, BCC_MAIL_ADDRESS_2_]
      .map(function (a) { return String(a || "").trim(); })
      .filter(function (a) { return a; });
    if (bccList.length) {
      sendOptions.bcc = bccList.join(",");
    }
  }

  GmailApp.sendEmail(to, subject, body, sendOptions);
}

/**
 * 回答シート名の候補（2本目のフォームは「フォームの回答 1」になることが多い）
 */
var VIDEO_FORM_RESPONSE_SHEET_NAMES_ = [
  "フォームの回答 1",
  "フォームの回答 2",
  "フォームの回答 3",
  "フォームの回答",
];

/**
 * 動画提出用の回答シートを探す
 */
function findVideoFormResponseSheet_(ss) {
  var i;
  var sh;
  for (i = 0; i < VIDEO_FORM_RESPONSE_SHEET_NAMES_.length; i++) {
    sh = ss.getSheetByName(VIDEO_FORM_RESPONSE_SHEET_NAMES_[i]);
    if (sh) return sh;
  }
  var sheets = ss.getSheets();
  for (i = 0; i < sheets.length; i++) {
    if (/^フォームの回答/.test(sheets[i].getName())) {
      return sheets[i];
    }
  }
  return null;
}

/**
 * フォーム送信イベント + 回答シート行をマージ（ヘッダーは trim してキーにする）
 * - シート名「フォームの回答 1」および a.〜d. 列に対応
 */
function buildMergedValuesForEmail_(e) {
  var named = {};
  var key;
  var trimmed;

  if (e && e.namedValues) {
    for (key in e.namedValues) {
      if (Object.prototype.hasOwnProperty.call(e.namedValues, key)) {
        trimmed = String(key).trim();
        named[trimmed] = e.namedValues[key];
      }
    }
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = null;
  var row = 0;

  if (e && e.range) {
    sheet = e.range.getSheet();
    row = e.range.getRow();
    if (row <= 1) {
      row = 0;
    }
  }

  if (!sheet || row < 2) {
    sheet = findVideoFormResponseSheet_(ss);
    if (sheet) {
      row = sheet.getLastRow();
    }
  }

  if (!sheet || row < 2) {
    return named;
  }

  var lastCol = sheet.getLastColumn();
  if (!lastCol) {
    return named;
  }

  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var rowVals = sheet.getRange(row, 1, 1, lastCol).getValues()[0];
  var tz = Session.getScriptTimeZone();
  var i;
  var h;
  var v;

  for (i = 0; i < lastCol; i++) {
    h = String(headers[i] || "").trim();
    if (!h) continue;
    v = rowVals[i];
    if (v === "" || v === null || v === undefined) continue;
    if (Object.prototype.toString.call(v) === "[object Date]") {
      named[h] = [Utilities.formatDate(v, tz, "yyyy-MM-dd HH:mm:ss")];
    } else {
      named[h] = [String(v).trim()];
    }
  }

  return named;
}

/**
 * 回答シートのメール列から送信先を決める
 */
function getResolvedEmailForVideoForm_(values) {
  var aliases = [
    "メールアドレス",
    "メール",
    "Eメール",
    "Email",
    "email",
    "E-mail",
  ];
  var i;
  var v;
  for (i = 0; i < aliases.length; i++) {
    v = getValue_(values, aliases[i]);
    if (v && v.indexOf("@") >= 0) return v;
  }
  var k;
  for (k in values) {
    if (!Object.prototype.hasOwnProperty.call(values, k)) continue;
    if (/メール|mail/i.test(k) && k.indexOf("指導者") === -1) {
      v = getValue_(values, k);
      if (v && v.indexOf("@") >= 0) return v;
    }
  }
  return "";
}

/**
 * 指導者情報
 */
function buildVideoSubmissionLeaderInfo_(values) {
  const lines = [];
  addLineIfValue_(lines, "指導者氏名", getValue_(values, "指導者氏名"));
  addLineIfValue_(lines, "メールアドレス", getValue_(values, "メールアドレス"));
  return lines.join("\n") || "指導者情報はありません。";
}

/**
 * 参加内容
 */
function buildVideoSubmissionParticipantInfo_(values) {
  const lines = [];
  const prefix = resolveVideoTypePrefix_(values);
  const typeText = normalizeVideoTypeLabel_(
    getValue_(values, "参加種別") || getValue_(values, "参加種別（選択）")
  );

  addLineIfValue_(lines, "参加者氏名", getValue_(values, "参加者氏名"));
  addLineIfValue_(lines, "参加種別", typeText);
  addLineIfValue_(lines, "コース", getScopedValue_(values, prefix, "コース"));

  const pieceName =
    getScopedValue_(values, prefix, "曲目") ||
    getScopedValue_(values, prefix, "曲名");
  addLineIfValue_(lines, "曲目", pieceName);

  addLineIfValue_(lines, "動画受付番号", getScopedVideoOrExamNumber_(values, prefix));
  addLineIfValue_(lines, "動画URL", getScopedValue_(values, prefix, "動画URL"));

  const sheetSubmitted = getValue_(values, "楽譜提出");
  if (sheetSubmitted) {
    addLineIfValue_(lines, "楽譜提出", sheetSubmitted);
  }

  return lines.join("\n") || "参加内容はありません。";
}

/**
 * 確認情報
 */
function buildVideoSubmissionConfirmationInfo_(values) {
  const lines = [];
  const prefix = resolveVideoTypePrefix_(values);

  addLineIfValue_(lines, "動画受付番号", getScopedVideoOrExamNumber_(values, prefix));

  return lines.join("\n") || "確認情報はありません。";
}

/**
 * 動画受付番号の値のみ（プレフィックスなし）。名簿・メール {{動画受付番号行}} 兼用。
 * 優先: 列「動画受付番号」→ 参加種別に応じた a.〜d.動画受付番号 → 分岐列のいずれか → 審査番号系
 */
function getVideoMovieReceptionNumberPlain_(values) {
  var movieNo = getValue_(values, "動画受付番号");
  var prefix = "";
  if (!movieNo) {
    prefix = resolveVideoTypePrefix_(values);
    if (prefix) {
      movieNo = getScopedValue_(values, prefix, "動画受付番号");
    }
  }
  if (!movieNo) {
    var letters = ["a", "b", "c", "d"];
    var i;
    for (i = 0; i < letters.length; i++) {
      movieNo = getValue_(values, letters[i] + ".動画受付番号");
      if (movieNo) break;
    }
  }
  if (!movieNo) {
    movieNo = getValue_(values, "審査番号");
    if (!movieNo) {
      prefix = resolveVideoTypePrefix_(values);
      if (prefix) {
        movieNo = getScopedValue_(values, prefix, "審査番号");
      }
    }
  }
  return movieNo ? String(movieNo).trim() : "";
}

/**
 * メール本文の {{動画受付番号行}} 用（値のみ。ドキュメント側で「動画受付番号：」等を記載する）
 */
function buildVideoMovieNoLine_(values) {
  return getVideoMovieReceptionNumberPlain_(values);
}

/**
 * 分岐列の「動画受付番号」、なければ旧ヘッダー「審査番号」
 */
function getScopedVideoOrExamNumber_(values, prefix) {
  var v = getScopedValue_(values, prefix, "動画受付番号");
  if (v) return v;
  return getScopedValue_(values, prefix, "審査番号");
}

/**
 * 参加種別から a / b / c / d を判定
 */
function resolveVideoTypePrefix_(values) {
  const raw = String(
    getValue_(values, "参加種別") || getValue_(values, "参加種別（選択）") || ""
  ).trim();

  if (!raw) return "";

  const lower = raw.toLowerCase();

  if (/^a[\.\-]/.test(lower) || (raw.indexOf("ピアノ") >= 0 && raw.indexOf("課題曲") >= 0)) return "a";
  if (/^b[\.\-]/.test(lower) || (raw.indexOf("ピアノ") >= 0 && raw.indexOf("自由曲") >= 0)) return "b";
  if (
    /^c[\.\-]/.test(lower) ||
    (raw.indexOf("うた") >= 0 && raw.indexOf("課題曲") >= 0) ||
    (raw.indexOf("歌") >= 0 && raw.indexOf("課題曲") >= 0)
  )
    return "c";
  if (
    /^d[\.\-]/.test(lower) ||
    (raw.indexOf("うた") >= 0 && raw.indexOf("自由曲") >= 0) ||
    (raw.indexOf("歌") >= 0 && raw.indexOf("自由曲") >= 0)
  )
    return "d";

  return "";
}

/**
 * 参加種別の見た目を自然にする
 * 例: a.ピアノ部門_課題曲 → ピアノ部門（課題曲）
 */
function normalizeVideoTypeLabel_(text) {
  let s = String(text || "").trim();
  s = s.replace(/^[a-zA-Z][\.\-]\s*/, "");
  s = s.replace(/^【[A-Za-z0-9]+】\s*/, "");

  if (s.indexOf("_") >= 0) {
    const parts = s.split("_");
    if (parts.length >= 2) {
      return parts[0] + "（" + parts.slice(1).join("_") + "）";
    }
  }
  return s;
}

/**
 * a.コース などの分岐項目を取得
 */
function getScopedValue_(values, prefix, baseKey) {
  const candidates = [];
  if (prefix) candidates.push(prefix + "." + baseKey);
  candidates.push(baseKey);

  for (let i = 0; i < candidates.length; i++) {
    const val = getValue_(values, candidates[i]);
    if (val) return val;
  }
  return "";
}

function getValue_(values, key) {
  var arr = values[key];
  if (!arr || !arr.length) return "";
  var parts = [];
  var k;
  var cell;
  for (k = 0; k < arr.length; k++) {
    cell = arr[k];
    if (cell === null || cell === undefined || cell === "") continue;
    if (Object.prototype.toString.call(cell) === "[object Date]") {
      parts.push(
        Utilities.formatDate(cell, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss")
      );
    } else if (Array.isArray(cell)) {
      parts.push(cell.join(", "));
    } else {
      parts.push(String(cell).trim());
    }
  }
  return parts.join(", ").trim();
}

function addLineIfValue_(lines, label, value) {
  if (value !== "") {
    lines.push(label + "：" + value);
  }
}

function escapeRegExp_(text) {
  return String(text).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}