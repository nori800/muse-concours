/**
 * 動画URL・楽譜提出フォーム → シート「名簿」への1行追加
 * 同一プロジェクト内の buildMergedValuesForEmail_ / getValue_ / getScopedValue_ /
 * resolveVideoTypePrefix_ / getVideoMovieReceptionNumberPlain_ / getSettingValue_ を利用する。
 * 名簿「審査・部門」はフォーム「動画審査時期」を優先（空なら設定シート「審査・部門」のB列にフォールバック）。
 */

var VIDEO_MEIBO_SHEET_NAME_ = "名簿";
var VIDEO_MEIBO_HEADERS_ = [
  "申し込み日時",
  "動画受付番号",
  "指導者名",
  "メールアドレス",
  "参加者氏名",
  "審査・部門",
  "参加種別",
  "コース",
  "曲目",
  "楽譜提出",
  "動画URL",
];

/**
 * フォーム送信時に名簿へ追記（onVideoFormSubmit から呼ぶ）
 */
function appendVideoUrlFormToMeiboSheet_(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settingSheet = ss.getSheetByName("設定");
  if (!settingSheet) {
    throw new Error("「設定」シートが見つかりません。");
  }

  var values = buildMergedValuesForEmail_(e);
  var meiboSheet = ensureMeiboSheetWithHeaders_(ss);
  var row = buildMeiboRowFromVideoForm_(values, settingSheet);

  if (isDuplicateMeiboRow_(meiboSheet, row)) {
    formSubmitTraceLog_("meibo", "skip duplicate row");
    return;
  }

  meiboSheet.appendRow(row);
}

/**
 * 「名簿」シートを取得または作成し、1行目を所定ヘッダにそろえる
 */
function ensureMeiboSheetWithHeaders_(ss) {
  var sh = ss.getSheetByName(VIDEO_MEIBO_SHEET_NAME_);
  if (!sh) {
    sh = ss.insertSheet(VIDEO_MEIBO_SHEET_NAME_);
  }

  var nc = VIDEO_MEIBO_HEADERS_.length;
  var lr = sh.getLastRow();

  if (lr === 0) {
    sh.getRange(1, 1, 1, nc).setValues([VIDEO_MEIBO_HEADERS_]);
    sh.setFrozenRows(1);
    return sh;
  }

  var existing = sh.getRange(1, 1, 1, nc).getValues()[0];
  var i;
  var match = true;
  for (i = 0; i < nc; i++) {
    if (String(existing[i] || "").trim() !== VIDEO_MEIBO_HEADERS_[i]) {
      match = false;
      break;
    }
  }

  if (!match) {
    var allEmpty = true;
    for (i = 0; i < nc; i++) {
      if (String(existing[i] || "").trim() !== "") {
        allEmpty = false;
        break;
      }
    }
    if (allEmpty) {
      sh.getRange(1, 1, 1, nc).setValues([VIDEO_MEIBO_HEADERS_]);
      sh.setFrozenRows(1);
    } else {
      var prevHeaders = VIDEO_MEIBO_HEADERS_.slice(0, -1);
      var extendMatch = true;
      for (i = 0; i < prevHeaders.length; i++) {
        if (String(existing[i] || "").trim() !== prevHeaders[i]) {
          extendMatch = false;
          break;
        }
      }
      if (
        extendMatch &&
        String(existing[prevHeaders.length] || "").trim() === ""
      ) {
        sh.getRange(1, prevHeaders.length + 1).setValue(
          VIDEO_MEIBO_HEADERS_[prevHeaders.length]
        );
      }
    }
  }

  return sh;
}

/**
 * 名簿1行分の配列を組み立てる
 */
function buildMeiboRowFromVideoForm_(values, settingSheet) {
  var ts = getValue_(values, "タイムスタンプ");
  if (!ts) {
    ts = Utilities.formatDate(
      new Date(),
      Session.getScriptTimeZone(),
      "yyyy-MM-dd HH:mm:ss"
    );
  }

  var mno = getVideoMovieReceptionNumberPlain_(values);
  var leader = getValue_(values, "指導者氏名");
  var mail = getValue_(values, "メールアドレス");
  var participant = getValue_(values, "参加者氏名");
  var division = resolveMeiboDivisionFromFormOrSettings_(values, settingSheet);

  var rawType =
    getValue_(values, "参加種別") || getValue_(values, "参加種別（選択）");
  var shosa = mapVideoFormShosaCategory_(rawType);

  var prefix = resolveVideoTypePrefix_(values);
  var course = getScopedValue_(values, prefix, "コース");
  var piece =
    getScopedValue_(values, prefix, "曲目") ||
    getScopedValue_(values, prefix, "曲名");
  var yuepu = getValue_(values, "楽譜提出");
  var videoUrl = getScopedValue_(values, prefix, "動画URL");

  piece = meiboBlankToNotApplicable_(piece);
  yuepu = meiboBlankToNotApplicable_(yuepu);

  return [
    ts,
    mno,
    leader,
    mail,
    participant,
    division,
    shosa,
    course,
    piece,
    yuepu,
    String(videoUrl || "").trim(),
  ];
}

/**
 * 名簿「審査・部門」＝フォーム「動画審査時期」。未回答・旧フォーム向けに設定シートをフォールバック。
 */
function resolveMeiboDivisionFromFormOrSettings_(values, settingSheet) {
  var v = getValue_(values, "動画審査時期");
  if (v) return v;
  return getSettingValue_(settingSheet, "審査・部門");
}

/**
 * 曲目・楽譜提出など、フォームで未回答のとき名簿には「該当なし」とする
 */
function meiboBlankToNotApplicable_(s) {
  return String(s || "").trim() === "" ? "該当なし" : String(s).trim();
}

/**
 * フォーム「参加種別」→ 名簿列「参加種別」（ピアノ部門 / うた部門）
 */
function mapVideoFormShosaCategory_(raw) {
  var s = String(raw || "").trim();
  if (!s) return "";

  var lower = s.toLowerCase();

  if (
    /^a[\.\-]/.test(lower) ||
    (s.indexOf("ピアノ") >= 0 && s.indexOf("課題曲") >= 0)
  ) {
    return "ピアノ部門";
  }
  if (
    /^b[\.\-]/.test(lower) ||
    (s.indexOf("ピアノ") >= 0 && s.indexOf("自由曲") >= 0)
  ) {
    return "ピアノ部門";
  }
  if (
    /^c[\.\-]/.test(lower) ||
    (s.indexOf("うた") >= 0 && s.indexOf("課題曲") >= 0) ||
    (s.indexOf("歌") >= 0 && s.indexOf("課題曲") >= 0)
  ) {
    return "うた部門";
  }
  if (
    /^d[\.\-]/.test(lower) ||
    (s.indexOf("うた") >= 0 && s.indexOf("自由曲") >= 0) ||
    (s.indexOf("歌") >= 0 && s.indexOf("自由曲") >= 0)
  ) {
    return "うた部門";
  }

  return "";
}

/**
 * 同一回答の二重追記防止（申し込み日時・動画受付番号・メールアドレスが一致）
 */
function isDuplicateMeiboRow_(meiboSheet, row) {
  var last = meiboSheet.getLastRow();
  if (last < 2) return false;

  var ts = String(row[0] || "");
  var mno = String(row[1] || "");
  var mail = String(row[3] || "");
  if (ts === "" && mail === "") return false;

  var nc = VIDEO_MEIBO_HEADERS_.length;
  var data = meiboSheet.getRange(2, 1, last, nc).getValues();
  var i;
  for (i = 0; i < data.length; i++) {
    if (
      String(data[i][0] || "") === ts &&
      String(data[i][1] || "") === mno &&
      String(data[i][3] || "") === mail
    ) {
      return true;
    }
  }
  return false;
}
