/**
 * 指導者（代理申込）のみ「名簿｜指導者」へ転記
 * 
 * 修正内容：
 * - 共通関数（Common.js）を利用し、引数で設定を渡す形式に変更
 * - 同名ヘルパー関数の競合による「名簿｜生徒」への誤転記を防止
 */

const CONFIG_TEACHER_ROSTER_V2 = {
  SRC_SHEET_NAME: "フォームの回答 1",
  DST_SHEET_NAME: "名簿｜指導者",

  // 判定
  APPLICANT_TYPE_HEADER_CANDIDATES: ["申込者区分", "お申込み区分", "申込み区分"],
  APPLICANT_TYPE_TARGET: "指導者（代理申込）",

  // 動画受付番号が空のときに入れる表示（空白回避）
  VIDEO_NOT_APPLICABLE: "対象外",

  // 転記先ヘッダー（1行目にこの順で作る/揃える）
  DST_HEADERS: [
    "受付番号",
    "動画受付番号",
    "申込者区分",
    "氏名（漢字）",
    "氏名（フリガナ）",
    "電話番号",
    "郵便番号",
    "住所",
    "メールアドレス",
  ],

  // 元シートのヘッダー候補（揺れ対策）
  SRC_HEADERS: {
    reception: ["受付番号"],
    videoReception: ["動画受付番号"],
    applicantType: ["申込者区分", "お申込み区分", "申込み区分"],
    lastNameKanji: ["性（漢字）", "姓（漢字）"],
    firstNameKanji: ["名（漢字）"],
    lastNameKana: ["セイ（フリガナ）", "性（フリガナ）"],
    firstNameKana: ["メイ（フリガナ）", "名（フリガナ）"],
    phone: ["電話番号（ハイフンなし）", "電話番号"],
    zip: ["郵便番号（ハイフンなし・7桁）", "郵便番号（ハイフンなし）", "郵便番号"],
    address: ["住所（都道府県から）", "住所"],
    email: ["メールアドレス", "メールアドレス（連絡用）"],
  },

  // 氏名の結合時の区切り（スペース不要なら "" に）
  NAME_SEPARATOR: " ",
};

function onFormSubmitToTeacherRoster(e) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30 * 1000);

  try {
    // ① 先に採番（受付番号/動画受付番号）を確実に入れる
    runReceiptNumberIssuerIfExists_(e);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const src = ss.getSheetByName(CONFIG_TEACHER_ROSTER_V2.SRC_SHEET_NAME);
    if (!src) throw new Error(`元シート「${CONFIG_TEACHER_ROSTER_V2.SRC_SHEET_NAME}」が見つかりません。`);

    const row = e?.range?.getRow();
    if (!row || row <= 1) return;

    // 共通関数（Common.js）を使用
    const srcHeaderMap = buildHeaderMap_(src);

    // 申込者区分で判定
    const applicantTypeCol = getColByCandidates_(
      srcHeaderMap,
      CONFIG_TEACHER_ROSTER_V2.SRC_HEADERS.applicantType,
      true
    );
    const applicantType = String(src.getRange(row, applicantTypeCol).getValue() || "").trim();
    if (applicantType !== CONFIG_TEACHER_ROSTER_V2.APPLICANT_TYPE_TARGET) return;

    // 値取得
    const reception = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_TEACHER_ROSTER_V2.SRC_HEADERS.reception, true
    );

    // 動画受付番号：空なら「対象外」
    let videoReception = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_TEACHER_ROSTER_V2.SRC_HEADERS.videoReception, false
    );
    if (!String(videoReception || "").trim()) {
      videoReception = CONFIG_TEACHER_ROSTER_V2.VIDEO_NOT_APPLICABLE;
    }

    const lastKanji = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_TEACHER_ROSTER_V2.SRC_HEADERS.lastNameKanji, true
    );
    const firstKanji = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_TEACHER_ROSTER_V2.SRC_HEADERS.firstNameKanji, true
    );
    const fullNameKanji = joinName_(lastKanji, firstKanji, CONFIG_TEACHER_ROSTER_V2.NAME_SEPARATOR);

    const lastKana = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_TEACHER_ROSTER_V2.SRC_HEADERS.lastNameKana, true
    );
    const firstKana = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_TEACHER_ROSTER_V2.SRC_HEADERS.firstNameKana, true
    );
    const fullNameKana = joinName_(lastKana, firstKana, CONFIG_TEACHER_ROSTER_V2.NAME_SEPARATOR);

    const phone = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_TEACHER_ROSTER_V2.SRC_HEADERS.phone, true
    );
    const zip = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_TEACHER_ROSTER_V2.SRC_HEADERS.zip, true
    );
    const address = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_TEACHER_ROSTER_V2.SRC_HEADERS.address, true
    );
    const email = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_TEACHER_ROSTER_V2.SRC_HEADERS.email, true
    );

    // 転記先準備（引数で設定を渡す）
    const dst = ensureDstSheetAndHeaders_(ss, CONFIG_TEACHER_ROSTER_V2.DST_SHEET_NAME, CONFIG_TEACHER_ROSTER_V2.DST_HEADERS);

    // 二重登録防止（受付番号で判定）
    if (reception && alreadyExistsByReception_(dst, reception)) return;

    // 追記（転記先ヘッダー順）
    const outRow = [
      reception,
      videoReception,
      applicantType,
      fullNameKanji,
      fullNameKana,
      formatPhoneNumber_(phone),  // 先頭0を補完
      formatZipCode_(zip),        // 先頭0を補完
      address,
      email,
    ];

    // 追加行を取得
    const nextRow = Math.max(dst.getLastRow() + 1, 2);
    
    // 電話番号列（6列目）をプレーンテキストに設定してから書き込み（先頭0対策）
    const phoneColIndex = 6;
    dst.getRange(nextRow, phoneColIndex).setNumberFormat("@");
    
    // 郵便番号列（7列目）もプレーンテキストに設定（先頭0対策）
    const zipColIndex = 7;
    dst.getRange(nextRow, zipColIndex).setNumberFormat("@");
    
    // 値を書き込み
    dst.getRange(nextRow, 1, 1, outRow.length).setValues([outRow]);
  } finally {
    lock.releaseLock();
  }
}

/** ===== helpers (Teacher Roster Specific) ===== */

/**
 * 電話番号の先頭0を保持するためのフォーマット処理
 * - 数値として読み込まれた場合、先頭に0を補完
 * - 10桁または11桁の電話番号を想定
 */
function formatPhoneNumber_(phone) {
  if (!phone) return "";
  
  let phoneStr = String(phone).trim();
  
  // 数字以外を除去
  phoneStr = phoneStr.replace(/[^\d]/g, "");
  
  // 既に0で始まっている場合はそのまま返す
  if (phoneStr.startsWith("0")) {
    return phoneStr;
  }
  
  // 数値として読み込まれて先頭0が消えた場合を補完
  // 日本の電話番号は通常10桁（固定）または11桁（携帯）
  // 先頭0が消えると9桁または10桁になる
  if (phoneStr.length === 9 || phoneStr.length === 10) {
    return "0" + phoneStr;
  }
  
  return phoneStr;
}

/**
 * 郵便番号の先頭0を保持するためのフォーマット処理
 * - 数値として読み込まれた場合、先頭に0を補完
 * - 7桁の郵便番号を想定
 */
function formatZipCode_(zip) {
  if (!zip) return "";
  
  let zipStr = String(zip).trim();
  
  // 数字以外を除去
  zipStr = zipStr.replace(/[^\d]/g, "");
  
  // 既に0で始まっている場合はそのまま返す
  if (zipStr.startsWith("0")) {
    return zipStr;
  }
  
  // 数値として読み込まれて先頭0が消えた場合を補完
  // 日本の郵便番号は7桁、先頭0が消えると6桁になる
  if (zipStr.length === 6) {
    return "0" + zipStr;
  }
  
  return zipStr;
}
