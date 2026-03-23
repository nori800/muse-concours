/**
 * 名簿｜生徒へ転記（フォーム送信時）
 *
 * 元データ：正本「Form回答_正本」（一次→マッピング・採番後の行を resolveCanonicalSourceRowForFollowup_ で参照）
 */

const CONFIG_STUDENT_ROSTER = {
  SRC_SHEET_NAME: "Form回答_正本",
  DST_SHEET_NAME: "名簿｜生徒",

  // 名簿ヘッダー（固定）
  DST_HEADERS: [
    "受付番号",
    "動画受付番号",
    "氏名（漢字）",
    "氏名（フリガナ）",
    "電話番号",
    "メールアドレス",
    "指導者名",
    "会場",
    "審査・部門",
    "参加種別",
    "学年",
    "コース",
    "曲目",
    "作曲者",
    "演奏時間",
    "生年月日",
    "郵便番号",
    "住所",
  ],

  // 判定キー
  DIVISION_HEADER_CANDIDATES: ["参加部門（選択）", "参加部門"],
  DIVISION_PREFIX: {
    a: "【a】",
    b: "【b】",
    c: "【c】",
    d: "【d】",
    e: "【e】",
  },

  // 固定値・空欄補完
  DEFAULT: {
    notApplicable: "該当なし",
    videoVenue: "動画",
    assignmentSong: "課題曲",
    studentEmail: "", // 生徒メールは現状なし
  },

  // 氏名結合の区切り（半角スペース）
  NAME_SEPARATOR: " ",

  // 元シートのヘッダー候補（揺れ対策）
  SRC_HEADERS: {
    reception: ["受付番号"],
    videoReception: ["動画受付番号"],

    // 申込者（＝指導者名に使う）
    applicantLastKanji: ["性（漢字）", "姓（漢字）"],
    applicantFirstKanji: ["名（漢字）"],

    // 参加部門
    division: ["参加部門（選択）", "参加部門"],

    // a〜eブロック（生徒本人）
    a: {
      kind: ["a.参加種別"],
      venue: ["a.参加会場"],
      grade: ["a.学年"],
      course: ["a.コース"],
      lastKanji: ["a.性（漢字）"],
      firstKanji: ["a.名（漢字）"],
      lastKana: ["a.セイ（フリガナ）"],
      firstKana: ["a.メイ（フリガナ）"],
      dob: ["a.生年月日（8桁）", "a.生年月日（YYYYMMDD）"],
      zip: ["a.郵便番号（ハイフンなし・7桁）"],
      address: ["a.住所（都道府県から）"],
      phone: ["a.電話番号（ハイフンなし）"],
      song: [],
      composer: [],
      duration: [],
    },
    b: {
      kind: ["b.参加種別"],
      venue: ["b.参加会場"],
      grade: ["b.学年"],
      course: ["b.コース"],
      lastKanji: ["b.性（漢字）"],
      firstKanji: ["b.名（漢字）"],
      lastKana: ["b.セイ（フリガナ）"],
      firstKana: ["b.メイ（フリガナ）"],
      dob: ["b.生年月日（8桁）", "b.生年月日（YYYYMMDD）"],
      zip: ["b.郵便番号（ハイフンなし・7桁）"],
      address: ["b.住所（都道府県から）"],
      phone: ["b.電話番号（ハイフンなし）"],
      song: ["b.曲名", "b.曲目"],
      composer: ["b.作曲者"],
      duration: ["b.演奏時間（分:秒）"],
    },
    c: {
      kind: ["c.参加種別"], // リサイタル等は正本で c.参加種別 を補完（例: ピアノ部門）
      venue: ["c.参加会場"],
      grade: ["c.学年"],
      course: ["c.コース"],
      lastKanji: ["c.性（漢字）"],
      firstKanji: ["c.名（漢字）"],
      lastKana: ["c.セイ（フリガナ）"],
      firstKana: ["c.メイ（フリガナ）"],
      dob: ["c.生年月日（YYYYMMDD）", "c.生年月日（8桁）"],
      zip: ["c.郵便番号（ハイフンなし・7桁）"],
      address: ["c.住所（都道府県から）"],
      phone: ["c.電話番号（ハイフンなし）"],
      song: ["c.曲目", "c.曲名"],
      composer: ["c.作曲者"],
      duration: ["c.演奏時間（分:秒）"],
    },
    d: {
      kind: ["d.参加種別"],
      venue: [], // 動画審査時期から取得するため空配列を維持
      videoTerm: ["d.動画審査時期"], // 動画審査時期（会場に反映）
      grade: ["d.学年"],
      course: ["d.コース"],
      lastKanji: ["d.性（漢字）"],
      firstKanji: ["d.名（漢字）"],
      lastKana: ["d.セイ（フリガナ）"],
      firstKana: ["d.メイ（フリガナ）"],
      dob: ["d.生年月日（YYYYMMDD）", "d.生年月日（8桁）"],
      zip: ["d.郵便番号（ハイフンなし・7桁）"],
      address: ["d.住所（都道府県から）"],
      phone: ["d.電話番号（ハイフンなし）"],
      song: [],
      composer: [],
      duration: [],
    },
    e: {
      kind: ["e.参加種別"],
      venue: [], // 動画審査時期から取得するため空配列を維持
      videoTerm: ["e.動画審査時期"], // 動画審査時期（会場に反映）
      grade: ["e.学年"],
      course: ["e.コース"],
      lastKanji: ["e.性（漢字）"],
      firstKanji: ["e.名（漢字）"],
      lastKana: ["e.セイ（フリガナ）"],
      firstKana: ["e.メイ（フリガナ）"],
      dob: ["e.生年月日（YYYYMMDD）", "e.生年月日（8桁）"],
      zip: ["e.郵便番号（ハイフンなし・7桁）"],
      address: ["e.住所（都道府県から）"],
      phone: ["e.電話番号（ハイフンなし）"],
      song: ["e.曲目", "e.曲名"],
      composer: ["e.作曲者"],
      duration: ["e.演奏時間（分:秒）"],
    },
  },
};

function onFormSubmitToStudentRoster(e) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30 * 1000);

  try {
    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("名簿|生徒", "開始", {
        evSheet: e && e.range ? e.range.getSheet().getName() : null,
        evRow: e && e.range ? e.range.getRow() : null,
      });
    }

    // 採番は Common.js の onFormSubmit で先に実行済み（ここで再実行すると正本へ同一行が重複する）

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const resolved =
      typeof resolveCanonicalSourceRowForFollowup_ === "function"
        ? resolveCanonicalSourceRowForFollowup_(e)
        : null;

    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("名簿|生徒", "resolveCanonicalSourceRowForFollowup_", {
        hit: !!(resolved && resolved.sheet && resolved.row),
        canonRow: resolved ? resolved.row : null,
        canonSheet: resolved && resolved.sheet ? resolved.sheet.getName() : null,
      });
    }

    let src;
    let row;
    if (resolved && resolved.sheet && resolved.row) {
      src = resolved.sheet;
      row = resolved.row;
    } else if (e?.range && String(e.range.getSheet().getName()) === CONFIG_STUDENT_ROSTER.SRC_SHEET_NAME) {
      src = ss.getSheetByName(CONFIG_STUDENT_ROSTER.SRC_SHEET_NAME);
      row = e.range.getRow();
    } else {
      throw new Error(
        `名簿｜生徒：正本「${CONFIG_STUDENT_ROSTER.SRC_SHEET_NAME}」の対象行を特定できません。マッピング・採番が先に成功しているか確認してください。`
      );
    }

    if (!src) throw new Error(`元シート「${CONFIG_STUDENT_ROSTER.SRC_SHEET_NAME}」が見つかりません。`);
    if (!row || row <= 1) return;

    // 採番後にヘッダーマップ作成
    const srcHeaderMap = buildHeaderMap_(src);

    // 参加部門でブロック判定
    const division = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_STUDENT_ROSTER.SRC_HEADERS.division, true
    );
    const blockKey = detectBlockKey_(division);
    if (!blockKey) {
      throw new Error(`参加部門（選択）の判定に失敗しました: ${division}`);
    }

    const b = CONFIG_STUDENT_ROSTER.SRC_HEADERS[blockKey];

    // 二重登録防止（受付番号で判定）
    const reception = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_STUDENT_ROSTER.SRC_HEADERS.reception, true
    );

    // 引数を渡す形式に変更
    const dst = ensureDstSheetAndHeaders_(ss, CONFIG_STUDENT_ROSTER.DST_SHEET_NAME, CONFIG_STUDENT_ROSTER.DST_HEADERS);
    if (reception && alreadyExistsByReception_(dst, reception)) {
      if (typeof formSubmitTraceLog_ === "function") {
        formSubmitTraceLog_("名簿|生徒", "スキップ（受付番号既存）", { reception: reception });
      }
      return;
    }

    // 共通
    const videoReception = getValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_STUDENT_ROSTER.SRC_HEADERS.videoReception, false
    );

    // 氏名（生徒）
    const studentLastKanji = getValueByCandidates_(src, row, srcHeaderMap, b.lastKanji, true);
    const studentFirstKanji = getValueByCandidates_(src, row, srcHeaderMap, b.firstKanji, true);
    const studentNameKanji = joinName_(studentLastKanji, studentFirstKanji, CONFIG_STUDENT_ROSTER.NAME_SEPARATOR);

    const studentLastKana = getValueByCandidates_(src, row, srcHeaderMap, b.lastKana, true);
    const studentFirstKana = getValueByCandidates_(src, row, srcHeaderMap, b.firstKana, true);
    const studentNameKana = joinName_(studentLastKana, studentFirstKana, CONFIG_STUDENT_ROSTER.NAME_SEPARATOR);

    // 連絡先（生徒）
    // 電話番号は先頭0を保持するため、文字列として処理
    let studentPhone = getValueByCandidates_(src, row, srcHeaderMap, b.phone, true);
    studentPhone = formatPhoneNumber_(studentPhone);
    const studentEmail = CONFIG_STUDENT_ROSTER.DEFAULT.studentEmail; // 空欄固定

    // 指導者名（申込者の氏名）
    const teacherLast = getValueByCandidates_(src, row, srcHeaderMap, CONFIG_STUDENT_ROSTER.SRC_HEADERS.applicantLastKanji, true);
    const teacherFirst = getValueByCandidates_(src, row, srcHeaderMap, CONFIG_STUDENT_ROSTER.SRC_HEADERS.applicantFirstKanji, true);
    const teacherName = joinName_(teacherLast, teacherFirst, CONFIG_STUDENT_ROSTER.NAME_SEPARATOR);

    // 会場
    let venue = "";
    if (blockKey === "d" || blockKey === "e") {
      // 動画審査の場合：フォームの「動画審査時期」から取得
      // 取得できない場合はフォールバックとして「動画」を設定
      venue = getValueByCandidates_(src, row, srcHeaderMap, b.videoTerm, false);
      if (!venue) {
        venue = CONFIG_STUDENT_ROSTER.DEFAULT.videoVenue;
      }
    } else {
      venue = getValueByCandidates_(src, row, srcHeaderMap, b.venue, true);
    }

    // 審査・部門（参加部門（選択）そのまま）
    const divisionOut = division;

    // 参加種別（無い/空 → 該当なし）
    let kind = "";
    if (b.kind && b.kind.length > 0) {
      kind = getValueByCandidates_(src, row, srcHeaderMap, b.kind, false);
    }
    if (!kind) kind = CONFIG_STUDENT_ROSTER.DEFAULT.notApplicable;

    // 学年・コース
    const grade = getValueByCandidates_(src, row, srcHeaderMap, b.grade, true);
    const course = getValueByCandidates_(src, row, srcHeaderMap, b.course, true);

    // 曲目・作曲者・演奏時間
    let song = "";
    let composer = "";
    let duration = "";

    if (blockKey === "a" || blockKey === "d") {
      song = CONFIG_STUDENT_ROSTER.DEFAULT.assignmentSong;
      composer = CONFIG_STUDENT_ROSTER.DEFAULT.notApplicable;
      duration = CONFIG_STUDENT_ROSTER.DEFAULT.notApplicable;
    } else {
      song = getValueByCandidates_(src, row, srcHeaderMap, b.song, false);
      composer = getValueByCandidates_(src, row, srcHeaderMap, b.composer, false);
      duration = getDurationValueByCandidates_(src, row, srcHeaderMap, b.duration, false);

      if (!song) song = CONFIG_STUDENT_ROSTER.DEFAULT.notApplicable;
      if (!composer) composer = CONFIG_STUDENT_ROSTER.DEFAULT.notApplicable;
      if (!duration) duration = CONFIG_STUDENT_ROSTER.DEFAULT.notApplicable;
    }

    // 生年月日・郵便番号・住所（生徒）
    const dob = getValueByCandidates_(src, row, srcHeaderMap, b.dob, true);
    const zip = getValueByCandidates_(src, row, srcHeaderMap, b.zip, true);
    const address = getValueByCandidates_(src, row, srcHeaderMap, b.address, true);

    const durationForSheet =
      typeof durationLikeValueForSheetWrite_ === "function"
        ? durationLikeValueForSheetWrite_(duration)
        : duration;

    // 出力（名簿ヘッダー順）
    const outRow = [
      reception,
      videoReception,
      studentNameKanji,
      studentNameKana,
      studentPhone,
      studentEmail,
      teacherName,
      venue,
      divisionOut,
      kind,
      grade,
      course,
      song,
      composer,
      durationForSheet,
      dob,
      formatZipCode_(zip),  // 先頭0を補完
      address,
    ];

    const nextRow = Math.max(dst.getLastRow() + 1, 2);

    const phoneColIndex = 5;
    const zipColIndex = 17;
    const durationColIndex =
      CONFIG_STUDENT_ROSTER.DST_HEADERS.indexOf("演奏時間") + 1;
    if (typeof trySetRangePlainTextFormatBestEffort_ === "function") {
      trySetRangePlainTextFormatBestEffort_(dst.getRange(nextRow, phoneColIndex));
      trySetRangePlainTextFormatBestEffort_(dst.getRange(nextRow, zipColIndex));
    }

    try {
      dst.getRange(nextRow, 1, 1, outRow.length).setValues([outRow]);
      SpreadsheetApp.flush();
    } catch (writeErr) {
      if (typeof formSubmitTraceLog_ === "function") {
        formSubmitTraceLog_("名簿|生徒", "setValues 失敗（型付き列の可能性）: " + writeErr.message, writeErr.stack || null);
      }
      throw writeErr;
    }
    if (
      durationColIndex >= 1 &&
      typeof trySetRangeDurationMinuteSecondFormatBestEffort_ === "function"
    ) {
      trySetRangeDurationMinuteSecondFormatBestEffort_(
        dst.getRange(nextRow, durationColIndex)
      );
    }
    if (typeof formSubmitTraceLog_ === "function") {
      formSubmitTraceLog_("名簿|生徒", "追記完了（flush済み）", { nextRow: nextRow, reception: reception, blockKey: blockKey });
    }
  } finally {
    lock.releaseLock();
  }
}

/** ===== helpers (Student Specific) ===== */

function detectBlockKey_(divisionValue) {
  const v = String(divisionValue || "").trim();
  if (v.startsWith(CONFIG_STUDENT_ROSTER.DIVISION_PREFIX.a)) return "a";
  if (v.startsWith(CONFIG_STUDENT_ROSTER.DIVISION_PREFIX.b)) return "b";
  if (v.startsWith(CONFIG_STUDENT_ROSTER.DIVISION_PREFIX.c)) return "c";
  if (v.startsWith(CONFIG_STUDENT_ROSTER.DIVISION_PREFIX.d)) return "d";
  if (v.startsWith(CONFIG_STUDENT_ROSTER.DIVISION_PREFIX.e)) return "e";
  return null;
}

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
