/**
 * 入金確認シートへ転記（フォーム送信時）
 *
 * シート名：入金確認
 * ヘッダー行：5行目（A列開始）
 * データ開始：6行目以降
 *
 * 列順：
 * 受付番号 / 申込者区分 / 指導者名 / 電話番号 / 氏名（漢字） / 参加部門 / 参加種別 / 会場 /
 * 入金ステータス / 入金日 / 確認者
 *
 * 仕様：
 * - 入金ステータス以降は手入力のため空欄で追記
 * - 電話番号は指導者（申込者）の電話番号（共通欄）を使用
 * - 電話番号は先頭0が落ちないよう「文字列（プレーンテキスト）」で入れる
 * - 参加部門（選択）の先頭【a】〜【e】で会場/参加種別の参照先が変わる
 *
 * 前提：
 * - 採番は Common.js の onFormSubmit で先に実行（本関数内では再実行しない）
 * - 元データは正本「Form回答_正本」（resolveCanonicalSourceRowForFollowup_）
 */

const CONFIG_PAYMENT_SHEET = {
  SRC_SHEET_NAME: "Form回答_正本",
  DST_SHEET_NAME: "入金確認",
  HEADER_ROW: 5,
  START_COL: 1, // A列

  OUT_HEADERS: [
    "受付番号",
    "申込者区分",
    "指導者名",
    "電話番号",
    "氏名（漢字）",
    "参加部門",
    "参加種別",
    "会場",
    "入金ステータス",
    "入金日",
    "確認者",
  ],

  // 電話番号の出力列（OUT_HEADERS上の位置：1始まり）
  PHONE_OUT_COL_INDEX: 4,

  // 元シートのヘッダー候補
  SRC_HEADERS: {
    reception: ["受付番号"],
    applicantType: ["申込者区分", "お申込み区分", "申込み区分"],
    applicantLastKanji: ["性（漢字）", "姓（漢字）"],
    applicantFirstKanji: ["名（漢字）"],
    applicantPhone: ["電話番号（ハイフンなし）", "電話番号"],
    division: ["参加部門（選択）", "参加部門"],

    kindByBlock: {
      a: ["a.参加種別"],
      b: ["b.参加種別"],
      c: ["c.参加種別"], // リサイタル等（正本で補完）
      d: ["d.参加種別"],
      e: ["e.参加種別"],
    },

    venueByBlock: {
      a: ["a.参加会場"],
      b: ["b.参加会場"],
      c: ["c.参加会場"],
      d: [], // 動画固定
      e: [], // 動画固定
    },
  },

  DIVISION_PREFIX: { a: "【a】", b: "【b】", c: "【c】", d: "【d】", e: "【e】" },

  DEFAULT: {
    notApplicable: "該当なし",
    videoVenue: "動画",
  },

  NAME_SEPARATOR: " ",
};

function onFormSubmitToPaymentSheet(e) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30 * 1000);

  try {
    // 採番は Common.js の onFormSubmit で先に実行済み（ここで再実行すると正本へ同一行が重複する）

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const resolved =
      typeof resolveCanonicalSourceRowForFollowup_ === "function"
        ? resolveCanonicalSourceRowForFollowup_(e)
        : null;

    let src;
    let row;
    if (resolved && resolved.sheet && resolved.row) {
      src = resolved.sheet;
      row = resolved.row;
    } else if (e?.range && String(e.range.getSheet().getName()) === CONFIG_PAYMENT_SHEET.SRC_SHEET_NAME) {
      src = ss.getSheetByName(CONFIG_PAYMENT_SHEET.SRC_SHEET_NAME);
      row = e.range.getRow();
    } else {
      throw new Error(
        `入金確認：正本「${CONFIG_PAYMENT_SHEET.SRC_SHEET_NAME}」の対象行を特定できません。マッピング・採番が先に成功しているか確認してください。`
      );
    }

    if (!src) throw new Error(`元シート「${CONFIG_PAYMENT_SHEET.SRC_SHEET_NAME}」が見つかりません。`);
    if (!row || row <= 1) return;

    const srcHeaderMap = paymentBuildHeaderMap_(src);

    // 主キー：受付番号
    const reception = paymentGetValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_PAYMENT_SHEET.SRC_HEADERS.reception, true
    );

    // 転記先準備（ヘッダーを5行目に）
    const dst = paymentEnsureDstSheetAndHeader_(ss);

    // 二重登録防止（受付番号で判定：データ行は6行目以降）
    if (reception && paymentAlreadyExistsByReception_(dst, reception)) return;

    // 申込者区分
    const applicantType = paymentGetValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_PAYMENT_SHEET.SRC_HEADERS.applicantType, true
    );

    // 指導者名（申込者の氏名）
    const tLast = paymentGetValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_PAYMENT_SHEET.SRC_HEADERS.applicantLastKanji, true
    );
    const tFirst = paymentGetValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_PAYMENT_SHEET.SRC_HEADERS.applicantFirstKanji, true
    );
    const teacherName = paymentJoinName_(tLast, tFirst);

    // 電話番号（申込者）※先頭0を維持するため正規化＋文字列扱い
    const teacherPhoneRaw = paymentGetValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_PAYMENT_SHEET.SRC_HEADERS.applicantPhone, true
    );
    const teacherPhone = paymentNormalizePhone_(teacherPhoneRaw);

    // 生徒氏名（参加部門で埋まってるブロックから取得）
    const studentName = paymentGetStudentNameKanji_(src, row, srcHeaderMap);

    // 参加部門
    const division = paymentGetValueByCandidates_(
      src, row, srcHeaderMap, CONFIG_PAYMENT_SHEET.SRC_HEADERS.division, true
    );
    const blockKey = paymentDetectBlockKey_(division);

    // 参加種別（無い/空 → 該当なし）
    let kind = "";
    const kindCandidates = CONFIG_PAYMENT_SHEET.SRC_HEADERS.kindByBlock[blockKey] || [];
    if (kindCandidates.length > 0) {
      kind = paymentGetValueByCandidates_(src, row, srcHeaderMap, kindCandidates, false);
    }
    if (!kind) kind = CONFIG_PAYMENT_SHEET.DEFAULT.notApplicable;

    // 会場（d/eは動画固定）
    let venue = "";
    if (blockKey === "d" || blockKey === "e") {
      venue = CONFIG_PAYMENT_SHEET.DEFAULT.videoVenue;
    } else {
      const venueCandidates = CONFIG_PAYMENT_SHEET.SRC_HEADERS.venueByBlock[blockKey] || [];
      venue = paymentGetValueByCandidates_(src, row, srcHeaderMap, venueCandidates, true);
    }

    // 手入力列は空欄で追記
    const outRow = [
      reception,
      applicantType,
      teacherName,
      teacherPhone,   // ← テキスト扱いで出す
      studentName,
      division,
      kind,
      venue,
      "", // 入金ステータス
      "", // 入金日
      "", // 確認者
    ];

    // 追加行を明示して書き込み（appendRowだと書式制御しづらいので）
    const nextRow = Math.max(dst.getLastRow() + 1, CONFIG_PAYMENT_SHEET.HEADER_ROW + 1);

    const phoneCol = CONFIG_PAYMENT_SHEET.START_COL + (CONFIG_PAYMENT_SHEET.PHONE_OUT_COL_INDEX - 1);
    if (typeof trySetRangePlainTextFormatBestEffort_ === "function") {
      trySetRangePlainTextFormatBestEffort_(dst.getRange(nextRow, phoneCol));
    }

    dst.getRange(nextRow, CONFIG_PAYMENT_SHEET.START_COL, 1, outRow.length).setValues([outRow]);
  } finally {
    lock.releaseLock();
  }
}

/** ===== helpers（衝突回避のため prefix: payment...） ===== */

function paymentEnsureDstSheetAndHeader_(ss) {
  let dst = ss.getSheetByName(CONFIG_PAYMENT_SHEET.DST_SHEET_NAME);
  if (!dst) dst = ss.insertSheet(CONFIG_PAYMENT_SHEET.DST_SHEET_NAME);

  const headerRow = CONFIG_PAYMENT_SHEET.HEADER_ROW;
  const startCol = CONFIG_PAYMENT_SHEET.START_COL;
  const headers = CONFIG_PAYMENT_SHEET.OUT_HEADERS;

  dst.getRange(headerRow, startCol, 1, headers.length).setValues([headers]);
  dst.setFrozenRows(headerRow);

  const phoneCol = startCol + (CONFIG_PAYMENT_SHEET.PHONE_OUT_COL_INDEX - 1);
  if (typeof trySetRangePlainTextFormatBestEffort_ === "function") {
    trySetRangePlainTextFormatBestEffort_(dst.getRange(1, phoneCol, dst.getMaxRows(), 1));
  }

  return dst;
}

function paymentBuildHeaderMap_(sheet) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = new Map();
  headers.forEach((h, i) => {
    const key = String(h || "").trim();
    if (key) map.set(key, i + 1);
  });
  return map;
}

function paymentGetColByCandidates_(headerMap, candidates, required) {
  for (const name of candidates) {
    const col = headerMap.get(String(name).trim());
    if (col) return col;
  }
  if (required) throw new Error(`必要な列が見つかりません：${candidates.join(" / ")}`);
  return null;
}

function paymentGetValueByCandidates_(sheet, row, headerMap, candidates, required) {
  const col = paymentGetColByCandidates_(headerMap, candidates, required);
  if (!col) return "";
  return String(sheet.getRange(row, col).getValue() ?? "").trim();
}

function paymentJoinName_(last, first) {
  return [String(last || "").trim(), String(first || "").trim()]
    .filter(Boolean)
    .join(CONFIG_PAYMENT_SHEET.NAME_SEPARATOR);
}

function paymentDetectBlockKey_(divisionValue) {
  const v = String(divisionValue || "").trim();
  if (v.startsWith(CONFIG_PAYMENT_SHEET.DIVISION_PREFIX.a)) return "a";
  if (v.startsWith(CONFIG_PAYMENT_SHEET.DIVISION_PREFIX.b)) return "b";
  if (v.startsWith(CONFIG_PAYMENT_SHEET.DIVISION_PREFIX.c)) return "c";
  if (v.startsWith(CONFIG_PAYMENT_SHEET.DIVISION_PREFIX.d)) return "d";
  if (v.startsWith(CONFIG_PAYMENT_SHEET.DIVISION_PREFIX.e)) return "e";
  throw new Error(`参加部門（選択）の先頭判定に失敗しました: ${divisionValue}`);
}

function paymentGetStudentNameKanji_(src, row, headerMap) {
  const pairs = [
    ["a.性（漢字）", "a.名（漢字）"],
    ["b.性（漢字）", "b.名（漢字）"],
    ["c.性（漢字）", "c.名（漢字）"],
    ["d.性（漢字）", "d.名（漢字）"],
    ["e.性（漢字）", "e.名（漢字）"],
  ];

  for (const [ln, fn] of pairs) {
    const lnCol = headerMap.get(ln);
    const fnCol = headerMap.get(fn);
    if (!lnCol || !fnCol) continue;

    const last = String(src.getRange(row, lnCol).getValue() ?? "").trim();
    const first = String(src.getRange(row, fnCol).getValue() ?? "").trim();
    if (last || first) return paymentJoinName_(last, first);
  }
  return "";
}

/**
 * 電話番号の先頭0維持用
 * - 数値になってしまった場合でも、できる範囲で復元（例：9012345678 → 09012345678）
 * - 記号や空白は除去
 */
function paymentNormalizePhone_(value) {
  let s = String(value ?? "").trim();
  if (!s) return "";

  // まず数字以外を除去
  s = s.replace(/[^\d]/g, "");

  // 先頭0が落ちているっぽいケースを補正（よくある：11桁が10桁になる）
  if (s && !s.startsWith("0") && (s.length === 9 || s.length === 10)) {
    s = "0" + s;
  }
  return s;
}

function paymentAlreadyExistsByReception_(dstSheet, reception) {
  const headerRow = CONFIG_PAYMENT_SHEET.HEADER_ROW;
  const startDataRow = headerRow + 1;

  const lastRow = dstSheet.getLastRow();
  if (lastRow < startDataRow) return false;

  const finder = dstSheet
    .getRange(startDataRow, 1, lastRow - startDataRow + 1, 1)
    .createTextFinder(reception)
    .matchEntireCell(true);

  return !!finder.findNext();
}