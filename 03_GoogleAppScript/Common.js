/**
 * 共通ユーティリティ関数
 * 
 * 各転記スクリプトから呼び出される共通処理を集約。
 * 特定の CONFIG オブジェクトに依存せず、引数によって動作を制御します。
 */

/**
 * 採番スクリプト（受付番号/動画受付番号）を先に走らせる
 * ※ onFormSubmit は Common.js で「採番＋メール」用のエントリにも使うため、採番本体は issueReceiptNumbersOnFormSubmit_ を直呼びする。
 */
function runReceiptNumberIssuerIfExists_(e) {
  try {
    if (typeof issueReceiptNumbersOnFormSubmit_ === "function") {
      issueReceiptNumbersOnFormSubmit_(e);
      SpreadsheetApp.flush();
    }
  } catch (err) {
    throw new Error("採番処理（issueReceiptNumbersOnFormSubmit_）の実行に失敗しました: " + err.message);
  }
}

/**
 * フォーム送信時（インストール型トリガーの唯一のエントリ）
 *
 * GAS のドキュメントロックは同一実行内では再入可能（再取得はno-op）のため、
 * 各転記関数が内部で取得するロックは問題なく動作する。
 *
 * 実行順:
 *   1) 受付番号・動画受付番号の採番
 *   2) 名簿｜生徒 へ転記
 *   3) 名簿｜指導者 へ転記
 *   4) 入金確認 へ転記
 *   5) 申込完了メール送信
 */
function onFormSubmit(e) {
  // 1) 採番（他の転記関数の前に必ず実行）
  issueReceiptNumbersOnFormSubmit_(e);
  SpreadsheetApp.flush();

  // 2) 名簿｜生徒
  try {
    if (typeof onFormSubmitToStudentRoster === "function") onFormSubmitToStudentRoster(e);
  } catch (err) { Logger.log("名簿｜生徒 転記エラー: " + err.message); }

  // 3) 名簿｜指導者
  try {
    if (typeof onFormSubmitToTeacherRoster === "function") onFormSubmitToTeacherRoster(e);
  } catch (err) { Logger.log("名簿｜指導者 転記エラー: " + err.message); }

  // 4) 入金確認
  try {
    if (typeof onFormSubmitToPaymentSheet === "function") onFormSubmitToPaymentSheet(e);
  } catch (err) { Logger.log("入金確認 転記エラー: " + err.message); }

  // 5) 申込完了メール（データ処理完了後に送信）
  try {
    if (typeof sendApplicationCompleteEmailOnFormSubmit_ === "function") {
      sendApplicationCompleteEmailOnFormSubmit_(e);
    }
  } catch (err) { Logger.log("自動応答メール送信エラー: " + err.message); }
}

/**
 * 出力先シートの存在確認とヘッダーの準備
 */
function ensureDstSheetAndHeaders_(ss, sheetName, headers) {
  let dst = ss.getSheetByName(sheetName);
  if (!dst) dst = ss.insertSheet(sheetName);

  const lastCol = Math.max(dst.getLastColumn(), headers.length);
  const current = dst.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v || "").trim());
  const isAllBlank = current.every(v => v === "");

  if (isAllBlank) {
    dst.getRange(1, 1, 1, headers.length).setValues([headers]);
    dst.setFrozenRows(1);
    dst.autoResizeColumns(1, headers.length);
  } else {
    // 運用中のヘッダー保護のため上書き（必要に応じて調整）
    dst.getRange(1, 1, 1, headers.length).setValues([headers]);
    dst.setFrozenRows(1);
  }
  return dst;
}

/**
 * シートのヘッダー名と列番号のマップを作成
 */
function buildHeaderMap_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return new Map();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = new Map();
  headers.forEach((h, i) => {
    const key = String(h || "").trim();
    if (key) map.set(key, i + 1); // 1-based
  });
  return map;
}

/**
 * 候補リストの中から存在する列番号を返す
 */
function getColByCandidates_(headerMap, candidates, required) {
  for (const name of candidates) {
    const col = headerMap.get(String(name).trim());
    if (col) return col;
  }
  if (required) throw new Error(`必要な列が見つかりません：${candidates.join(" / ")}`);
  return null;
}

/**
 * 候補リストの中から値を取得する
 */
function getValueByCandidates_(sheet, row, headerMap, candidates, required) {
  if (!candidates || candidates.length === 0) {
    if (required) throw new Error("必要な列候補が空です。");
    return "";
  }
  const col = getColByCandidates_(headerMap, candidates, required);
  if (!col) return "";
  return String(sheet.getRange(row, col).getValue() || "").trim();
}

/**
 * 受付番号による二重登録チェック
 */
function alreadyExistsByReception_(dstSheet, reception) {
  const lastRow = dstSheet.getLastRow();
  if (lastRow <= 1) return false;

  const finder = dstSheet
    .getRange(2, 1, lastRow - 1, 1)
    .createTextFinder(reception)
    .matchEntireCell(true);

  return !!finder.findNext();
}

/**
 * 氏名の結合
 */
function joinName_(last, first, separator) {
  return [String(last || "").trim(), String(first || "").trim()]
    .filter(Boolean)
    .join(separator);
}

/**
 * 安全な関数呼び出し
 */
function safeCall(fn, fallback) {
  try {
    const v = fn();
    return v === undefined || v === null ? fallback : v;
  } catch (e) {
    return fallback;
  }
}
