/**
 * フォーム送信時：
 * 1) 正本「Form回答_正本」の末尾に「受付番号」「動画受付番号」列を（なければ）追加
 *    ※一次回答→正本の転記は Form回答_マッピング.js の syncFormSubmitRowToCanonicalSheet_ が先行
 * 2) 受付番号：全回答で連番（例：MUSE-2026-000001）
 * 3) 動画受付番号（新仕様）：
 *    - 構造: {年度下2桁}D{期コード}{曲種}{_00}{ランダム3桁}
 *    - 期コード: 全国→Z, 第X期→X
 *    - 曲種: 【d】(課題曲)→K, 【e】(自由曲)→J
 *    - 例: 26DZK_00482, 26D7J_00031
 *    - ランダム3桁は既存値と重複しない
 *    - 動画でない → 「対象外」
 *
 * 採番本体は issueReceiptNumbersOnFormSubmit_(e)。
 * トリガーは Common.js の onFormSubmit に紐づける。
 */

const CONFIG_SUBMIT = {
  /** 採番対象は正本（Form回答_マッピング.FORM_CANONICAL_SHEET_NAME と一致させる） */
  SHEET_NAME: "Form回答_正本",

  HEADER_RECEPTION: "受付番号",
  HEADER_VIDEO: "動画受付番号",

  DIVISION_HEADER_CANDIDATES: ["参加部門（選択）", "参加部門"],

  VIDEO_PREFIX_D: "【d】",
  VIDEO_PREFIX_E: "【e】",

  VIDEO_NOT_APPLICABLE: "対象外",

  RECEPTION_PREFIX: "MUSE",
  PAD: 6,

  PROP_KEY_ALL: "SEQ_RECEPTION",

  VIDEO_TERM_HEADERS_D: ["d.動画審査時期"],
  VIDEO_TERM_HEADERS_E: ["e.動画審査時期"],
};

/**
 * 同一トリガー実行内で、同一回答行に対する「一次→正本」同期を複数回走らせない
 * （過去は名簿・入金が採番を再呼び出しして appendRow が4重になっていた）
 */
var receiptSyncCacheForSubmit_ = null;

function issueReceiptNumbersOnFormSubmit_(e) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30 * 1000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet;
    let row;

    if (typeof syncFormSubmitRowToCanonicalSheet_ === "function") {
      const range = e && e.range;
      if (!range) return;
      const cacheKey =
        typeof getFormSubmitSourceRowCacheKey_ === "function"
          ? getFormSubmitSourceRowCacheKey_(e)
          : String(range.getSheet().getSheetId()) + ":" + String(range.getRow());
      if (!cacheKey) return;
      if (receiptSyncCacheForSubmit_ && receiptSyncCacheForSubmit_.key === cacheKey) {
        sheet = receiptSyncCacheForSubmit_.sheet;
        row = receiptSyncCacheForSubmit_.row;
      } else {
        const resolved = syncFormSubmitRowToCanonicalSheet_(e);
        if (!resolved || !resolved.sheet) return;
        sheet = resolved.sheet;
        row = resolved.row;
        receiptSyncCacheForSubmit_ = { key: cacheKey, sheet, row };
      }
    } else {
      sheet = ss.getSheetByName(CONFIG_SUBMIT.SHEET_NAME);
      if (!sheet) throw new Error(`シート「${CONFIG_SUBMIT.SHEET_NAME}」が見つかりません。`);
      row = e?.range?.getRow();
    }

    if (!row || row <= 1) return;

    const colMap = ensureHeaders_(sheet);

    const receptionCell = sheet.getRange(row, colMap.receptionCol);
    const videoCell = sheet.getRange(row, colMap.videoCol);

    const hasReception = String(receptionCell.getValue() || "").trim() !== "";
    const hasVideo = String(videoCell.getValue() || "").trim() !== "";

    const divisionValue = colMap.divisionCol
      ? String(sheet.getRange(row, colMap.divisionCol).getValue() || "").trim()
      : "";

    const videoKind = detectVideoKind_(divisionValue);
    const year = String(new Date().getFullYear());

    if (!hasReception) {
      const seq = nextSeq_(CONFIG_SUBMIT.PROP_KEY_ALL);
      receptionCell.setValue(formatReceptionId_(CONFIG_SUBMIT.RECEPTION_PREFIX, year, seq));
    }

    if (!hasVideo) {
      if (videoKind) {
        const yearLast2 = getYearLast2ForVideoId_(ss);
        const allHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        const termCandidates = videoKind === "D"
          ? CONFIG_SUBMIT.VIDEO_TERM_HEADERS_D
          : CONFIG_SUBMIT.VIDEO_TERM_HEADERS_E;
        const termCol = findHeaderColByCandidates_(allHeaders, termCandidates);
        const termValue = termCol
          ? String(sheet.getRange(row, termCol).getValue() || "").trim()
          : "";
        const videoId = generateVideoId_(sheet, colMap.videoCol, yearLast2, videoKind, termValue);
        videoCell.setValue(videoId);
      } else {
        videoCell.setValue(CONFIG_SUBMIT.VIDEO_NOT_APPLICABLE);
      }
    }
  } finally {
    lock.releaseLock();
  }
}

// === 動画受付番号 生成 ===

/**
 * 新仕様の動画受付番号を生成する。
 * 形式: {年度下2桁}D{期コード}{曲種}_00{ランダム3桁}
 *
 * @param {Sheet} sheet 回答シート
 * @param {number} videoCol 動画受付番号の列番号
 * @param {string} yearLast2 年度下2桁（例: "26"）
 * @param {string} videoKind "D"(課題曲) または "E"(自由曲)
 * @param {string} videoTermValue 動画審査時期の値（例: "動画審査（全国）", "動画審査（第7期）"）
 * @returns {string} 動画受付番号
 */
function generateVideoId_(sheet, videoCol, yearLast2, videoKind, videoTermValue) {
  const typeChar = videoKind === "D" ? "K" : "J";
  const periodChar = parseVideoPeriod_(videoTermValue);
  const prefix = yearLast2 + "D" + periodChar + typeChar + "_00";

  const existing = collectExistingVideoSuffixes_(sheet, videoCol, prefix);

  const available = [];
  for (let i = 0; i < 1000; i++) {
    const suffix = String(i).padStart(3, "0");
    if (!existing.has(suffix)) {
      available.push(suffix);
    }
  }

  if (available.length === 0) {
    throw new Error("動画受付番号の空き番号がありません（接頭辞: " + prefix + "）。1000件を超えました。");
  }

  const randomIndex = Math.floor(Math.random() * available.length);
  return prefix + available[randomIndex];
}

/**
 * 動画審査時期の値から期コードを抽出する。
 * 「全国」→ "Z", 「第7期」→ "7"
 */
function parseVideoPeriod_(videoTermValue) {
  const v = String(videoTermValue || "").trim();
  if (!v) return "Z";
  if (v.indexOf("全国") >= 0) return "Z";

  const m = v.match(/第(\d+)期/);
  if (m) return m[1];

  const digitMatch = v.match(/(\d+)/);
  if (digitMatch) return digitMatch[1];

  return "Z";
}

/**
 * シート上の既存動画受付番号から、指定 prefix にマッチする末尾3桁を Set で返す。
 */
function collectExistingVideoSuffixes_(sheet, videoCol, prefix) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return new Set();

  const values = sheet.getRange(2, videoCol, lastRow - 1, 1).getValues();
  const set = new Set();
  for (let i = 0; i < values.length; i++) {
    const v = String(values[i][0] || "").trim();
    if (v.startsWith(prefix) && v.length === prefix.length + 3) {
      set.add(v.substring(prefix.length));
    }
  }
  return set;
}

/**
 * 設定シートの「年度」から下2桁を取得する。無ければ今年の下2桁。
 */
function getYearLast2ForVideoId_(ss) {
  const settingSheet = ss.getSheetByName('設定');
  if (!settingSheet) return String(new Date().getFullYear()).slice(-2);
  const year = getSettingValue_(settingSheet, '年度');
  if (!year) return String(new Date().getFullYear()).slice(-2);
  return String(year).trim().slice(-2);
}

// === ヘッダー管理 ===

function ensureHeaders_(sheet) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

  let receptionCol = findHeaderCol_(headers, CONFIG_SUBMIT.HEADER_RECEPTION);
  let videoCol = findHeaderCol_(headers, CONFIG_SUBMIT.HEADER_VIDEO);

  if (!receptionCol) {
    sheet.insertColumnAfter(sheet.getLastColumn());
    const newCol = sheet.getLastColumn();
    sheet.getRange(1, newCol).setValue(CONFIG_SUBMIT.HEADER_RECEPTION);
    receptionCol = newCol;
  }

  if (!videoCol) {
    sheet.insertColumnAfter(sheet.getLastColumn());
    const newCol = sheet.getLastColumn();
    sheet.getRange(1, newCol).setValue(CONFIG_SUBMIT.HEADER_VIDEO);
    videoCol = newCol;
  }

  const headers2 = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const divisionCol = findHeaderColByCandidates_(headers2, CONFIG_SUBMIT.DIVISION_HEADER_CANDIDATES);

  return { receptionCol, videoCol, divisionCol };
}

function findHeaderCol_(headers, target) {
  const idx = headers.findIndex(h => String(h).trim() === target);
  return idx >= 0 ? idx + 1 : null;
}

function findHeaderColByCandidates_(headers, candidates) {
  for (const c of candidates) {
    const col = findHeaderCol_(headers, c);
    if (col) return col;
  }
  return null;
}

function detectVideoKind_(divisionValue) {
  if (!divisionValue) return null;
  if (divisionValue.startsWith(CONFIG_SUBMIT.VIDEO_PREFIX_D)) return "D";
  if (divisionValue.startsWith(CONFIG_SUBMIT.VIDEO_PREFIX_E)) return "E";
  return null;
}

function nextSeq_(propKey) {
  const props = PropertiesService.getDocumentProperties();
  const cur = Number(props.getProperty(propKey) || "0");
  const next = cur + 1;
  props.setProperty(propKey, String(next));
  return next;
}

function formatReceptionId_(prefix, year, seq) {
  return `${prefix}-${year}-${String(seq).padStart(CONFIG_SUBMIT.PAD, "0")}`;
}

// === バッチ処理 ===

/**
 * 過去行で受付番号/動画受付番号が空の行を埋める。
 */
function backfillIds() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG_SUBMIT.SHEET_NAME);
  if (!sheet) throw new Error(`シート「${CONFIG_SUBMIT.SHEET_NAME}」が見つかりません。`);

  const lock = LockService.getDocumentLock();
  lock.waitLock(30 * 1000);

  try {
    const colMap = ensureHeaders_(sheet);
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return;

    const year = String(new Date().getFullYear());
    const yearLast2 = getYearLast2ForVideoId_(ss);
    const allHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const termColD = findHeaderColByCandidates_(allHeaders, CONFIG_SUBMIT.VIDEO_TERM_HEADERS_D);
    const termColE = findHeaderColByCandidates_(allHeaders, CONFIG_SUBMIT.VIDEO_TERM_HEADERS_E);

    for (let r = 2; r <= lastRow; r++) {
      const receptionCell = sheet.getRange(r, colMap.receptionCol);
      if (!String(receptionCell.getValue() || "").trim()) {
        const seq = nextSeq_(CONFIG_SUBMIT.PROP_KEY_ALL);
        receptionCell.setValue(formatReceptionId_(CONFIG_SUBMIT.RECEPTION_PREFIX, year, seq));
      }

      const videoCell = sheet.getRange(r, colMap.videoCol);
      if (String(videoCell.getValue() || "").trim()) continue;

      const divisionValue = colMap.divisionCol
        ? String(sheet.getRange(r, colMap.divisionCol).getValue() || "").trim()
        : "";
      const videoKind = detectVideoKind_(divisionValue);

      if (videoKind) {
        const termCol = videoKind === "D" ? termColD : termColE;
        const termValue = termCol
          ? String(sheet.getRange(r, termCol).getValue() || "").trim()
          : "";
        const videoId = generateVideoId_(sheet, colMap.videoCol, yearLast2, videoKind, termValue);
        videoCell.setValue(videoId);
      } else {
        videoCell.setValue(CONFIG_SUBMIT.VIDEO_NOT_APPLICABLE);
      }
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * 受付番号の採番カウンターをリセット（次回から 1 から採番）。
 * 動画受付番号はランダム方式のためリセット不要。
 */
function resetSequences() {
  const props = PropertiesService.getDocumentProperties();
  props.deleteProperty(CONFIG_SUBMIT.PROP_KEY_ALL);
  // 旧仕様の連番キーも念のため削除
  props.deleteProperty("SEQ_VIDEO_D");
  props.deleteProperty("SEQ_VIDEO_E");

  SpreadsheetApp.getUi().alert(
    "受付番号の採番カウンターをリセットしました（次回から1から採番します）。\n" +
    "動画受付番号はランダム方式のためリセット不要です。"
  );
}

/**
 * シート上の既存「受付番号」「動画受付番号」を全行クリア
 */
function clearIssuedIdsOnSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG_SUBMIT.SHEET_NAME);
  if (!sheet) throw new Error(`シート「${CONFIG_SUBMIT.SHEET_NAME}」が見つかりません。`);

  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

  const receptionCol = headers.findIndex(h => String(h).trim() === CONFIG_SUBMIT.HEADER_RECEPTION) + 1;
  const videoCol = headers.findIndex(h => String(h).trim() === CONFIG_SUBMIT.HEADER_VIDEO) + 1;

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    SpreadsheetApp.getUi().alert("データ行がありません。");
    return;
  }

  if (receptionCol > 0) sheet.getRange(2, receptionCol, lastRow - 1, 1).clearContent();
  if (videoCol > 0) sheet.getRange(2, videoCol, lastRow - 1, 1).clearContent();

  SpreadsheetApp.getUi().alert("シート上の受付番号/動画受付番号をクリアしました。");
}
