/**
 * フォーム送信時：
 * 1) 「フォームの回答 1」の末尾に「受付番号」「動画受付番号」列を（なければ）追加
 * 2) 受付番号：全回答で連番（例：MUSE-2026-000001）
 * 3) 動画受付番号：
 *    - 参加部門（選択）の先頭が【d】→ DK00-000001（別連番）
 *    - 参加部門（選択）の先頭が【e】→ DJ00-000001（別連番）
 *    - それ以外（動画でない）→ 対象外（空白にしない）
 *
 * 採番本体は issueReceiptNumbersOnFormSubmit_(e)。
 * フォーム送信時のトリガーは Common.js の onFormSubmit（採番＋申込完了メール）に紐づけてください。
 */

const CONFIG_SUBMIT = {
  SHEET_NAME: "フォームの回答 1",

  HEADER_RECEPTION: "受付番号",
  HEADER_VIDEO: "動画受付番号",

  // 参加部門列の見出し候補（フォームの質問タイトルに合わせて調整）
  DIVISION_HEADER_CANDIDATES: ["参加部門（選択）", "参加部門"],

  // 動画判定（選択肢の先頭）
  VIDEO_PREFIX_D: "【d】",
  VIDEO_PREFIX_E: "【e】",

  // 動画受付番号の接頭辞
  VIDEO_ID_PREFIX_D: "DK00",
  VIDEO_ID_PREFIX_E: "DJ00",

  // 動画でない場合に入れる表示（空白にしない）
  VIDEO_NOT_APPLICABLE: "対象外",

  // 受付番号フォーマット
  RECEPTION_PREFIX: "MUSE",
  PAD: 6, // 000001 の桁数

  // カウンター保存キー（DocumentProperties）
  PROP_KEY_ALL: "SEQ_RECEPTION",
  PROP_KEY_VIDEO_D: "SEQ_VIDEO_D", // 【d】用
  PROP_KEY_VIDEO_E: "SEQ_VIDEO_E", // 【e】用
};

function issueReceiptNumbersOnFormSubmit_(e) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30 * 1000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG_SUBMIT.SHEET_NAME);
    if (!sheet) throw new Error(`シート「${CONFIG_SUBMIT.SHEET_NAME}」が見つかりません。`);

    const colMap = ensureHeaders_(sheet);

    // 送信された行（e.range が入る想定）
    const row = e?.range?.getRow();
    if (!row || row <= 1) return;

    // 既に入っていたら何もしない（再実行対策）
    const receptionCell = sheet.getRange(row, colMap.receptionCol);
    const videoCell = sheet.getRange(row, colMap.videoCol);

    const hasReception = String(receptionCell.getValue() || "").trim() !== "";
    const hasVideo = String(videoCell.getValue() || "").trim() !== "";

    // 参加部門の値（動画かどうか判定）
    const divisionValue = colMap.divisionCol
      ? String(sheet.getRange(row, colMap.divisionCol).getValue() || "").trim()
      : "";

    const videoKind = detectVideoKind_(divisionValue); // "D" | "E" | null

    const year = String(new Date().getFullYear());

    // 受付番号（全件）
    if (!hasReception) {
      const seq = nextSeq_(CONFIG_SUBMIT.PROP_KEY_ALL);
      receptionCell.setValue(formatReceptionId_(CONFIG_SUBMIT.RECEPTION_PREFIX, year, seq));
    }

    // 動画受付番号（d/eのみ採番、その他は対象外を入れる）
    if (!hasVideo) {
      if (videoKind === "D") {
        const seqD = nextSeq_(CONFIG_SUBMIT.PROP_KEY_VIDEO_D);
        videoCell.setValue(formatVideoId_(CONFIG_SUBMIT.VIDEO_ID_PREFIX_D, seqD));
      } else if (videoKind === "E") {
        const seqE = nextSeq_(CONFIG_SUBMIT.PROP_KEY_VIDEO_E);
        videoCell.setValue(formatVideoId_(CONFIG_SUBMIT.VIDEO_ID_PREFIX_E, seqE));
      } else {
        videoCell.setValue(CONFIG_SUBMIT.VIDEO_NOT_APPLICABLE);
      }
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * 末尾に「受付番号」「動画受付番号」列が無ければ追加し、列番号を返す
 */
function ensureHeaders_(sheet) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

  let receptionCol = findHeaderCol_(headers, CONFIG_SUBMIT.HEADER_RECEPTION);
  let videoCol = findHeaderCol_(headers, CONFIG_SUBMIT.HEADER_VIDEO);

  // 受付番号が無い → 末尾に追加
  if (!receptionCol) {
    sheet.insertColumnAfter(sheet.getLastColumn());
    const newCol = sheet.getLastColumn();
    sheet.getRange(1, newCol).setValue(CONFIG_SUBMIT.HEADER_RECEPTION);
    receptionCol = newCol;
  }

  // 動画受付番号が無い → 末尾に追加
  if (!videoCol) {
    sheet.insertColumnAfter(sheet.getLastColumn());
    const newCol = sheet.getLastColumn();
    sheet.getRange(1, newCol).setValue(CONFIG_SUBMIT.HEADER_VIDEO);
    videoCol = newCol;
  }

  // 参加部門列（見つからない場合もあるので optional）
  const headers2 = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const divisionCol = findHeaderColByCandidates_(headers2, CONFIG_SUBMIT.DIVISION_HEADER_CANDIDATES);

  return { receptionCol, videoCol, divisionCol };
}

function findHeaderCol_(headers, target) {
  const idx = headers.findIndex(h => String(h).trim() === target);
  return idx >= 0 ? idx + 1 : null; // 1-based
}

function findHeaderColByCandidates_(headers, candidates) {
  for (const c of candidates) {
    const col = findHeaderCol_(headers, c);
    if (col) return col;
  }
  return null;
}

/**
 * 参加部門の回答値から、動画種別を判定
 * - 先頭が【d】なら "D"
 * - 先頭が【e】なら "E"
 */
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

function formatVideoId_(prefix, seq) {
  // DK00-000001 / DJ00-000001
  return `${prefix}-${String(seq).padStart(CONFIG_SUBMIT.PAD, "0")}`;
}

/**
 * （任意）過去行も埋めたい時に実行：
 * - 受付番号が空の行に採番
 * - 【d】【e】は動画採番、その他は「対象外」を入れる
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

    for (let r = 2; r <= lastRow; r++) {
      // 受付番号
      const receptionCell = sheet.getRange(r, colMap.receptionCol);
      const reception = String(receptionCell.getValue() || "").trim();
      if (!reception) {
        const seq = nextSeq_(CONFIG_SUBMIT.PROP_KEY_ALL);
        receptionCell.setValue(formatReceptionId_(CONFIG_SUBMIT.RECEPTION_PREFIX, year, seq));
      }

      // 動画受付番号
      const divisionValue = colMap.divisionCol
        ? String(sheet.getRange(r, colMap.divisionCol).getValue() || "").trim()
        : "";
      const videoKind = detectVideoKind_(divisionValue);

      const videoCell = sheet.getRange(r, colMap.videoCol);
      const video = String(videoCell.getValue() || "").trim();

      if (!video) {
        if (videoKind === "D") {
          const seqD = nextSeq_(CONFIG_SUBMIT.PROP_KEY_VIDEO_D);
          videoCell.setValue(formatVideoId_(CONFIG_SUBMIT.VIDEO_ID_PREFIX_D, seqD));
        } else if (videoKind === "E") {
          const seqE = nextSeq_(CONFIG_SUBMIT.PROP_KEY_VIDEO_E);
          videoCell.setValue(formatVideoId_(CONFIG_SUBMIT.VIDEO_ID_PREFIX_E, seqE));
        } else {
          videoCell.setValue(CONFIG_SUBMIT.VIDEO_NOT_APPLICABLE);
        }
      }
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * 採番カウンターをリセット（次回から 1 から採番）
 */
function resetSequences() {
  const props = PropertiesService.getDocumentProperties();
  props.deleteProperty(CONFIG_SUBMIT.PROP_KEY_ALL);
  props.deleteProperty(CONFIG_SUBMIT.PROP_KEY_VIDEO_D);
  props.deleteProperty(CONFIG_SUBMIT.PROP_KEY_VIDEO_E);

  SpreadsheetApp.getUi().alert("採番カウンターをリセットしました（次回から1から採番します）。");
}

/**
 * （任意）シート上の既存「受付番号」「動画受付番号」を全行クリア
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