/**
 * Form項目を取得してシート「Form項目一覧」に出力する
 * - スプレッドシートに紐づく（bound）Apps Scriptとして使う想定
 * - フォームへの閲覧権限が必要
 * - フォームIDは「設定」シートの「動画URL送信Form編集用URL」行（旧キー可）から取得する。
 */

const CONFIG = {
  OUT_SHEET_NAME: "Form項目一覧",
  MENU_NAME: "フォーム",
  MENU_ITEM_LABEL: "Form項目一覧を更新",
};


function exportFormItemsToSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const formId = getFormIdFromSettings_(ss);
  const form = FormApp.openById(formId);

  let sheet = ss.getSheetByName(CONFIG.OUT_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(CONFIG.OUT_SHEET_NAME);

  const headers = [
    "No",
    "itemId",
    "type",
    "title",
    "required",
    "helpText",
    "choices_or_settings",
  ];

  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow, headers.length).clearContent();
  }
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.setFrozenRows(1);

  const items = form.getItems();
  const rows = [];

  items.forEach((item, idx) => {
    const type = item.getType();
    const title = safeCall(() => item.getTitle(), "");
    const helpText = safeCall(() => item.getHelpText(), "");

    let required = "";
    let choicesOrSettings = "";

    switch (type) {
      case FormApp.ItemType.MULTIPLE_CHOICE: {
        const it = item.asMultipleChoiceItem();
        required = it.isRequired();
        choicesOrSettings = it.getChoices().map(c => c.getValue()).join(" | ");
        break;
      }
      case FormApp.ItemType.CHECKBOX: {
        const it = item.asCheckboxItem();
        required = it.isRequired();
        choicesOrSettings = it.getChoices().map(c => c.getValue()).join(" | ");
        break;
      }
      case FormApp.ItemType.LIST: {
        const it = item.asListItem();
        required = it.isRequired();
        choicesOrSettings = it.getChoices().map(c => c.getValue()).join(" | ");
        break;
      }
      case FormApp.ItemType.TEXT: {
        const it = item.asTextItem();
        required = it.isRequired();
        choicesOrSettings = "short text";
        break;
      }
      case FormApp.ItemType.PARAGRAPH_TEXT: {
        const it = item.asParagraphTextItem();
        required = it.isRequired();
        choicesOrSettings = "long text";
        break;
      }
      case FormApp.ItemType.SCALE: {
        const it = item.asScaleItem();
        required = it.isRequired();
        choicesOrSettings = `${it.getLowerBound()}〜${it.getUpperBound()} / L:${it.getLeftLabel() || ""} / R:${it.getRightLabel() || ""}`;
        break;
      }
      case FormApp.ItemType.DATE: {
        const it = item.asDateItem();
        required = it.isRequired();
        choicesOrSettings = `includesYear=${it.includesYear()} / includesTime=${it.includesTime()}`;
        break;
      }
      case FormApp.ItemType.TIME: {
        const it = item.asTimeItem();
        required = it.isRequired();
        choicesOrSettings = "time";
        break;
      }
      case FormApp.ItemType.DATETIME: {
        const it = item.asDateTimeItem();
        required = it.isRequired();
        choicesOrSettings = "date & time";
        break;
      }
      case FormApp.ItemType.DURATION: {
        const it = item.asDurationItem();
        required = it.isRequired();
        choicesOrSettings = "duration";
        break;
      }
      case FormApp.ItemType.GRID: {
        const it = item.asGridItem();
        required = it.isRequired();
        const rows_ = it.getRows().join(" / ");
        const cols_ = it.getColumns().join(" / ");
        choicesOrSettings = `rows: ${rows_} | cols: ${cols_}`;
        break;
      }
      case FormApp.ItemType.CHECKBOX_GRID: {
        const it = item.asCheckboxGridItem();
        required = it.isRequired();
        const rows_ = it.getRows().join(" / ");
        const cols_ = it.getColumns().join(" / ");
        choicesOrSettings = `rows: ${rows_} | cols: ${cols_}`;
        break;
      }
      case FormApp.ItemType.SECTION_HEADER: {
        choicesOrSettings = "section header";
        break;
      }
      case FormApp.ItemType.PAGE_BREAK: {
        choicesOrSettings = "page break";
        break;
      }
      case FormApp.ItemType.IMAGE: {
        choicesOrSettings = "image";
        break;
      }
      case FormApp.ItemType.VIDEO: {
        choicesOrSettings = "video";
        break;
      }
      default: {
        choicesOrSettings = "unsupported or unknown";
      }
    }

    rows.push([
      idx + 1,
      item.getId(),
      String(type),
      title,
      required,
      helpText,
      choicesOrSettings,
    ]);
  });

  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
    sheet.autoResizeColumns(1, headers.length);
  }

  SpreadsheetApp.getUi().alert(`完了：${rows.length}件を「${CONFIG.OUT_SHEET_NAME}」へ出力しました。`);
}

/** 動画URL送付フォーム用。新キー優先、旧テンプレ向けにフォールバック。 */
const VIDEO_FORM_SETTING_KEYS_ = [
  '動画URL送信Form編集用URL',
  'GoogleFormID_動画URL送付',
  'GoogleFormID',
];

/**
 * 「設定」シートの「動画URL送信Form編集用URL」等からフォームIDを取得する。
 * B列はフォームIDのみ、または編集用URL（https://docs.google.com/forms/d/.../edit）のどちらでも可。
 */
function getFormIdFromSettings_(ss) {
  const sheet = ss.getSheetByName('設定');
  if (!sheet) {
    throw new Error('「設定」シートが見つかりません。');
  }
  const data = sheet.getDataRange().getValues();
  for (let k = 0; k < VIDEO_FORM_SETTING_KEYS_.length; k++) {
    const wantKey = VIDEO_FORM_SETTING_KEYS_[k];
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() !== wantKey) continue;
      const raw = String(data[i][1] || '').trim();
      if (!raw || raw === '未作成') continue;
      const id = parseGoogleFormIdFromSetting_(raw);
      if (!id) {
        throw new Error('設定シートの「' + wantKey + '」からフォームIDを解釈できませんでした。');
      }
      return id;
    }
  }
  throw new Error(
    '設定シートに「動画URL送信Form編集用URL」（旧: GoogleFormID_動画URL送付 / GoogleFormID）行が見つかりません。\n' +
    'A列にいずれかのキー、B列にフォームのURLまたはIDを入力してください。'
  );
}

/**
 * 設定セルの値から Google フォームの ID を取り出す。
 * URL（/forms/d/{id}/...）または ID のみのどちらにも対応。
 */
function parseGoogleFormIdFromSetting_(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  const m = s.match(/\/forms\/d\/([a-zA-Z0-9_-]+)/);
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]+$/.test(s)) return s;
  return '';
}