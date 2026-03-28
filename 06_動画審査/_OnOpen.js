/**
 * メニューボタン作成
 */

function onOpen() {
  var ui = SpreadsheetApp.getUi();

  ui.createMenu(CONFIG.MENU_NAME)
    .addItem(CONFIG.MENU_ITEM_LABEL, "exportFormItemsToSheet")
    .addToUi();

  ui.createMenu("動画提出メール")
    .addItem("フォーム送信トリガーをインストール（要1回）", "ensureVideoFormSubmitTrigger")
    .addToUi();
}
