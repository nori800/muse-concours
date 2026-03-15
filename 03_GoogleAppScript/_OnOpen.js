/**
 * メニューボタン作成
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(CONFIG.MENU_NAME)
    .addItem(CONFIG.MENU_ITEM_LABEL, "exportFormItemsToSheet")
    .addToUi();
}
