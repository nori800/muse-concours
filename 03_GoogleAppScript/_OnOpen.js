/**
 * メニューボタン作成
 */

function onOpen() {
  var ui = SpreadsheetApp.getUi();

  ui.createMenu(CONFIG.MENU_NAME)
    .addItem(CONFIG.MENU_ITEM_LABEL, "exportFormItemsToSheet")
    .addToUi();

  ui.createMenu('ミューズ管理')
    .addItem('全会場を一括セットアップ', 'setupAllVenues')
    .addSeparator()
    .addItem('年度セットアップ（フォーム紐づけ・シート整理）', 'runPostCopySetupFromMenu')
    .addToUi();
}
