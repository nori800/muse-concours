/**
 * メニューボタン作成
 *
 * 注: 簡易のフォーム送信では GmailApp が使えないため、完了メール用の自動処理設定は
 * 「セットアップ」1本で登録する（重複メニューは置かない）。
 */

function onOpen() {
  var ui = SpreadsheetApp.getUi();

  ui.createMenu(CONFIG.MENU_NAME)
    .addItem(CONFIG.MENU_ITEM_LABEL, "exportFormItemsToSheet")
    .addToUi();

  ui.createMenu("セットアップ")
    .addItem("動画受付のセットアップ（フォーム・メール・自動処理）", "runVideoReceptionSetupFromMenu")
    .addToUi();
}
