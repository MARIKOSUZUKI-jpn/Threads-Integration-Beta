/**
 * スプレッドシートが開かれたときに実行される
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🧵 Threadsツール')
    .addItem('1. 認証を開始する（トークン確認）', 'runInitialSetup')
    .addSeparator() // 区切り線
    .addItem('2. 全履歴を一括取得', 'startBatch')
    .addItem('3. 定期実行を設定', 'setupTrigger')
    .addItem('4. 定期実行を停止', 'removeTrigger')
    .addToUi();
}

