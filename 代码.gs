function onOpen() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss || ss.getId() !== PV2_ID_) return;

  SpreadsheetApp.getUi()
    .createMenu('Portfolio V2')
    .addItem('检查表格结构及账户', 'checkPortfolioV2')
    .addItem('试算交易与持仓（只读）', 'previewPortfolioV2')
    .addItem('运行离线自检', 'selfTestPortfolioV2')
    .addToUi();
}
