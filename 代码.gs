function onOpen() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss || ss.getId() !== PV2_ID_) return;

  SpreadsheetApp.getUi()
    .createMenu('Portfolio V2')
    .addItem('检查表格结构及账户', 'checkPortfolioV2')
    .addItem('试算交易与持仓（只读）', 'previewPortfolioV2')
    .addSeparator()
    .addItem('一键更新全部', 'updatePortfolioV2')
    .addItem('更新行情及汇率', 'updateV2Market')
    .addItem('用缓存重算持仓、现金及业绩', 'rebuildV2Ledger')
    .addSeparator()
    .addItem('启用每日更新', 'enableV2Daily')
    .addItem('关闭每日更新', 'disableV2Daily')
    .addItem('运行离线自检', 'selfTestPortfolioV2')
    .addToUi();
}
