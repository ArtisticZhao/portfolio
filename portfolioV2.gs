// V2 is a separate bound project. Never infer the target from tab names.
const PV2_ID_ = '1b3gFS57uTuBjRlUxxNHt0BpSCgrxqKVs2lUnnoSnOCg';
const PV2_HEADERS_ = {
  Transactions: 'TransactionID TradeDate SettlementDate AccountID AssetID Type Currency Quantity UnitPrice GrossAmount Fee Tax OtherCost Income QuantityChange NetCashFlow ExternalFlow FXRate ExternalFlowCNY Source SourceFile SourceRecordID GroupID Status Note',
  Assets: 'AssetID Symbol Name AssetType UnderlyingClass Market Region Currency Issuer PriceSource PriceSymbol ValuationFrequency MaturityDate Status',
  Accounts: 'AccountID AccountName Institution AccountType BaseCurrency CashMode StartDate Status Note',
  Prices: 'Date AssetID Price Currency Source Status UpdatedAt',
  FX_Rates: 'Date FromCurrency ToCurrency Rate Source Status UpdatedAt',
  Statements: 'StatementDate AccountID AssetID Currency Quantity NAV ValuationDate MarketValue SourceFile Adjustment AdjustmentReason Status',
  Positions: 'AsOfDate AccountID AssetID Currency Status Quantity AvgCost TotalCost LastPrice PriceDate MarketValue UnrealizedPnL UnrealizedReturn RealizedPnL Income TotalPnL FXRate MarketValueCNY TotalPnLCNY FXPnLCNY Weight ValuationStatus',
  CashLedger: 'Date AccountID Currency TransactionID OpeningBalance CashChange ClosingBalance FXRate BalanceCNY Source Status',
  NAV_Daily: 'Date SecuritiesCNY WealthManagementCNY OtherAssetsCNY CashCNY TotalAssetCNY InflowCNY OutflowCNY NetFlowCNY CumulativeNetFlowCNY DailyPnLCNY CumulativePnLCNY DailyReturn NAVIndex Drawdown DataQuality',
  PnL_Daily: 'Date AccountID AssetID Currency RealizedPnL UnrealizedPnLChange Income Fees Tax AssetPnLCNY FXPnLCNY TotalPnLCNY DataQuality',
  Checks: 'CheckDate Severity CheckType AccountID AssetID ReferenceID Expected Actual Difference Message Status UpdatedAt',
  Config: 'Category Key Value DataType Description'
};

function pv2Check_(ss) {
  if (!ss || ss.getId() !== PV2_ID_) throw new Error('仅允许在 Portfolio V2 运行');
  const errors = [];
  const tabs = new Map(ss.getSheets().map(s => [s.getName(), s]));
  for (const name of ['Dashboard', 'Holdings', 'Performance', 'Allocation', ...Object.keys(PV2_HEADERS_)]) {
    const sheet = tabs.get(name);
    if (!sheet) {
      errors.push('缺少 ' + name);
      continue;
    }
    if (!PV2_HEADERS_[name]) continue;
    const fields = PV2_HEADERS_[name].split(' ');
    if (sheet.getMaxColumns() < fields.length ||
        sheet.getRange(1, 1, 1, fields.length).getValues()[0].some((v, i) => v !== fields[i])) {
      errors.push(name + ' 表头不匹配');
    }
  }
  if (errors.length) return {errors, accounts: 0};
  const sheet = tabs.get('Accounts');
  const ids = new Set();
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 9).getValues().forEach((row, i) => {
      if (row.every(v => v === '')) return;
      const id = String(row[0]).trim();
      if (!id || ids.has(id)) errors.push('Accounts 第 ' + (i + 2) + ' 行编号缺失或重复');
      else ids.add(id);
      if (!['EXCLUDED', 'TRACKED'].includes(row[5])) {
        errors.push('Accounts 第 ' + (i + 2) + ' 行需指定 CashMode');
      }
    });
  }
  return {errors, accounts: ids.size};
}

function checkPortfolioV2() {
  const result = pv2Check_(SpreadsheetApp.getActiveSpreadsheet());
  SpreadsheetApp.getUi().alert(result.errors.length ? result.errors.join('\n') :
    '结构检查通过。' + (result.accounts ? '账户数 ' + result.accounts : '尚未配置账户，暂不可导入。'));
  return result;
}

// Explicit market mapping only. Returns staged rows, never writes a workbook.
function pv2History_(assets, start, end, now) {
  const validDate = d => /^\d{4}-\d{2}-\d{2}$/.test(d) &&
    Number.isFinite(Date.parse(d)) && new Date(d).toISOString().slice(0, 10) === d;
  if (!validDate(start) || !validDate(end) || start > end) throw new Error('日期区间无效');
  const prices = [], fx = [], missing = [], google = new Map(), ids = new Set();
  const jobs = [];
  const stamp = now || new Date();
  function collect(map, key, source, currency) {
    let count = 0;
    for (const [day, value] of Object.entries(map || {})) {
      if (!validDate(day) || day < start || day > end || !Number.isFinite(value) || value <= 0) continue;
      const date = new Date(day + 'T00:00:00+08:00');
      const tail = [source, 'FINAL', stamp];
      if (currency) prices.push([date, key, value, currency, ...tail]);
      else fx.push([date, key, 'CNY', value, ...tail]);
      count++;
    }
    if (!count) missing.push(key);
  }
  for (const a of assets) {
    if (!a.AssetID || ids.has(a.AssetID)) throw new Error('资产编号缺失或重复');
    ids.add(a.AssetID);
    if (!['CNY','USD','HKD'].includes(a.Currency)) throw new Error('币种无效 ' + a.AssetID);
    if (a.Currency !== 'CNY') {
      const pair = a.Currency + 'CNY';
      google.set(pair, {symbol: pair, googleSymbol: 'CURRENCY:' + pair});
    }
    if (['WEALTH_MANAGEMENT','DEPOSIT','CASH'].includes(a.AssetType) || a.PriceSource === 'STATEMENT') continue;
    const symbol = normalizeSymbol_(a.PriceSymbol || a.Symbol);
    const market = a.Market;
    const pattern = {CN: /^\d{6}$/, HK: /^HKG:\d{1,5}$/, US: /^(?:[A-Z]+:)?[A-Z][A-Z0-9.\-]*$/}[market];
    if (!(pattern instanceof RegExp) || !pattern.test(symbol)) throw new Error('市场或代码无效 ' + a.AssetID);
    if (market === 'US') google.set('US:' + symbol, {symbol:'US:' + symbol, googleSymbol:symbol});
    jobs.push({a, symbol, market});
  }
  // Each symbol spills into two columns of a 26-column temporary sheet.
  const history = {};
  const requests = [...google.values()];
  for (let i = 0; i < requests.length; i += 13) {
    Object.assign(history, fetchGoogleFinanceHistoryBatch_(requests.slice(i, i + 13), start, end));
  }
  for (const [key] of google) {
    if (!key.startsWith('US:')) collect(history[key], key.slice(0, 3), 'GoogleFinance');
  }
  for (const {a, symbol, market} of jobs) {
    const series = market === 'CN' ? fetchSinaDailyHistory_(symbol, start, end) :
      market === 'HK' ? fetchTencentHkDailyHistory_(symbol, start, end) : history['US:' + symbol];
    collect(series, a.AssetID, {CN:'Sina', HK:'Tencent', US:'GoogleFinance'}[market], a.Currency);
  }
  return {prices, fx, missing};
}
