// Read-only adapter. Preserve source row for diagnostics and same-day ordering.
function pv2Rows_(ss, name) {
  const sheet = ss.getSheetByName(name);
  const keys = PV2_HEADERS_[name].split(' ');
  const n = sheet.getLastRow() - 1;
  if (n < 1) return [];
  return sheet.getRange(2, 1, n, keys.length).getValues().map((row, i) => {
    if (row.every(v => v === '')) return null;
    const item = {row: i + 2};
    keys.forEach((key, j) => item[key] = typeof row[j] === 'string' ? row[j].trim() : row[j]);
    return item;
  }).filter(Boolean);
}

function pv2Ledger_(accounts, assets, trades, rates) {
  const requireValue = (test, message) => { if (!test) throw new Error(message); };
  function index(rows, key) {
    const map = new Map();
    for (const r of rows) {
      requireValue(r[key] && !map.has(r[key]), key + ' 缺失或重复，行 ' + r.row);
      map.set(r[key], r);
    }
    return map;
  }
  const accountMap = index(accounts, 'AccountID');
  const assetMap = index(assets, 'AssetID');
  index(trades, 'TransactionID');
  const dateKey = d => {
    if (d instanceof Date) return Utilities.formatDate(d, 'Asia/Shanghai', 'yyyy-MM-dd');
    requireValue(/^\d{4}-\d{2}-\d{2}$/.test(d) && Number.isFinite(Date.parse(d)) &&
      new Date(d).toISOString().slice(0, 10) === d, '日期无效');
    return d;
  };
  const fx = new Map();
  for (const r of rates) {
    if (r.ToCurrency !== 'CNY' || r.Status === 'MISSING') continue;
    requireValue(Number.isFinite(r.Rate) && r.Rate > 0, 'FX_Rates 汇率无效，行 ' + r.row);
    if (!fx.has(r.FromCurrency)) fx.set(r.FromCurrency, new Map());
    const lookup = fx.get(r.FromCurrency);
    const day = dateKey(r.Date);
    requireValue(!lookup.has(day), '重复汇率 ' + r.FromCurrency + ' ' + day);
    lookup.set(day, r.Rate);
  }
  const events = [], sources = new Set(), positions = new Map(), cash = new Map();
  for (const t of trades) {
    try {
      const account = accountMap.get(t.AccountID);
      requireValue(account && ['EXCLUDED','TRACKED'].includes(account.CashMode), '账户未知或未指定 CashMode');
      requireValue(!t.Status || ['ACTIVE','CONFIRMED','FINAL'].includes(t.Status), '状态待确认 ' + t.Status);
      const tracked = account.CashMode === 'TRACKED';
      const type = t.Type;
      const funding = ['DEPOSIT','WITHDRAWAL'].includes(type);
      const distribution = ['DIVIDEND','INTEREST'].includes(type);
      const feeOnly = ['FEE','TAX'].includes(type);
      const sale = ['SELL','MATURITY'].includes(type);
      const reinvest = type === 'REINVEST';
      requireValue(funding || distribution || sale || feeOnly || reinvest || type === 'BUY', '尚不支持 ' + type);
      requireValue(!funding || (tracked && !t.AssetID), '出入金只适用于独立现金账户且不填资产');
      requireValue(['CNY','HKD','USD'].includes(t.Currency), '币种无效');
      if (!funding && !(feeOnly && !t.AssetID)) {
        const asset = assetMap.get(t.AssetID);
        requireValue(asset && asset.Currency === t.Currency, '资产不存在或币种不匹配');
      }
      if (t.SourceRecordID) {
        const key = JSON.stringify([t.AccountID,t.Source,t.SourceFile,t.SourceRecordID]);
        requireValue(!sources.has(key), '重复来源记录');
        sources.add(key);
      }
      const day = dateKey(t.TradeDate);
      const amount = k => {
        const v = t[k] === '' || t[k] == null ? 0 : t[k];
        requireValue(Number.isFinite(v) && v >= 0, k + ' 必须为非负数');
        return v;
      };
      const q = amount('Quantity'), price = amount('UnitPrice');
      const fees = amount('Fee') + amount('Tax') + amount('OtherCost');
      const gross = amount('GrossAmount') || (distribution || reinvest ? amount('Income') : q * price);
      requireValue(gross > 0, '缺少交易金额');
      requireValue(!(funding || feeOnly || reinvest) || fees === 0, '费用请单独列示，不能重复扣除');
      if (distribution || reinvest) requireValue(!amount('Income') || amount('Income') === gross, '收益与毛额冲突');
      const change = funding || distribution || feeOnly ? 0 : sale ? -q : q;
      if (!(funding || distribution || feeOnly)) requireValue(q > 0, '缺少成交数量');
      const net = reinvest ? 0 : (sale || distribution || type === 'DEPOSIT' ? gross : -gross) - fees;
      const flow = tracked ? (funding ? net : 0) : -net;
      const lookup = fx.get(t.Currency);
      const key = lookup && [...lookup.keys()].filter(d => d <= day).sort().pop();
      const rate = t.Currency === 'CNY' ? 1 : key && lookup.get(key);
      requireValue(rate, '缺少当日或此前的汇率 ' + t.Currency);
      events.push({...t, day, tracked, QuantityChange:change, NetCashFlow:net,
        ExternalFlow:flow || 0, FXRate:rate, ExternalFlowCNY:flow * rate || 0,
        GrossAmount:gross, Income:distribution ? net : reinvest ? gross : 0});
    } catch (error) {
      throw new Error('Transactions 第 ' + t.row + ' 行 · ' + error.message);
    }
  }
  events.sort((a,b) => a.day.localeCompare(b.day) || a.row - b.row);
  for (const e of events) {
    if (e.tracked) {
      const key = JSON.stringify([e.AccountID,e.Currency]);
      const balance = (cash.get(key) || 0) + e.NetCashFlow;
      requireValue(balance >= -1e-8, '独立账户余额不足，请核对期初入金，行 ' + e.row);
      cash.set(key,balance);
      e.balance = balance;
    }
    if (!e.AssetID) continue;
    const key = JSON.stringify([e.AccountID,e.AssetID]);
    const p = positions.get(key) || {AccountID:e.AccountID, AssetID:e.AssetID, Currency:e.Currency,
      Quantity:0, TotalCost:0, RealizedPnL:0, Income:0};
    if (e.QuantityChange < 0) {
      requireValue(p.Quantity > 0 && p.Quantity + e.QuantityChange >= -1e-8, '卖出超过持仓，行 ' + e.row);
      const basis = -e.QuantityChange * p.TotalCost / p.Quantity;
      p.RealizedPnL += e.NetCashFlow - basis;
      p.TotalCost -= basis;
    } else if (e.QuantityChange > 0) {
      p.TotalCost += e.Type === 'REINVEST' ? e.GrossAmount : -e.NetCashFlow;
    } else if (['FEE','TAX'].includes(e.Type)) p.RealizedPnL += e.NetCashFlow;
    p.Income += e.Income;
    p.Quantity += e.QuantityChange;
    if (Math.abs(p.Quantity) < 1e-8) p.Quantity = p.TotalCost = 0;
    p.AvgCost = p.Quantity ? p.TotalCost / p.Quantity : 0;
    positions.set(key,p);
    e.position = {...p};
  }
  return {events, positions:[...positions.values()], cash};
}

function previewPortfolioV2() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const check = pv2Check_(ss);
  if (check.errors.length) return ui.alert(check.errors.join('\n'));
  if (!check.accounts) return ui.alert('请先在 Accounts 填写账户编号和 CashMode。');
  const rows = name => pv2Rows_(ss,name);
  const trades = rows('Transactions');
  if (!trades.length) return ui.alert('账户检查通过，Transactions 尚无交易。');
  try {
    const result = pv2Ledger_(rows('Accounts'),rows('Assets'),trades,rows('FX_Rates'));
    const flow = result.events.reduce((sum,e) => sum + e.ExternalFlowCNY,0);
    const lines = result.positions.filter(p => p.Quantity > 0).map(p =>
      p.AccountID + ' / ' + p.AssetID + ' · ' + Number(p.Quantity.toFixed(8)) + ' 份 · 均价 ' + p.AvgCost.toFixed(6) + ' ' + p.Currency);
    ui.alert('试算完成，未写入表格。交易 ' + trades.length + ' 笔，持仓 ' + lines.length +
      ' 项，净外部流入 ' + flow.toFixed(2) + ' CNY\n' + lines.slice(0,15).join('\n'));
  } catch (error) { ui.alert('试算停止：' + error.message); }
}

// In-memory examples only. No spreadsheet reads, network calls or writes.
function selfTestPortfolioV2() {
  const accounts = [{AccountID:'A',CashMode:'EXCLUDED'},{AccountID:'B',CashMode:'TRACKED'}];
  const assets = [{AssetID:'X',Currency:'CNY'}];
  const rows = [
    ['A','BUY',10,100,1], ['A','BUY',10,120,1], ['A','SELL',10,130,1],
    ['A','DIVIDEND',0,6,1], ['A','REINVEST',1,10,0],
    ['B','DEPOSIT',0,200,0], ['B','BUY',10,150,0], ['B','MATURITY',10,165,0]
  ].map(([AccountID,Type,Quantity,GrossAmount,Fee],i) => ({
    AccountID,Type,Quantity,GrossAmount,Fee,row:i+2,TransactionID:'T'+i,
    TradeDate:'2025-01-02',Currency:'CNY',AssetID:Type === 'DEPOSIT' ? '' : 'X'
  }));
  const result = pv2Ledger_(accounts,assets,rows,[]);
  const [a,b] = result.positions;
  const flow = result.events.reduce((sum,t) => sum + t.ExternalFlowCNY,0);
  if (a.Quantity !== 11 || a.TotalCost !== 121 || a.RealizedPnL !== 18 || a.Income !== 15 ||
      b.Quantity !== 0 || b.TotalCost !== 0 || b.RealizedPnL !== 15 ||
      result.cash.get(JSON.stringify(['B','CNY'])) !== 215 || flow !== 288) {
    throw new Error('试算结果不符');
  }
  const daily = pv2Daily_({Accounts:accounts,Assets:assets,Transactions:rows,Config:[],FX_Rates:[],
    Prices:[{Date:'2025-01-02',AssetID:'X',Price:12,Currency:'CNY'}]},'2025-01-03');
  if (daily.NAV_Daily.length!==2 || daily.NAV_Daily[1][5]!==347 ||
      daily.NAV_Daily[1][11]!==59 || daily.CashLedger.length!==3 ||
      daily.PnL_Daily.some(row=>row.some(v=>typeof v==='number' && !Number.isFinite(v)))) {
    throw new Error('每日资产与现金自检失败');
  }
  SpreadsheetApp.getUi().alert('自检通过。两种现金模式、移动平均成本、分红再投及每日盈亏核对通过。未读写业务数据。');
  return true;
}
