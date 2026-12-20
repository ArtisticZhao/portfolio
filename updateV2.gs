// Apps Script entry points. Only this spreadsheet may be updated.
function pv2Target_() {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if (!ss || ss.getId()!==PV2_ID_) throw new Error('仅允许在 Portfolio V2 运行');
  return ss;
}
function pv2Input_(ss) {
  const check=pv2Check_(ss);
  if (check.errors.length || !check.accounts) throw new Error(check.errors.join('\n')||'请先配置账户');
  const data={};
  for (const name of ['Accounts','Assets','Transactions','Statements','Prices','FX_Rates','Config'])
    data[name]=pv2Rows_(ss,name);
  for (const [key,row] of [['UpdatedAt',9],['XIRR',10]]) {
    if (!data.Config.some(r=>r.Key===key && r.row===row)) throw new Error('Config 行号不符 '+key);
  }
  return data;
}

// Merge by observation date. Manual data takes precedence over API history.
function pv2Market_(data,today,fetchRemote) {
  const used=new Set(data.Transactions.map(t=>t.AssetID).filter(Boolean));
  const assets=data.Assets.filter(a=>used.has(a.AssetID));
  if (assets.length!==used.size) throw new Error('交易引用未知资产，请检查 Assets');
  const priceMap=new Map(), rateMap=new Map();
  function insert(map,row,id,source) {
    const key=JSON.stringify([pv2Day_(row.Date),id]);
    const prev=map.get(key);
    if (prev && source==='existing') throw new Error('重复行情或汇率 '+key);
    if (prev && !['GoogleFinance','Sina','Tencent','Statement'].includes(prev.Source)
        && prev.Status!=='MISSING') return;
    map.set(key,row);
  }
  // Statement quotes are regenerated on each run, including corrections and deletions.
  data.Prices.filter(p=>p.Source!=='Statement').forEach(p=>insert(priceMap,p,p.AssetID,'existing'));
  data.FX_Rates.forEach(f=>insert(rateMap,f,[f.FromCurrency,f.ToCurrency],'existing'));
  const now=new Date();
  const warnings=[];
  if (fetchRemote) {
    const days=data.Transactions.map(t=>pv2Day_(t.TradeDate)).sort();
    if (days[0]<'1900-01-01' || days[days.length-1]>today) throw new Error('交易日期超出范围');
    const currencies=new Set(assets.map(a=>a.Currency));
    for (const c of new Set(data.Transactions.map(t=>t.Currency))) {
      if (!currencies.has(c)) assets.push({AssetID:'_FX_'+c,AssetType:'CASH',Currency:c});
    }
    // Backfill first use; subsequently refresh an overlapping window and fill trailing gaps.
    const first=pv2Shift_(days[0],-10);
    let from=pv2Shift_(today,-10);
    const coverage=new Map();
    function record(key,r) {
      if (r.Status==='MISSING') return;
      const day=pv2Day_(r.Date);
      if (day>today) return;
      const range=coverage.get(key)||[day,day];
      if (day<range[0]) range[0]=day;
      if (day>range[1]) range[1]=day;
      coverage.set(key,range);
    }
    data.Prices.forEach(r=>record('P'+r.AssetID,r));
    data.FX_Rates.filter(r=>r.ToCurrency==='CNY').forEach(r=>record('F'+r.FromCurrency,r));
    function need(key,begin) {
      const range=coverage.get(key);
      const tail=!range || range[0]>begin ? first : pv2Shift_(range[1],-2);
      if (tail<from) from=tail;
    }
    for (const a of assets) {
      if (a.Currency!=='CNY') need('F'+a.Currency,days[0]);
      if (!['CASH','DEPOSIT','WEALTH_MANAGEMENT'].includes(a.AssetType) && a.PriceSource!=='STATEMENT')
        need('P'+a.AssetID,data.Transactions.filter(t=>t.AssetID===a.AssetID).map(t=>pv2Day_(t.TradeDate)).sort()[0]);
    }
    if (from<first) from=first;
    for (let day=from;day<=today;day=pv2Shift_(day,731)) {
      const end=pv2Shift_(day,730);
      const chunk=pv2History_(assets,day,end>today?today:end,now);
      for (const [Date,AssetID,Price,Currency,Source,Status,UpdatedAt] of chunk.prices)
        insert(priceMap,{Date,AssetID,Price,Currency,Source,Status,UpdatedAt},AssetID);
      for (const [Date,FromCurrency,ToCurrency,Rate,Source,Status,UpdatedAt] of chunk.fx)
        insert(rateMap,{Date,FromCurrency,ToCurrency,Rate,Source,Status,UpdatedAt},[FromCurrency,ToCurrency]);
      if (end>=today) warnings.push(...chunk.missing);
    }
  }
  const observations=new Map();
  for (const s of data.Statements) {
    // Empty statement lines may carry indicative, non-unit figures before purchase.
    // Keep them for balance reconciliation only, never as valuation observations.
    if (!used.has(s.AssetID) || s.Status==='MISSING' || !(s.Quantity>0)) continue;
    const d=pv2Day_(s.ValuationDate||s.StatementDate);
    if (d>today || pv2Day_(s.StatementDate)>today) continue;
    const value=s.NAV || (s.Quantity>0 && s.MarketValue/s.Quantity);
    if (!(value>0)) throw new Error('账单净值无效，行 '+s.row);
    const key=JSON.stringify([d,s.AssetID]);
    if (observations.has(key) && Math.abs(observations.get(key)-value)>1e-8)
      throw new Error('同日账单净值冲突 '+key);
    observations.set(key,value);
    insert(priceMap,{Date:d,AssetID:s.AssetID,Price:value,Currency:s.Currency,
      Source:'Statement',Status:'FINAL',UpdatedAt:now},s.AssetID);
  }
  const sortByDate=(a,b)=>pv2Day_(a.Date).localeCompare(pv2Day_(b.Date));
  data.Prices=[...priceMap.values()].sort(sortByDate);
  data.FX_Rates=[...rateMap.values()].sort(sortByDate);
  return warnings;
}

function pv2Audit_(data,out,today,missing) {
  const date=pv2Serial_(today);
  function warn(type,account,asset,expected,actual,message) {
    out.Checks.push([date,'WARNING',type,account,asset,'',expected,actual,
      typeof expected==='number'?actual-expected:'',message,'OPEN',date]);
  }
  for (const key of missing) warn('NO_QUOTES','',key,'','','最近请求未返回行情，请核对缓存日期');
  for (const p of out.Positions) if (p[21]==='STALE')
    warn('STALE_PRICE',p[1],p[2],'','','估值超过配置时限');
  if (out.NAV_Daily[out.NAV_Daily.length-1][15].includes('STALE_FX'))
    warn('STALE_FX','','','','','汇率超过配置时限');
  const configured=data.Config.find(r=>r.Key==='Tolerance')?.Value;
  const tolerance=Number(configured==null || configured==='' ? 0.01 : configured);
  if (!Number.isFinite(tolerance) || tolerance<0) throw new Error('无效的对账容差');
  for (const s of data.Statements) {
    const day=pv2Day_(s.StatementDate);
    if (day>today || s.Status==='MISSING') continue;
    const events=out.events.filter(e=>e.AccountID===s.AccountID && e.AssetID===s.AssetID && e.day<=day);
    const quantity=events.reduce((total,e)=>total+e.QuantityChange,0);
    if (Number.isFinite(s.Quantity) && Math.abs(quantity-s.Quantity)>1e-6)
      warn('QUANTITY',s.AccountID,s.AssetID,s.Quantity,quantity,day+' 账单份额不符');
    if (Number.isFinite(s.MarketValue) && s.NAV>0) {
      const expected=s.MarketValue+(s.Adjustment||0);
      // Ignore binary floating-point noise only in the comparison, never in the ledger.
      if (Number(Math.abs(quantity*s.NAV-expected).toFixed(8))>tolerance)
        warn('VALUE',s.AccountID,s.AssetID,expected,quantity*s.NAV,day+' 账单市值不符');
    }
  }
}

// Commit values in a single API batch. An invalid request rejects the entire batch.
function pv2Publish_(ss,data,out,now) {
  if (ss.getId()!==PV2_ID_) throw new Error('目标错误');
  const requests=[];
  const stamp=pv2Serial_(pv2Day_(now))+(now.getTime()+8*3600000)%86400000/86400000;
  function cell(v) {
    if (v==='' || v==null) return {};
    if (v instanceof Date) v=25569+(v.getTime()+8*3600000)/86400000;
    if (typeof v==='number' && !Number.isFinite(v)) throw new Error('计算产生无效数字');
    return {userEnteredValue:typeof v==='number'?{numberValue:v}:{stringValue:String(v)}};
  }
  function write(name,rows,r,c,width,replace) {
    const sheet=ss.getSheetByName(name), sheetId=sheet.getSheetId();
    const end=Math.max(r+rows.length,replace?sheet.getLastRow():0);
    if (end<=r) return;
    const max=sheet.getMaxRows();
    if (end>max) {
      requests.push({appendDimension:{sheetId,dimension:'ROWS',length:end-max}});
      requests.push({copyPaste:{source:{sheetId,startRowIndex:1,endRowIndex:2,startColumnIndex:0,endColumnIndex:width},
        destination:{sheetId,startRowIndex:max,endRowIndex:end,startColumnIndex:0,endColumnIndex:width},pasteType:'PASTE_FORMAT'}});
    }
    requests.push({updateCells:{range:{sheetId,startRowIndex:r,endRowIndex:end,startColumnIndex:c,endColumnIndex:c+width},
      rows:rows.map(row=>({values:row.map(cell)})),fields:'userEnteredValue'}});
  }
  for (const name of ['Prices','FX_Rates']) {
    const keys=PV2_HEADERS_[name].split(' ');
    write(name,data[name].map(v=>keys.map(k=>k==='Date'?pv2Serial_(pv2Day_(v.Date)):v[k])),1,0,keys.length,true);
  }
  if (out) {
    for (const name of ['Positions','CashLedger','NAV_Daily','PnL_Daily','Checks']) {
      const width=PV2_HEADERS_[name].split(' ').length;
      if (out[name].some(r=>r.length!==width)) throw new Error('输出列数不符 '+name);
      write(name,out[name],1,0,width,true);
    }
    const derived=Array.from({length:ss.getSheetByName('Transactions').getLastRow()-1},()=>['','','','','']);
    for (const t of out.events) derived[t.row-2]=[t.QuantityChange,t.NetCashFlow,t.ExternalFlow,t.FXRate,t.ExternalFlowCNY];
    write('Transactions',derived,1,14,5,false);
    write('Config',[[stamp],[out.xirr]],8,2,1,false);
  }
  if (requests.length) Sheets.Spreadsheets.batchUpdate({requests},PV2_ID_);
}

function pv2Run_(ss,mode) {
  if (!ss || ss.getId()!==PV2_ID_) throw new Error('目标错误');
  const lock=LockService.getScriptLock();
  if (!lock.tryLock(1000)) throw new Error('已有更新正在执行');
  try {
    const data=pv2Input_(ss);
    if (!data.Transactions.length) return 'Transactions 暂无交易，已跳过更新。';
    if (typeof Sheets==='undefined') throw new Error('请同步 appsscript.json 并启用 Google Sheets API 高级服务');
    const snapshot=JSON.stringify(data);
    const today=pv2Day_(new Date());
    const missing=pv2Market_(data,today,mode!=='cached');
    const out=mode==='market'?null:pv2Daily_(data,today);
    if (out) pv2Audit_(data,out,today,missing);
    SpreadsheetApp.flush();
    if (snapshot!==JSON.stringify(pv2Input_(ss))) throw new Error('输入已变动，取消发布，请重试');
    pv2Publish_(ss,data,out,new Date());
    return out ? '更新完成。交易 '+out.events.length+' 笔，资产历史 '+out.NAV_Daily.length+
      ' 天，警告 '+out.Checks.length+' 条。' :
      '行情缓存更新完成。无返回项目 '+missing.length+' 项，请重新计算持仓。';
  } finally { lock.releaseLock(); }
}
function pv2Manual_(mode) {
  let message;
  try { message=pv2Run_(pv2Target_(),mode); }
  catch (error) { message='更新失败 · '+error.message; }
  SpreadsheetApp.getUi().alert(message);
}
function updatePortfolioV2() { pv2Manual_('all'); }
function updateV2Market() { pv2Manual_('market'); }
function rebuildV2Ledger() { pv2Manual_('cached'); }
function scheduledPortfolioV2() {
  console.log(pv2Run_(SpreadsheetApp.openById(PV2_ID_),'all'));
}
function pv2Triggers_() {
  return ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='scheduledPortfolioV2');
}
function enableV2Daily() {
  pv2Target_();
  if (!pv2Triggers_().length) ScriptApp.newTrigger('scheduledPortfolioV2').timeBased()
    .atHour(7).everyDays(1).inTimezone('Asia/Shanghai').create();
  SpreadsheetApp.getUi().alert('已启用每日更新，北京时间 07:00 至 08:00 运行。');
}
function disableV2Daily() {
  pv2Target_();
  pv2Triggers_().forEach(t=>ScriptApp.deleteTrigger(t));
  SpreadsheetApp.getUi().alert('当前用户的 V2 每日更新已关闭。');
}
