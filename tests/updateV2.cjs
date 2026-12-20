const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const repo=path.resolve(__dirname,'..');
const ctx=vm.createContext({Date,console,Utilities:{formatDate:d=>new Date(+d+28800000).toISOString().slice(0,10)}});
for(const f of fs.readdirSync(repo).filter(f=>f.endsWith('.gs'))) vm.runInContext(fs.readFileSync(path.join(repo,f),'utf8'),ctx,{filename:f});
const id=vm.runInContext('PV2_ID_',ctx), headers=vm.runInContext('PV2_HEADERS_',ctx);
const day=n=>'2025-01-0'+n;
const rows=[
  ['A','DEPOSIT','',0,1000],['A','BUY','S',10,500],['B','BUY','H',1,100],
  ['B','DIVIDEND','H',0,5],['A','SELL','S',4,240],['B','SELL','H',1,110]
].map(([AccountID,Type,AssetID,Quantity,GrossAmount],i)=>({AccountID,Type,AssetID,Quantity,GrossAmount,
  row:i+2,TransactionID:'T'+i,TradeDate:day(i<3?1:i===5?3:2),Currency:AccountID==='A'?'CNY':'HKD'}));
const data={Accounts:[{AccountID:'A',CashMode:'TRACKED'},{AccountID:'B',CashMode:'EXCLUDED'}],
 Assets:[{AssetID:'S',AssetType:'ETF',Currency:'CNY'},{AssetID:'H',AssetType:'STOCK',Currency:'HKD'}],
 Transactions:rows,Statements:[],Config:[],Prices:[],FX_Rates:[]};
for(const n of [1,2,3]){
 data.FX_Rates.push({Date:day(n),FromCurrency:'HKD',ToCurrency:'CNY',Rate:n===1?0.9:1});
 data.Prices.push({Date:day(n),AssetID:'S',Price:n===1?50:60,Currency:'CNY'},
 {Date:day(n),AssetID:'H',Price:n===1?100:110,Currency:'HKD'});
}
const out=ctx.pv2Daily_(data,day(3));
assert.equal(out.NAV_Daily[0][5],1090);
assert.equal(out.NAV_Daily[1][10],125);
assert.equal(out.NAV_Daily[2][10],0);
assert.equal(out.NAV_Daily[2][5],1100);
assert.equal(out.CashLedger.at(-1)[6],740);
assert.equal(out.Positions.find(p=>p[2]==='H')[18],25);
assert.ok(Math.abs(out.Positions.find(p=>p[2]==='H')[19]-10)<1e-10);
assert.ok(Math.abs(ctx.pv2Xirr_([[1,-100],[366,110]])-.1)<1e-10);
assert.equal(ctx.pv2Xirr_([[1,-100],[1,101]]),'');
assert.throws(()=>ctx.pv2Daily_({...data,Prices:[]},day(3)),/估值/);
assert.throws(()=>ctx.pv2Daily_({...data,Transactions:[]},day(3)),/没有交易/);
const wm={...data,Assets:[{AssetID:'W',Currency:'CNY',AssetType:'WEALTH_MANAGEMENT'}],
 Transactions:[{...rows[1],AccountID:'B',AssetID:'W'}],Prices:[],FX_Rates:[],
 Statements:[{AssetID:'W',AccountID:'B',Quantity:10,StatementDate:day(2),Currency:'CNY',NAV:52,MarketValue:520}]};
ctx.pv2Market_(wm,day(3),false);
const w=ctx.pv2Daily_(wm,day(3));
assert.equal(w.NAV_Daily[0][15],'ESTIMATED');
assert.equal(w.NAV_Daily[1][2],520);
assert.equal(w.NAV_Daily[2][15],'CARRIED');
ctx.pv2Audit_(wm,w,day(3),[]);
assert.equal(w.Checks.length,0);
const sheets=Object.keys(headers);
const ss={getId:()=>id,getSheetByName:name=>({getSheetId:()=>sheets.indexOf(name),getMaxRows:()=>5,
  getLastRow:()=>name==='Transactions'?7:10})};
let calls=0;
ctx.Sheets={Spreadsheets:{batchUpdate:({requests},target)=>{
  calls++;assert.equal(target,id);
  const updates=requests.filter(r=>r.updateCells).map(r=>r.updateCells);
  for(const r of updates) {
    const name=sheets[r.range.sheetId];
    assert.ok(!['Accounts','Assets','Statements'].includes(name));
    if(name==='Transactions') assert.equal(r.range.startColumnIndex,14);
  }
  assert.ok(requests.some(r=>r.appendDimension));
}}};
ctx.pv2Publish_(ss,data,out,new Date());
assert.equal(calls,1);
assert.throws(()=>ctx.pv2Publish_({getId:()=>''},data,out,new Date()),/目标/);
ctx.pv2History_=()=>({prices:[],fx:[],missing:[]});
ctx.pv2Market_(data,day(3),true);
ctx.pv2Market_(data,day(3),true);
assert.equal(data.Prices.length,6);
assert.equal(data.FX_Rates.length,3);
let releases=0;
ctx.LockService={getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>releases++})};
ctx.pv2Input_=()=>({Transactions:[]});
assert.match(ctx.pv2Run_(ss,'all'),/暂无/);
assert.equal(releases,1);
assert.equal(calls,1);
console.log('Daily NAV, attribution, cash, XIRR, statement, cache and atomic publish tests passed');

ctx.SpreadsheetApp={flush(){}};
let reads=0;
ctx.pv2Input_=()=>++reads===1 ? structuredClone(data) : {...data,Accounts:[]};
assert.throws(()=>ctx.pv2Run_(ss,'market'),/输入已变动/);
assert.equal(calls,1);
assert.equal(releases,2);
ctx.pv2Input_=()=>structuredClone(data);
assert.match(ctx.pv2Run_(ss,'cached'),/更新完成/);
assert.equal(calls,2);
ctx.pv2Input_=()=>({...structuredClone(data),Transactions:[...rows,rows[0]]});
assert.throws(()=>ctx.pv2Run_(ss,'cached'),/重复/);
assert.equal(calls,2);
const old=wm.Statements;
wm.Statements=[];
ctx.pv2Market_(wm,day(3),false);
assert.equal(wm.Prices.length,0);
wm.Statements=old;
ctx.pv2Market_(wm,day(3),false);
assert.equal(wm.Prices.length,1);
let triggers=[];
ctx.SpreadsheetApp={getActiveSpreadsheet:()=>ss,getUi:()=>({alert(){}})};
ctx.ScriptApp={getProjectTriggers:()=>triggers,deleteTrigger:t=>{triggers=triggers.filter(x=>x!==t)},
 newTrigger:name=>({timeBased(){return this},atHour(){return this},everyDays(){return this},
 inTimezone(){return this},create(){triggers.push({getHandlerFunction:()=>name})}})};
ctx.enableV2Daily();ctx.enableV2Daily();
assert.equal(triggers.length,1);
ctx.disableV2Daily();
assert.equal(triggers.length,0);
console.log('Input changes, failed refresh, cache rebuild and trigger controls passed');

function valueWarnings(expected,tolerance) {
  const audit={Checks:[],Positions:[],NAV_Daily:out.NAV_Daily,
    events:[{AccountID:'A',AssetID:'S',day:day(1),QuantityChange:250765.09000000005}]};
  ctx.pv2Audit_({Config:[{Key:'Tolerance',Value:tolerance}],
    Statements:[{AccountID:'A',AssetID:'S',StatementDate:day(1),MarketValue:expected,NAV:1}]},
    audit,day(1),[]);
  return audit.Checks.length;
}
assert.equal(valueWarnings(250765.08,0.01),0);
assert.equal(valueWarnings(250765.10,0.01),0);
assert.equal(valueWarnings(250765.0799,0.01),1);
assert.equal(valueWarnings(250765.08,0),1);

// A zero-balance statement with an indicative figure must not reprice a later purchase.
const preBuy={...wm,Prices:[{Date:'2024-12-30',AssetID:'W',Currency:'CNY',Price:0.506,Source:'Statement'}],
  Statements:[{AssetID:'W',AccountID:'B',StatementDate:'2024-12-31',ValuationDate:'2024-12-30',
    Currency:'CNY',NAV:0.506,Quantity:0,MarketValue:0},...wm.Statements]};
ctx.pv2Market_(preBuy,day(3),false);
assert.equal(preBuy.Prices.length,1);
const corrected=ctx.pv2Daily_(preBuy,day(3));
assert.equal(corrected.NAV_Daily[0][5],500);
assert.equal(corrected.NAV_Daily[0][14],0);
assert.equal(corrected.NAV_Daily[0][15],'ESTIMATED');
assert.equal(corrected.NAV_Daily[1][5],520);
assert.equal(corrected.NAV_Daily[2][11],20);
console.log('Pre-purchase statement and stale cache regression passed');
