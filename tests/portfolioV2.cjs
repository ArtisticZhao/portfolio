const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const repo = path.resolve(__dirname, '..');
const ctx = vm.createContext({});
for (const f of fs.readdirSync(repo).filter(f => f.endsWith('.gs'))) {
  vm.runInContext(fs.readFileSync(path.join(repo, f), 'utf8'), ctx, {filename:f});
}
const headers = vm.runInContext('PV2_HEADERS_', ctx);
const id = vm.runInContext('PV2_ID_', ctx);
let accounts = [];
const tabs = ['Dashboard','Holdings','Performance','Allocation',...Object.keys(headers)].map(name => ({
  getName: () => name, getMaxColumns: () => 26, getLastRow: () => accounts.length + 1,
  getRange: r => ({getValues: () => r === 1 ? [headers[name].split(' ')] : accounts})
}));
let active = {getId: () => id, getSheets: () => tabs};
let menu;
ctx.SpreadsheetApp = {getActiveSpreadsheet: () => active,
  getUi: () => ({createMenu(name) {menu = name; return this}, addItem(){return this}, addToUi(){}})};
ctx.onOpen();
assert.equal(menu,'Portfolio V2');
assert.equal(ctx.runDailyPortfolioUpdate, undefined);
assert.equal(ctx.setupPerformanceView, undefined);
assert.equal(ctx.pv2Check_(active).errors.length,0);
accounts = [['A','','','','',''],['A','','','','','EXCLUDED']];
assert.equal(ctx.pv2Check_(active).errors.length,2);
accounts = [['A','','','','','TRACKED'],['B','','','','','EXCLUDED']];
assert.equal(ctx.pv2Check_(active).accounts,2);
tabs.pop();
assert.match(ctx.pv2Check_(active).errors.join(),/Config/);
active = {getId: () => 'legacy'};
assert.throws(() => ctx.pv2Check_(active), /仅允许/);
menu = undefined;
ctx.onOpen();
assert.equal(menu, undefined);
active = null;
ctx.onOpen();
assert.equal(menu, undefined);
const day = '2025-03-05';
const series = v => ({[day]:v,'2025-03-06':0,'2025-03-01':99});
ctx.fetchSinaDailyHistory_ = () => series(1.32);
ctx.fetchTencentHkDailyHistory_ = () => series(9.325);
let batches = [];
ctx.fetchGoogleFinanceHistoryBatch_ = rows => {
  batches.push(rows.length);
  return Object.fromEntries(rows.map(r => [r.symbol,series(r.googleSymbol.startsWith('CURRENCY:') ? 7 : 100)]));
};
const assets = [['CN','513520','CNY'],['HK','HKG:6862','HKD'],['US','ABC','USD']]
  .map(([Market,Symbol,Currency]) => ({AssetID:Symbol,Market,Symbol,Currency,AssetType:'ETF'}));
const run = a => ctx.pv2History_(a,day,day);
const out = run([...assets,{AssetID:'WM',AssetType:'WEALTH_MANAGEMENT',Currency:'USD'}]);
assert.equal(out.prices.length,3);
assert.equal(out.fx.length,2);
assert.equal(out.prices[1][2],9.325);
assert.equal(out.fx[0][2],'CNY');
assert.equal(out.fx[0][3],7);
assert.equal(out.prices[2][2],100);
assert.equal(out.missing.length,0);
assert.throws(() => run([assets[0],assets[0]]), /重复/);
assert.throws(() => run([{...assets[2],Symbol:'"'}]), /无效/);
ctx.fetchSinaDailyHistory_ = () => series(0);
assert.equal(run([assets[0]]).missing[0],'513520');
batches = [];
run(Array.from({length:15},(_,i)=>({...assets[2],AssetID:'A'+i,Symbol:'A'+i})));
assert.deepEqual(batches,[13,3]);
console.log('V2 checks, legacy isolation, price and FX adapters passed');
