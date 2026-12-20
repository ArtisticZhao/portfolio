// Calendar keys use the workbook timezone. Numeric output dates are Sheets serials.
function pv2Day_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Shanghai', 'yyyy-MM-dd');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v) || !Number.isFinite(Date.parse(v)) ||
      new Date(v).toISOString().slice(0,10) !== v) throw new Error('无效日期 ' + v);
  return v;
}
function pv2Serial_(key) { return Date.parse(key) / 86400000 + 25569; }
function pv2Shift_(key,n) { return new Date(Date.parse(key) + n*86400000).toISOString().slice(0,10); }

// Discount by actual days; leave empty if no bracket or the flows do not determine a rate.
function pv2Xirr_(flows) {
  const entries = flows.filter(x => x[1] !== 0);
  if (entries.length < 2 || entries[0][0] === entries[entries.length-1][0]) return '';
  const npv = x => entries.reduce((v,[d,c]) => v+c*Math.exp(-x*(d-entries[0][0])/365),0);
  let low = -12, high = 12, left = npv(low);
  if (left * npv(high) >= 0) return '';
  for (let i=0; i<70; i++) {
    const mid = (low+high)/2, value = npv(mid);
    if (value === 0) return Math.expm1(mid);
    if (Math.sign(value) === Math.sign(left)) low=mid;
    else high=mid;
  }
  return Math.expm1((low+high)/2);
}

function pv2Daily_(data,today) {
  const book = pv2Ledger_(data.Accounts,data.Assets,data.Transactions,data.FX_Rates);
  if (!book.events.length) throw new Error('没有交易，保留原结果');
  const start = book.events[0].day;
  if (book.events[book.events.length-1].day > today) throw new Error('存在未来交易');
  const assets = new Map(data.Assets.map(a=>[a.AssetID,a]));
  const config = new Map(data.Config.map(c=>[c.Key,c.Value]));
  const quotes = new Map(), rates = new Map();
  function put(map,id,day,value) {
    if (!Number.isFinite(value) || value <= 0) throw new Error('无效估值 ' + id);
    if (!map.has(id)) map.set(id,new Map());
    map.get(id).set(day,value);
  }
  for (const r of data.Prices) {
    if (r.Status === 'MISSING') continue;
    if (assets.has(r.AssetID) && assets.get(r.AssetID).Currency !== r.Currency)
      throw new Error('价格币种冲突 ' + r.AssetID);
    put(quotes,r.AssetID,pv2Day_(r.Date),r.Price);
  }
  for (const r of data.FX_Rates) {
    if (r.ToCurrency === 'CNY' && r.Status !== 'MISSING') put(rates,r.FromCurrency,pv2Day_(r.Date),r.Rate);
  }
  // At the end of each day a series cursor only sees observations available by that date.
  function cursor(map) {
    const series = new Map();
    for (const [k,v] of map) series.set(k,{rows:[...v].sort((a,b)=>a[0].localeCompare(b[0])),i:-1});
    return (k,d) => {
      const s = series.get(k);
      if (!s) return null;
      while (s.i+1<s.rows.length && s.rows[s.i+1][0]<=d) s.i++;
      return s.rows[s.i];
    };
  }
  const price = cursor(quotes), fx = cursor(rates);
  const out = {Positions:[],CashLedger:[],NAV_Daily:[],PnL_Daily:[],Checks:[],events:book.events};
  const states = new Map(), flows = [];
  let prior=0, cumulative=0, index=1, peak=1, next=0;
  for (let day=start;day<=today;day=pv2Shift_(day,1)) {
    const date=pv2Serial_(day);
    let incoming=0,outgoing=0,securities=0,wm=0,other=0,cash=0,attributed=0;
    const flags=new Set();
    function rate(ccy) {
      if (ccy==='CNY') return 1;
      const r=fx(ccy,day);
      if (!r) throw new Error(day+' 缺汇率 '+ccy);
      if (date-pv2Serial_(r[0])>Number(config.get('DailyPriceAge')||5)) flags.add('STALE_FX');
      return r[1];
    }
    function state(e,asset,kind) {
      const key=JSON.stringify([e.AccountID,asset,kind,e.Currency]);
      if (!states.has(key)) states.set(key,{account:e.AccountID,asset,kind,ccy:e.Currency,
        qty:0,basis:0,avg:0,real:0,income:0,oldValue:0,oldRate:0,oldReal:0,oldIncome:0,
        oldFloat:0,cum:0,exchange:0,fees:0,tax:0,changed:false});
      return states.get(key);
    }
    while (next<book.events.length && book.events[next].day===day) {
      const e=book.events[next++];
      incoming+=Math.max(0,e.ExternalFlowCNY);
      outgoing+=Math.max(0,-e.ExternalFlowCNY);
      if (e.tracked) {
        const c=state(e,'CASH_'+e.Currency,'cash');
        out.CashLedger.push([date,c.account,c.ccy,e.TransactionID,c.qty,e.NetCashFlow,e.balance,
          e.FXRate,e.balance*e.FXRate,e.Source||'','FINAL']);
        c.qty=c.basis=e.balance;
        c.avg=1;
        c.changed=true;
      }
      if (!e.position && !['TAX','FEE'].includes(e.Type)) continue;
      const s=state(e,e.AssetID||'',e.position?'security':'expense');
      if (e.position) {
        const p=e.position;
        s.qty=p.Quantity; s.basis=p.TotalCost; s.avg=p.AvgCost;
        s.real=p.RealizedPnL; s.income=p.Income;
      } else s.real+=e.NetCashFlow;
      s.fees+=(e.Fee||0)+(e.OtherCost||0)+(e.Type==='FEE'?e.GrossAmount:0);
      s.tax+=(e.Tax||0)+(e.Type==='TAX'?e.GrossAmount:0);
      s.changed=true;
    }
    for (const s of states.values()) {
      if (!s.qty && !s.changed && day!==today) continue;
      const a=assets.get(s.asset)||{};
      const isCash=s.kind==='cash';
      const isWM=['WEALTH_MANAGEMENT','DEPOSIT'].includes(a.AssetType)||a.PriceSource==='STATEMENT';
      const r=s.qty||s.changed?rate(s.ccy):s.oldRate;
      let unit=isCash?1:'', observed=isCash?date:'', status='FINAL';
      if (s.qty && !isCash) {
        const q=price(s.asset,day);
        if (!q) {
          if (!isWM || day===today) throw new Error(day+' 缺少估值 '+s.asset);
          unit=s.avg; status='ESTIMATED';
        } else {
          unit=q[1]; observed=pv2Serial_(q[0]);
          const age=Number(isWM?config.get('MonthlyPriceAge')||45:config.get('DailyPriceAge')||5);
          if (date-observed>age) status='STALE';
          else if (date!==observed) status='CARRIED';
        }
        if (status!=='FINAL') flags.add(status);
      }
      const value=unit*s.qty, market=value*r, unreal=value-s.basis;
      const real=s.real-s.oldReal, income=s.income-s.oldIncome, delta=unreal-s.oldFloat;
      const gain=(real+income+delta)*r, exchange=s.oldValue*(r-s.oldRate);
      s.cum+=gain+exchange; s.exchange+=exchange; attributed+=gain+exchange;
      if (isCash) cash+=market;
      else if (isWM) wm+=market;
      else if (['ETF','STOCK'].includes(a.AssetType)) securities+=market;
      else other+=market;
      if (s.qty || s.changed) out.PnL_Daily.push([date,s.account,s.asset,s.ccy,real,delta,income,
        s.fees,s.tax,gain,exchange,gain+exchange,status]);
      if (day===today && s.kind!=='expense') out.Positions.push([date,s.account,s.asset,s.ccy,
        s.qty?'OPEN':'CLOSED',s.qty,s.avg,s.basis,unit,observed,value,unreal,s.basis?unreal/s.basis:'',
        s.real,s.income,s.real+s.income+unreal,r,market,s.cum,s.exchange,'',status]);
      s.oldValue=value; s.oldRate=r; s.oldReal=s.real; s.oldIncome=s.income; s.oldFloat=unreal;
      s.fees=s.tax=0; s.changed=false;
    }
    const total=securities+wm+other+cash, net=incoming-outgoing, pnl=total-prior-net;
    if (!Number.isFinite(pnl) || Math.abs(pnl-attributed)>0.005) throw new Error(day+' 盈亏归因不平');
    const ret=prior+incoming>0?pnl/(prior+incoming):'';
    if (ret!=='') index*=1+ret;
    peak=Math.max(peak,index);
    cumulative+=net;
    out.NAV_Daily.push([date,securities,wm,other,cash,total,incoming,outgoing,net,cumulative,pnl,
      total-cumulative,ret,index,index/peak-1,[...flags].join(',')||'FINAL']);
    if (net || day===today) flows.push([date,(day===today?total:0)-net]);
    prior=total;
  }
  for (const p of out.Positions) p[20]=prior?p[17]/prior:'';
  out.xirr=pv2Xirr_(flows);
  return out;
}
