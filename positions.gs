/**
 * Update LastPrice in Positions sheet by fetching latest prices.
 * @param {Spreadsheet} spreadsheet
 */
function updatePositionsPrices_(spreadsheet) {
  const sheet = spreadsheet.getSheetByName("Positions");
  if (!sheet) {
    throw new Error('Sheet "Positions" not found');
  }

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return;

  const header = data[0];
  const col = name => header.indexOf(name);

  const iMarket = col("Market");
  const iName = col("Name");
  const iSymbol = col("Symbol");
  const iStatus = col("Status");
  const iQty = col("PositionQty");
  const iLastPrice = col("LastPrice");

  const cnAssets = [];
  const hkAssets = [];
  const googleAssets = [];

  for (let i = 1; i < data.length; i++) {
    const symbol = data[i][iSymbol];
    const market = data[i][iMarket];
    const status = iStatus >= 0 ? String(data[i][iStatus] || "").trim().toUpperCase() : "OPEN";
    const qty = iQty >= 0 ? (Number(data[i][iQty]) || 0) : 0;
    if (!symbol || !market) continue;
    if (status === "CLOSED" || qty <= 0) continue;

    if (market === "CN") {
      cnAssets.push({ symbol: symbol, row: i + 1 });
    } else if (market === "HK") {
      hkAssets.push({ symbol: symbol, row: i + 1 });
    } else if (market === "US") {
      googleAssets.push({ symbol: symbol, row: i + 1 });
    }
  }

  // Fetch prices. HK comes from Tencent; GOOGLEFINANCE is only a fallback
  // for symbols Tencent did not return (it rounds to 2 decimals).
  const cnPrices = fetchFromSina_(cnAssets);
  const hkPrices = fetchFromTencentHk_(hkAssets);
  hkAssets.filter(a => !hkPrices[a.symbol]).forEach(a => {
    Logger.log(`Tencent has no quote for ${a.symbol}, falling back to GOOGLEFINANCE.`);
    googleAssets.push(a);
  });
  const googlePrices = fetchFromGoogle_(googleAssets);

  // Write back prices
  cnAssets.forEach(a => {
    const item = cnPrices[a.symbol];
    if (item && item.price > 0) {
      sheet.getRange(a.row, iLastPrice + 1).setValue(item.price);
    }
    if (item && item.name) {
      sheet.getRange(a.row, iName + 1).setValue(item.name);
    }
  });

  hkAssets.filter(a => hkPrices[a.symbol]).forEach(a => {
    const item = hkPrices[a.symbol];
    sheet.getRange(a.row, iLastPrice + 1).setValue(item.price);
    if (item.name) {
      sheet.getRange(a.row, iName + 1).setValue(item.name);
    }
  });

  googleAssets.forEach(a => {
    const item = googlePrices[a.symbol];
    if (item && item.price > 0) {
      sheet.getRange(a.row, iLastPrice + 1).setValue(item.price);
    }
    if (item && item.name) {
      sheet.getRange(a.row, iName + 1).setValue(item.name);
    }
  });

  const symbolInfoMap = {};
  Object.assign(symbolInfoMap, cnPrices);
  Object.assign(symbolInfoMap, googlePrices);
  Object.assign(symbolInfoMap, hkPrices);
  return symbolInfoMap;
}

// Positions columns the script writes; every other column is formula-driven
// and left empty, as in fillPositionsFromTrades_.
const POSITIONS_SCRIPT_COLUMNS_ = [
  "Name", "Symbol", "Status", "PositionQty", "AvgCost", "TotalCost", "LastPrice", "RealizedPnL"
];

/**
 * Reorder Positions rows: CLOSED first, then open positions by Weight
 * descending. Run after updatePositionsPrices_ so Weight reflects today's
 * prices.
 * @param {Spreadsheet} spreadsheet
 */
function sortPositionsRows_(spreadsheet) {
  const sheet = spreadsheet.getSheetByName("Positions");
  if (!sheet) {
    throw new Error('Sheet "Positions" not found');
  }

  // Same layout as fillPositionsFromTrades_: header in row 1, data from row 3.
  const data = sheet.getDataRange().getValues();
  if (data.length < 4) return;

  const header = data[0];
  const col = name => header.indexOf(name);
  const iSymbol = col("Symbol");
  const iStatus = col("Status");
  const iQty = col("PositionQty");
  const iWeight = col("Weight") >= 0 ? col("Weight") : col("MarketValue");
  const keep = POSITIONS_SCRIPT_COLUMNS_.map(col).filter(i => i >= 0);

  const isClosed = row =>
    String(row[iStatus] || "").trim().toUpperCase() === "CLOSED" || !(Number(row[iQty]) > 0);
  const weight = row => iWeight >= 0 ? (Number(row[iWeight]) || 0) : 0;

  const rows = data.slice(2).filter(row => row[iSymbol]);
  if (rows.length < 2) return;
  rows.sort((a, b) => {
    const ca = isClosed(a), cb = isClosed(b);
    if (ca !== cb) return ca ? -1 : 1;
    if (!ca && weight(a) !== weight(b)) return weight(b) - weight(a);
    return String(a[iSymbol]) < String(b[iSymbol]) ? -1 : 1;
  });

  const out = rows.map(row => header.map((_, i) => keep.indexOf(i) >= 0 ? row[i] : ""));
  sheet.getRange(3, 1, out.length, header.length).setValues(out);
}

// Daily PnL columns appended to the right of Positions.
const POSITIONS_DAILY_PNL_HEADERS_ = ["日期", "当日盈亏%", "当日盈亏", "当日盈亏(CNY)"];

// Exchange timezone and regular session (close incl. HK closing auction),
// used to tell which session the latest quote belongs to and whether it is
// still moving.
const MARKET_SESSIONS_ = {
  CN: { tz: "Asia/Shanghai", open: "09:30", close: "15:00" },
  HK: { tz: "Asia/Hong_Kong", open: "09:30", close: "16:10" },
  US: { tz: "America/New_York", open: "09:30", close: "16:00" }
};

/**
 * Session date (exchange-local) the latest quote belongs to.
 *
 * By the clock it is today once today's session has opened, else the
 * previous weekday (so Saturday -> Friday). A reported quote date earlier
 * than that means the market was closed on that day (holiday) and wins.
 * GOOGLEFINANCE's tradetime may be in Beijing wall time rather than the
 * exchange's; Beijing is never behind HK/US, so taking the earlier of the
 * two is right either way.
 *
 * @param {string} quoteDateKey date reported by the source, or ""
 * @param {boolean} quoteDateIsLocal true when the source reports the
 *   exchange-local session date (Sina), which is then used as is
 */
function resolveSessionDateKey_(market, quoteDateKey, quoteDateIsLocal, localDateKey, localTime) {
  if (quoteDateKey && quoteDateIsLocal) return quoteDateKey;
  const session = MARKET_SESSIONS_[market];
  let clockKey = localDateKey;
  if (!isWeekdayDateKey_(clockKey) || !session || localTime < session.open) {
    do {
      clockKey = addDaysToDateKey_(clockKey, -1);
    } while (!isWeekdayDateKey_(clockKey));
  }
  return quoteDateKey && quoteDateKey < clockKey ? quoteDateKey : clockKey;
}

/**
 * A quote is LIVE when it is from today's session (exchange-local date) and
 * that session has not closed yet.
 */
function isQuoteLive_(market, sessionDateKey, localDateKey, localTime) {
  const session = MARKET_SESSIONS_[market];
  if (!session || !sessionDateKey) return false;
  return sessionDateKey === localDateKey && localTime < session.close;
}

/**
 * Daily PnL of one open position from the previous session's close to the
 * latest price. The CNY figure values both ends at their own FX rate, as
 * NAV_Daily does, so it includes the currency move and the column sums to
 * NAV_Daily's TradingPnL (absent trades that day).
 * @return {Object|null} { pct, pnl, pnlCny }, or null without both prices
 */
function computePositionDailyPnL_(qty, price, prevClose, fxRate, prevFxRate) {
  if (!(qty > 0) || !(price > 0) || !(prevClose > 0) || !fxRate || !prevFxRate) return null;
  return {
    pct: price / prevClose - 1,
    pnl: roundMoney_(qty * (price - prevClose)),
    pnlCny: roundMoney_(qty * (price * fxRate - prevClose * prevFxRate))
  };
}

/**
 * Fill Positions' daily PnL columns (see POSITIONS_DAILY_PNL_HEADERS_) from
 * this run's quotes, adding the headers after the last column if missing.
 * Run after syncCashAndNavHistory_: the previous close and its FX rate come
 * from PriceHistory/FxHistory, the same data NAV_Daily uses, so that
 * PriceHistory already holds yesterday's closes.
 *
 * Date is the quote's session date in exchange-local time, suffixed " LIVE"
 * while that session is open. 当日盈亏 is in the position's currency with a
 * HKD/USD suffix (number format, so the cells stay numeric); CNY has none.
 *
 * @param {Object} symbolInfoMap from updatePositionsPrices_
 * @param {Object} fxMap live rates from getFxToCnyMap_
 */
function fillPositionsDailyPnL_(spreadsheet, symbolInfoMap, fxMap) {
  const sheet = spreadsheet.getSheetByName("Positions");
  if (!sheet) {
    throw new Error('Sheet "Positions" not found');
  }

  const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  POSITIONS_DAILY_PNL_HEADERS_.forEach(name => {
    if (header.indexOf(name) >= 0) return;
    header.push(name);
    sheet.getRange(1, header.length).setValue(name);
  });

  // Same layout as fillPositionsFromTrades_: data from row 3.
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;
  const data = sheet.getRange(3, 1, lastRow - 2, header.length).getValues();

  const col = name => header.indexOf(name);
  const iSymbol = col("Symbol");
  const iQty = col("PositionQty");
  const iCurrency = col("Currency");
  const [iDate, iPct, iPnl, iPnlCny] = POSITIONS_DAILY_PNL_HEADERS_.map(col);

  const now = new Date();
  const localNow = {};
  Object.keys(MARKET_SESSIONS_).forEach(market => {
    const tz = MARKET_SESSIONS_[market].tz;
    localNow[market] = {
      dateKey: Utilities.formatDate(now, tz, "yyyy-MM-dd"),
      time: Utilities.formatDate(now, tz, "HH:mm")
    };
  });

  const priceLookup = makeHistoricalPriceLookup_(loadPriceHistoryMap_(spreadsheet));
  const historicalFx = makeHistoricalFxLookup_(loadFxHistoryMap_(spreadsheet));
  const prevFxLookup = (currency, dateKey) => {
    try {
      return historicalFx(currency, dateKey);
    } catch (e) {
      return 0;
    }
  };

  const info = symbolInfoMap || {};
  const blank = { date: "", pct: "", pnl: "", pnlCny: "", format: "#,##0.00" };
  const out = data.map(row => {
    const symbol = normalizeSymbol_(row[iSymbol]);
    const quote = info[symbol] || info[row[iSymbol]];
    const market = inferMarketFromSymbol_(symbol);
    const local = localNow[market];
    if (!quote || !local) return blank;

    const currency = String(row[iCurrency] || "").trim().toUpperCase() ||
      inferCurrencyFromSymbol_(symbol);
    const sessionKey = resolveSessionDateKey_(
      market, quote.quoteDate, !!quote.quoteDateIsLocal, local.dateKey, local.time
    );
    const prevKey = addDaysToDateKey_(sessionKey, -1);
    // Latest cached close before the session (skips holidays); the quote's
    // own previous close (Sina/Tencent) only if the cache has nothing yet.
    const prevClose = priceLookup(symbol, prevKey).price || quote.prevClose || 0;
    const result = computePositionDailyPnL_(
      Number(row[iQty]) || 0,
      quote.price,
      prevClose,
      currency === "CNY" ? 1 : (fxMap || {})[currency],
      currency === "CNY" ? 1 : prevFxLookup(currency, prevKey)
    );
    if (!result) return blank;

    const live = isQuoteLive_(market, sessionKey, local.dateKey, local.time);
    return {
      date: sessionKey + (live ? " LIVE" : ""),
      pct: result.pct,
      pnl: result.pnl,
      pnlCny: result.pnlCny,
      format: currency === "CNY" ? "#,##0.00" : `#,##0.00"${currency}"`
    };
  });

  const column = i => sheet.getRange(3, i + 1, out.length, 1);
  // Typed Table columns reject number formats; the values are still right.
  const tryFormat = (fn, label) => {
    try {
      fn();
      return true;
    } catch (e) {
      Logger.log(`Positions ${label}: number format not applied (${e.message}).`);
      return false;
    }
  };

  tryFormat(() => column(iDate).setNumberFormat("@"), "日期");
  column(iDate).setValues(out.map(r => [r.date]));

  tryFormat(() => column(iPct).setNumberFormat("0.00%"), "当日盈亏%");
  column(iPct).setValues(out.map(r => [r.pct]));

  // Fall back to text ("10.00HKD") if the per-row currency format is refused.
  const formatted = tryFormat(() => column(iPnl).setNumberFormats(out.map(r => [r.format])), "当日盈亏");
  column(iPnl).setValues(out.map(r => {
    if (formatted || r.pnl === "" || r.format === "#,##0.00") return [r.pnl];
    return [r.pnl.toFixed(2) + r.format.match(/"(\w+)"/)[1]];
  }));

  tryFormat(() => column(iPnlCny).setNumberFormat("#,##0.00"), "当日盈亏(CNY)");
  column(iPnlCny).setValues(out.map(r => [r.pnlCny]));
}
