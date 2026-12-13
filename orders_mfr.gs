const MFR_CONFIG = {
  SHEET_NAME: 'mfrdata',
  STATUS_SHEET: 'Main',
  // 0-based column indices matching mfrdata layout
  COL_TICKER: 0,        // Column A
  COL_LOW: 4,           // Column E
  COL_HIGH: 5,          // Column F
  COL_CURRENT_PRICE: 7, // Column H
  COL_MOMENTUM: 17,     // Column R
  COL_TREND: 18,        // Column S

  TIME_IN_FORCE: 'gtc',
  // Offset below range low (in dollars) for stop_limit limit_price (0.00 = exact range low)
  STOP_LIMIT_OFFSET: 0.00,
  // Set true to require Column S trend === 'BULL' for the 50/50 range split (NEUTRAL still triggers its own sell rule)
  REQUIRE_BULL_TREND: false,
  // Cancel existing open sell orders for the ticker before submitting new orders
  CANCEL_EXISTING_SELL_ORDERS: false,
  // Keep true on the first run to inspect payloads in the Executions log
  DRY_RUN: true,
};

function placeMfrRangeOrders() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    throw new Error('Another order script execution is currently running.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mainSheet = ss.getSheetByName(MFR_CONFIG.STATUS_SHEET);
  if (mainSheet) {
    mainSheet.getRange('B1').setValue(MFR_CONFIG.DRY_RUN ? 'Dry Run...' : 'Submitting...');
    mainSheet.getRange('B2').clearContent();
  }

  try {
    const creds = getMfrAlpacaCredentials_();
    if (!creds.keyId || !creds.secretKey) {
      if (mainSheet) {
        mainSheet.getRange('B1').setValue('Key Error');
        mainSheet.getRange('B2').setValue("Run 'Setup API Keys' first.");
      }
      return;
    }

    const rangeMap = loadMfrRanges_(MFR_CONFIG.SHEET_NAME);
    console.log(`Loaded ${rangeMap.size} ticker range row(s) from "${MFR_CONFIG.SHEET_NAME}".`);

    const positions = listPositions() || [];
    const longPositions = positions.filter(p => Number(p.qty) > 0 && p.side === 'long');
    console.log(`Found ${longPositions.length} open long position(s).`);

    const openStatuses = ['new', 'partially_filled', 'pending_cancel', 'accepted'];
    const openOrders = (listOrders() || []).filter(o => openStatuses.indexOf(o.status) !== -1);

    let processedTickers = 0;

    for (const pos of longPositions) {
      const symbol = String(pos.symbol || '').trim().toUpperCase();
      const totalQty = Number(pos.qty);
      const range = rangeMap.get(symbol);

      if (!range) {
        console.log(`SKIP ${symbol}: not found in "${MFR_CONFIG.SHEET_NAME}".`);
        continue;
      }

      const wholeShares = Math.floor(totalQty);
      if (wholeShares < 1) {
        console.log(`SKIP ${symbol}: qty=${totalQty} yields fewer than 1 whole share.`);
        continue;
      }

      // NEUTRAL trend rule: limit sell entire whole-share position at Column H current price
      if (range.trend === 'NEUTRAL') {
        if (!isFinite(range.currentPrice) || range.currentPrice <= 0) {
          console.log(`SKIP ${symbol}: trend=NEUTRAL but invalid Column H price=${range.currentPrice}.`);
          continue;
        }

        const exitPrice = roundPrice_(range.currentPrice);
        console.log(
          `PLAN ${symbol} | NEUTRAL exit | qty=${wholeShares} | limit=${exitPrice} | momentum=${range.momentum}`
        );

        if (MFR_CONFIG.CANCEL_EXISTING_SELL_ORDERS) {
          const symbolSells = openOrders.filter(o => o.symbol === symbol && o.side === 'sell');
          cancelOrders_(creds, symbolSells, symbol);
        }

        const neutralPayload = {
          symbol: symbol,
          qty: String(wholeShares),
          side: 'sell',
          type: 'limit',
          order_class: 'simple',
          time_in_force: MFR_CONFIG.TIME_IN_FORCE,
          limit_price: String(exitPrice),
          client_order_id: buildClientOrderId_(symbol, 'neut'),
        };

        if (MFR_CONFIG.DRY_RUN) {
          console.log(`  [DRY_RUN] neutral limit sell payload: ${JSON.stringify(neutralPayload)}`);
          processedTickers++;
          continue;
        }

        const res = alpacaOrderRequest_(creds, 'POST', '/v2/orders', neutralPayload);
        console.log(`  SUBMITTED neutral limit sell ${symbol}: id=${res.id}, status=${res.status}`);
        processedTickers++;
        continue;
      }

      if (MFR_CONFIG.REQUIRE_BULL_TREND && range.trend !== 'BULL') {
        console.log(`SKIP ${symbol}: trend="${range.trend}" (momentum="${range.momentum}").`);
        continue;
      }

      if (!isFinite(range.low) || !isFinite(range.high) || range.low <= 0 || range.high <= range.low) {
        console.log(`SKIP ${symbol}: invalid range low=${range.low}, high=${range.high}.`);
        continue;
      }

      if (wholeShares < 2) {
        console.log(`SKIP ${symbol}: qty=${totalQty} yields fewer than 2 whole shares to split 50/50.`);
        continue;
      }

      const stopLimitQty = Math.floor(wholeShares / 2);
      const ocoQty = wholeShares - stopLimitQty;

      const rangeLow = roundPrice_(range.low);
      const rangeHigh = roundPrice_(range.high);
      const stopLimitPrice = roundPrice_(Math.max(0.01, range.low - MFR_CONFIG.STOP_LIMIT_OFFSET));

      console.log(
        `PLAN ${symbol} | qty=${wholeShares} (stop_limit=${stopLimitQty}, oco=${ocoQty}) | low=${rangeLow} | high=${rangeHigh} | trend=${range.trend} | momentum=${range.momentum}`
      );

      if (MFR_CONFIG.CANCEL_EXISTING_SELL_ORDERS) {
        const symbolSells = openOrders.filter(o => o.symbol === symbol && o.side === 'sell');
        cancelOrders_(creds, symbolSells, symbol);
      }

      // Leg 1: 50% stop-limit sell at range low
      const stopLimitPayload = {
        symbol: symbol,
        qty: String(stopLimitQty),
        side: 'sell',
        type: 'stop_limit',
        order_class: 'simple',
        time_in_force: MFR_CONFIG.TIME_IN_FORCE,
        stop_price: String(stopLimitPrice),
        limit_price: String(stopLimitPrice),
        client_order_id: buildClientOrderId_(symbol, 'sl'),
      };

      // Leg 2: 50% OCO sell (take profit at range high, stop loss at range low)
      const ocoPayload = {
        symbol: symbol,
        qty: String(ocoQty),
        side: 'sell',
        type: 'limit',
        order_class: 'oco',
        time_in_force: MFR_CONFIG.TIME_IN_FORCE,
        take_profit: {
          limit_price: String(rangeHigh),
        },
        stop_loss: {
          stop_price: String(rangeLow),
          limit_price: String(stopLimitPrice),
        },
        client_order_id: buildClientOrderId_(symbol, 'oco'),
      };

      if (MFR_CONFIG.DRY_RUN) {
        console.log(`  [DRY_RUN] stop_limit payload: ${JSON.stringify(stopLimitPayload)}`);
        console.log(`  [DRY_RUN] oco payload: ${JSON.stringify(ocoPayload)}`);
        processedTickers++;
        continue;
      }

      const res1 = alpacaOrderRequest_(creds, 'POST', '/v2/orders', stopLimitPayload);
      console.log(`  SUBMITTED stop_limit ${symbol}: id=${res1.id}, status=${res1.status}`);

      const res2 = alpacaOrderRequest_(creds, 'POST', '/v2/orders', ocoPayload);
      console.log(`  SUBMITTED oco ${symbol}: id=${res2.id}, status=${res2.status}`);
      processedTickers++;
    }

    if (mainSheet) {
      mainSheet.getRange('B1').setValue(MFR_CONFIG.DRY_RUN ? 'Dry Run Done' : 'Success');
      mainSheet.getRange('B2').setValue(
        `${MFR_CONFIG.DRY_RUN ? 'Planned' : 'Submitted'} orders for ${processedTickers} ticker(s).`
      );
    }

    if (!MFR_CONFIG.DRY_RUN && typeof updateSheet === 'function') {
      updateSheet();
    }
  } catch (err) {
    console.error(`placeMfrRangeOrders failed: ${err.message}\n${err.stack}`);
    if (mainSheet) {
      mainSheet.getRange('B1').setValue('Error');
      mainSheet.getRange('B2').setValue(err.message);
    }
    throw err;
  } finally {
    lock.releaseLock();
  }
}

function getMfrAlpacaCredentials_() {
  if (typeof initializeCredentials === 'function') {
    initializeCredentials();
  }
  const props = PropertiesService.getScriptProperties();
  const keyId = String(
    props.getProperty('ALPACA_KEY') ||
    (typeof ALPAC_API_KEY_ID !== 'undefined' ? ALPAC_API_KEY_ID : '')
  ).trim();
  const secretKey = String(
    props.getProperty('ALPACA_SECRET') ||
    (typeof ALPAC_API_SECRET_KEY !== 'undefined' ? ALPAC_API_SECRET_KEY : '')
  ).trim();
  const baseUrl = keyId.startsWith('PK')
    ? 'https://paper-api.alpaca.markets'
    : 'https://api.alpaca.markets';

  return { keyId, secretKey, baseUrl };
}

function loadMfrRanges_(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`Sheet "${sheetName}" not found.`);
  }

  const values = sheet.getDataRange().getValues();
  const map = new Map();

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const ticker = String(row[MFR_CONFIG.COL_TICKER] || '').trim().toUpperCase();
    if (!ticker) continue;

    map.set(ticker, {
      low: parseNumber_(row[MFR_CONFIG.COL_LOW]),
      high: parseNumber_(row[MFR_CONFIG.COL_HIGH]),
      currentPrice: parseNumber_(row[MFR_CONFIG.COL_CURRENT_PRICE]),
      momentum: String(row[MFR_CONFIG.COL_MOMENTUM] || '').trim(),
      trend: String(row[MFR_CONFIG.COL_TREND] || '').trim().toUpperCase(),
    });
  }
  return map;
}

function cancelOrders_(creds, orders, symbol) {
  for (const order of orders) {
    if (MFR_CONFIG.DRY_RUN) {
      console.log(`  [DRY_RUN] Would cancel open sell order ${order.id} (${order.type}) for ${symbol}`);
      continue;
    }
    alpacaOrderRequest_(creds, 'DELETE', `/v2/orders/${encodeURIComponent(order.id)}`);
    console.log(`  Canceled open sell order ${order.id} for ${symbol}`);
  }
}

function alpacaOrderRequest_(creds, method, path, payload) {
  const options = {
    method: method.toLowerCase(),
    headers: {
      'APCA-API-KEY-ID': creds.keyId,
      'APCA-API-SECRET-KEY': creds.secretKey,
      Accept: 'application/json',
    },
    muteHttpExceptions: true,
  };

  if (payload !== undefined) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(payload);
  }

  const response = UrlFetchApp.fetch(creds.baseUrl + path, options);
  const code = response.getResponseCode();
  const text = response.getContentText();

  if (code < 200 || code >= 300) {
    throw new Error(`Alpaca ${method} ${path} failed (${code}): ${text}`);
  }
  return text ? JSON.parse(text) : null;
}

function parseNumber_(val) {
  if (typeof val === 'number') return val;
  const cleaned = String(val || '').replace(/[$,\s]/g, '');
  return cleaned === '' ? NaN : Number(cleaned);
}

function roundPrice_(price) {
  const decimals = price >= 1 ? 2 : 4;
  return Number(price.toFixed(decimals));
}

function buildClientOrderId_(symbol, tag) {
  const stamp = Utilities.formatDate(new Date(), 'UTC', 'yyyyMMddHHmmss');
  return `mfr_${symbol}_${tag}_${stamp}`.slice(0, 48);
}
