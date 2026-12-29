/**
 * Hedgeye RTA -> Alpaca Automated Execution Module (RTA_trade_trigger.gs)
 * Reads messages under Gmail label: hedgeye\rta
 */

const RTA_CONFIG = {
  GMAIL_LABEL: 'hedgeye/rta',          // Escaped backslash for Gmail label "hedgeye\rta"
  DEFAULT_BASE_URL: 'https://paper-api.alpaca.markets', // Fallback if global BASE_URL is undefined
  SPREADSHEET_ID: '',                   // Optional: paste Sheet ID here, or run once manually to auto-capture
  LOG_SHEET_NAME: 'RTA_Executions',
  MAX_POSITION_PCT: 0.02,               // Hard cap: 2% of total portfolio equity per ticker
  CAP_TOTAL_TICKER_EXPOSURE: true,      // Subtracts existing position + open entry order value so total exposure <= 2%
  PARTIAL_CLOSE_PCT: 0.50,              // Fraction to cover/trim on "cover-SOME" / trim alerts (0.50 = 50%)
  MAX_ALERT_AGE_MINUTES: 15,            // Skip alerts older than 15 mins to avoid chasing stale prices
  TIME_IN_FORCE: 'day',                 // 'day' or 'gtc'
  EXTENDED_HOURS: false,                // Set true to allow pre/post-market limit execution
  DRY_RUN: true                         // Keep true for initial verification; set false to submit live/paper orders
};

const RTA_LOG_BUFFER_ = [];

/**
 * Main entry point — attach to a 1-minute time-driven trigger in Apps Script.
 */
function processHedgeyeRtaEmails() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    console.warn('Another instance of processHedgeyeRtaEmails is already running.');
    return;
  }

  try {
    // 1. Load credentials from existing project globals / initializeCredentials()
    if (typeof initializeCredentials === 'function') {
      initializeCredentials();
    }
    const props = PropertiesService.getScriptProperties();

    const apiKey = (typeof ALPAC_API_KEY_ID !== 'undefined' && ALPAC_API_KEY_ID)
      || (typeof ALPACA_API_KEY_ID !== 'undefined' && ALPACA_API_KEY_ID)
      || props.getProperty('ALPAC_API_KEY_ID')
      || props.getProperty('ALPACA_API_KEY_ID');

    const apiSecret = (typeof ALPAC_API_SECRET_KEY !== 'undefined' && ALPAC_API_SECRET_KEY)
      || (typeof ALPACA_API_SECRET_KEY !== 'undefined' && ALPACA_API_SECRET_KEY)
      || props.getProperty('ALPAC_API_SECRET_KEY')
      || props.getProperty('ALPACA_API_SECRET_KEY');

    const baseUrl = (typeof BASE_URL !== 'undefined' && BASE_URL)
      || (typeof ALPACA_BASE_URL !== 'undefined' && ALPACA_BASE_URL)
      || RTA_CONFIG.DEFAULT_BASE_URL;

    if (!apiKey || !apiSecret) {
      throw new Error('Missing Alpaca API credentials (checked global constants and ScriptProperties).');
    }

    // 2. Locate Gmail label
    const label = GmailApp.getUserLabelByName(RTA_CONFIG.GMAIL_LABEL);
    if (!label) {
      console.error(`Gmail label "${RTA_CONFIG.GMAIL_LABEL}" not found.`);
      return;
    }

    // 3. Process the 15 most recent threads under hedgeye\rta
    const threads = label.getThreads(0, 15);
    const now = new Date();

    for (const thread of threads) {
      const messages = thread.getMessages();

      for (const msg of messages) {
        const msgId = msg.getId();
        const propKey = `RTA_DONE_${msgId}`;

        // Skip already processed message IDs
        if (props.getProperty(propKey)) continue;

        const msgDate = msg.getDate();
        const ageMinutes = (now.getTime() - msgDate.getTime()) / 60000;
        const subject = msg.getSubject();
        const plainBody = msg.getPlainBody();

        const signal = parseHedgeyeRta_(plainBody, subject);

        if (!signal) {
          logRtaExecution_(msgDate, msgId, null, {
            status: 'IGNORED',
            reason: 'No actionable Hedgeye RTA signal matched'
          });
          props.setProperty(propKey, now.toISOString());
          continue;
        }

        if (ageMinutes > RTA_CONFIG.MAX_ALERT_AGE_MINUTES) {
          logRtaExecution_(msgDate, msgId, signal, {
            status: 'SKIPPED_STALE',
            reason: `Alert is ${ageMinutes.toFixed(1)} mins old (max ${RTA_CONFIG.MAX_ALERT_AGE_MINUTES})`
          });
          props.setProperty(propKey, now.toISOString());
          continue;
        }

        const result = executeRtaSignal_(signal, apiKey, apiSecret, baseUrl);
        logRtaExecution_(msgDate, msgId, signal, result);

        // Mark processed unless a transient 5xx/network error occurred
        if (result.status !== 'RETRY_ERROR') {
          props.setProperty(propKey, now.toISOString());
        }
      }
    }

    // 4. Write all queued execution logs to Google Sheets in one atomic batch
    flushRtaLogs_();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Parses Hedgeye RTA email subject/body into a structured trade intent.
 * Handles:
 *   "short  BUY SIGNAL - COVERING SHORT SYK $296.09"
 *   "long   BUY SIGNAL AAPL $225.50"
 *   "long   SELL SIGNAL - SELLING LONG NVDA $140.00"
 *   "short  SELL SIGNAL - SHORTING TSLA $410.00"
 */
function parseHedgeyeRta_(body, subject) {
  const combined = `${subject || ''}\n${body || ''}`.replace(/\r\n/g, '\n');

  const regex = /\b(long|short)\s+(BUY|SELL)\s+SIGNAL(?:\s*-\s*([A-Z\s]+?))?\s+([A-Z]{1,5})\s+\$(\d+(?:\.\d{1,4})?)/i;
  const match = combined.match(regex);

  if (!match) return null;

  const book = match[1].toLowerCase();                      // 'long' | 'short'
  const side = match[2].toLowerCase();                      // 'buy' | 'sell'
  const descriptor = (match[3] || '').trim().toUpperCase(); // e.g., 'COVERING SHORT'
  const symbol = match[4].toUpperCase();
  const limitPrice = parseFloat(match[5]);

  let intent = 'UNKNOWN';
  if (book === 'long' && side === 'buy') intent = 'OPEN_LONG';
  else if (book === 'long' && side === 'sell') intent = 'TRIM_LONG';
  else if (book === 'short' && side === 'sell') intent = 'OPEN_SHORT';
  else if (book === 'short' && side === 'buy') intent = 'COVER_SHORT';

  return { book, side, descriptor, intent, symbol, limitPrice };
}

/**
 * Validates account equity, open positions, and resting orders, then routes to Alpaca.
 */
function executeRtaSignal_(signal, apiKey, apiSecret, baseUrl) {
  const headers = {
    'APCA-API-KEY-ID': apiKey,
    'APCA-API-SECRET-KEY': apiSecret
  };

  let qty = 0;

  if (signal.intent === 'OPEN_LONG' || signal.intent === 'OPEN_SHORT') {
    const acctRes = fetchAlpacaJson_(`${baseUrl}/v2/account`, 'get', headers);
    if (!acctRes.ok || !acctRes.data) {
      return { status: 'RETRY_ERROR', reason: `Failed to fetch Alpaca account equity (HTTP ${acctRes.code})` };
    }

    const portfolioEquity = parseFloat(acctRes.data.equity || acctRes.data.portfolio_value || 0);
    const buyingPower = parseFloat(acctRes.data.buying_power || 0);

    if (portfolioEquity <= 0) {
      return { status: 'SKIPPED', reason: 'Account equity is $0 or unavailable' };
    }

    const maxTickerBudget = portfolioEquity * RTA_CONFIG.MAX_POSITION_PCT;
    let remainingBudget = maxTickerBudget;

    // Subtract existing position value + open entry orders on this ticker so total weight stays <= 2%
    if (RTA_CONFIG.CAP_TOTAL_TICKER_EXPOSURE) {
      let existingExposure = 0;

      const existingPos = fetchAlpacaJson_(`${baseUrl}/v2/positions/${encodeURIComponent(signal.symbol)}`, 'get', headers);
      if (existingPos.ok && existingPos.data) {
        existingExposure += Math.abs(parseFloat(existingPos.data.market_value || 0));
      }

      const openOrders = fetchAlpacaJson_(
        `${baseUrl}/v2/orders?status=open&symbols=${encodeURIComponent(signal.symbol)}`,
        'get',
        headers
      );
      if (openOrders.ok && Array.isArray(openOrders.data)) {
        for (const o of openOrders.data) {
          if (o.side === signal.side) {
            const openShares = Math.max(0, parseFloat(o.qty || 0) - parseFloat(o.filled_qty || 0));
            const orderPrice = parseFloat(o.limit_price || signal.limitPrice);
            existingExposure += openShares * orderPrice;
          }
        }
      }

      remainingBudget = Math.max(0, maxTickerBudget - existingExposure);
      if (remainingBudget < signal.limitPrice) {
        return {
          status: 'SKIPPED',
          reason: `${signal.symbol} exposure already $${existingExposure.toFixed(2)} (max 2% = $${maxTickerBudget.toFixed(2)})`
        };
      }
    }

    const usableDollars = Math.min(remainingBudget, buyingPower * 0.98);
    qty = Math.floor(usableDollars / signal.limitPrice);

    if (qty < 1) {
      return {
        status: 'SKIPPED',
        reason: `Limit price $${signal.limitPrice} exceeds available 2% allocation ($${usableDollars.toFixed(2)} of $${portfolioEquity.toFixed(2)})`
      };
    }
  } else if (signal.intent === 'COVER_SHORT' || signal.intent === 'TRIM_LONG') {
    const pos = fetchAlpacaJson_(`${baseUrl}/v2/positions/${encodeURIComponent(signal.symbol)}`, 'get', headers);
    if (!pos.ok || !pos.data) {
      return { status: 'SKIPPED', reason: `No open position in ${signal.symbol} to ${signal.intent}` };
    }

    const currentQty = parseFloat(pos.data.qty);
    if (signal.intent === 'COVER_SHORT' && currentQty >= 0) {
      return { status: 'SKIPPED', reason: `Expected short in ${signal.symbol}, current qty is ${currentQty}` };
    }
    if (signal.intent === 'TRIM_LONG' && currentQty <= 0) {
      return { status: 'SKIPPED', reason: `Expected long in ${signal.symbol}, current qty is ${currentQty}` };
    }

    // Check if open exit orders already lock up shares
    const openOrders = fetchAlpacaJson_(
      `${baseUrl}/v2/orders?status=open&symbols=${encodeURIComponent(signal.symbol)}`,
      'get',
      headers
    );
    const heldQty = (openOrders.ok && Array.isArray(openOrders.data))
      ? openOrders.data
          .filter(o => o.side === signal.side)
          .reduce((sum, o) => sum + Math.max(0, parseFloat(o.qty || 0) - parseFloat(o.filled_qty || 0)), 0)
      : 0;

    const availableQty = Math.abs(currentQty) - heldQty;
    if (availableQty < 1) {
      return {
        status: 'SKIPPED',
        reason: `All ${Math.abs(currentQty)} shares of ${signal.symbol} are tied up in open ${signal.side} orders`
      };
    }

    qty = Math.min(availableQty, Math.max(1, Math.floor(Math.abs(currentQty) * RTA_CONFIG.PARTIAL_CLOSE_PCT)));
  } else {
    return { status: 'SKIPPED', reason: `Unmapped intent: ${signal.intent}` };
  }

  const formattedPrice = signal.limitPrice >= 1
    ? signal.limitPrice.toFixed(2)
    : signal.limitPrice.toFixed(4);

  const payload = {
    symbol: signal.symbol,
    qty: qty.toString(),
    side: signal.side,
    type: 'limit',
    time_in_force: RTA_CONFIG.TIME_IN_FORCE,
    limit_price: formattedPrice,
    extended_hours: RTA_CONFIG.EXTENDED_HOURS,
    client_order_id: `rta_${signal.symbol}_${signal.intent}_${Date.now()}`
  };

  if (RTA_CONFIG.DRY_RUN) {
    return { status: 'DRY_RUN', qty, limitPrice: formattedPrice, payload };
  }

  const orderRes = fetchAlpacaJson_(`${baseUrl}/v2/orders`, 'post', headers, payload);
  if (orderRes.ok) {
    return { status: 'SUBMITTED', orderId: orderRes.data.id, qty, limitPrice: formattedPrice };
  }

  return {
    status: orderRes.code >= 500 ? 'RETRY_ERROR' : 'API_ERROR',
    code: orderRes.code,
    reason: JSON.stringify(orderRes.data)
  };
}

/**
 * Helper for Alpaca HTTP requests with safe JSON parsing.
 */
function fetchAlpacaJson_(url, method, headers, payloadObj) {
  const options = {
    method,
    headers,
    muteHttpExceptions: true
  };
  if (payloadObj) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(payloadObj);
  }

  const res = UrlFetchApp.fetch(url, options);
  const code = res.getResponseCode();
  let data = null;
  try {
    data = JSON.parse(res.getContentText());
  } catch (e) {
    data = res.getContentText();
  }
  return { ok: code >= 200 && code < 300, code, data };
}

/**
 * Buffers an execution log row in memory during the script run.
 */
function logRtaExecution_(msgDate, msgId, signal, result) {
  console.log(JSON.stringify({ msgDate, msgId, signal, result }));
  RTA_LOG_BUFFER_.push([
    new Date(),
    msgDate,
    msgId,
    signal ? signal.intent : '',
    signal ? signal.symbol : '',
    signal ? signal.side : '',
    result.qty || '',
    result.limitPrice || (signal ? signal.limitPrice : ''),
    result.status,
    result.orderId || result.reason || ''
  ]);
}

/**
 * Flushes buffered execution logs to Google Sheets using an explicit Spreadsheet ID
 * so background time-driven triggers always log reliably.
 */
function flushRtaLogs_() {
  if (RTA_LOG_BUFFER_.length === 0) return;

  try {
    const props = PropertiesService.getScriptProperties();
    let ssId = RTA_CONFIG.SPREADSHEET_ID || props.getProperty('RTA_LOG_SPREADSHEET_ID');

    // Auto-capture and persist the bound Spreadsheet ID when run interactively
    if (!ssId) {
      const activeSs = SpreadsheetApp.getActiveSpreadsheet();
      if (activeSs) {
        ssId = activeSs.getId();
        props.setProperty('RTA_LOG_SPREADSHEET_ID', ssId);
      }
    }

    if (!ssId) {
      console.error('RTA Logging Warning: No SPREADSHEET_ID found. Paste your Sheet ID into RTA_CONFIG.SPREADSHEET_ID.');
      return;
    }

    const ss = SpreadsheetApp.openById(ssId);
    let sheet = ss.getSheetByName(RTA_CONFIG.LOG_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(RTA_CONFIG.LOG_SHEET_NAME);
      sheet.appendRow([
        'Processed At', 'Email Timestamp', 'Message ID', 'Intent',
        'Symbol', 'Side', 'Qty', 'Limit Price', 'Status', 'Order ID / Details'
      ]);
      sheet.setFrozenRows(1);
    }

    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, RTA_LOG_BUFFER_.length, RTA_LOG_BUFFER_[0].length)
         .setValues(RTA_LOG_BUFFER_);
    SpreadsheetApp.flush();
  } catch (err) {
    console.error('Failed to flush RTA logs to sheet: ' + err.message);
  } finally {
    RTA_LOG_BUFFER_.length = 0;
  }
}

/**
 * Utility helper: clears stored RTA_DONE_* keys so existing emails can be re-evaluated.
 */
function resetRtaProcessedHistory() {
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties();
  let count = 0;
  for (const key in all) {
    if (key.startsWith('RTA_DONE_')) {
      props.deleteProperty(key);
      count++;
    }
  }
  console.log(`Cleared ${count} processed RTA message markers.`);
}
