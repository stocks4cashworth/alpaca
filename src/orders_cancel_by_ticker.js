/**
 * Cancels all open Alpaca orders for the ticker in Main!D4.
 * Uses ALPAC_API_KEY_ID, ALPAC_API_SECRET_KEY, and ALPAC_API_ENDPOINT
 * populated by initializeCredentials() in apikeys.js.
 */
function cancelOrdersByTicker() {
  initializeCredentials();

  if (!ALPAC_API_KEY_ID || !ALPAC_API_SECRET_KEY) {
    promptForApiKeys();
    if (!ALPAC_API_KEY_ID || !ALPAC_API_SECRET_KEY) {
      return;
    }
  }

  if (!ALPAC_API_ENDPOINT) {
    throw new Error(
      'ALPAC_API_ENDPOINT is not set. Run "Switch to Paper Trading" or "Switch to Live Trading" from the Alpaca Tools menu.'
    );
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Main');
  if (!sheet) {
    throw new Error('Sheet "Main" not found.');
  }

  const symbol = String(sheet.getRange('D4').getValue() || '')
    .trim()
    .toUpperCase();
  if (!symbol) {
    throw new Error('Cell Main!D4 is empty; enter a ticker symbol first.');
  }

  const baseUrl = String(ALPAC_API_ENDPOINT).replace(/\/+$/, '');
  const headers = {
    'APCA-API-KEY-ID': ALPAC_API_KEY_ID,
    'APCA-API-SECRET-KEY': ALPAC_API_SECRET_KEY,
    Accept: 'application/json',
  };

  // nested=true includes legs of bracket/OCO/OTO orders
  const query = [
    'status=open',
    `symbols=${encodeURIComponent(symbol)}`,
    'limit=500',
    'nested=true',
  ].join('&');

  const listResp = UrlFetchApp.fetch(`${baseUrl}/v2/orders?${query}`, {
    method: 'get',
    headers,
    muteHttpExceptions: true,
  });

  if (listResp.getResponseCode() < 200 || listResp.getResponseCode() >= 300) {
    throw new Error(
      `Failed to fetch open orders (${listResp.getResponseCode()}): ${listResp.getContentText()}`
    );
  }

  const orders = JSON.parse(listResp.getContentText());
  const orderIds = collectOrderIdsForSymbol_(orders, symbol);

  if (orderIds.length === 0) {
    ss.toast(`No open orders for ${symbol}.`, 'Cancel Orders');
    return { symbol, canceled: [], failed: [] };
  }

  const canceled = [];
  const failed = [];

  for (const orderId of orderIds) {
    const delResp = UrlFetchApp.fetch(
      `${baseUrl}/v2/orders/${encodeURIComponent(orderId)}`,
      {
        method: 'delete',
        headers,
        muteHttpExceptions: true,
      }
    );

    const code = delResp.getResponseCode();
    if (code >= 200 && code < 300) {
      canceled.push(orderId);
    } else {
      failed.push({ orderId, status: code, body: delResp.getContentText() });
    }
  }

  Logger.log(
    `Symbol ${symbol}: canceled ${canceled.length}, failed ${failed.length}. ${JSON.stringify(failed)}`
  );
  ss.toast(
    `Canceled ${canceled.length} order(s) for ${symbol}` +
      (failed.length ?` (${failed.length} failed — check Executions log)` : '.'),
    'Cancel Orders'
  );

  if (typeof updateOpenOrdersSheet === 'function') {
    updateOpenOrdersSheet();
  }

  return { symbol, canceled, failed };
}

/**
 * Collects unique order IDs matching targetSymbol, including nested legs.
 */
function collectOrderIdsForSymbol_(orders, targetSymbol) {
  const seen = new Set();
  const ids = [];

  const visit = (order) => {
    if (!order || !order.id) return;
    const orderSymbol = String(order.symbol || '').trim().toUpperCase();
    if (orderSymbol === targetSymbol && !seen.has(order.id)) {
      seen.add(order.id);
      ids.push(order.id);
    }
    if (Array.isArray(order.legs)) {
      order.legs.forEach(visit);
    }
  };

  if (Array.isArray(orders)) {
    orders.forEach(visit);
  }
  return ids;
}
