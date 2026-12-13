/**
 * Shared Alpaca REST helper using the globals from apikeys_2.js.
 */
function alpacaRequest_(path, queryParams) {
  initializeCredentials();
  if (!ALPAC_API_KEY_ID || !ALPAC_API_SECRET_KEY) {
    throw new Error("Missing Alpaca API credentials. Run 'Setup API Keys' first.");
  }

  const baseUrl = ALPAC_API_ENDPOINT.replace(/\/$/, "");
  let url = `${baseUrl}${path}`;
  if (queryParams) {
    const qs = Object.entries(queryParams)
      .filter(([, v]) => v !== undefined && v !== null && v !== "")
      .map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(v)}`)
      .join("&");
    if (qs) url += `?${qs}`;
  }

  const res = UrlFetchApp.fetch(url, {
    method: "get",
    headers: {
      "APCA-API-KEY-ID": ALPAC_API_KEY_ID.trim(),
      "APCA-API-SECRET-KEY": ALPAC_API_SECRET_KEY.trim(),
      accept: "application/json"
    },
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  const body = res.getContentText();
  if (code < 200 || code >= 300) {
    throw new Error(`Alpaca API ${code} on ${path}: ${body}`);
  }
  return body ? JSON.parse(body) : null;
}

// --- Core data helpers called by eod_2.js and filled_2.js ---
function getAccount() {
  return alpacaRequest_("/v2/account");
}

function listPositions() {
  return alpacaRequest_("/v2/positions") || [];
}

function listOrders() {
  const after = new Date();
  after.setDate(after.getDate() - 30);
  return alpacaRequest_("/v2/orders", {
    status: "all",
    limit: 500,
    after: after.toISOString(),
    direction: "desc"
  }) || [];
}

// --- Placeholders for menu items & macros not yet in the project ---
function notImplemented_(name) {
  SpreadsheetApp.getActiveSpreadsheet().toast(`${name}() is not implemented yet.`, "Alpaca Tools", 4);
}

function updateSheet() { notImplemented_("updateSheet"); }
function submitOrder() { notImplemented_("submitOrder"); }
function cancelOrderFromSheet() { notImplemented_("cancelOrderFromSheet"); }
function cancelOrdersByTicker() { notImplemented_("cancelOrdersByTicker"); }
function protectRemainingShares() { notImplemented_("protectRemainingShares"); }
function protectShortPositions() { notImplemented_("protectShortPositions"); }
function updateOpenOrdersSheet() { notImplemented_("updateOpenOrdersSheet"); }
function listAllWatchlists() { notImplemented_("listAllWatchlists"); }
function promptAndUpdateWatchlist() { notImplemented_("promptAndUpdateWatchlist"); }
function importLatestCsvs() { notImplemented_("importLatestCsvs"); }
function clearProcessedLog() { notImplemented_("clearProcessedLog"); }
function orderFromSheet() { notImplemented_("orderFromSheet"); }
function OCOorderFromSheet() { notImplemented_("OCOorderFromSheet"); }
