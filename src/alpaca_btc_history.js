/**
 * Fetches historical daily crypto bars from Alpaca for BTC/USD
 * using your existing Script Properties setup and populates Sheet1.
 */
function fetchAlpacaBitcoinData() {
  // 1. Ensure credentials are loaded from your existing Script Properties
  if (!ALPAC_API_KEY_ID || !ALPAC_API_SECRET_KEY) {
    initializeCredentials();
  }

  if (!ALPAC_API_KEY_ID || !ALPAC_API_SECRET_KEY) {
    SpreadsheetApp.getUi().alert("Missing Alpaca API credentials. Please set them using the 'Setup API Keys' menu option.");
    return;
  }

  const SYMBOL = "BTC/USD";
  const DAYS_BACK = 180;

  // Calculate start/end ISO dates
  const now = new Date();
  const startDate = new Date();
  startDate.setDate(now.getDate() - DAYS_BACK);

  const startISO = startDate.toISOString();
  const endISO = now.toISOString();

  // Alpaca Market Data Crypto Bars endpoint (v1beta3)
  const baseUrl = "https://data.alpaca.markets/v1beta3/crypto/us/bars";
  const url = `${baseUrl}?symbols=${encodeURIComponent(SYMBOL)}&timeframe=1Day&start=${encodeURIComponent(startISO)}&end=${encodeURIComponent(endISO)}&limit=1000&sort=asc`;

  const options = {
    method: "get",
    headers: {
      "APCA-API-KEY-ID": ALPAC_API_KEY_ID.trim(),
      "APCA-API-SECRET-KEY": ALPAC_API_SECRET_KEY.trim(),
      "accept": "application/json"
    },
    muteHttpExceptions: true
  };

  let allBars = [];
  let pageToken = null;

  // Pagination loop to capture all bars
  do {
    let fetchUrl = url;
    if (pageToken) {
      fetchUrl += `&page_token=${encodeURIComponent(pageToken)}`;
    }

    const response = UrlFetchApp.fetch(fetchUrl, options);
    const code = response.getResponseCode();

    if (code !== 200) {
      SpreadsheetApp.getUi().alert(`Alpaca API Error (${code}):\n${response.getContentText()}`);
      return;
    }

    const json = JSON.parse(response.getContentText());
    const bars = json.bars && json.bars[SYMBOL] ? json.bars[SYMBOL] : [];

    allBars = allBars.concat(bars);
    pageToken = json.next_page_token || null;
  } while (pageToken);

  if (allBars.length === 0) {
    SpreadsheetApp.getUi().alert("No bar data returned from Alpaca for " + SYMBOL);
    return;
  }

  // --- Populate Sheet1 ---
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Sheet1") || ss.insertSheet("Sheet1");

  // Row 1: Ticker
  sheet.getRange("A1").setValue(SYMBOL);

  // Row 2: Headers
  const headers = [["Date", "Open", "High", "Low", "Close", "Volume"]];
  sheet.getRange(2, 1, 1, 6).setValues(headers)
    .setFontWeight("bold")
    .setBackground("#f1f5f9");

// Rows 3+: Map bar objects
  const rows = allBars.map(bar => {
    const close = parseFloat(bar.c);
    const btcVolume = parseFloat(bar.v);
    
    // Convert to Dollar Volume: (BTC units * price)
    // If you prefer raw BTC with decimal precision, just use btcVolume.
    const dollarVolume = btcVolume * close; 

    return [
      new Date(bar.t),
      parseFloat(bar.o),
      parseFloat(bar.h),
      parseFloat(bar.l),
      close,
      dollarVolume // or btcVolume if keeping raw units
    ];
  });

  // Clear previous data
  const maxRows = sheet.getMaxRows();
  if (maxRows > 2) {
    sheet.getRange(3, 1, maxRows - 2, 6).clearContent();
  }

  // Write new bars starting at Row 3
  sheet.getRange(3, 1, rows.length, 6).setValues(rows);

  // Format columns
  sheet.getRange(3, 1, rows.length, 1).setNumberFormat("yyyy-MM-dd");
  sheet.getRange(3, 2, rows.length, 4).setNumberFormat("$#,##0.00");
  sheet.getRange(3, 6, rows.length, 1).setNumberFormat("$#,##0");
  sheet.autoResizeColumns(1, 6);

  SpreadsheetApp.getActiveSpreadsheet().toast(`Loaded ${rows.length} daily bars for ${SYMBOL}.`, "Alpaca Feed", 4);
  fetchCoinbaseBitcoinData();
}


/**
 * Fetches BTC-USD daily bars directly from Coinbase API
 * Coinbase has massive spot liquidity, giving accurate market volume.
 */
function fetchCoinbaseBitcoinData() {
  const SYMBOL = "BTC-USD";
  const url = `https://api.exchange.coinbase.com/products/${SYMBOL}/candles?granularity=86400`;

  const response = UrlFetchApp.fetch(url, {
    headers: { "User-Agent": "GoogleAppsScript" },
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 200) {
    SpreadsheetApp.getUi().alert("Coinbase Error: " + response.getContentText());
    return;
  }

  // Coinbase returns: [ [time, low, high, open, close, volume], ... ]
  // Sorted newest first, so we reverse it to ascending order
  const candles = JSON.parse(response.getContentText()).reverse();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Sheet1") || ss.insertSheet("Sheet1");

  sheet.getRange("A1").setValue("BTC/USD");
  sheet.getRange(2, 1, 1, 6).setValues([["Date", "Open", "High", "Low", "Close", "Volume"]])
    .setFontWeight("bold")
    .setBackground("#f1f5f9");

  const rows = candles.map(c => [
    new Date(c[0] * 1000), // convert unix timestamp to ms
    parseFloat(c[3]),      // open
    parseFloat(c[2]),      // high
    parseFloat(c[1]),      // low
    parseFloat(c[4]),      // close
    parseFloat(c[5])       // volume (thousands of BTC daily)
  ]);

  const maxRows = sheet.getMaxRows();
  if (maxRows > 2) {
    sheet.getRange(3, 1, maxRows - 2, 6).clearContent();
  }

  sheet.getRange(3, 1, rows.length, 6).setValues(rows);
  sheet.getRange(3, 1, rows.length, 1).setNumberFormat("yyyy-MM-dd");
  sheet.getRange(3, 2, rows.length, 4).setNumberFormat("$#,##0.00");
  sheet.getRange(3, 6, rows.length, 1).setNumberFormat("#,##0.00");
  sheet.autoResizeColumns(1, 6);

  SpreadsheetApp.getActiveSpreadsheet().toast(`Loaded ${rows.length} spot bars from Coinbase.`, "Success", 4);
}