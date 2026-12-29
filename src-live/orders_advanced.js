/**
 * Configuration for sheet names, row offsets, and mfrdata column headers.
 * Update MFR_LOW_HEADER and MFR_HIGH_HEADER to match your exact headers in 'mfrdata'.
 */
const OCO_CONFIG = {
  MAIN_SHEET: "Main",
  MFR_SHEET: "mfrdata",
  START_ROW: 14,          // Matches your existing portfolio layout in lossprevention.js
  MFR_TICKER_HEADER: null, // Uses Col A (index 0) by default, matching import_mfr.js
  MFR_LOW_HEADER: "Range low",   // <-- UPDATE to match your 'mfrdata' low price header
  MFR_HIGH_HEADER: "Range high"  // <-- UPDATE to match your 'mfrdata' high price header
};

/**
 * Evaluates all Long and Short positions in 'Main', calculates unprotected ("open") shares
 * against live Alpaca open orders, submits OCO orders using 'mfrdata' bounds, or flags
 * existing stop orders in Column N.
 */
function managePositionOCOs() {
  initializeCredentials();
  if (!ALPAC_API_KEY_ID || !ALPAC_API_SECRET_KEY) {
    throw new Error("Missing Alpaca API credentials. Run 'Setup API Keys' first.");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mainSheet = ss.getSheetByName(OCO_CONFIG.MAIN_SHEET);
  const mfrSheet = ss.getSheetByName(OCO_CONFIG.MFR_SHEET);

  if (!mainSheet) throw new Error(`Sheet '${OCO_CONFIG.MAIN_SHEET}' not found.`);
  if (!mfrSheet) throw new Error(`Sheet '${OCO_CONFIG.MFR_SHEET}' not found.`);

  const lastRow = mainSheet.getLastRow();
  if (lastRow < OCO_CONFIG.START_ROW) {
    Logger.log("No positions found starting at row " + OCO_CONFIG.START_ROW);
    return;
  }

  // 1. Load mfrdata lookup map: { TICKER: { low: Number, high: Number } }
  const mfrMap = buildMfrLookup_(mfrSheet);

  // 2. Fetch all open orders from Alpaca once (avoids per-row API rate limits)
  // Using nested=true ensures OCO child legs are visible inside order.legs
  const allOpenOrders = ocoAlpacaFetch_("/v2/orders", {
    method: "GET",
    queryParams: { status: "open", limit: 500, nested: "true" }
  }) || [];

  // 3. Read Main sheet rows starting at row 14 through Column U (21 columns)
  const numRows = lastRow - OCO_CONFIG.START_ROW + 1;
  const mainValues = mainSheet.getRange(OCO_CONFIG.START_ROW, 1, numRows, 21).getValues();
  const colNOutputs = []; // Batch results for Column N (index 13, 1-based col 14)

  mainValues.forEach((row) => {
    const ticker = row[0] ? String(row[0]).trim().toUpperCase() : ""; // Col A
    const rawQty = parseFloat(row[1]) || 0;                           // Col B
    const positionType = row[20] ? String(row[20]).trim().toLowerCase() : ""; // Col U
    const existingColN = row[13];                                     // Preserve existing Col N if untouched

    if (!ticker) {
      colNOutputs.push([existingColN]);
      return;
    }

    const mfr = mfrMap.get(ticker);
    if (!mfr || mfr.low <= 0 || mfr.high <= 0) {
      colNOutputs.push([`Skipped: Missing/invalid mfrdata bounds for ${ticker}`]);
      return;
    }

    // Filter open orders belonging to this ticker
    const tickerOrders = allOpenOrders.filter(o => String(o.symbol || "").toUpperCase() === ticker);

    // =========================================================================
    // BRANCH A: LONG POSITIONS
    // =========================================================================
    if (positionType === "long" && rawQty > 0) {
      // Calculate open (unprotected) shares: shares that do not have an open sell order
      const openSellOrders = extractClosingOrders_(tickerOrders, "sell");
      const coveredSellQty = openSellOrders.reduce((sum, o) => sum + o.remainingQty, 0);
      const openShares = Math.max(0, rawQty - coveredSellQty);

      if (openShares > 0) {
        // [True]: If long and open shares -> Submit OCO: stop at mfrdata low, sell limit at high
        try {
          const order = submitAlpacaOcoOrder_(ticker, openShares, "sell", mfr.high, mfr.low);
          colNOutputs.push([`OCO Submitted (${openShares} sh): ID ${order.id} | TP $${mfr.high.toFixed(2)} / SL $${mfr.low.toFixed(2)}`]);
        } catch (err) {
          colNOutputs.push([`OCO Error: ${err.message}`]);
        }
      } else {
        // [False -> True]: If long and no open shares -> Review sell order prices vs mfr low
        const hasStopBelowMfrLow = openSellOrders.some(o => o.stopPrice > 0 && o.stopPrice < mfr.low);
        if (hasStopBelowMfrLow) {
          colNOutputs.push([`REVIEW_LONG_STOP: Stop < MFR Low ($${mfr.low.toFixed(2)})`]);
        } else {
          colNOutputs.push([existingColN]); // End without overwriting
        }
      }
      return;
    }

    // =========================================================================
    // BRANCH B: SHORT POSITIONS
    // =========================================================================
    if (positionType === "short" && rawQty !== 0) {
      const shortQty = Math.abs(rawQty);
      // Calculate open (unprotected) short shares: shares without an open buy-to-cover order
      const openBuyOrders = extractClosingOrders_(tickerOrders, "buy");
      const coveredBuyQty = openBuyOrders.reduce((sum, o) => sum + o.remainingQty, 0);
      const openShares = Math.max(0, shortQty - coveredBuyQty);

      if (openShares > 0) {
        // [True]: If short and open shares -> Submit OCO: stop at mfrdata high, cover/take-profit limit at low
        try {
          const order = submitAlpacaOcoOrder_(ticker, openShares, "buy", mfr.low, mfr.high);
          colNOutputs.push([`OCO Submitted (${openShares} sh): ID ${order.id} | TP $${mfr.low.toFixed(2)} / SL $${mfr.high.toFixed(2)}`]);
        } catch (err) {
          colNOutputs.push([`OCO Error: ${err.message}`]);
        }
      } else {
        // [False -> True]: If short and no open shares -> Review buy order prices vs mfr high
        // Note: Flowchart checks "if stop is below mfr high" -> write identifier in Col N
        const hasStopBelowMfrHigh = openBuyOrders.some(o => o.stopPrice > 0 && o.stopPrice < mfr.high);
        if (hasStopBelowMfrHigh) {
          colNOutputs.push([`REVIEW_SHORT_STOP: Stop < MFR High ($${mfr.high.toFixed(2)})`]);
        } else {
          colNOutputs.push([existingColN]); // End without overwriting
        }
      }
      return;
    }

    // =========================================================================
    // BRANCH C: NEITHER VALID LONG NOR VALID SHORT (Final False branch)
    // =========================================================================
    colNOutputs.push([`UNMATCHED_TYPE: U='${row[20]}', Qty=${rawQty}`]);
  });

  // Batch write all updates to Column N (Column 14)
  mainSheet.getRange(OCO_CONFIG.START_ROW, 14, colNOutputs.length, 1).setValues(colNOutputs);
  SpreadsheetApp.getActiveSpreadsheet().toast("OCO position check complete.", "Alpaca Tools", 4);
}

/**
 * Submits an OCO (One-Cancels-Other) closing order to Alpaca.
 * For Longs (side="sell"): takeProfitLimit = mfrHigh, stopLossPrice = mfrLow.
 * For Shorts (side="buy"): takeProfitLimit = mfrLow, stopLossPrice = mfrHigh.
 */
function submitAlpacaOcoOrder_(symbol, qty, side, takeProfitLimit, stopLossPrice) {
  const payload = {
    symbol: symbol,
    qty: String(qty),
    side: side,
    type: "limit",
    time_in_force: "gtc",
    order_class: "oco",
    take_profit: {
      limit_price: Number(takeProfitLimit).toFixed(2)
    },
    stop_loss: {
      stop_price: Number(stopLossPrice).toFixed(2)
    }
  };

  return ocoAlpacaFetch_("/v2/orders", {
    method: "POST",
    payload: payload
  });
}

/**
 * Flattens top-level open orders and nested OCO legs for a given side ("buy" or "sell")
 * so both standard orders and OCO child legs are counted accurately.
 */
function extractClosingOrders_(orders, targetSide) {
  const results = [];

  orders.forEach(order => {
    // If the order has nested legs (e.g., an open OCO order), inspect the active child legs
    if (Array.isArray(order.legs) && order.legs.length > 0) {
      // For an OCO order, both legs cover the same share quantity; take the max remaining qty across matching legs
      // while collecting stop prices from any stop/stop_limit leg.
      const matchingLegs = order.legs.filter(leg =>
        String(leg.side || "").toLowerCase() === targetSide &&
        !["filled", "canceled", "expired", "replaced"].includes(String(leg.status || "").toLowerCase())
      );

      if (matchingLegs.length > 0) {
        const legQty = Math.max(...matchingLegs.map(l => Math.max(0, (parseFloat(l.qty) || 0) - (parseFloat(l.filled_qty) || 0))));
        const stopLeg = matchingLegs.find(l => parseFloat(l.stop_price) > 0);
        results.push({
          id: order.id,
          remainingQty: legQty,
          stopPrice: stopLeg ? parseFloat(stopLeg.stop_price) : 0,
          limitPrice: parseFloat(matchingLegs[0].limit_price) || 0
        });
      }
    } else if (String(order.side || "").toLowerCase() === targetSide) {
      const remainingQty = Math.max(0, (parseFloat(order.qty) || 0) - (parseFloat(order.filled_qty) || 0));
      results.push({
        id: order.id,
        remainingQty: remainingQty,
        stopPrice: parseFloat(order.stop_price) || 0,
        limitPrice: parseFloat(order.limit_price) || 0
      });
    }
  });

  return results;
}

/**
 * Reads the 'mfrdata' sheet and builds a Map of TICKER -> { low, high }.
 */
function buildMfrLookup_(mfrSheet) {
  const data = mfrSheet.getDataRange().getValues();
  const map = new Map();
  if (data.length < 2) return map;

  const headers = data[0].map(h => String(h || "").trim().toLowerCase());
  const lowIdx = headers.indexOf(OCO_CONFIG.MFR_LOW_HEADER.toLowerCase());
  const highIdx = headers.indexOf(OCO_CONFIG.MFR_HIGH_HEADER.toLowerCase());

  if (lowIdx === -1 || highIdx === -1) {
    throw new Error(
      `Could not find '${OCO_CONFIG.MFR_LOW_HEADER}' or '${OCO_CONFIG.MFR_HIGH_HEADER}' headers in '${OCO_CONFIG.MFR_SHEET}'. Found: [${data[0].join(", ")}]`
    );
  }

  for (let i = 1; i < data.length; i++) {
    const ticker = String(data[i][0] || "").trim().toUpperCase(); // Col A per import_mfr.js
    if (!ticker) continue;
    map.set(ticker, {
      low: parseFloat(data[i][lowIdx]) || 0,
      high: parseFloat(data[i][highIdx]) || 0
    });
  }
  return map;
}

/**
 * Self-contained Alpaca REST helper supporting GET and POST.
 */
function ocoAlpacaFetch_(path, options = {}) {
  const baseUrl = ALPAC_API_ENDPOINT.replace(/\/$/, "");
  let url = `${baseUrl}${path}`;

  if (options.queryParams) {
    const qs = Object.entries(options.queryParams)
      .filter(([, v]) => v !== undefined && v !== null && v !== "")
      .map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(v)}`)
      .join("&");
    if (qs) url += `?${qs}`;
  }

  const fetchOpts = {
    method: options.method || "GET",
    headers: {
      "APCA-API-KEY-ID": ALPAC_API_KEY_ID.trim(),
      "APCA-API-SECRET-KEY": ALPAC_API_SECRET_KEY.trim(),
      "Accept": "application/json",
      "Content-Type": "application/json"
    },
    muteHttpExceptions: true
  };

  if (options.payload) {
    fetchOpts.payload = JSON.stringify(options.payload);
  }

  const res = UrlFetchApp.fetch(url, fetchOpts);
  const code = res.getResponseCode();
  const text = res.getContentText();

  if (code < 200 || code >= 300) {
    throw new Error(`Alpaca ${code}: ${text}`);
  }
  return text ? JSON.parse(text) : null;
}

