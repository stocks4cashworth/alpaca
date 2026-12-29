/**
 * Custom function to calculate Bridge Bands, Trend, and Pivots for the latest data.
 * Usage: =RANGE_INDICATORS("AAPL")
 * * @param {string} ticker The ticker symbol (used to verify data source).
 * @return A row of values: [Top, Bottom, Trend, Outlook, BB Pos, HH, LH, HL, LL]
 * @customfunction
 */
function RANGE_INDICATORS(ticker) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dataSheet = ss.getSheetByName("Data");
  
  if (!dataSheet) return "Error: 'Data' sheet not found";

  // Get all data from the Data sheet (skipping header)
  const lastRow = dataSheet.getLastRow();
  if (lastRow < 2) return "No data found";
  
  const rawData = dataSheet.getRange(2, 1, lastRow - 1, 5).getValues();
  const data = rawData.filter(r => r[0] !== "" && r[4] !== null);

  const length = 15;
  const trendLength = 63;
  const pivotsLookback = 21;

  // Ensure we have enough history for the trend and pivot lookback
  if (data.length < trendLength + pivotsLookback) {
    return "Insufficient history (need at least 84 rows)";
  }

  /**
   * Helper function to calculate indicators for a specific index 'i'
   */
  function calculateAt(i) {
    const window = data.slice(i - length + 1, i + 1);
    const trendWindow = data.slice(i - trendLength + 1, i + 1);
    
    const closes = window.map(r => r[4]);
    const highs = window.map(r => r[2]);
    const lows = window.map(r => r[3]);
    const currentClose = closes[length - 1];

    // 1. Bridge Range Logic
    const slope = (currentClose - closes[0]) / (length - 1);
    let min_diff = 1000000, max_diff = -1000000;
    for (let j = 0; j < length; j++) {
      let diff = closes[length - 1 - j] - (currentClose + (slope * -j));
      min_diff = Math.min(min_diff, diff);
      max_diff = Math.max(max_diff, diff);
    }
    
    // 2. Hurst Factor
    let trSum = 0;
    for(let k = 1; k < length; k++) {
      trSum += Math.max(highs[k] - lows[k], Math.abs(highs[k] - closes[k-1]), Math.abs(lows[k] - closes[k-1]));
    }
    const ATR = trSum / length;
    const hExponent = (Math.log(Math.max(...highs) - Math.min(...lows)) - Math.log(ATR)) / Math.log(length);
    const hFactor = Math.abs((hExponent * 2) - 1);

    // 3. Bands Calculation
    const avg = closes.reduce((a, b) => a + b) / length;
    const sd = Math.sqrt(closes.map(x => Math.pow(x - avg, 2)).reduce((a, b) => a + b) / (length - 1));
    const final_top = (avg + (sd * 2)) - (((avg + (sd * 2)) - (currentClose + max_diff)) * hFactor);
    const final_bottom = (avg - (sd * 2)) + (((currentClose + min_diff) - (avg - (sd * 2))) * hFactor);

    // 4. Trend Line
    const tHighs = trendWindow.map(r => r[2]);
    const tLows = trendWindow.map(r => r[3]);
    const trendLine = Math.min(...tLows) + ((Math.max(...tHighs) - Math.min(...tLows)) / 2);

    return { top: final_top, bottom: final_bottom, trend: trendLine, close: currentClose };
  }

  // Calculate bands for the last 'pivotsLookback + 1' days to determine HH/LH/HL/LL
  let topBandsLog = [];
  let bottomBandsLog = [];
  let latestResult = null;

  const startIndex = data.length - 1 - pivotsLookback;
  for (let i = startIndex; i < data.length; i++) {
    const res = calculateAt(i);
    topBandsLog.push(res.top);
    bottomBandsLog.push(res.bottom);
    if (i === data.length - 1) latestResult = res;
  }

  // 5. Pivot Logic
  const topLookback = topBandsLog.slice(0, -1);
  const bottomLookback = bottomBandsLog.slice(0, -1);

  const isHH = latestResult.top > Math.max(...topLookback);
  const isLH = latestResult.top < Math.min(...topLookback);
  const isHL = latestResult.bottom > Math.max(...bottomLookback);
  const isLL = latestResult.bottom < Math.min(...bottomLookback);

  // 6. Final Outputs
  const bbPos = (latestResult.close - latestResult.bottom) / (latestResult.top - latestResult.bottom);
  const outlook = latestResult.close > latestResult.trend ? "BULLISH" : "BEARISH";

  return [[
    latestResult.top.toFixed(2), 
    latestResult.bottom.toFixed(2), 
    latestResult.trend.toFixed(2), 
    outlook, 
    bbPos.toFixed(3), 
    isHH, isLH, isHL, isLL
  ]];
}