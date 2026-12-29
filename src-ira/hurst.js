/**
 * Calculates the Rolling Hurst Exponent (Approximate R/S Analysis)
 * @param {Range} priceRange The column of Close Prices.
 * @return {Array} The Hurst values.
 * @customfunction
 */
function ROLLING_HURST(priceRange, n) {
  if (!Array.isArray(priceRange)) return "Select a range";
  
  let prices = priceRange.flat().filter(p => p !== "");
  let results = new Array(prices.length).fill("");

  // We need at least 'n' data points to start the calculation
  for (let i = n; i < prices.length; i++) {
    let window = prices.slice(i - n + 1, i + 1);
    
    // 1. Calculate Log Returns
    let logReturns = [];
    for (let j = 1; j < window.length; j++) {
      logReturns.push(Math.log(window[j] / window[j-1]));
    }
    
    let mean = logReturns.reduce((a, b) => a + b) / logReturns.length;
    
    // 2. Cumulative Deviations
    let cumulDev = 0;
    let maxDev = 0;
    let minDev = 0;
    let currentPath = [0];
    
    for (let j = 0; j < logReturns.length; j++) {
      cumulDev += (logReturns[j] - mean);
      currentPath.push(cumulDev);
    }
    
    let R = Math.max(...currentPath) - Math.min(...currentPath);
    
    // 3. Standard Deviation
    let avg = logReturns.reduce((a, b) => a + b) / logReturns.length;
    let sqDiffs = logReturns.map(v => Math.pow(v - avg, 2));
    let S = Math.sqrt(sqDiffs.reduce((a, b) => a + b) / logReturns.length);
    
    // 4. Hurst Calculation: H = log(R/S) / log(n)
    if (S > 0 && R > 0) {
      results[i] = Math.log(R / S) / Math.log(n);
    } else {
      results[i] = 0.5; // Default to random walk if no movement
    }
  }
  return results;
}