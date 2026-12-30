/**
 * Updates the "Main" sheet with portfolio summary, positions, and combined open orders.
 */
function updateSheet() {
  initializeCredentials(); 
  var ss = SpreadsheetApp.getActiveSpreadsheet(); 
  var sheet = ss.getSheetByName("Main"); 
  if (!sheet) return; 

  // 1. Update Account Summary
  var accountInfo = getAccount(); 
  if (accountInfo) {
    sheet.getRange("B4").setValue(accountInfo.portfolio_value || 0).setNumberFormat("$#,##0.00"); 
    sheet.getRange("B5").setValue(accountInfo.cash || 0).setNumberFormat("$#,##0.00"); 
    sheet.getRange("B6").setValue(accountInfo.buying_power || 0).setNumberFormat("$#,##0.00"); 
  }

  // 2. Define Headers - J updated to "Buy Price", L handles all order types, M acts as "Sell Price"
  var headers = [
    "Ticker", "Owned Qty", "Cost Basis", "Unrealized Gain", "Profit %", 
    "Cost Basis/Share", "Current Price", "% of Portfolio", 
    "Buy Qty", "Buy Price", 
    "Sell Qty", "Order Type", "Sell Price", "Order ID"
  ];
  sheet.getRange(13, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#f3f3f3"); 

  // 3. Process Positions and Orders
  var positions = listPositions(); 
  var allOrders = listOrders(); 
  var openOrders = allOrders.filter(o => ['new', 'partially_filled', 'pending_cancel', 'accepted'].indexOf(o.status) !== -1); 
  var portfolioValue = parseFloat(accountInfo.portfolio_value) || 1; 

  var masterMap = {}; 
  positions.forEach(p => { masterMap[p.symbol] = { pos: p, buys: [], sells: [] }; }); 

  // Grouping logic: Pair OCO legs together
  openOrders.forEach(o => { 
    if (!masterMap[o.symbol]) masterMap[o.symbol] = { pos: null, buys: [], sells: [] }; 
    if (o.side === 'buy') { 
      masterMap[o.symbol].buys.push(o); 
    } else { 
      var added = false; 
      masterMap[o.symbol].sells.forEach(s => { 
        if (s.order_class === 'oco' || s.order_class === 'bracket') { 
          s.legs = s.legs || []; 
          s.legs.push(o); 
          added = true; 
        }
      });
      if (!added) masterMap[o.symbol].sells.push(o); 
    }
  }); 

  var symbols = Object.keys(masterMap).sort(); 
  var outputRows = []; 

  symbols.forEach(sym => { 
    var data = masterMap[sym]; 
    var p = data.pos; 
    var rowCount = Math.max(1, data.buys.length, data.sells.length); 

    for (var i = 0; i < rowCount; i++) { 
      var buy = data.buys[i] || {}; 
      var sell = data.sells[i] || {}; 
      
      // Extract Buy Price (handles limit or stop)
      var buyPrice = buy.limit_price || buy.stop_price || "";
      var buyType = buy.type || "";
      
      // Extract Sell Types and Prices (including multi-leg parsing)
      var sellType = "";
      var sellPrice = "";
      
      if (sell.id) {
        if (sell.legs && sell.legs.length > 0) {
          var types = [sell.type];
          var prices = [sell.limit_price || sell.stop_price || ""];
          
          sell.legs.forEach(leg => {
            types.push(leg.type);
            prices.push(leg.limit_price || leg.stop_price || "");
          });
          
          sellType = types.join("/");
          sellPrice = prices.join(" / ");
        } else {
          sellType = sell.type || "";
          sellPrice = sell.limit_price || sell.stop_price || "";
        }
      }

      // Combine all order types into Column L cleanly
      var combinedOrderType = "";
      if (buyType && sellType) {
        combinedOrderType = buyType + " (Buy) / " + sellType + " (Sell)";
      } else {
        combinedOrderType = buyType || sellType || "";
      }

      var row = [
        sym, 
        (i === 0 && p) ? p.qty : "", 
        (i === 0 && p) ? p.market_value : "", 
        (i === 0 && p) ? p.unrealized_pl : "", 
        (i === 0 && p) ? p.unrealized_plpc : "", 
        (i === 0 && p) ? (p.cost_basis / p.qty) : "", 
        (i === 0 && p) ? p.current_price : "", 
        (i === 0 && p) ? (p.market_value / portfolioValue) : "", 
        buy.qty || "", 
        buyPrice,            // Column J: Buy Price (Limit or Stop)
        sell.qty || "", 
        combinedOrderType,   // Column L: All Order Types
        sellPrice,           // Column M: Sell Price
        buy.id || sell.id || "" 
      ];
      outputRows.push(row); 
    }
  }); 

  // 4. Write Data
  sheet.getRange(14, 1, 500, headers.length).clearContent(); 
  if (outputRows.length > 0) { 
    sheet.getRange(14, 1, outputRows.length, headers.length).setValues(outputRows); 
    sheet.getRange(14, 5, outputRows.length, 1).setNumberFormat("0.00%"); 
    
    // Format numeric columns nicely, but use plaintext/string compatibility for combo rows
    sheet.getRange(14, 10, outputRows.length, 1).setNumberFormat("$#,##0.00"); // Column J Buy Price formatting
    sheet.getRange(14, 13, outputRows.length, 1).setNumberFormat("@");         // Column M text layout for combined leg strings
  }

  // 5. Status Update: Write 'sheet updated' in A2 and clear B2
  sheet.getRange("b1:B2").setValues([["sheet updated"],['']]);
}
