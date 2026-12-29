/**
 * Closes the position for the symbol found in Main!D4.
 */
function closePositionFromSheet() {
  initializeCredentials();
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mainSheet = ss.getSheetByName("Main");
  
  if (!mainSheet) {
    SpreadsheetApp.getUi().alert("Error: 'Main' tab not found.");
    return;
  }

  // 1. Get the symbol from D4
  const symbol = mainSheet.getRange("D4").getValue().toString().toUpperCase().trim();
  
  if (!symbol) {
    SpreadsheetApp.getUi().alert("Please enter a ticker symbol in cell D4.");
    return;
  }

  // 2. Safety Confirmation
  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    '🚨 CONFIRM LIQUIDATION', 
    `Are you sure you want to close your ENTIRE position in ${symbol}?`, 
    ui.ButtonSet.YES_NO
  );

  if (confirm !== ui.Button.YES) return;

  // 3. Execute the DELETE request
  const baseUrl = ALPAC_API_ENDPOINT.replace(/\/$/, "");
  const url = `${baseUrl}/v2/positions/${symbol}`;

  const options = {
    "method": "delete",
    "headers": {
      "APCA-API-KEY-ID": ALPAC_API_KEY_ID,
      "APCA-API-SECRET-KEY": ALPAC_API_SECRET_KEY
    },
    "muteHttpExceptions": true
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    const result = JSON.parse(response.getContentText());

    if (responseCode === 200 || responseCode === 204) {
      ui.alert(`Successfully submitted closing order for ${symbol}.`);
      // Update your portfolio data immediately
      if (typeof updateSheet === 'function') updateSheet();
    } else {
      const errorMsg = result.message || response.getContentText();
      ui.alert(`Failed to close ${symbol}: ${errorMsg}`);
    }
  } catch (e) {
    ui.alert("Error: " + e.toString());
  }
}