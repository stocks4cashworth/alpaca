/**
 * Triggers a pop-up to ask for the watchlist name, then updates the tab.
 */
function promptAndUpdateWatchlist() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'Update Watchlist Symbols', 
    'Enter the exact name of the watchlist to load:', 
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response.getSelectedButton() == ui.Button.OK) {
    const watchlistName = response.getResponseText().trim();
    if (watchlistName) {
      updateWatchlistTab(watchlistName); // Calls the symbol retrieval function
    } else {
      ui.alert("Please enter a name.");
    }
  }
}
/**
 * Fetches all watchlists and writes them to the 'watchlist' tab.
 */
function listAllWatchlists() {
  initializeCredentials();
  
  if (!ALPAC_API_KEY_ID || !ALPAC_API_SECRET_KEY) {
    SpreadsheetApp.getUi().alert("API Keys missing.");
    return;
  }

  const baseUrl = ALPAC_API_ENDPOINT.replace(/\/$/, "");
  const options = {
    "method": "get",
    "headers": {
      "APCA-API-KEY-ID": ALPAC_API_KEY_ID,
      "APCA-API-SECRET-KEY": ALPAC_API_SECRET_KEY
    },
    "muteHttpExceptions": true
  };

  try {
    const response = UrlFetchApp.fetch(`${baseUrl}/v2/watchlists`, options);
    const watchlists = JSON.parse(response.getContentText());

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    // FIX: Check if it exists; if not, insert it.
    let sheet = ss.getSheetByName("watchlist");
    if (!sheet) {
      sheet = ss.insertSheet("watchlist");
    }
    
    sheet.clear(); // Clear old data

    if (watchlists && watchlists.length > 0) {
      const headers = [["Watchlist Name", "ID", "Created At"]];
      const rows = watchlists.map(w => [w.name, w.id, w.created_at]);

      sheet.getRange(1, 1, 1, headers[0].length).setValues(headers);
      sheet.getRange(2, 1, rows.length, headers[0].length).setValues(rows);
      
      sheet.getRange("1:1").setFontWeight("bold").setBackground("#d9ead3");
      sheet.setFrozenRows(1);
      sheet.autoResizeColumns(1, headers[0].length);
    }
  } catch (e) {
    Logger.log("Error: " + e.toString());
  }
}





function updateWatchlistTab(watchlistName) {
  // 1. Load the keys from PropertiesService into global variables
  initializeCredentials();
  
  // Safety check to prevent the "Header:null" error
  if (!ALPAC_API_KEY_ID || !ALPAC_API_SECRET_KEY) {
    SpreadsheetApp.getUi().alert("API Keys missing. Please use Alpaca Tools > Setup API Keys.");
    return;
  }

  // Clean up the endpoint URL (remove trailing slash if present)
  const baseUrl = ALPAC_API_ENDPOINT.replace(/\/$/, "");

  const options = {
    "method": "get",
    "headers": {
      "APCA-API-KEY-ID": ALPAC_API_KEY_ID,
      "APCA-API-SECRET-KEY": ALPAC_API_SECRET_KEY
    },
    "muteHttpExceptions": true
  };

  try {
    // 2. Fetch all watchlists to find the one matching the name
    const listResponse = UrlFetchApp.fetch(`${baseUrl}/v2/watchlists`, options);
    const watchlists = JSON.parse(listResponse.getContentText());
    
    const targetWatchlist = watchlists.find(w => w.name === watchlistName);

    if (!targetWatchlist) {
      SpreadsheetApp.getUi().alert("Watchlist not found: " + watchlistName);
      return;
    }

    // 3. Fetch the specific symbols in that watchlist
    const detailResponse = UrlFetchApp.fetch(`${baseUrl}/v2/watchlists/${targetWatchlist.id}`, options);
    const data = JSON.parse(detailResponse.getContentText());
    const assets = data.assets;

    // 4. Write to the "watchlist" tab
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("watchlist") || ss.insertSheet("watchlist");
    
    sheet.clear();

    if (assets && assets.length > 0) {
      const headers = [["Symbol", "Name", "Asset Class", "ID"]];
      const rows = assets.map(a => [a.symbol, a.name, a.class, a.id]);

      sheet.getRange(1, 1, 1, headers[0].length).setValues(headers);
      sheet.getRange(2, 1, rows.length, headers[0].length).setValues(rows);
      
      // Basic formatting for visibility
      sheet.getRange("1:1").setFontWeight("bold").setBackground("#f3f3f3");
      sheet.setFrozenRows(1);
      sheet.autoResizeColumns(1, headers[0].length);
      
      console.log("Watchlist updated successfully.");
    } else {
      SpreadsheetApp.getUi().alert("The watchlist is empty.");
    }
  } catch (e) {
    Logger.log("Error updating watchlist: " + e.toString());
    SpreadsheetApp.getUi().alert("Error: " + e.toString());
  }
}