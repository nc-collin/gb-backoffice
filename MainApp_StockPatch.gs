// MainApp_StockPatch.gs
//
// ============================================================
// IMPORTANT: This file is a PATCH for the main Goed Bos app.
// Copy the updated recalculateStockSummary() function below
// into the main app's Stock.gs, replacing the existing version.
//
// This adds support for two new movement types written by the
// Recap app:
//   SOLD      → subtract qty from from_location_id (same as WRITE_OFF)
//   SOLD_VOID → add qty back to from_location_id (reversal)
// ============================================================

/**
 * Recalculates the entire Stock_Summary sheet from scratch
 * based on all rows in Stock_Movements.
 *
 * Movement types handled:
 *   STOCK_IN   → add qty to to_location_id
 *   TRANSFER   → subtract qty from from_location_id, add to to_location_id
 *   WRITE_OFF  → subtract qty from from_location_id
 *   ADJUSTMENT → add qty to to_location_id (signed, can be negative)
 *   SOLD       → subtract qty from from_location_id  [RECAP APP]
 *   SOLD_VOID  → add qty back to from_location_id    [RECAP APP]
 *
 * PASTE THIS INTO THE MAIN APP'S Stock.gs, replacing the existing
 * recalculateStockSummary() function.
 */
function recalculateStockSummary() {
  var ss         = SpreadsheetApp.openById(
    PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')
  );
  var mvSheet    = ss.getSheetByName('Stock_Movements');
  var sumSheet   = ss.getSheetByName('Stock_Summary');
  var prodSheet  = ss.getSheetByName('Products');
  var locSheet   = ss.getSheetByName('Locations');

  // Build index of all products
  var products = {};
  prodSheet.getDataRange().getValues().slice(1).forEach(function(r) {
    if (r[0]) products[r[0]] = { name: r[1], category: r[2], unit: r[3], price: r[4] };
  });

  // Build index of all locations
  var locations = {};
  locSheet.getDataRange().getValues().slice(1).forEach(function(r) {
    if (r[0]) locations[r[0]] = { name: r[2], type: r[3] };
  });

  // Accumulate stock: { productId: { locationId: qty } }
  var stock = {};

  function ensureEntry(pid, lid) {
    if (!stock[pid]) stock[pid] = {};
    if (stock[pid][lid] === undefined) stock[pid][lid] = 0;
  }

  var mvRows = mvSheet.getDataRange().getValues().slice(1);
  mvRows.forEach(function(r) {
    var type    = r[2];
    var pid     = r[3];
    var fromLoc = r[5];
    var toLoc   = r[6];
    var qty     = Number(r[7]) || 0;

    if (!pid) return;

    switch (type) {
      case 'STOCK_IN':
        if (toLoc) { ensureEntry(pid, toLoc); stock[pid][toLoc] += qty; }
        break;

      case 'TRANSFER':
        if (fromLoc) { ensureEntry(pid, fromLoc); stock[pid][fromLoc] -= qty; }
        if (toLoc)   { ensureEntry(pid, toLoc);   stock[pid][toLoc]   += qty; }
        break;

      case 'WRITE_OFF':
      case 'SOLD':
        // Both subtract from the from_location
        if (fromLoc) { ensureEntry(pid, fromLoc); stock[pid][fromLoc] -= qty; }
        break;

      case 'SOLD_VOID':
        // Reversal: add back to the from_location
        if (fromLoc) { ensureEntry(pid, fromLoc); stock[pid][fromLoc] += qty; }
        break;

      case 'ADJUSTMENT':
        // qty may be negative for downward adjustments
        if (toLoc) { ensureEntry(pid, toLoc); stock[pid][toLoc] += qty; }
        break;

      default:
        // Unknown type — ignore
        break;
    }
  });

  // Rebuild Stock_Summary
  var now     = new Date();
  var newRows = [['product_id','product_name','location_id','location_name','current_qty','last_updated']];

  Object.keys(stock).forEach(function(pid) {
    Object.keys(stock[pid]).forEach(function(lid) {
      var qty   = stock[pid][lid];
      var pName = products[pid] ? products[pid].name : pid;
      var lName = locations[lid] ? locations[lid].name : lid;
      newRows.push([pid, pName, lid, lName, qty, now]);
    });
  });

  // Clear and rewrite
  sumSheet.clearContents();
  if (newRows.length > 0) {
    sumSheet.getRange(1, 1, newRows.length, newRows[0].length).setValues(newRows);
    sumSheet.setFrozenRows(1);
  }

  SpreadsheetApp.flush();
  Logger.log('Stock_Summary recalculated. Rows: ' + (newRows.length - 1));
}
