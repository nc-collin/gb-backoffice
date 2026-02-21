// Recap.gs — Core recap logic for Goed Bos Recap App

/**
 * Main submission function.
 *
 * payload = {
 *   locationId:   string,
 *   staffName:    string,
 *   recapDate:    string,   // "YYYY-MM-DD"
 *   items: [{
 *     productId:    string,
 *     productName:  string,
 *     openingStock: number,
 *     closingStock: number,
 *     normalPrice:  number,
 *   }],
 *   cashIn:       number,
 *   cashOut:      number,
 *   cashNotes:    string,
 *   generalNotes: string,
 * }
 */
function submitRecap(payload) {
  try {
    const existing  = getTodayRecap(payload.locationId);
    const sessionId = generateSessionId();

    // 1. Void previous session if this is an update
    if (existing) voidPreviousRecap(existing.sessionId);

    // 2. Write SOLD rows to Stock_Movements
    const mvSheet = getSheet('Stock_Movements');
    payload.items.forEach(function(item) {
      var soldQty = item.openingStock - item.closingStock;
      if (soldQty <= 0) return;
      mvSheet.appendRow([
        generateTxId(),
        new Date(),
        'SOLD',
        item.productId,
        item.productName,
        payload.locationId,
        '',
        soldQty,
        sessionId,
        'Rekap harian \u2013 ' + payload.staffName,
        payload.staffName,
        'recap-v1.0'
      ]);
    });

    // 3. Recalculate Stock_Summary (function from main app's Stock.gs)
    recalculateStockSummary();
    SpreadsheetApp.flush();

    // 4. Compute totals
    var totalSoldQty = payload.items.reduce(function(s, i) {
      return s + Math.max(0, i.openingStock - i.closingStock);
    }, 0);
    var estimatedRevenue = payload.items.reduce(function(s, i) {
      return s + Math.max(0, i.openingStock - i.closingStock) * i.normalPrice;
    }, 0);

    // 5. Write or overwrite Daily_Recaps row
    var recapSheet = getSheet('Daily_Recaps');
    var recapRow = [
      existing ? existing.recapId : generateRecapId(),
      payload.recapDate,
      new Date(),
      payload.locationId,
      getLocationDisplayName(payload.locationId),
      payload.staffName,
      payload.cashIn,
      payload.cashOut,
      estimatedRevenue,
      totalSoldQty,
      payload.cashNotes,
      payload.generalNotes,
      sessionId,
      existing ? true : false
    ];

    if (existing) {
      var rows   = recapSheet.getDataRange().getValues();
      var rowIdx = rows.findIndex(function(r) { return r[0] === existing.recapId; });
      if (rowIdx >= 0) {
        recapSheet.getRange(rowIdx + 1, 1, 1, 14).setValues([recapRow]);
      } else {
        recapSheet.appendRow(recapRow);
      }
    } else {
      recapSheet.appendRow(recapRow);
    }

    SpreadsheetApp.flush();
    return { success: true, sessionId: sessionId, totalSoldQty: totalSoldQty, estimatedRevenue: estimatedRevenue };

  } catch (e) {
    console.error('submitRecap error:', e);
    return { success: false, error: e.message || 'Terjadi kesalahan server.' };
  }
}

/**
 * Voids all SOLD movements from a previous session by writing SOLD_VOID rows.
 * Never deletes rows from Stock_Movements.
 */
function voidPreviousRecap(prevSessionId) {
  var mvSheet = getSheet('Stock_Movements');
  var rows    = mvSheet.getDataRange().getValues().slice(1);
  var toVoid  = rows.filter(function(r) { return r[8] === prevSessionId && r[2] === 'SOLD'; });

  toVoid.forEach(function(r) {
    mvSheet.appendRow([
      generateTxId(),
      new Date(),
      'SOLD_VOID',
      r[3], r[4],                          // product_id, product_name (copy)
      r[5], r[6],                          // from/to location (copy)
      r[7],                                // qty (same positive number)
      prevSessionId + '_VOID',             // session_id
      'Koreksi rekap: ' + prevSessionId,   // notes
      r[10], 'recap-v1.0'                  // recorded_by, app_version
    ]);
  });
}

/**
 * Returns today's recap for a location, or null if none exists.
 */
function getTodayRecap(locationId) {
  try {
    var tz    = 'Asia/Jakarta';
    var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    var rows  = getSheet('Daily_Recaps').getDataRange().getValues().slice(1);
    var row   = rows.find(function(r) {
      if (r[3] !== locationId) return false;
      var dateVal = r[1];
      var dateStr;
      if (dateVal instanceof Date) {
        dateStr = Utilities.formatDate(dateVal, tz, 'yyyy-MM-dd');
      } else {
        dateStr = String(dateVal).substring(0, 10);
      }
      return dateStr === today;
    });

    if (!row) return null;

    return {
      recapId:       row[0],
      submittedAt:   Utilities.formatDate(new Date(row[2]), tz, 'HH:mm'),
      cashIn:        row[6],
      cashOut:       row[7],
      cashNotes:     row[10],
      generalNotes:  row[11],
      sessionId:     row[12],
      closingStocks: getClosingStocksFromSession(row[12], locationId)
    };
  } catch (e) {
    console.error('getTodayRecap error:', e);
    return null;
  }
}

/**
 * Reconstructs closing stocks from a session's SOLD movements.
 * closing = current_stock + sold_qty_in_session
 * (current stock has already had those sales deducted, so we add back to get closing at submission time)
 */
function getClosingStocksFromSession(sessionId, locationId) {
  var mvRows = getSheet('Stock_Movements').getDataRange().getValues().slice(1);
  var stock  = getLocationStock(locationId);
  var result = {};

  // Copy current stock
  Object.keys(stock).forEach(function(k) { result[k] = stock[k]; });

  // Add back the sold quantities from this session to reconstruct closing stock at submission
  mvRows
    .filter(function(r) { return r[8] === sessionId && r[2] === 'SOLD'; })
    .forEach(function(r) {
      var pid = r[3];
      result[pid] = (result[pid] || 0) + r[7];
    });

  return result;
}

/**
 * Returns current stock for a location from Stock_Summary.
 * Returns { productId: qty }
 */
function getLocationStock(locationId) {
  var rows   = getSheet('Stock_Summary').getDataRange().getValues().slice(1);
  var result = {};
  rows.filter(function(r) { return r[2] === locationId; })
      .forEach(function(r) { result[r[0]] = r[4]; });
  return result;
}
