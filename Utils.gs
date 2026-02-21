// Utils.gs — Shared utilities for Goed Bos Recap App

/**
 * Returns a sheet by name from the spreadsheet defined in Script Properties.
 */
function getSheet(name) {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('SPREADSHEET_ID not set in Script Properties.');
  return SpreadsheetApp.openById(id).getSheetByName(name);
}

/**
 * Generates a unique movement transaction ID based on the last row count.
 */
function generateTxId() {
  const last = getSheet('Stock_Movements').getLastRow();
  return 'MV-' + String(last).padStart(3, '0');
}

/**
 * Generates a unique recap ID based on the last row in Daily_Recaps.
 */
function generateRecapId() {
  const last = getSheet('Daily_Recaps').getLastRow();
  return 'RCP-' + String(last).padStart(3, '0');
}

/**
 * Generates a unique session ID using timestamp + random suffix.
 */
function generateSessionId() {
  const ts = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd-HHmm');
  return 'SESS-' + ts + '-' + Math.random().toString(36).slice(2, 6).toUpperCase();
}

/**
 * Returns all active products from the Products sheet.
 */
function getActiveProducts() {
  return getSheet('Products').getDataRange().getValues().slice(1)
    .filter(function(r) { return r[6] === true; })
    .map(function(r) {
      return {
        productId:   r[0],
        name:        r[1],
        category:    r[2],
        normalPrice: r[4],
        emoji:       r[8]
      };
    });
}

/**
 * Returns a single location object by locationId, or null if not found.
 */
function getLocationById(locationId) {
  const rows = getSheet('Locations').getDataRange().getValues().slice(1);
  const r = rows.find(function(r) { return r[0] === locationId; });
  return r ? { locationId: r[0], displayName: r[2], emoji: r[4] } : null;
}

/**
 * Returns just the display name for a location.
 */
function getLocationDisplayName(locationId) {
  const loc = getLocationById(locationId);
  return loc ? loc.displayName : locationId;
}

/**
 * Formats a number as IDR currency string.
 */
function formatIDR(amount) {
  return 'IDR ' + Math.round(amount).toLocaleString('id-ID');
}
