// Code.gs — Entry point for Goed Bos Recap App

/**
 * Web app entry point.
 * Loads MOVING locations with active PINs and passes them to the template.
 */
function doGet(e) {
  var locations = getMovingLocations();
  var template  = HtmlService.createTemplateFromFile('index');
  template.locationsJson = JSON.stringify(locations);

  return template.evaluate()
    .setTitle('Goed Bos \u00b7 Rekap Harian')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Returns MOVING locations that have an active PIN entry.
 * Never returns the PIN itself.
 */
function getMovingLocations() {
  var locs = getSheet('Locations').getDataRange().getValues().slice(1);
  var pins = getSheet('Location_PINs').getDataRange().getValues().slice(1);
  var activePinIds = new Set(
    pins.filter(function(r) { return r[2] === true; }).map(function(r) { return r[0]; })
  );

  return locs
    .filter(function(r) { return r[3] === 'MOVING' && r[5] === true && activePinIds.has(r[0]); })
    .map(function(r) { return { locationId: r[0], displayName: r[2], emoji: r[4] }; });
}

/**
 * HtmlService include helper — allows partials in index.html.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * One-time setup function. Creates Location_PINs and Daily_Recaps sheets if missing.
 * Safe to run multiple times.
 */
function setupRecapSheets() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('SPREADSHEET_ID not set. Run the main app setup first.');
  var ss = SpreadsheetApp.openById(id);

  if (!ss.getSheetByName('Location_PINs')) {
    var s = ss.insertSheet('Location_PINs');
    s.appendRow(['location_id', 'pin', 'is_active']);
    s.appendRow(['LOC-003', '1234', true]);
    s.appendRow(['LOC-004', '5678', true]);
    s.setFrozenRows(1);
    Logger.log('Created Location_PINs sheet.');
  } else {
    Logger.log('Location_PINs already exists — skipped.');
  }

  if (!ss.getSheetByName('Daily_Recaps')) {
    var dr = ss.insertSheet('Daily_Recaps');
    dr.appendRow([
      'recap_id', 'recap_date', 'submitted_at', 'location_id', 'location_display_name',
      'staff_name', 'cash_in', 'cash_out', 'estimated_revenue', 'total_sold_qty',
      'cash_notes', 'general_notes', 'session_id', 'is_update'
    ]);
    dr.setFrozenRows(1);
    Logger.log('Created Daily_Recaps sheet.');
  } else {
    Logger.log('Daily_Recaps already exists — skipped.');
  }

  Logger.log('Recap sheets ready.');
}
