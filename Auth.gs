// Auth.gs — PIN authentication for Goed Bos Recap App

/**
 * Validates a PIN for a given location.
 * On success returns location data, product list, opening stocks, and today's recap.
 * On failure returns { success: false, error: string }.
 * Never returns the PIN value to the client.
 */
function validatePin(locationId, pin) {
  try {
    const rows = getSheet('Location_PINs').getDataRange().getValues().slice(1);
    const row  = rows.find(function(r) { return r[0] === locationId; });

    if (!row)            return { success: false, error: 'Lokasi tidak ditemukan.' };
    if (row[2] !== true) return { success: false, error: 'Akses lokasi dinonaktifkan.' };
    if (String(row[1]) !== String(pin)) return { success: false, error: 'PIN salah. Coba lagi.' };

    const todayRecap = getTodayRecap(locationId);

    return {
      success:    true,
      location:   getLocationById(locationId),
      products:   getActiveProducts(),
      stock:      getLocationStock(locationId),
      todayRecap: todayRecap
    };
  } catch (e) {
    console.error('validatePin error:', e);
    return { success: false, error: 'Terjadi kesalahan server. Coba lagi.' };
  }
}

/**
 * Returns all MOVING locations that have an active PIN entry.
 * Used by the Settings tab in the main app.
 * Never returns the PIN value.
 */
function getLocationPins() {
  try {
    const locs = getSheet('Locations').getDataRange().getValues().slice(1);
    const pins = getSheet('Location_PINs').getDataRange().getValues().slice(1);

    return locs
      .filter(function(r) { return r[3] === 'MOVING' && r[5] === true; })
      .map(function(loc) {
        const pinRow = pins.find(function(p) { return p[0] === loc[0]; });
        return {
          locationId:  loc[0],
          displayName: loc[2],
          emoji:       loc[4],
          isActive:    pinRow ? pinRow[2] === true : false,
          hasPin:      !!pinRow
        };
      });
  } catch (e) {
    console.error('getLocationPins error:', e);
    throw e;
  }
}

/**
 * Sets a new 4-digit PIN for a location.
 * Creates a new row if the location has no PIN entry yet.
 */
function setLocationPin(locationId, newPin) {
  if (!/^\d{4}$/.test(String(newPin))) {
    throw new Error('PIN harus tepat 4 digit angka.');
  }

  const sheet = getSheet('Location_PINs');
  const rows  = sheet.getDataRange().getValues();

  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] === locationId) {
      sheet.getRange(i + 1, 2).setValue(String(newPin));
      SpreadsheetApp.flush();
      return { success: true };
    }
  }

  // No existing row — append new
  sheet.appendRow([locationId, String(newPin), true]);
  SpreadsheetApp.flush();
  return { success: true };
}

/**
 * Enables or disables access for a location.
 */
function setLocationAccess(locationId, isActive) {
  const sheet = getSheet('Location_PINs');
  const rows  = sheet.getDataRange().getValues();

  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] === locationId) {
      sheet.getRange(i + 1, 3).setValue(isActive === true);
      SpreadsheetApp.flush();
      return { success: true };
    }
  }

  throw new Error('Lokasi tidak ditemukan di Location_PINs: ' + locationId);
}
