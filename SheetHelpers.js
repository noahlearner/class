/**
 * Sheet read/write utilities for Search Console data.
 */

/**
 * Gets or creates a sheet by name in the active spreadsheet.
 * @param {string} name - The sheet name.
 * @return {GoogleAppsScript.Spreadsheet.Sheet} The sheet.
 */
function getOrCreateSheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);

  if (!sheet) {
    sheet = ss.insertSheet(name);
  }

  return sheet;
}

/**
 * Writes query-level data rows to the "Query Data" sheet.
 * Clears existing content, writes headers, writes all data in a single
 * setValues call, then formats CTR and position columns.
 * @param {Array<Object>} rows - Array of {keys, clicks, impressions, ctr, position}.
 */
function writeQueryData(rows) {
  var sheet = getOrCreateSheet_('Query Data');
  sheet.clearContents();

  var headers = [['Query', 'Clicks', 'Impressions', 'CTR', 'Avg Position']];
  sheet.getRange(1, 1, 1, 5).setValues(headers).setFontWeight('bold');

  if (rows.length === 0) {
    return;
  }

  var data = rows.map(function(row) {
    return [
      row.keys[0],
      row.clicks,
      row.impressions,
      row.ctr,
      row.position
    ];
  });

  sheet.getRange(2, 1, data.length, 5).setValues(data);

  // Format CTR as percentage (column D)
  sheet.getRange(2, 4, data.length, 1).setNumberFormat('0.00%');

  // Format Avg Position as 1 decimal (column E)
  sheet.getRange(2, 5, data.length, 1).setNumberFormat('0.0');

  // Auto-resize all columns
  for (var col = 1; col <= 5; col++) {
    sheet.autoResizeColumn(col);
  }
}

/**
 * Writes the list of Search Console properties to the "Properties" sheet.
 * @param {Array<Object>} sites - Array of {siteUrl, permissionLevel}.
 */
function writePropertyList(sites) {
  var sheet = getOrCreateSheet_('Properties');
  sheet.clearContents();

  var headers = [['Property URL', 'Permission Level']];
  sheet.getRange(1, 1, 1, 2).setValues(headers).setFontWeight('bold');

  if (sites.length === 0) {
    return;
  }

  var data = sites.map(function(site) {
    return [site.siteUrl, site.permissionLevel];
  });

  sheet.getRange(2, 1, data.length, 2).setValues(data);

  sheet.autoResizeColumn(1);
  sheet.autoResizeColumn(2);
}

/**
 * Sets up the Settings sheet with labels, default dates, and instructions.
 * Only runs once (checks if A1 is empty).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The Settings sheet.
 */
function initSettingsSheet_(sheet) {
  if (sheet.getRange('A1').getValue() && sheet.getRange('B1').getValue()) {
    return;
  }

  var defaults = getDateRange();

  // Row 1: Labels
  sheet.getRange('A1').setValue('Property URL').setFontWeight('bold');
  sheet.getRange('B1').setValue('Start Date').setFontWeight('bold');
  sheet.getRange('C1').setValue('End Date').setFontWeight('bold');

  // Row 2: Values — dates pre-filled, property URL left blank for user
  sheet.getRange('B2').setValue(defaults.startDate);
  sheet.getRange('C2').setValue(defaults.endDate);

  // Format date cells as plain text so they stay YYYY-MM-DD
  sheet.getRange('B2').setNumberFormat('@');
  sheet.getRange('C2').setNumberFormat('@');

  // Instructions
  sheet.getRange('A4').setValue('How to use:').setFontWeight('bold');
  sheet.getRange('A5').setValue('1. Go to Search Console > 1. List My Properties (in the menu bar above)');
  sheet.getRange('A6').setValue('2. Copy a URL from the "Properties" sheet and paste it into cell A2');
  sheet.getRange('A7').setValue('3. Optionally change the Start Date (B2) and End Date (C2)');
  sheet.getRange('A8').setValue('4. Go to Search Console > 2. Fetch Query Data');
  sheet.getRange('A10').setValue('Notes:').setFontWeight('bold');
  sheet.getRange('A11').setValue('- Dates must be in YYYY-MM-DD format (e.g. 2026-01-15)');
  sheet.getRange('A12').setValue('- Search Console data is delayed ~3 days, so the most recent available data is usually 3 days ago');
  sheet.getRange('A13').setValue('- Property URL example: https://www.example.com/ or sc-domain:example.com');
  sheet.getRange('A11:A13').setFontColor('#888888');

  sheet.autoResizeColumn(1);
  sheet.autoResizeColumn(2);
  sheet.autoResizeColumn(3);
}

/**
 * Reads the Search Console property URL from Settings!A2.
 * @return {string|null} The property URL, or null if empty.
 */
function getPropertyUrl() {
  var sheet = getOrCreateSheet_('Settings');
  initSettingsSheet_(sheet);

  var value = sheet.getRange('A2').getValue();

  if (!value || String(value).trim() === '') {
    return null;
  }

  return String(value).trim();
}

/**
 * Reads start and end dates from Settings!B2 and C2.
 * Falls back to the default 30-day range if cells are empty.
 * Validates that dates are in YYYY-MM-DD format.
 * @return {Object} {startDate: string, endDate: string} in YYYY-MM-DD format.
 */
function getDateRangeFromSettings() {
  var sheet = getOrCreateSheet_('Settings');
  initSettingsSheet_(sheet);

  var defaults = getDateRange();
  var datePattern = /^\d{4}-\d{2}-\d{2}$/;

  var startRaw = String(sheet.getRange('B2').getValue()).trim();
  var endRaw = String(sheet.getRange('C2').getValue()).trim();

  var startDate = (startRaw && datePattern.test(startRaw)) ? startRaw : defaults.startDate;
  var endDate = (endRaw && datePattern.test(endRaw)) ? endRaw : defaults.endDate;

  // Write back resolved values so the user can see what was actually used
  sheet.getRange('B2').setValue(startDate);
  sheet.getRange('C2').setValue(endDate);

  return {
    startDate: startDate,
    endDate: endDate
  };
}
