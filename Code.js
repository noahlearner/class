/**
 * Adds a custom menu to the spreadsheet when it opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Search Console')
    .addItem('1. List My Properties', 'listProperties')
    .addItem('2. Fetch Query Data', 'startFetchQueryData')
    .addToUi();
}

/**
 * Lists all Search Console properties the user has access to,
 * writes them to the "Properties" sheet, and activates that sheet.
 */
function listProperties() {
  var ui = SpreadsheetApp.getUi();

  try {
    SpreadsheetApp.getActiveSpreadsheet().toast('Loading your Search Console properties...', 'Please wait');

    var sites = getSiteList();

    if (!sites || sites.length === 0) {
      ui.alert('No Properties Found', 'No Search Console properties were found for your account.', ui.ButtonSet.OK);
      return;
    }

    writePropertyList(sites);

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ss.getSheetByName('Properties').activate();
    ss.toast('Done! Copy a Property URL from column A and paste it into Settings!A2.', 'Found ' + sites.length + ' Properties', 10);
  } catch (error) {
    handleApiError_(error, ui);
  }
}

/**
 * Menu handler for fetching query data.
 * Reads the property URL from Settings!A2, confirms with the user,
 * then fetches the last 30 days of query-level data.
 */
function startFetchQueryData() {
  var ui = SpreadsheetApp.getUi();

  try {
    var siteUrl = getPropertyUrl();

    if (!siteUrl) {
      ui.alert(
        'Missing Property URL',
        'Please enter a Search Console property URL in the Settings sheet (cell A2) before fetching data.\n\n' +
        'Tip: Use "Search Console > 1. List My Properties" first to see your available properties, ' +
        'then copy one of the URLs into Settings!A2.',
        ui.ButtonSet.OK
      );
      return;
    }

    var dateRange = getDateRangeFromSettings();

    var confirmation = ui.alert(
      'Fetch Query Data?',
      'This will download search query data for:\n\n' +
      siteUrl + '\n\n' +
      'Date range: ' + dateRange.startDate + ' to ' + dateRange.endDate + '\n\n' +
      'The results will be written to the "Query Data" sheet. Continue?',
      ui.ButtonSet.YES_NO
    );

    if (confirmation !== ui.Button.YES) {
      return;
    }

    SpreadsheetApp.getActiveSpreadsheet().toast('Fetching data from Search Console... This may take a minute for large sites.', 'Working', -1);

    var rows = fetchAllQueryData(siteUrl, dateRange.startDate, dateRange.endDate);

    if (!rows || rows.length === 0) {
      SpreadsheetApp.getActiveSpreadsheet().toast('');
      ui.alert('No Data', 'No query data found for this property in the date range ' + dateRange.startDate + ' to ' + dateRange.endDate + '.', ui.ButtonSet.OK);
      return;
    }

    writeQueryData(rows);

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ss.getSheetByName('Query Data').activate();
    ss.toast('Done! ' + rows.length + ' queries written to "Query Data" sheet.', 'Success', 10);
  } catch (error) {
    SpreadsheetApp.getActiveSpreadsheet().toast('');
    handleApiError_(error, ui);
  }
}

/**
 * Handles API errors with user-friendly messages.
 * @param {Error} error - The caught error.
 * @param {GoogleAppsScript.Base.Ui} ui - The spreadsheet UI.
 */
function handleApiError_(error, ui) {
  var message = error.message || String(error);

  if (message.indexOf('403') !== -1) {
    ui.alert(
      'Permission Denied (403)',
      'You do not have permission to access this Search Console property.\n\n' +
      'Make sure:\n' +
      '1. The property URL is correct\n' +
      '2. You have access to this property in Search Console\n' +
      '3. The Search Console API is enabled in your Cloud project',
      ui.ButtonSet.OK
    );
  } else if (message.indexOf('401') !== -1) {
    ui.alert(
      'Authorization Required (401)',
      'Your authorization has expired or is missing.\n\n' +
      'Try re-authorizing the script by running it again from the menu.',
      ui.ButtonSet.OK
    );
  } else {
    ui.alert('Error', 'An error occurred:\n\n' + message, ui.ButtonSet.OK);
  }
}
