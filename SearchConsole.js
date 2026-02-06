/**
 * Search Console API layer.
 *
 * All functions call the Search Console REST API v3 via UrlFetchApp
 * using the current user's OAuth token for authentication.
 */

var GSC_API_BASE = 'https://www.googleapis.com/webmasters/v3';
var ROW_LIMIT = 25000;
var MAX_RETRIES = 3;
var INITIAL_BACKOFF_MS = 1000;

/**
 * Returns the authorization headers for Search Console API requests.
 * @return {Object} Headers object with Authorization bearer token.
 */
function getAuthHeaders_() {
  return {
    'Authorization': 'Bearer ' + ScriptApp.getOAuthToken(),
    'Content-Type': 'application/json'
  };
}

/**
 * Makes an API request with exponential backoff retry for rate limiting.
 * @param {string} url - The API endpoint URL.
 * @param {Object} options - The UrlFetchApp options.
 * @return {Object} Parsed JSON response.
 */
function fetchWithRetry_(url, options) {
  var backoffMs = INITIAL_BACKOFF_MS;

  for (var attempt = 0; attempt < MAX_RETRIES; attempt++) {
    var response = UrlFetchApp.fetch(url, options);
    var statusCode = response.getResponseCode();

    if (statusCode === 200) {
      return JSON.parse(response.getContentText());
    }

    if (statusCode === 429 && attempt < MAX_RETRIES - 1) {
      Utilities.sleep(backoffMs);
      backoffMs = backoffMs * 2;
      continue;
    }

    throw new Error('API request failed with status ' + statusCode + ': ' + response.getContentText());
  }
}

/**
 * Retrieves the list of Search Console properties the user has access to.
 * @return {Array<Object>} Array of {siteUrl, permissionLevel} objects.
 */
function getSiteList() {
  var url = GSC_API_BASE + '/sites';
  var options = {
    'method': 'get',
    'headers': getAuthHeaders_(),
    'muteHttpExceptions': true
  };

  var data = fetchWithRetry_(url, options);
  return data.siteEntry || [];
}

/**
 * Fetches a single page of query-level Search Analytics data.
 * @param {string} siteUrl - The Search Console property URL.
 * @param {string} startDate - Start date in YYYY-MM-DD format.
 * @param {string} endDate - End date in YYYY-MM-DD format.
 * @param {number} startRow - The row offset for pagination.
 * @return {Array<Object>} Array of row objects with keys, clicks, impressions, ctr, position.
 */
function fetchQueryPage_(siteUrl, startDate, endDate, startRow) {
  var encodedUrl = encodeURIComponent(siteUrl);
  var url = GSC_API_BASE + '/sites/' + encodedUrl + '/searchAnalytics/query';

  var payload = {
    'startDate': startDate,
    'endDate': endDate,
    'dimensions': ['query'],
    'rowLimit': ROW_LIMIT,
    'startRow': startRow || 0
  };

  var options = {
    'method': 'post',
    'headers': getAuthHeaders_(),
    'payload': JSON.stringify(payload),
    'muteHttpExceptions': true
  };

  var data = fetchWithRetry_(url, options);
  return data.rows || [];
}

/**
 * Fetches all query-level data with automatic pagination.
 * Keeps requesting pages of 25,000 rows until the API returns fewer rows
 * than the limit or an empty result.
 * @param {string} siteUrl - The Search Console property URL.
 * @param {string} startDate - Start date in YYYY-MM-DD format.
 * @param {string} endDate - End date in YYYY-MM-DD format.
 * @return {Array<Object>} All query rows concatenated.
 */
function fetchAllQueryData(siteUrl, startDate, endDate) {
  var allRows = [];
  var startRow = 0;
  var pageNum = 1;
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  while (true) {
    ss.toast('Fetching page ' + pageNum + ' (' + allRows.length + ' queries so far)...', 'Working', -1);

    var rows = fetchQueryPage_(siteUrl, startDate, endDate, startRow);

    if (!rows || rows.length === 0) {
      break;
    }

    allRows = allRows.concat(rows);
    startRow = startRow + ROW_LIMIT;
    pageNum = pageNum + 1;

    if (rows.length < ROW_LIMIT) {
      break;
    }
  }

  return allRows;
}

/**
 * Calculates the date range for the last 30 days of available data.
 * Accounts for Google Search Console's ~3-day data delay by ending
 * 3 days ago and starting 33 days ago.
 * @return {Object} {startDate: string, endDate: string} in YYYY-MM-DD format.
 */
function getDateRange() {
  var now = new Date();

  var endDate = new Date(now);
  endDate.setDate(endDate.getDate() - 3);

  var startDate = new Date(now);
  startDate.setDate(startDate.getDate() - 33);

  return {
    startDate: formatDate_(startDate),
    endDate: formatDate_(endDate)
  };
}

/**
 * Formats a Date object as YYYY-MM-DD.
 * @param {Date} date - The date to format.
 * @return {string} Formatted date string.
 */
function formatDate_(date) {
  var year = date.getFullYear();
  var month = String(date.getMonth() + 1).padStart(2, '0');
  var day = String(date.getDate()).padStart(2, '0');
  return year + '-' + month + '-' + day;
}
