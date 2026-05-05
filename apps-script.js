// ===== CONFIGURATION =====

const KEYWORDS = [
  'CoinGecko',
  'GeckoTerminal',
  'CoinMarketCap',
  'DexScreener',
  'Birdeye',
  'CoinPaprika',
  'CoinDesk',
  'Glassnode',
  'Moralis',
  'Mobula',
];

const FIXED_START_DATE = '2025-02-02'; // Must be a Sunday for 4-week interval alignment
const SHEET_NAME = 'raw';

const GITHUB_TOKEN =
  '';
const GH_BASE_URL = 'https://api.github.com';
const HEADERS = {
  Accept: 'application/vnd.github+json',
  Authorization: 'Bearer ' + GITHUB_TOKEN,
  'X-GitHub-Api-Version': '2022-11-28',
};

let API_CALL_COUNT = 0;
let BATCH_START_TIME = Date.now();
let TOTAL_REQUESTS_NEEDED = Number.MAX_SAFE_INTEGER;

// ===== UTILITY FUNCTIONS =====

/**
 * Formats a Date object as "YYYY-MM-DD".
 */
function formatDate(date) {
  const year = date.getFullYear();
  const month = (date.getMonth() + 1).toString().padStart(2, '0');
  const day = date.getDate().toString().padStart(2, '0');
  return `${year}-${month}-${day}`;
}

// ===== GITHUB API FUNCTIONS =====

/**
 * Queries GitHub's search API with retry on rate-limit errors.
 */
function searchRepositories(
  query,
  per_page = 30,
  page = 1,
  created_start = '*',
  created_end = '*',
  pushed_start = '*',
  pushed_end = '*',
) {
  if (created_start !== '*' || created_end !== '*') {
    query += ` created:${created_start}..${created_end}`;
  }
  if (pushed_start !== '*' || pushed_end !== '*') {
    query += ` pushed:${pushed_start}..${pushed_end}`;
  }
  const params = { q: query, per_page, page };
  const queryString = Object.keys(params)
    .map((key) => key + '=' + encodeURIComponent(params[key]))
    .join('&');
  const finalUrl = GH_BASE_URL + '/search/repositories?' + queryString;
  const options = {
    method: 'get',
    headers: HEADERS,
    muteHttpExceptions: false,
  };

  const maxRetries = 3;
  for (let attempt = 0; attempt < maxRetries; attempt++) {
    try {
      // Before each call, check if we've used up our batch of 29 calls
      // (GitHub search allows 30 requests per minute)
      if (API_CALL_COUNT > 0 && API_CALL_COUNT % 29 === 0) {
        const elapsed = Date.now() - BATCH_START_TIME;
        const sleepTime = Math.max(0, 61000 - elapsed); // 61s to be safe
        if (sleepTime > 0) {
          Logger.log(
            `Batch of 29 reached (total: ${API_CALL_COUNT}). Sleeping ${Math.ceil(sleepTime / 1000)}s to respect rate limit.`,
          );
          Utilities.sleep(sleepTime);
        }
        BATCH_START_TIME = Date.now();
      }

      API_CALL_COUNT++;
      const response = UrlFetchApp.fetch(finalUrl, options);
      return JSON.parse(response.getContentText());
    } catch (e) {
      if (e.toString().indexOf('API rate limit exceeded') !== -1) {
        Logger.log(
          `Rate limit exceeded. Attempt ${attempt + 1} of ${maxRetries}. Sleeping for 60 seconds.`,
        );
        Utilities.sleep(60000);
        BATCH_START_TIME = Date.now();
      } else {
        throw e;
      }
    }
  }
  throw new Error('Failed to fetch from GitHub after multiple attempts.');
}

/**
 * Returns the total repository count for a keyword, based on the given date type.
 */
function countSearchRepo(keyword, dateType, start, end) {
  let result;
  if (dateType === 'created') {
    result = searchRepositories(keyword, 30, 1, start, end, '*', '*');
  } else if (dateType === 'pushed') {
    result = searchRepositories(keyword, 30, 1, '*', '*', start, end);
  }
  return result.total_count || 0;
}

// ===== INTERVAL GENERATION =====

/**
 * Generates 4-week intervals (Sunday to Saturday) from FIXED_START_DATE
 * until the latest complete 4-week period.
 */
function getFourWeekIntervals(startDateString) {
  const intervals = [];
  const startDate = new Date(startDateString);

  // Ensure start is Sunday
  if (startDate.getDay() !== 0) {
    throw new Error(
      'Start date must be a Sunday. Got: ' +
        formatDate(startDate) +
        ' (day of week: ' +
        startDate.getDay() +
        ')',
    );
  }

  // Calculate latest complete 4-week interval
  const timeZone = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
  const today = new Date(todayStr);

  const daysSinceStart = Math.floor(
    (today - startDate) / (1000 * 60 * 60 * 24),
  );
  const complete4WeekPeriods = Math.floor(daysSinceStart / 28);

  // Generate intervals
  for (let i = 0; i < complete4WeekPeriods; i++) {
    const currentStart = new Date(startDate);
    currentStart.setDate(startDate.getDate() + i * 28);

    const currentEnd = new Date(currentStart);
    currentEnd.setDate(currentStart.getDate() + 27);

    intervals.push({
      start: formatDate(currentStart),
      end: formatDate(currentEnd),
    });
  }

  return intervals;
}

// ===== MAIN BACKFILL =====

/**
 * Main function to backfill the "main" sheet with combined data.
 * Fetches created + pushed counts for each keyword and stores the sum.
 */
function backfillMainData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  // Create sheet if it doesn't exist
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    const header = ['month', ...KEYWORDS];
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    Logger.log('Created new sheet: ' + SHEET_NAME);
  }

  // Build a set of existing months
  const lastRow = sheet.getLastRow();
  const existingMonths = {};
  if (lastRow > 1) {
    const monthColumn = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    monthColumn.forEach((row) => {
      let cellValue = row[0];
      if (cellValue) {
        if (cellValue instanceof Date) cellValue = formatDate(cellValue);
        existingMonths[cellValue] = true;
      }
    });
  }

  // Generate 4-week intervals and filter for missing ones
  const intervals = getFourWeekIntervals(FIXED_START_DATE);
  const intervalsToFill = intervals.filter(
    (interval) => !existingMonths[interval.start],
  );

  if (intervalsToFill.length === 0) {
    Logger.log('No missing intervals. Nothing to backfill.');
    return;
  }

  // Calculate total API calls: KEYWORDS.length * 2 (created + pushed) * intervals
  TOTAL_REQUESTS_NEEDED = intervalsToFill.length * KEYWORDS.length * 2;
  Logger.log(`Total API requests needed: ${TOTAL_REQUESTS_NEEDED}`);
  Logger.log(
    `Estimated time (in minutes): ${Math.ceil(TOTAL_REQUESTS_NEEDED / 30)}`,
  );

  const rowsToAppend = [];

  intervalsToFill.forEach((interval) => {
    const row = [interval.start];

    // For each keyword, fetch created + pushed and sum them
    KEYWORDS.forEach((keyword) => {
      const createdCount = countSearchRepo(
        keyword,
        'created',
        interval.start,
        interval.end,
      );
      const pushedCount = countSearchRepo(
        keyword,
        'pushed',
        interval.start,
        interval.end,
      );
      row.push(createdCount + pushedCount);
    });

    rowsToAppend.push(row);
  });

  // Append new rows
  if (rowsToAppend.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    const numCols = KEYWORDS.length + 1; // month + keywords
    sheet
      .getRange(startRow, 1, rowsToAppend.length, numCols)
      .setValues(rowsToAppend);

    // Sort by month ascending (oldest on top)
    if (sheet.getLastRow() > 1) {
      sheet
        .getRange(2, 1, sheet.getLastRow() - 1, numCols)
        .sort({ column: 1, ascending: true });
    }

    Logger.log(`Backfilled ${rowsToAppend.length} interval(s) of data.`);
  }
}

// ===== ENTRY POINT =====

/**
 * Main entry point for the script.
 */
function myFunction() {
  backfillMainData();
}
