/**
 * Delivery / Throughput Logger  — demo
 * -------------------------------------------------------------------
 * A small Google Apps Script that records work items as they complete
 * and builds a daily throughput summary in a Google Sheet.
 *
 * This is a clean, generic demonstration. It contains no company data
 * and no proprietary logic — it is a reusable technique, not a copy of
 * any internal tool.
 *
 * What it shows:
 *   - logging events to a Sheet via a simple function or web endpoint
 *   - rolling those events up into a daily summary
 *   - a time-driven trigger that runs the summary automatically
 *
 * Setup:
 *   1. Create a Google Sheet with two tabs: "Log" and "Summary".
 *   2. Put the Sheet ID in Script Properties as SHEET_ID
 *      (Project Settings → Script Properties). Never hardcode IDs/keys.
 *   3. Run setup() once to add headers.
 *   4. (Optional) Run createDailyTrigger() once to schedule the summary.
 * -------------------------------------------------------------------
 */

// ---- Config (read from Script Properties, never hardcoded) ----------

function getSheetId_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) {
    throw new Error('SHEET_ID is not set. Add it in Project Settings → Script Properties.');
  }
  return id;
}

var LOG_TAB = 'Log';
var SUMMARY_TAB = 'Summary';

// ---- One-time setup -------------------------------------------------

function setup() {
  var ss = SpreadsheetApp.openById(getSheetId_());
  var log = ss.getSheetByName(LOG_TAB) || ss.insertSheet(LOG_TAB);
  var sum = ss.getSheetByName(SUMMARY_TAB) || ss.insertSheet(SUMMARY_TAB);

  if (log.getLastRow() === 0) {
    log.appendRow(['Timestamp', 'Item ID', 'Category', 'Owner', 'Status']);
  }
  if (sum.getLastRow() === 0) {
    sum.appendRow(['Date', 'Total', 'Completed', 'Rejected', 'In Progress']);
  }
  Logger.log('Setup complete.');
}

// ---- Logging a single item -----------------------------------------

/**
 * Record one work item. Call this from elsewhere in your project,
 * or expose it through doPost() below for external systems.
 *
 * @param {string} itemId    an identifier for the item
 * @param {string} category  a grouping label (e.g. a job type)
 * @param {string} owner     who handled it
 * @param {string} status    "Completed" | "Rejected" | "In Progress"
 */
function logItem(itemId, category, owner, status) {
  var ss = SpreadsheetApp.openById(getSheetId_());
  var log = ss.getSheetByName(LOG_TAB);
  log.appendRow([new Date(), itemId, category, owner, status]);
}

// ---- Optional: accept logs from an external system ------------------

/**
 * Minimal web endpoint. Deploy as a Web App to POST events in, e.g.:
 *   { "itemId": "A123", "category": "batch", "owner": "team", "status": "Completed" }
 *
 * Keep it simple and validate input. For anything sensitive, add a
 * shared token (stored in Script Properties) and check it here.
 */
function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    logItem(
      String(data.itemId || ''),
      String(data.category || ''),
      String(data.owner || ''),
      String(data.status || 'In Progress')
    );
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ---- Daily summary --------------------------------------------------

/**
 * Roll today's log rows up into one summary row.
 * Safe to run repeatedly — it replaces today's summary row if present.
 */
function buildDailySummary() {
  var ss = SpreadsheetApp.openById(getSheetId_());
  var log = ss.getSheetByName(LOG_TAB);
  var sum = ss.getSheetByName(SUMMARY_TAB);

  var rows = log.getDataRange().getValues();
  var today = toDateKey_(new Date());

  var counts = { total: 0, completed: 0, rejected: 0, inProgress: 0 };

  for (var i = 1; i < rows.length; i++) {       // skip header
    var ts = rows[i][0];
    if (!(ts instanceof Date)) continue;
    if (toDateKey_(ts) !== today) continue;

    counts.total++;
    var status = String(rows[i][4]).toLowerCase();
    if (status === 'completed') counts.completed++;
    else if (status === 'rejected') counts.rejected++;
    else counts.inProgress++;
  }

  upsertSummaryRow_(sum, today, counts);
  Logger.log('Summary for %s: %s', today, JSON.stringify(counts));
}

function upsertSummaryRow_(sum, dateKey, counts) {
  var data = sum.getDataRange().getValues();
  var rowIndex = -1;
  for (var i = 1; i < data.length; i++) {
    if (toDateKey_(new Date(data[i][0])) === dateKey) { rowIndex = i + 1; break; }
  }
  var values = [dateKey, counts.total, counts.completed, counts.rejected, counts.inProgress];
  if (rowIndex === -1) {
    sum.appendRow(values);
  } else {
    sum.getRange(rowIndex, 1, 1, values.length).setValues([values]);
  }
}

// ---- Trigger --------------------------------------------------------

/** Run once to schedule the summary every evening. */
function createDailyTrigger() {
  ScriptApp.newTrigger('buildDailySummary')
    .timeBased()
    .everyDays(1)
    .atHour(18)
    .create();
  Logger.log('Daily trigger created for ~18:00.');
}

// ---- Helpers --------------------------------------------------------

function toDateKey_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

// ---- Demo -----------------------------------------------------------

/** Populate a few fake rows so you can see it working. */
function demoSeed() {
  logItem('DEMO-001', 'batch', 'alex', 'Completed');
  logItem('DEMO-002', 'batch', 'sam', 'Rejected');
  logItem('DEMO-003', 'rush', 'alex', 'In Progress');
  buildDailySummary();
}
