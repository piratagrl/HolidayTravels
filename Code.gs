/**
 * Holiday Travels — Google Apps Script Backend (Code.gs)
 *
 * Workplace Deployment Instructions (100% Self-Contained, Zero External Calls):
 * 1. Create or open a Google Sheet and choose Extensions -> Apps Script.
 * 2. Paste this file into Code.gs.
 * 3. Create two HTML files in the Apps Script editor:
 *      - index.html        (paste from the "index.html" tab)
 *      - construction.html (paste from the "construction.html" tab)
 * 4. Adjust EVENT_END_DATE_ISO below to the exact date/time the event wraps up.
 * 5. Click Deploy -> New deployment -> Web app:
 *      - Execute as: Me
 *      - Who has access: Anyone within your organization
 * 6. Share the Web App URL with coworkers!
 *    - Preview wrap-up screen anytime by appending ?page=construction to the URL.
 *    - Preview the game after the end date by appending ?page=app to the URL (optional).
 */

/* ===================== CONFIGURATION ===================== */
var EVENT_END_DATE_ISO = '2026-12-31T23:59:59-08:00'; // End-of-month automatic lock
var PROGRESS_SHEET_NAME = 'AppProgress';
var PROGRESS_HEADERS = [
  'Email',
  'UpdatedAt',
  'EngineName',
  'CurrentPart',
  'YardScore',
  'DrivingScore',
  'SwitchboardScore',
  'RouteMapScore',
  'TotalScore',
  'StateJson'
];

var BOARD_SHEET_NAME = '202811_ArrivalBoard';
var BOARD_HEADERS = ['Timestamp', 'EngineName', 'Destination', 'Snack', 'Score', 'Punches'];
var VALID_SHAPES = { star: true, crescent: true, diamond: true, circle: true };
var LOCK_WAIT_MS = 15000;

/* ===================== WEB APP ROUTING ===================== */
/**
 * Serves construction.html once EVENT_END_DATE_ISO passes (or when ?page=construction),
 * otherwise serves the main self-contained game (index.html).
 */
function doGet(e) {
  var pageParam = e && e.parameter && e.parameter.page
    ? String(e.parameter.page).toLowerCase()
    : '';
  var now = new Date();
  var endDate = new Date(EVENT_END_DATE_ISO);
  var isEventOver = !isNaN(endDate.getTime()) && now.getTime() >= endDate.getTime();
  var showWrapUp = pageParam === 'construction' || (isEventOver && pageParam !== 'app');

  var output = showWrapUp
    ? createHtmlSafe_(['construction', 'Construction'])
    : createHtmlSafe_(['index', 'Index']);

  return output
    .setTitle(showWrapUp ? 'Holiday Travels · Season Wrap-Up' : 'Holiday Travels')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Supports either lowercase or capitalized Apps Script HTML filenames gracefully.
 */
function createHtmlSafe_(names) {
  var lastErr = null;
  for (var i = 0; i < names.length; i++) {
    try {
      return HtmlService.createHtmlOutputFromFile(names[i]);
    } catch (err) {
      lastErr = err;
    }
  }
  throw lastErr || new Error('Missing HTML file: ' + names.join(' / '));
}

/* ===================== HELPERS ===================== */
function getActiveEmail_() {
  try {
    var email = Session.getActiveUser().getEmail();
    return email ? String(email).trim().toLowerCase() : '';
  } catch (err) {
    return '';
  }
}

function getSpreadsheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Bind this Apps Script project to a Google Sheet before saving data.');
  }
  return ss;
}

function sanitizeCellText_(value, fallback, maxLen) {
  var s = String(value == null ? '' : value).replace(/\s+/g, ' ').trim();
  if (!s) s = fallback;
  if (s.length > maxLen) s = s.slice(0, maxLen);
  if (/^[=+\-@\t\r]/.test(s)) {
    s = "'" + s;
  }
  return s;
}

function clampScore_(value) {
  var n = Number(value);
  if (!isFinite(n) || n < 0) return 0;
  return Math.min(20000, Math.round(n));
}

function sanitizePunches_(raw) {
  var arr = [];
  if (typeof raw === 'string') {
    try { raw = JSON.parse(raw); } catch (e) { return []; }
  }
  if (!Array.isArray(raw)) return [];
  for (var i = 0; i < raw.length && arr.length < 16; i++) {
    var p = raw[i];
    if (!p || !VALID_SHAPES[p.shape]) continue;
    var x = Math.max(4, Math.min(96, Math.round(Number(p.x) || 0)));
    var y = Math.max(4, Math.min(96, Math.round(Number(p.y) || 0)));
    var rot = Math.max(-35, Math.min(35, Math.round(Number(p.rot) || 0)));
    arr.push({ shape: p.shape, x: x, y: y, rot: rot });
  }
  return arr;
}

function safeDisplayName_(email, engineName) {
  var clean = String(email || '').split('@')[0] || 'Passenger';
  if (clean.length > 24) clean = clean.slice(0, 24);
  return clean + (engineName ? ' · ' + engineName : '');
}

/* ===================== APP PROGRESS & LEADERBOARD ===================== */
function getOrCreateProgressSheet_() {
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(PROGRESS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(PROGRESS_SHEET_NAME);
    sheet.appendRow(PROGRESS_HEADERS);
    sheet.getRange(1, 1, 1, PROGRESS_HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(PROGRESS_HEADERS);
    sheet.getRange(1, 1, 1, PROGRESS_HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getCurrentUserEmail() {
  return getActiveEmail_();
}

/**
 * Saves or updates one player's progress row in AppProgress keyed by Session.getActiveUser().getEmail().
 * Uses LockService.getScriptLock() to prevent write collisions across 300+ concurrent coworkers.
 *
 * @param {Object} payload { engineName, currentPart, scores: { yard, driving, switchboard, sudoku }, state }
 * @return {Object} { ok, email, updatedAt, totalScore, leaderboard }
 */
function savePlayerProgress(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_WAIT_MS);
  try {
    var email = getActiveEmail_() || 'anonymous@local';
    var sheet = getOrCreateProgressSheet_();
    var now = new Date();

    var engineName = sanitizeCellText_(payload && payload.engineName, 'The Fall Flyer', 60);
    var currentPart = sanitizeCellText_(payload && payload.currentPart, 'title', 24);
    var sc = (payload && payload.scores) || {};
    var yard = clampScore_(sc.yard);
    var driving = clampScore_(sc.driving);
    var switchboard = clampScore_(sc.switchboard);
    var routeMap = clampScore_(sc.sudoku);
    var total = yard + driving + switchboard + routeMap;

    var stateStr = '{}';
    try {
      stateStr = JSON.stringify((payload && payload.state) || {}).slice(0, 4000);
    } catch (e) {
      stateStr = '{}';
    }

    var lastRow = sheet.getLastRow();
    var targetRow = -1;
    if (lastRow >= 2) {
      var emails = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < emails.length; i++) {
        if (String(emails[i][0] || '').trim().toLowerCase() === email) {
          targetRow = i + 2;
          break;
        }
      }
    }

    // Keep the player's highest recorded total score if replaying
    if (targetRow > 0) {
      var prevTotal = Number(sheet.getRange(targetRow, 9).getValue()) || 0;
      var bestTotal = Math.max(prevTotal, total);
      sheet.getRange(targetRow, 1, 1, PROGRESS_HEADERS.length).setValues([[
        email, now, engineName, currentPart, yard, driving, switchboard, routeMap, bestTotal, stateStr
      ]]);
      total = bestTotal;
    } else {
      sheet.appendRow([
        email, now, engineName, currentPart, yard, driving, switchboard, routeMap, total, stateStr
      ]);
    }

    return {
      ok: true,
      email: email,
      updatedAt: now.toISOString(),
      totalScore: total,
      leaderboard: getLeaderboard_()
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Loads the signed-in player's saved progress from AppProgress (if any).
 *
 * @return {Object|null}
 */
function loadPlayerProgress() {
  var email = getActiveEmail_();
  if (!email) return null;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return null;
  var sheet = ss.getSheetByName(PROGRESS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return null;

  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, PROGRESS_HEADERS.length).getValues();
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (String(row[0] || '').trim().toLowerCase() === email) {
      var parsedState = {};
      try { parsedState = JSON.parse(String(row[9] || '{}')); } catch (e) {}
      return {
        email: email,
        updatedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1] || ''),
        engineName: String(row[2] || ''),
        currentPart: String(row[3] || 'title'),
        scores: {
          yard: Number(row[4]) || 0,
          driving: Number(row[5]) || 0,
          switchboard: Number(row[6]) || 0,
          sudoku: Number(row[7]) || 0
        },
        totalScore: Number(row[8]) || 0,
        state: parsedState
      };
    }
  }
  return null;
}

function getLeaderboard_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return [];
  var sheet = ss.getSheetByName(PROGRESS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return [];

  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 9).getValues();
  var rows = [];
  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    var score = Number(r[8]) || 0;
    if (score <= 0) continue;
    rows.push({
      label: safeDisplayName_(r[0], String(r[2] || '')),
      engineName: String(r[2] || ''),
      totalScore: score,
      updatedAt: r[1] instanceof Date ? r[1].toISOString() : String(r[1] || '')
    });
  }
  rows.sort(function(a, b) { return b.totalScore - a.totalScore; });
  return rows.slice(0, 25);
}

function getLeaderboard() {
  return getLeaderboard_();
}

/* ===================== ARRIVAL TICKET BOARD ===================== */
function getOrCreateBoardSheet_() {
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(BOARD_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(BOARD_SHEET_NAME);
    sheet.appendRow(BOARD_HEADERS);
    sheet.getRange(1, 1, 1, BOARD_HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(BOARD_HEADERS);
    sheet.getRange(1, 1, 1, BOARD_HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else if (sheet.getLastColumn() < BOARD_HEADERS.length) {
    sheet.getRange(1, 6).setValue('Punches').setFontWeight('bold');
  }
  return sheet;
}

/**
 * Saves one punched arrival stub to 202811_ArrivalBoard and updates the player's AppProgress row.
 * Uses LockService.getScriptLock() for collision-safe writes across 300+ concurrent users.
 */
function saveArrivalStub(entry) {
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_WAIT_MS);
  try {
    var sheet = getOrCreateBoardSheet_();
    var ts = new Date();
    var engineName = sanitizeCellText_(entry && entry.engineName, 'The Fall Flyer', 60);
    var destination = sanitizeCellText_(entry && entry.destination, 'Cozy Home Station', 80);
    var snack = sanitizeCellText_(entry && entry.snack, 'Warm Apple Cider', 80);
    var score = clampScore_(entry && entry.score);
    var punches = sanitizePunches_(entry && entry.punches);

    sheet.appendRow([ts, engineName, destination, snack, score, JSON.stringify(punches)]);
    return getArrivalStubs();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Reads up to the 40 most recent arrival stubs from 202811_ArrivalBoard.
 */
function getArrivalStubs() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return [];
  var sheet = ss.getSheetByName(BOARD_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return [];

  var lastRow = sheet.getLastRow();
  var startRow = Math.max(2, lastRow - 39);
  var numRows = lastRow - startRow + 1;
  var numCols = Math.min(6, Math.max(5, sheet.getLastColumn()));
  var values = sheet.getRange(startRow, 1, numRows, numCols).getValues();

  var list = [];
  for (var i = values.length - 1; i >= 0; i--) {
    var row = values[i];
    var ts = row[0] instanceof Date ? row[0].toISOString() : String(row[0] || '');
    var punches = numCols >= 6 ? sanitizePunches_(row[5]) : [];
    list.push({
      timestamp: ts,
      engineName: String(row[1] || ''),
      destination: String(row[2] || ''),
      snack: String(row[3] || ''),
      score: Number(row[4]) || 0,
      punches: punches
    });
  }
  return list;
}
