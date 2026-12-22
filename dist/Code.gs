/**
 * PeopleSearch.im for Google Sheets: the server half of the add-on (Apps Script).
 *
 * It does two things only: reads and writes the open spreadsheet for the side panel, and keeps this user's own
 * connection to PeopleSearch.im. Every lookup is made by the side panel (Sidebar.html) straight to peoplesearch.im from
 * the user's browser, so the script needs no permission to call outside services: its two scopes are the open
 * spreadsheet and the side panel itself.
 *
 * ROWS CAN MOVE WHILE A LIST RUNS. A run takes minutes, and people sort, filter and insert rows meanwhile. So an answer
 * is never written by row number alone: writeAnswers compares the row's own cells with the ones that were looked up,
 * finds the row again when it moved, and leaves an answer out (counted as lost) when its row is gone.
 *
 * Source of truth: packages/google-sheets-addon/src in the PeopleSearch.im workspace. Not edited here.
 *
 * @OnlyCurrentDoc
 */

var CLIENT_ID = 'ps_client_pending';
var AUTHORIZE_URL = 'https://peoplesearch.im/oauth/authorize';
var CONNECTION_KEY = 'connection';
var PENDING_KEY = 'pending';

function onInstall(e) {
  onOpen(e);
}

function onOpen() {
  SpreadsheetApp.getUi().createAddonMenu()
    .addItem('Find emails and profiles', 'openSidebar')
    .addToUi();
}

function openSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('PeopleSearch.im');
  SpreadsheetApp.getUi().showSidebar(html);
}

/* ---------------------------------------------------------------- the spreadsheet */

function sheetById(sheetId) {
  var sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  for (var i = 0; i < sheets.length; i++) if (sheets[i].getSheetId() === sheetId) return sheets[i];
  throw new Error('This tab is no longer in the spreadsheet.');
}

function letterOf(column) {
  var s = '';
  for (var c = column; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return s;
}

/** The open tab: its columns with a few sample cells, how many rows it has, and the rows the user has selected. */
function readSheet() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var lastRow = sheet.getLastRow();
  var lastColumn = sheet.getLastColumn();
  var range = sheet.getActiveRange();
  var info = {
    id: sheet.getSheetId(),
    name: sheet.getName(),
    lastRow: lastRow,
    columns: [],
    selection: range ? { from: range.getRow(), to: range.getLastRow() } : null
  };
  if (lastRow === 0 || lastColumn === 0) return info;
  var top = sheet.getRange(1, 1, Math.min(lastRow, 6), lastColumn).getDisplayValues();
  for (var c = 0; c < lastColumn; c++) {
    var cells = top.map(function (row) { return String(row[c]).trim(); });
    if (cells.join('') === '') continue;
    info.columns.push({ index: c + 1, letter: letterOf(c + 1), cells: cells });
  }
  return info;
}

/** The asked columns of rows from..to, as shown in the sheet. */
function readRows(request) {
  var sheet = sheetById(request.sheetId);
  var to = Math.min(request.to, sheet.getLastRow());
  if (to < request.from) return [];
  var width = Math.max.apply(null, request.columns);
  var values = sheet.getRange(request.from, 1, to - request.from + 1, width).getDisplayValues();
  return values.map(function (row, i) {
    return { row: request.from + i, cells: request.columns.map(function (c) { return String(row[c - 1]).trim(); }) };
  });
}

/** The columns answers go into: the ones a run before made (these headings side by side; one heading alone, such as
 *  "Location", may be the user's own column), else new ones after the last used column. */
function answerColumns(request) {
  var sheet = sheetById(request.sheetId);
  var last = Math.max(sheet.getLastColumn(), 1);
  var headings = request.headings;
  if (request.hasHeader) {
    var head = sheet.getRange(1, 1, 1, last).getDisplayValues()[0].map(function (h) { return String(h).trim(); });
    for (var c = 0; c + headings.length <= head.length; c++) {
      if (headings.every(function (h, i) { return head[c + i] === h; })) return headings.map(function (_, i) { return c + 1 + i; });
    }
  }
  var missing = last + headings.length - sheet.getMaxColumns();
  if (missing > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), missing);
  if (request.hasHeader) {
    var target = sheet.getRange(1, last + 1, 1, headings.length);
    sheet.getRange(1, last).copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    target.setValues([headings]);
  }
  return headings.map(function (_, i) { return last + 1 + i; });
}

/** Text that a spreadsheet would read as a formula stays text. */
function asText(value) {
  var s = value === null || value === undefined ? '' : String(value);
  return /^[=+@\-]/.test(s) ? "'" + s : s;
}

/** Write each answer beside the row it was looked up for, wherever that row is now. */
function writeAnswers(request) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    var sheet = sheetById(request.sheetId);
    var last = sheet.getLastRow();
    var from = request.hasHeader ? 2 : 1;
    var width = Math.max.apply(null, request.keyColumns);
    var rows = last >= from ? sheet.getRange(from, 1, last - from + 1, width).getDisplayValues() : [];
    var keyAt = function (row) {
      var cells = rows[row - from];
      return cells ? request.keyColumns.map(function (c) { return String(cells[c - 1]).trim(); }).join('\u0001') : null;
    };
    var together = request.columns.every(function (c, i) { return c === request.columns[0] + i; });
    var index = null;
    var written = 0;
    var lost = 0;
    request.answers.forEach(function (answer) {
      var key = answer.key.join('\u0001');
      var targets = keyAt(answer.row) === key ? [answer.row] : [];
      if (!targets.length) {
        if (!index) {
          index = {};
          for (var r = from; r <= last; r++) (index[keyAt(r)] = index[keyAt(r)] || []).push(r);
        }
        targets = (index[key] || []).slice(0, 1);
      }
      if (!targets.length) { lost++; return; }
      var values = answer.values.map(asText);
      if (together) sheet.getRange(targets[0], request.columns[0], 1, values.length).setValues([values]);
      else request.columns.forEach(function (column, i) { sheet.getRange(targets[0], column).setValue(values[i]); });
      written++;
    });
    SpreadsheetApp.flush();
    return { written: written, lost: lost };
  } finally {
    lock.releaseLock();
  }
}

/** A new tab for people found from a description, opened for the user. */
function addTab(request) {
  var book = SpreadsheetApp.getActiveSpreadsheet();
  var name = String(request.name).replace(/[\[\]*?:\\\/]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80) || 'People';
  var free = name;
  for (var i = 2; book.getSheetByName(free); i++) free = name + ' ' + i;
  var rows = [request.headings].concat(request.rows).map(function (row) { return row.map(asText); });
  var sheet = book.insertSheet(free);
  sheet.getRange(1, 1, rows.length, request.headings.length).setValues(rows);
  sheet.getRange(1, 1, 1, request.headings.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, Math.min(request.headings.length, 4));
  book.setActiveSheet(sheet);
  return { name: free, rows: request.rows.length };
}

/* ---------------------------------------------------------------- the user's connection to PeopleSearch.im */

function base64Url(bytes) {
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, '');
}

function getConnection() {
  var held = PropertiesService.getUserProperties().getProperty(CONNECTION_KEY);
  return held ? JSON.parse(held) : null;
}

/** Keep what the panel holds: an API key, or the tokens of a one-click connection. Only this user can read it. */
function saveConnection(connection) {
  var kept = {};
  ['kind', 'key', 'access', 'refresh', 'expiresAt', 'clientId'].forEach(function (k) { if (connection[k]) kept[k] = connection[k]; });
  PropertiesService.getUserProperties().setProperty(CONNECTION_KEY, JSON.stringify(kept));
  return true;
}

function clearConnection() {
  var properties = PropertiesService.getUserProperties();
  properties.deleteProperty(CONNECTION_KEY);
  properties.deleteProperty(PENDING_KEY);
  return true;
}

function redirectUri() {
  return 'https://script.google.com/macros/d/' + ScriptApp.getScriptId() + '/usercallback';
}

/** The address that connects a PeopleSearch.im account, with a proof (PKCE) only this user's panel can finish. */
function startConnection() {
  var random = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
  var verifier = base64Url(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, random)) +
    base64Url(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, random + 'v'));
  var challenge = base64Url(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, verifier, Utilities.Charset.US_ASCII));
  var state = ScriptApp.newStateToken().withMethod('finishConnection').withTimeout(900).createToken();
  PropertiesService.getUserProperties().setProperty(PENDING_KEY, JSON.stringify({ verifier: verifier, at: Date.now() }));
  var params = {
    response_type: 'code', client_id: CLIENT_ID, redirect_uri: redirectUri(), code_challenge: challenge,
    code_challenge_method: 'S256', scope: 'peoplesearch offline_access', state: state
  };
  return AUTHORIZE_URL + '?' + Object.keys(params).map(function (k) { return k + '=' + encodeURIComponent(params[k]); }).join('&');
}

/** Where peoplesearch.im sends the user back. The panel, waiting in the sheet, takes the code from here. */
function finishConnection(request) {
  var properties = PropertiesService.getUserProperties();
  var pending = JSON.parse(properties.getProperty(PENDING_KEY) || 'null');
  var code = request && request.parameter ? request.parameter.code : '';
  var words = 'PeopleSearch.im was not connected. You can close this tab and press Connect again in your sheet.';
  if (pending && code) {
    pending.code = code;
    properties.setProperty(PENDING_KEY, JSON.stringify(pending));
    words = 'PeopleSearch.im is connected. Close this tab and go back to your sheet.';
  }
  return HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;font-size:18px;color:#1b2340;padding:48px 24px;text-align:center">' + words + '</div>'
  ).setTitle('PeopleSearch.im');
}

/** The code once it has arrived, handed out one time. */
function takeCode() {
  var properties = PropertiesService.getUserProperties();
  var pending = JSON.parse(properties.getProperty(PENDING_KEY) || 'null');
  if (!pending || !pending.code) return null;
  properties.deleteProperty(PENDING_KEY);
  return { code: pending.code, verifier: pending.verifier, redirectUri: redirectUri(), clientId: CLIENT_ID };
}
