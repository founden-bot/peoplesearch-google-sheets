/**
 * The spreadsheet as the panel sees it, in Microsoft Excel (Windows, Mac and the web), with the same functions as
 * host-google.js.
 *
 * ROWS CAN MOVE WHILE A LIST RUNS, as in Google Sheets: writeAnswers compares the row's own cells with the ones that were
 * looked up, finds the row again when it moved, and counts an answer as lost when its row is gone. Excel refuses a write
 * while the user is typing in a cell, so every call waits for that (delayForCellEdit).
 *
 * The connection to PeopleSearch.im is kept in this browser's storage for the add-in alone, under the partition Excel
 * names, as Microsoft asks of add-ins (Excel on the web shows the panel inside its own page).
 */
var Host = (function () {
  var CLIENT_ID = '__CLIENT_ID__';
  var SITE = 'https://peoplesearch.im';
  var RETURN = SITE + '/excel-addin/connected.html';
  var ROWS_A_CALL = 4000;
  var ready = Office.onReady();
  var memory = null;

  function run(work) {
    return ready.then(function () { return Excel.run({ delayForCellEdit: true }, work); }).catch(function (e) {
      throw new Error(e && e.code === 'ItemNotFound' ? 'This tab is no longer in the workbook.' : (e && e.message) || 'Excel did not answer. Try again.');
    });
  }
  function clean(v) { return String(v === null || v === undefined ? '' : v).trim(); }
  function letterOf(column) {
    var s = '';
    for (var c = column; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
    return s;
  }
  /** Text that a spreadsheet would read as a formula stays text. */
  function asText(value) {
    var s = value === null || value === undefined ? '' : String(value);
    return /^[=+@\-]/.test(s) ? "'" + s : s;
  }
  /** Where the sheet's content ends: { rows, columns }, both 0 in an empty sheet. */
  async function extent(context, sheet) {
    var used = sheet.getUsedRangeOrNullObject(true);
    used.load('rowIndex,columnIndex,rowCount,columnCount');
    await context.sync();
    return used.isNullObject ? { rows: 0, columns: 0 } : { rows: used.rowIndex + used.rowCount, columns: used.columnIndex + used.columnCount };
  }
  /** The first `width` cells of rows from..to, as shown in the sheet, read in parts: one answer of Excel is limited in size. */
  async function texts(context, sheet, from, to, width) {
    var out = [];
    for (var row = from; row <= to; row += ROWS_A_CALL) {
      var range = sheet.getRangeByIndexes(row - 1, 0, Math.min(ROWS_A_CALL, to - row + 1), width);
      range.load('text');
      await context.sync();
      out = out.concat(range.text);
    }
    return out;
  }

  function readSheet() {
    return run(async function (context) {
      var sheet = context.workbook.worksheets.getActiveWorksheet();
      sheet.load('id,name');
      var end = await extent(context, sheet);
      var info = { id: sheet.id, name: sheet.name, lastRow: end.rows, columns: [], selection: null };
      try {
        var picked = context.workbook.getSelectedRange();
        picked.load('rowIndex,rowCount');
        await context.sync();
        info.selection = { from: picked.rowIndex + 1, to: picked.rowIndex + picked.rowCount };
      } catch (e) { /* several separate areas are selected: only "all rows" can be used */ }
      if (!end.rows) return info;
      var top = await texts(context, sheet, 1, Math.min(end.rows, 6), end.columns);
      for (var c = 0; c < end.columns; c++) {
        var cells = top.map(function (row) { return clean(row[c]); });
        if (cells.join('') !== '') info.columns.push({ index: c + 1, letter: letterOf(c + 1), cells: cells });
      }
      return info;
    });
  }

  function readRows(request) {
    return run(async function (context) {
      var sheet = context.workbook.worksheets.getItem(request.sheetId);
      var to = Math.min(request.to, (await extent(context, sheet)).rows);
      if (to < request.from) return [];
      var rows = await texts(context, sheet, request.from, to, Math.max.apply(null, request.columns));
      return rows.map(function (row, i) { return { row: request.from + i, cells: request.columns.map(function (c) { return clean(row[c - 1]); }) }; });
    });
  }

  /** The columns answers go into: the ones a run before made, else new ones after the last used column. */
  function answerColumns(request) {
    return run(async function (context) {
      var sheet = context.workbook.worksheets.getItem(request.sheetId);
      var last = Math.max((await extent(context, sheet)).columns, 1);
      var headings = request.headings;
      var at = function (first) { return headings.map(function (_, i) { return first + i; }); };
      if (!request.hasHeader) return at(last + 1);
      var head = (await texts(context, sheet, 1, 1, last))[0].map(clean);
      for (var c = 0; c + headings.length <= head.length; c++) {
        if (headings.every(function (h, i) { return head[c + i] === h; })) return at(c + 1);
      }
      var target = sheet.getRangeByIndexes(0, last, 1, headings.length);
      target.copyFrom(sheet.getRangeByIndexes(0, last - 1, 1, 1), Excel.RangeCopyType.formats);
      target.values = [headings];
      await context.sync();
      return at(last + 1);
    });
  }

  function writeAnswers(request) {
    return run(async function (context) {
      var sheet = context.workbook.worksheets.getItem(request.sheetId);
      var last = (await extent(context, sheet)).rows;
      var from = request.hasHeader ? 2 : 1;
      var rows = last >= from ? await texts(context, sheet, from, last, Math.max.apply(null, request.keyColumns)) : [];
      var keyAt = function (row) {
        var cells = rows[row - from];
        return cells ? request.keyColumns.map(function (c) { return clean(cells[c - 1]); }).join('\u0001') : null;
      };
      var index = null;
      var written = 0;
      var lost = 0;
      request.answers.forEach(function (answer) {
        var key = answer.key.join('\u0001');
        var target = keyAt(answer.row) === key ? answer.row : 0;
        if (!target) {
          if (!index) {
            index = {};
            for (var r = last; r >= from; r--) index[keyAt(r)] = r;
          }
          target = index[key] || 0;
        }
        if (!target) { lost++; return; }
        sheet.getRangeByIndexes(target - 1, request.columns[0] - 1, 1, answer.values.length).values = [answer.values.map(asText)];
        written++;
      });
      await context.sync();
      return { written: written, lost: lost };
    });
  }

  /** A new tab for people found from a description, opened for the user. Excel allows 31 characters in its name. */
  function addTab(request) {
    return run(async function (context) {
      var sheets = context.workbook.worksheets;
      sheets.load('items/name');
      await context.sync();
      var taken = sheets.items.map(function (s) { return s.name.toLowerCase(); });
      var name = clean(String(request.name).replace(/[\[\]*?:\\\/]/g, ' ').replace(/\s+/g, ' ').replace(/^['\s]+/, '')).slice(0, 31).replace(/['\s]+$/, '') || 'People';
      var free = name;
      for (var i = 2; taken.indexOf(free.toLowerCase()) >= 0 || free.toLowerCase() === 'history'; i++) free = name.slice(0, 31 - String(i).length - 1).trim() + ' ' + i;
      var rows = [request.headings].concat(request.rows).map(function (row) { return row.map(asText); });
      var sheet = sheets.add(free);
      var range = sheet.getRangeByIndexes(0, 0, rows.length, request.headings.length);
      range.values = rows;
      sheet.getRangeByIndexes(0, 0, 1, request.headings.length).format.font.bold = true;
      sheet.freezePanes.freezeRows(1);
      sheet.getRangeByIndexes(0, 0, rows.length, Math.min(request.headings.length, 4)).format.autofitColumns();
      sheet.activate();
      await context.sync();
      return { name: free, rows: request.rows.length };
    });
  }

  /* -------------------------------------------------------------- the user's connection to PeopleSearch.im */

  function slot() { return (Office.context && Office.context.partitionKey ? Office.context.partitionKey : '') + 'peoplesearch-connection'; }
  async function getConnection() {
    await ready;
    try { var held = window.localStorage.getItem(slot()); return held ? JSON.parse(held) : memory; } catch (e) { return memory; }
  }
  async function saveConnection(connection) {
    memory = connection;
    try { window.localStorage.setItem(slot(), JSON.stringify(connection)); } catch (e) { /* kept while the panel is open */ }
    return true;
  }
  async function clearConnection() {
    memory = null;
    try { window.localStorage.removeItem(slot()); } catch (e) { /* nothing was kept */ }
    return true;
  }

  function base64Url(bytes) { return btoa(String.fromCharCode.apply(null, bytes)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
  function random() { return base64Url(crypto.getRandomValues(new Uint8Array(32))); }

  /** Connects a PeopleSearch.im account in Excel's own dialog window, with a proof (PKCE) only this panel can finish.
   *  Answers what the panel trades for its tokens, or null when the user closed the window. */
  async function authorize() {
    await ready;
    var verifier = random();
    var state = random();
    var challenge = base64Url(new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier))));
    var url = SITE + '/oauth/authorize?' + new URLSearchParams({
      response_type: 'code', client_id: CLIENT_ID, redirect_uri: RETURN, code_challenge: challenge,
      code_challenge_method: 'S256', scope: 'peoplesearch offline_access', state: state
    });
    var answer = await new Promise(function (resolve, reject) {
      Office.context.ui.displayDialogAsync(url, { width: 40, height: 75 }, function (opened) {
        if (opened.status !== Office.AsyncResultStatus.Succeeded) {
          // 12007: a dialog of this add-in is open already. 12009: the user said no to opening it.
          if (opened.error.code === 12009) return resolve(null);
          return reject(new Error(opened.error.code === 12007 ? 'The sign-in window is already open.' : 'Excel could not open the sign-in window. Allow pop-ups for Excel, or use an API key.'));
        }
        var dialog = opened.value;
        dialog.addEventHandler(Office.EventType.DialogMessageReceived, function (e) { dialog.close(); resolve(e.message); });
        dialog.addEventHandler(Office.EventType.DialogEventReceived, function () { resolve(null); });
      });
    });
    var back = answer ? new URLSearchParams(answer) : null;
    if (!back || !back.get('code') || back.get('state') !== state) return null;
    return { code: back.get('code'), verifier: verifier, redirectUri: RETURN, clientId: CLIENT_ID };
  }

  // Excel's own way to the user's browser: a link in a panel may otherwise open inside Excel or not at all.
  document.addEventListener('click', function (e) {
    var link = e.target.closest && e.target.closest('a[href^="https://"]');
    if (!link || !Office.context || !Office.context.requirements || !Office.context.requirements.isSetSupported('OpenBrowserWindowApi', '1.1')) return;
    e.preventDefault();
    Office.context.ui.openBrowserWindow(link.href);
  });

  return {
    client: 'peoplesearch-excel', via: 'excel', help: SITE + '/excel',
    readSheet: readSheet, readRows: readRows, answerColumns: answerColumns, writeAnswers: writeAnswers, addTab: addTab,
    getConnection: getConnection, saveConnection: saveConnection, clearConnection: clearConnection, authorize: authorize
  };
})();
