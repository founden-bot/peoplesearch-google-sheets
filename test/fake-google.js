/** Enough of Apps Script for dist/ to run in a plain page: a spreadsheet in memory, user properties, and
 *  google.script.run, which hands values over as JSON as the real one does. */
(function (w) {
  class Sheet {
    constructor(id, name, rows) { this.id = id; this.name = name; this.rows = rows; this.max = 26; this.sel = [1, 1]; }
    getSheetId() { return this.id; } getName() { return this.name; }
    getLastRow() { let n = 0; this.rows.forEach((r, i) => { if (r.some((c) => c !== '')) n = i + 1; }); return n; }
    getLastColumn() { let n = 0; this.rows.forEach((r) => r.forEach((c, i) => { if (c !== '' && i + 1 > n) n = i + 1; })); return n; }
    getMaxColumns() { return this.max; } insertColumnsAfter(_, n) { this.max += n; }
    getActiveRange() { return { getRow: () => this.sel[0], getLastRow: () => this.sel[1] }; }
    cell(r, c) { return (this.rows[r - 1] || [])[c - 1] ?? ''; }
    set(r, c, v) { if (c > this.max) throw new Error('outside the grid'); while (this.rows.length < r) this.rows.push([]); const row = this.rows[r - 1]; while (row.length < c) row.push(''); row[c - 1] = String(v).replace(/^'/, ''); }
    getRange(r, c, h = 1, wd = 1) {
      const s = this;
      if (r < 1 || c < 1 || h < 1 || wd < 1) throw new Error('bad range');
      return {
        getDisplayValues: () => Array.from({ length: h }, (_, i) => Array.from({ length: wd }, (_, j) => s.cell(r + i, c + j))),
        setValues: (v) => { if (v.length !== h || v.some((x) => x.length !== wd)) throw new Error('size mismatch'); v.forEach((row, i) => row.forEach((x, j) => s.set(r + i, c + j, x))); },
        setValue: (v) => s.set(r, c, v), copyTo: () => {}, setFontWeight: () => {},
      };
    }
    setFrozenRows() {} autoResizeColumns() {}
  }
  const book = { sheets: [], active: null, getSheets() { return this.sheets; }, getSheetByName(n) { return this.sheets.find((s) => s.name === n) || null; }, insertSheet(n) { const s = new Sheet(100 + this.sheets.length, n, []); this.sheets.push(s); return s; }, setActiveSheet(s) { this.active = s; } };
  const props = {};
  w.fake = { book, props, open(name, rows) { const s = new Sheet(book.sheets.length + 1, name, rows); book.sheets.push(s); book.active = s; return s; } };
  w.SpreadsheetApp = { getActiveSpreadsheet: () => book, getActiveSheet: () => book.active, flush() {}, CopyPasteType: { PASTE_FORMAT: 1 }, getUi: () => ({}) };
  w.PropertiesService = { getUserProperties: () => ({ getProperty: (k) => props[k] ?? null, setProperty: (k, v) => { props[k] = v; }, deleteProperty: (k) => { delete props[k]; } }) };
  w.LockService = { getDocumentLock: () => ({ waitLock() {}, releaseLock() {} }) };
  w.google = { script: { get run() {
    let ok = () => {}, bad = () => {};
    const p = new Proxy({}, { get: (_, k) => k === 'withSuccessHandler' ? (f) => (ok = f, p) : k === 'withFailureHandler' ? (f) => (bad = f, p) : (arg) => setTimeout(() => {
      try { const r = w[k](arg === undefined ? undefined : JSON.parse(JSON.stringify(arg))); ok(r === undefined ? null : JSON.parse(JSON.stringify(r))); } catch (e) { bad(e); }
    }, 5) });
    return p;
  } } };
})(window);
