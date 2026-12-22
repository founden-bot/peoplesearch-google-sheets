/** Enough of Office.js for the Excel panel to run in a plain page, over the same book in memory as fake-google.js.
 *  As in Excel, a value read before it was loaded and synced throws, and a write reaches the sheet only at sync. */
(function (w) {
  const book = w.fake.book;
  const Proxied = (get) => { const o = { loaded: {}, asked: [] }; o.load = (names) => o.asked.push(...names.split(',')); o.settle = () => { const v = get(); o.asked.forEach((n) => { n = n.split('/')[0]; o.loaded[n] = v[n]; }); o.asked = []; }; return new Proxy(o, { get: (t, k) => k in t ? t[k] : k === 'then' ? undefined : (() => { if (!(k in t.loaded)) throw new Error('The property ' + String(k) + ' is not available. Call load and sync first.'); return t.loaded[k]; })(), set: (t, k, v) => { t[k] = v; return true; } }); };
  w.Office = {
    onReady: (f) => Promise.resolve({ host: 'Excel' }).then((i) => (f && f(i), i)),
    AsyncResultStatus: { Succeeded: 'succeeded' }, EventType: { DialogMessageReceived: 'message', DialogEventReceived: 'event' },
    context: { partitionKey: 'part-', requirements: { isSetSupported: () => true }, ui: {
      openBrowserWindow: (u) => { (w.fake.opened = w.fake.opened || []).push(u); },
      displayDialogAsync: (url, _, done) => { const h = {}; w.fake.dialog = { url, send: (m) => h.message({ message: m }), close: () => h.event({ error: 12006 }), closed: false }; done({ status: 'succeeded', value: { addEventHandler: (t, f) => { h[t] = f; }, close: () => { w.fake.dialog.closed = true; } } }); },
    } },
  };
  w.Excel = { RangeCopyType: { formats: 'Formats' }, run: async (options, work) => {
    const open = []; const writes = [];
    const keep = (p) => (open.push(p), p);
    const real = (id) => { const s = book.sheets.find((x) => String(x.id) === id); if (!s) throw Object.assign(new Error('gone'), { code: 'ItemNotFound' }); return s; };
    const range = (s, r, c, h, wd) => {
      const p = keep(Proxied(() => ({ rowIndex: r, columnIndex: c, rowCount: h, columnCount: wd, text: Array.from({ length: h }, (_, i) => Array.from({ length: wd }, (_, j) => s().cell(r + i + 1, c + j + 1))) })));
      return new Proxy(p, { get: (t, k) => k === 'copyFrom' ? () => {} : k === 'format' ? { font: {}, autofitColumns() {} } : t[k], set: (t, k, v) => { if (k !== 'values') throw new Error('unknown property ' + k); if (v.length !== h || v.some((x) => x.length !== wd)) throw new Error('size mismatch'); writes.push(() => { s().max = 1e4; v.forEach((row, i) => row.forEach((x, j) => s().set(r + i + 1, c + j + 1, x))); }); return true; } });
    };
    const sheet = (s) => { const p = keep(Proxied(() => ({ id: String(s().id), name: s().name }))); return new Proxy(p, { get: (t, k) => ({
      getUsedRangeOrNullObject: () => keep(Proxied(() => ({ isNullObject: !s().getLastRow(), rowIndex: 0, columnIndex: 0, rowCount: s().getLastRow(), columnCount: s().getLastColumn() }))),
      getRangeByIndexes: (r, c, h, wd) => { if (r < 0 || c < 0 || h < 1 || wd < 1) throw new Error('bad range'); return range(s, r, c, h, wd); },
      freezePanes: { freezeRows() {} }, activate: () => writes.push(() => book.setActiveSheet(s())),
    })[k] ?? t[k] }); };
    const names = keep(Proxied(() => ({ items: book.sheets.map((s) => ({ name: s.name })) })));
    const context = {
      sync: async () => { await new Promise((r) => setTimeout(r, 2)); writes.splice(0).forEach((f) => f()); open.forEach((p) => { p.settle(); if ('isNullObject' in p.loaded === false) try { p.loaded.isNullObject = undefined; } catch (e) { /* */ } }); },
      workbook: { getSelectedRange: () => { const s = book.active; return range(() => s, s.sel[0] - 1, 0, s.sel[1] - s.sel[0] + 1, 1); }, worksheets: new Proxy(names, { get: (t, k) => ({
        getActiveWorksheet: () => { const s = book.active; return sheet(() => s); }, getItem: (id) => sheet(() => real(id)),
        add: (n) => { if (n.length > 31 || /[\[\]*?:\\/]/.test(n) || book.sheets.some((s) => s.name.toLowerCase() === n.toLowerCase())) throw new Error('bad sheet name ' + n); let made; writes.push(() => { made = book.insertSheet(n); }); return sheet(() => made); },
      })[k] ?? t[k] }) },
    };
    return work(context);
  } };
})(window);
