/*
 * In-memory workbook for previewing pages in a normal browser (runtime.html?mock=1)
 * and for the automated tests. Same shape as excel-adapter.js.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.XlMockAdapter = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";
  var DEFAULT_SHEET = "Sheet1";
  var STORAGE_KEY = "xlhtml.mock.page";

  function colNumber(letters) {
    var n = 0;
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n;
  }

  function colLetters(n) {
    var s = "";
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  function parse(address, names) {
    var bang = address.lastIndexOf("!");
    var sheet = DEFAULT_SHEET;
    var local = address;
    if (bang >= 0) {
      sheet = address.slice(0, bang);
      if (sheet.charAt(0) === "'") sheet = sheet.slice(1, -1).replace(/''/g, "'");
      local = address.slice(bang + 1);
    }
    local = local.replace(/\$/g, "").toUpperCase();
    var m = /^([A-Z]{1,3})([0-9]+)(?::([A-Z]{1,3})([0-9]+))?$/.exec(local);
    if (!m) {
      if (bang < 0 && names[address]) return parse(names[address], names);
      throw new Error("The range '" + address + "' does not exist");
    }
    var c1 = colNumber(m[1]), r1 = Number(m[2]);
    var c2 = m[3] ? colNumber(m[3]) : c1, r2 = m[4] ? Number(m[4]) : r1;
    return { sheet: sheet, top: Math.min(r1, r2), left: Math.min(c1, c2), bottom: Math.max(r1, r2), right: Math.max(c1, c2) };
  }

  function create(options) {
    var opts = options || {};
    var cells = {};
    var names = Object.assign({}, opts.names || {});
    var listeners = [];
    var storage = opts.storage === undefined ? (typeof localStorage !== "undefined" ? localStorage : null) : opts.storage;
    var selection = null;

    function key(sheet, row, col) { return sheet + "!" + colLetters(col) + row; }

    function emit() { listeners.slice().forEach(function (cb) { cb(); }); }

    function grid(address) {
      var r = parse(address, names);
      var out = [];
      for (var row = r.top; row <= r.bottom; row++) {
        var line = [];
        for (var col = r.left; col <= r.right; col++) {
          var v = cells[key(r.sheet, row, col)];
          line.push(v === undefined ? "" : v);
        }
        out.push(line);
      }
      return out;
    }

    function put(address, values, silent) {
      var r = parse(address, names);
      var rows = r.bottom - r.top + 1, cols = r.right - r.left + 1;
      if (values.length !== rows || values[0].length !== cols) throw new Error("The number of rows or columns does not match the range");
      for (var i = 0; i < rows; i++) {
        for (var j = 0; j < cols; j++) {
          var v = values[i][j];
          var k = key(r.sheet, r.top + i, r.left + j);
          if (v === null || v === "") delete cells[k];
          else cells[k] = v;
        }
      }
      if (!silent) emit();
    }

    if (opts.seed) Object.keys(opts.seed).forEach(function (addr) { put(addr, opts.seed[addr], true); });

    return {
      kind: "mock",
      read: function (address) {
        try { return Promise.resolve(grid(address)); } catch (e) { return Promise.reject(e); }
      },
      write: function (address, values) {
        try { put(address, values, false); return Promise.resolve(true); } catch (e) { return Promise.reject(e); }
      },
      select: function (address) {
        try { parse(address, names); selection = address; emit(); return Promise.resolve(true); } catch (e) { return Promise.reject(e); }
      },
      onChange: function (cb) { listeners.push(cb); return Promise.resolve(); },
      loadPage: function () {
        if (!storage) return Promise.resolve(null);
        var raw = storage.getItem(STORAGE_KEY);
        return Promise.resolve(raw ? JSON.parse(raw) : null);
      },
      savePage: function (page) {
        if (storage) {
          if (page) storage.setItem(STORAGE_KEY, JSON.stringify(page));
          else storage.removeItem(STORAGE_KEY);
        }
        return Promise.resolve(true);
      },
      info: function () { return Promise.resolve({ host: "Excel (mock)", platform: "browser", version: "", mock: true }); },
      // preview helpers
      getSelection: function () { return selection; },
      colLetters: colLetters
    };
  }

  return { create: create, parse: parse, colLetters: colLetters, DEFAULT_SHEET: DEFAULT_SHEET };
});
