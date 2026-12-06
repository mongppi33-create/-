/*
 * Workbook access through Office.js (Excel). Same shape as mock-adapter.js:
 *   read(address) / write(address, values) / select(address) / onChange(cb)
 *   loadPage() / savePage(page) / info()
 * Requires ExcelApi 1.9 (Excel 2021, Microsoft 365 on Windows and Mac, Excel on the web).
 */
(function (root) {
  "use strict";
  var SETTINGS_KEY = "xlhtml.page";

  function splitAddress(address) {
    var bang = address.lastIndexOf("!");
    if (bang < 0) return { sheet: null, local: address };
    var sheet = address.slice(0, bang);
    if (sheet.charAt(0) === "'") sheet = sheet.slice(1, -1).replace(/''/g, "'");
    return { sheet: sheet, local: address.slice(bang + 1) };
  }

  function isA1(local) {
    return /^\$?[A-Za-z]{1,3}\$?[0-9]+(?::\$?[A-Za-z]{1,3}\$?[0-9]+)?$/.test(local);
  }

  // A1 address (optionally with sheet) or a workbook-level defined name.
  function getRange(context, address) {
    var parts = splitAddress(address);
    if (parts.sheet !== null) return context.workbook.worksheets.getItem(parts.sheet).getRange(parts.local);
    if (isA1(parts.local)) return context.workbook.worksheets.getActiveWorksheet().getRange(parts.local);
    return context.workbook.names.getItem(parts.local).getRange();
  }

  function create() {
    return {
      kind: "excel",

      read: function (address) {
        return Excel.run(function (context) {
          var range = getRange(context, address).load("values");
          return context.sync().then(function () { return range.values; });
        });
      },

      write: function (address, values) {
        return Excel.run(function (context) {
          getRange(context, address).values = values;
          return context.sync().then(function () { return true; });
        });
      },

      select: function (address) {
        return Excel.run(function (context) {
          var range = getRange(context, address);
          range.worksheet.activate();
          range.select();
          return context.sync().then(function () { return true; });
        });
      },

      // Calls cb (debounced by the runtime) after any edit or recalculation in the workbook.
      onChange: function (cb) {
        return Excel.run(function (context) {
          var sheets = context.workbook.worksheets;
          sheets.onChanged.add(function () { cb(); return Promise.resolve(); });
          sheets.onCalculated.add(function () { cb(); return Promise.resolve(); });
          return context.sync();
        });
      },

      // The page lives inside the workbook (add-in settings), so the file carries it.
      loadPage: function () {
        var page = Office.context.document.settings.get(SETTINGS_KEY);
        return Promise.resolve(page || null);
      },

      savePage: function (page) {
        var settings = Office.context.document.settings;
        if (page) settings.set(SETTINGS_KEY, page);
        else settings.remove(SETTINGS_KEY);
        return new Promise(function (resolve, reject) {
          settings.saveAsync(function (result) {
            if (result.status === Office.AsyncResultStatus.Succeeded) resolve(true);
            else reject(new Error(result.error ? result.error.message : "settings could not be saved"));
          });
        });
      },

      info: function () {
        var d = Office.context.diagnostics || {};
        return Promise.resolve({ host: "Excel", platform: d.platform || "unknown", version: d.version || "", mock: false });
      }
    };
  }

  root.XlExcelAdapter = { create: create, splitAddress: splitAddress };
})(typeof self !== "undefined" ? self : this);
