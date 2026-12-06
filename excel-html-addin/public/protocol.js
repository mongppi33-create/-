/*
 * Message protocol between the add-in runtime and the user page (sandboxed iframe).
 * Shared by the browser runtime and the Node unit tests, so it has no dependencies.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.XlProtocol = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  var CHANNEL = "xlhtml";
  var MAX_CELLS = 20000;
  var MAX_TEXT = 32767; // Excel's per-cell text limit
  var OPS = ["read", "write", "watch", "unwatch", "select", "info"];

  // Sheet!A1 or 'My Sheet'!A1:B2, or a defined name such as Sales_2026.
  var SHEET = "(?:'(?:[^'\\\\\\[\\]*?:/]|'')+'|[A-Za-z_\\u00C0-\\uFFFF][\\w.\\u00C0-\\uFFFF]*)";
  var CELL = "\\$?[A-Za-z]{1,3}\\$?[0-9]{1,7}";
  var RANGE_RE = new RegExp("^(?:" + SHEET + "!)?" + CELL + "(?::" + CELL + ")?$");
  var NAME_RE = /^[A-Za-z_À-￿][\w.À-￿]{0,254}$/;

  function isAddress(text) {
    if (typeof text !== "string" || text.length === 0 || text.length > 300) return false;
    return RANGE_RE.test(text) || (NAME_RE.test(text) && !/^[A-Za-z]{1,3}[0-9]+$/.test(text));
  }

  function columnNumber(letters) {
    var n = 0;
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.toUpperCase().charCodeAt(i) - 64);
    return n;
  }

  // Number of cells an A1 address covers, or null for a defined name (size known only to Excel).
  function cellCount(address) {
    var local = address.slice(address.lastIndexOf("!") + 1).replace(/\$/g, "");
    var m = /^([A-Za-z]{1,3})([0-9]+)(?::([A-Za-z]{1,3})([0-9]+))?$/.exec(local);
    if (!m) return null;
    if (!m[3]) return 1;
    var cols = Math.abs(columnNumber(m[3]) - columnNumber(m[1])) + 1;
    var rows = Math.abs(Number(m[4]) - Number(m[2])) + 1;
    return cols * rows;
  }

  function isCellValue(v) {
    if (v === null) return true;
    if (typeof v === "number") return isFinite(v);
    if (typeof v === "boolean") return true;
    return typeof v === "string" && v.length <= MAX_TEXT;
  }

  function isGrid(values) {
    if (!Array.isArray(values) || values.length === 0) return false;
    var width = Array.isArray(values[0]) ? values[0].length : -1;
    if (width <= 0 || values.length * width > MAX_CELLS) return false;
    for (var r = 0; r < values.length; r++) {
      var row = values[r];
      if (!Array.isArray(row) || row.length !== width) return false;
      for (var c = 0; c < width; c++) if (!isCellValue(row[c])) return false;
    }
    return true;
  }

  // Returns null when the request is acceptable, otherwise a short reason.
  function validateRequest(msg) {
    if (!msg || typeof msg !== "object" || msg.ch !== CHANNEL) return "not an xlhtml message";
    if (typeof msg.id !== "number" || !isFinite(msg.id)) return "missing request id";
    if (OPS.indexOf(msg.op) < 0) return "unknown operation";
    if (msg.op === "info") return null;
    if (!isAddress(msg.address)) return "invalid range address";
    var count = cellCount(msg.address);
    if (count !== null && count > MAX_CELLS) return "range is larger than " + MAX_CELLS + " cells";
    if ((msg.op === "watch" || msg.op === "unwatch") && !/^w[0-9]{1,9}$/.test(String(msg.watchId))) return "invalid watch id";
    if (msg.op === "write") {
      if (!isGrid(msg.values)) return "values must be a rectangular 2D array of text, numbers, booleans or null";
      if (count !== null && count !== msg.values.length * msg.values[0].length) return "values do not match the range size";
    }
    return null;
  }

  function reply(id, ok, payload) {
    return { ch: CHANNEL, id: id, ok: ok, data: ok ? payload : null, error: ok ? null : String(payload) };
  }

  function sameGrid(a, b) {
    if (!a || !b || a.length !== b.length) return false;
    for (var r = 0; r < a.length; r++) {
      if (a[r].length !== b[r].length) return false;
      for (var c = 0; c < a[r].length; c++) if (a[r][c] !== b[r][c]) return false;
    }
    return true;
  }

  return {
    CHANNEL: CHANNEL,
    MAX_CELLS: MAX_CELLS,
    isAddress: isAddress,
    cellCount: cellCount,
    isGrid: isGrid,
    validateRequest: validateRequest,
    reply: reply,
    sameGrid: sameGrid
  };
});
