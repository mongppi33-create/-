/*
 * Runtime side of the page <-> workbook bridge. Independent of the DOM so it can be unit-tested:
 * give it an adapter and a `post(msg)` function, feed it requests with handle(msg).
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory(require("./protocol.js"));
  else root.XlBridge = factory(root.XlProtocol);
})(typeof self !== "undefined" ? self : this, function (P) {
  "use strict";
  var MAX_IN_FLIGHT = 64;   // requests a page may have open at once
  var MAX_WATCHES = 32;     // ranges a page may watch
  var CHANGE_DELAY_MS = 120;

  function create(adapter, post, options) {
    var opts = options || {};
    var inFlight = 0;
    var watches = {};        // watchId -> { address, last }
    var timer = null;
    var delay = opts.changeDelay === undefined ? CHANGE_DELAY_MS : opts.changeDelay;
    var setT = opts.setTimeout || setTimeout;

    function run(msg) {
      switch (msg.op) {
        case "info": return adapter.info();
        case "read": return adapter.read(msg.address);
        case "write": return adapter.write(msg.address, msg.values);
        case "select": return adapter.select(msg.address);
        case "unwatch":
          delete watches[msg.watchId];
          return Promise.resolve(true);
        case "watch":
          if (!watches[msg.watchId] && Object.keys(watches).length >= MAX_WATCHES) {
            return Promise.reject(new Error("too many watched ranges (limit " + MAX_WATCHES + ")"));
          }
          return adapter.read(msg.address).then(function (values) {
            watches[msg.watchId] = { address: msg.address, last: values };
            return values;
          });
        default: return Promise.reject(new Error("unknown operation"));
      }
    }

    function handle(msg) {
      var problem = P.validateRequest(msg);
      if (problem) {
        if (msg && typeof msg.id === "number") post(P.reply(msg.id, false, problem));
        return Promise.resolve();
      }
      if (inFlight >= MAX_IN_FLIGHT) {
        post(P.reply(msg.id, false, "too many requests at once"));
        return Promise.resolve();
      }
      inFlight++;
      return run(msg).then(
        function (data) { post(P.reply(msg.id, true, data === undefined ? true : data)); },
        function (err) { post(P.reply(msg.id, false, (err && err.message) || "request failed")); }
      ).then(function () { inFlight--; });
    }

    // Re-read every watched range; push only the ones whose values changed.
    function refresh() {
      timer = null;
      var ids = Object.keys(watches);
      return Promise.all(ids.map(function (id) {
        var w = watches[id];
        return adapter.read(w.address).then(function (values) {
          if (!watches[id] || P.sameGrid(values, w.last)) return;
          watches[id] = { address: w.address, last: values };
          post({ ch: P.CHANNEL, push: "change", watchId: id, values: values });
        }, function () { /* range deleted or renamed: keep the last values */ });
      }));
    }

    function workbookChanged() {
      if (timer !== null) return;
      timer = setT(refresh, delay);
    }

    function reset() { watches = {}; inFlight = 0; }

    return { handle: handle, workbookChanged: workbookChanged, refresh: refresh, reset: reset,
      watchCount: function () { return Object.keys(watches).length; } };
  }

  return { create: create, MAX_IN_FLIGHT: MAX_IN_FLIGHT, MAX_WATCHES: MAX_WATCHES };
});
