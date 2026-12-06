/*
 * Page-side API. The runtime injects this file into every page before the page's own scripts,
 * so a page uses `xl` without including anything.
 *
 *   await xl.ready                        -> { host, platform, mock }
 *   await xl.read("Sheet1!A1:B6")         -> [[...], ...]   (2D array of values)
 *   await xl.write("Sheet1!D2", [[42]])   -> true
 *   const stop = xl.watch("A1:B6", values => ...)   // called now and on every change
 *   await xl.select("Sheet1!A1")          // moves the Excel selection
 *   window.addEventListener("xlhide"/"xlshow", ...) // pause / resume loops
 */
(function () {
  "use strict";
  var CHANNEL = "xlhtml";
  var nextId = 1;
  var pending = {};
  var watchers = {};

  function send(op, fields) {
    var id = nextId++;
    var msg = { ch: CHANNEL, id: id, op: op };
    for (var k in fields) if (Object.prototype.hasOwnProperty.call(fields, k)) msg[k] = fields[k];
    return new Promise(function (resolve, reject) {
      pending[id] = { resolve: resolve, reject: reject };
      window.parent.postMessage(msg, "*");
    });
  }

  window.addEventListener("message", function (event) {
    if (event.source !== window.parent) return;
    var msg = event.data;
    if (!msg || msg.ch !== CHANNEL) return;
    if (msg.push === "change") {
      var cb = watchers[msg.watchId];
      if (cb) cb(msg.values);
      return;
    }
    if (msg.push === "visibility") {
      window.dispatchEvent(new Event(msg.visible ? "xlshow" : "xlhide"));
      return;
    }
    var p = pending[msg.id];
    if (!p) return;
    delete pending[msg.id];
    if (msg.ok) p.resolve(msg.data);
    else p.reject(new Error(msg.error));
  });

  var xl = {
    ready: null,
    read: function (address) { return send("read", { address: address }); },
    write: function (address, values) { return send("write", { address: address, values: values }); },
    select: function (address) { return send("select", { address: address }); },
    info: function () { return send("info", {}); },
    watch: function (address, callback) {
      var watchId = "w" + nextId;
      watchers[watchId] = callback;
      send("watch", { address: address, watchId: watchId }).then(callback, function (err) {
        delete watchers[watchId];
        window.dispatchEvent(new CustomEvent("xlerror", { detail: err.message }));
      });
      return function stop() {
        delete watchers[watchId];
        send("unwatch", { address: address, watchId: watchId }).catch(function () {});
      };
    }
  };
  xl.ready = xl.info();
  window.xl = xl;
})();
