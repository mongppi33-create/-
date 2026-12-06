const test = require("node:test");
const assert = require("node:assert/strict");
const Bridge = require("../../public/bridge.js");
const Mock = require("../../public/mock-adapter.js");

function setup() {
  const adapter = Mock.create({ storage: null, seed: { "Sheet1!A1:B2": [["x", 1], ["y", 2]] }, names: { 표: "Sheet1!A1:B2" } });
  const sent = [];
  const bridge = Bridge.create(adapter, (m) => sent.push(m), { setTimeout: (fn) => { fn(); return 1; } });
  return { adapter, sent, bridge };
}

test("read returns the range values", async () => {
  const { bridge, sent } = setup();
  await bridge.handle({ ch: "xlhtml", id: 1, op: "read", address: "Sheet1!A1:B2" });
  assert.deepEqual(sent[0], { ch: "xlhtml", id: 1, ok: true, data: [["x", 1], ["y", 2]], error: null });
});

test("defined names resolve to their range", async () => {
  const { bridge, sent } = setup();
  await bridge.handle({ ch: "xlhtml", id: 1, op: "read", address: "표" });
  assert.deepEqual(sent[0].data, [["x", 1], ["y", 2]]);
});

test("write changes the workbook", async () => {
  const { bridge, sent, adapter } = setup();
  await bridge.handle({ ch: "xlhtml", id: 2, op: "write", address: "B1:B2", values: [[10], [20]] });
  assert.equal(sent[0].ok, true);
  assert.deepEqual(await adapter.read("A1:B2"), [["x", 10], ["y", 20]]);
});

test("invalid requests get an error reply and never reach the adapter", async () => {
  const { bridge, sent } = setup();
  await bridge.handle({ ch: "xlhtml", id: 3, op: "write", address: "A1", values: [[1, 2]] });
  assert.equal(sent[0].ok, false);
  assert.match(sent[0].error, /do not match/);
});

test("messages without an id are dropped silently", async () => {
  const { bridge, sent } = setup();
  await bridge.handle({ ch: "xlhtml", op: "read", address: "A1" });
  await bridge.handle("hello");
  assert.equal(sent.length, 0);
});

test("adapter errors are reported to the page", async () => {
  const { bridge, sent } = setup();
  await bridge.handle({ ch: "xlhtml", id: 4, op: "read", address: "Unknown_Name" });
  assert.equal(sent[0].ok, false);
  assert.match(sent[0].error, /does not exist/);
});

test("watch replies with current values and pushes only real changes", async () => {
  const { bridge, sent, adapter } = setup();
  adapter.onChange(() => bridge.workbookChanged());
  await bridge.handle({ ch: "xlhtml", id: 5, op: "watch", address: "A1:B2", watchId: "w5" });
  assert.deepEqual(sent[0].data, [["x", 1], ["y", 2]]);

  await adapter.write("D9", [[1]]);           // outside the watched range
  await bridge.refresh();
  assert.equal(sent.length, 1);

  await adapter.write("B2", [[99]]);
  await bridge.refresh();
  const push = sent.find((m) => m.push === "change");
  assert.deepEqual(push, { ch: "xlhtml", push: "change", watchId: "w5", values: [["x", 1], ["y", 99]] });
});

test("unwatch stops pushes", async () => {
  const { bridge, sent, adapter } = setup();
  await bridge.handle({ ch: "xlhtml", id: 6, op: "watch", address: "A1", watchId: "w6" });
  await bridge.handle({ ch: "xlhtml", id: 7, op: "unwatch", address: "A1", watchId: "w6" });
  await adapter.write("A1", [["z"]]);
  await bridge.refresh();
  assert.equal(sent.filter((m) => m.push).length, 0);
  assert.equal(bridge.watchCount(), 0);
});

test("watch count is limited", async () => {
  const { bridge, sent } = setup();
  for (let i = 0; i < Bridge.MAX_WATCHES + 1; i++) {
    await bridge.handle({ ch: "xlhtml", id: 100 + i, op: "watch", address: "A1", watchId: "w" + i });
  }
  const last = sent[sent.length - 1];
  assert.equal(last.ok, false);
  assert.match(last.error, /too many watched/);
});

test("in-flight requests are limited", async () => {
  const slow = { read: () => new Promise(() => {}), info: () => Promise.resolve({}) };
  const sent = [];
  const bridge = Bridge.create(slow, (m) => sent.push(m));
  for (let i = 0; i < Bridge.MAX_IN_FLIGHT + 1; i++) bridge.handle({ ch: "xlhtml", id: i + 1, op: "read", address: "A1" });
  await new Promise((r) => setImmediate(r));
  assert.equal(sent.length, 1);
  assert.match(sent[0].error, /too many requests/);
});
