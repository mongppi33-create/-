const test = require("node:test");
const assert = require("node:assert/strict");
const P = require("../../public/protocol.js");

const req = (fields) => ({ ch: "xlhtml", id: 1, ...fields });

test("accepts plain, sheet-qualified, quoted and absolute addresses", () => {
  for (const a of ["A1", "B2:C7", "Sheet1!A1:C7", "'My Sheet'!A1", "'O''Brien'!$A$1:$B$2", "시트1!A1", "Sales_2026"]) {
    assert.equal(P.isAddress(a), true, a);
  }
});

test("rejects addresses that are not ranges or names", () => {
  for (const a of ["", "A1;DROP", "=SUM(A1)", "A1:B", "Sheet1!", "javascript:alert(1)", "x".repeat(301), 5, null]) {
    assert.equal(P.isAddress(a), false, String(a));
  }
});

test("counts cells of A1 ranges and returns null for names", () => {
  assert.equal(P.cellCount("A1"), 1);
  assert.equal(P.cellCount("Sheet1!A1:C7"), 21);
  assert.equal(P.cellCount("C7:A1"), 21);
  assert.equal(P.cellCount("AA1:AB2"), 4);
  assert.equal(P.cellCount("Sales_2026"), null);
});

test("validates request envelope and operation", () => {
  assert.match(P.validateRequest(null), /not an xlhtml/);
  assert.match(P.validateRequest({ ch: "other", id: 1, op: "read" }), /not an xlhtml/);
  assert.match(P.validateRequest(req({ id: "1", op: "read", address: "A1" })), /request id/);
  assert.match(P.validateRequest(req({ op: "eval", address: "A1" })), /unknown operation/);
  assert.equal(P.validateRequest(req({ op: "info" })), null);
  assert.equal(P.validateRequest(req({ op: "read", address: "Sheet1!A1:C7" })), null);
});

test("rejects ranges above the cell limit", () => {
  assert.match(P.validateRequest(req({ op: "read", address: "A1:Z1000" })), /larger than/);
});

test("write needs a rectangular grid of primitive values matching the range", () => {
  assert.equal(P.validateRequest(req({ op: "write", address: "A1:B2", values: [[1, "a"], [true, null]] })), null);
  assert.match(P.validateRequest(req({ op: "write", address: "A1:B2", values: [[1, 2], [3]] })), /rectangular/);
  assert.match(P.validateRequest(req({ op: "write", address: "A1", values: [[{}]] })), /rectangular/);
  assert.match(P.validateRequest(req({ op: "write", address: "A1", values: [[Infinity]] })), /rectangular/);
  assert.match(P.validateRequest(req({ op: "write", address: "A1:B2", values: [[1]] })), /do not match/);
  assert.match(P.validateRequest(req({ op: "write", address: "A1", values: [] })), /rectangular/);
});

test("watch requires a well-formed watch id", () => {
  assert.equal(P.validateRequest(req({ op: "watch", address: "A1", watchId: "w3" })), null);
  assert.match(P.validateRequest(req({ op: "watch", address: "A1", watchId: "__proto__" })), /watch id/);
});

test("reply and sameGrid helpers", () => {
  assert.deepEqual(P.reply(4, true, [[1]]), { ch: "xlhtml", id: 4, ok: true, data: [[1]], error: null });
  assert.deepEqual(P.reply(4, false, "nope"), { ch: "xlhtml", id: 4, ok: false, data: null, error: "nope" });
  assert.equal(P.sameGrid([[1, "a"]], [[1, "a"]]), true);
  assert.equal(P.sameGrid([[1, "a"]], [[1, "b"]]), false);
  assert.equal(P.sameGrid([[1]], [[1], [2]]), false);
});
