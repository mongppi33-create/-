const test = require("node:test");
const assert = require("node:assert/strict");
const Doc = require("../../public/page-doc.js");
const Mock = require("../../public/mock-adapter.js");

const SDK = "window.xl = {}; // </script> inside";

test("injects the page API right after <head>", () => {
  const out = Doc.inject('<!DOCTYPE html><html><head><title>t</title></head><body><script>x()</script></body></html>', SDK);
  assert.ok(out.indexOf("window.xl") < out.indexOf("<title>"));
  assert.ok(out.indexOf("window.xl") < out.indexOf("x()"));
});

test("escapes a closing script tag inside the injected code", () => {
  const out = Doc.inject("<head></head>", SDK);
  assert.ok(!out.includes("// </script> inside"));
  assert.ok(out.includes("<\\/script> inside"));
});

test("adds a head when the page has none", () => {
  assert.match(Doc.inject("<html><body>hi</body></html>", "a()"), /^<html><head><script>a\(\)<\/script><\/head><body>/);
  assert.match(Doc.inject("<div>hi</div>", "a()"), /^<script>a\(\)<\/script><div>/);
});

test("check rejects empty or non-HTML input", () => {
  assert.equal(Doc.check("").ok, false);
  assert.equal(Doc.check("just words").ok, false);
  assert.equal(Doc.check("<div>ok</div>").ok, true);
});

test("check warns about large pages and relative links", () => {
  const big = "<div>" + "x".repeat(Doc.SOFT_LIMIT) + "</div>";
  assert.match(Doc.check(big).warning, /MB/);
  assert.match(Doc.check('<link rel="stylesheet" href="kit.css"><div></div>').warning, /npm run pack/);
  assert.equal(Doc.check('<link rel="stylesheet" href="https://cdn.example/x.css"><div></div>').warning, null);
});

test("mock adapter stores the page in the given storage", async () => {
  const store = new Map();
  const storage = { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, v), removeItem: (k) => store.delete(k) };
  const a = Mock.create({ storage });
  assert.equal(await a.loadPage(), null);
  await a.savePage({ html: "<div></div>", name: "p" });
  assert.equal((await a.loadPage()).name, "p");
  await a.savePage(null);
  assert.equal(await a.loadPage(), null);
});

test("mock adapter handles quoted sheet names and empty cells", async () => {
  const a = Mock.create({ storage: null });
  await a.write("'My Sheet'!B2:C2", [[1, ""]]);
  assert.deepEqual(await a.read("'My Sheet'!A2:C2"), [["", 1, ""]]);
  await assert.rejects(a.write("A1:B1", [[1]]), /does not match/);
});
