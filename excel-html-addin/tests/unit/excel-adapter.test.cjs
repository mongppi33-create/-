// Excel adapter against a fake Office.js object model (the real one exists only inside Excel).
const test = require("node:test");
const assert = require("node:assert/strict");
const vm = require("node:vm");
const fs = require("node:fs");
const path = require("node:path");

const SOURCE = fs.readFileSync(path.join(__dirname, "../../public/excel-adapter.js"), "utf8");

function fakeOffice() {
  const log = [];
  const handlers = { changed: [], calculated: [] };
  const settings = new Map();
  const range = (where) => ({
    where, values: [["v"]],
    load() { log.push(["load", where]); return this; },
    select() { log.push(["select", where]); },
    worksheet: { activate() { log.push(["activate", where]); } }
  });
  const context = {
    workbook: {
      worksheets: {
        getItem: (name) => ({ getRange: (a) => range(`${name}|${a}`) }),
        getActiveWorksheet: () => ({ getRange: (a) => range(`active|${a}`) }),
        onChanged: { add: (h) => handlers.changed.push(h) },
        onCalculated: { add: (h) => handlers.calculated.push(h) }
      },
      names: { getItem: (n) => ({ getRange: () => range(`name|${n}`) }) }
    },
    sync: () => Promise.resolve()
  };
  const sandbox = {
    self: {},
    Excel: { run: (fn) => fn(context) },
    Office: {
      AsyncResultStatus: { Succeeded: "succeeded" },
      context: {
        diagnostics: { platform: "PC", version: "16.0" },
        document: { settings: {
          get: (k) => settings.get(k), set: (k, v) => settings.set(k, v), remove: (k) => settings.delete(k),
          saveAsync: (cb) => cb({ status: "succeeded" })
        } }
      }
    }
  };
  sandbox.self = sandbox;
  vm.runInNewContext(SOURCE, sandbox);
  return { adapter: sandbox.XlExcelAdapter.create(), split: sandbox.XlExcelAdapter.splitAddress, log, handlers, settings };
}

test("splits sheet-qualified addresses and unquotes sheet names", () => {
  const { split } = fakeOffice();
  assert.deepEqual({ ...split("A1:B2") }, { sheet: null, local: "A1:B2" });
  assert.deepEqual({ ...split("Sheet1!A1") }, { sheet: "Sheet1", local: "A1" });
  assert.deepEqual({ ...split("'O''Brien Q1'!B2") }, { sheet: "O'Brien Q1", local: "B2" });
});

test("routes addresses to sheet, active sheet or defined name", async () => {
  const { adapter, log } = fakeOffice();
  await adapter.read("Sheet1!A1:C7");
  await adapter.read("B2");
  await adapter.read("Sales_2026");
  assert.deepEqual(log.filter((l) => l[0] === "load").map((l) => l[1]), ["Sheet1|A1:C7", "active|B2", "name|Sales_2026"]);
});

test("select activates the sheet and selects the range", async () => {
  const { adapter, log } = fakeOffice();
  assert.equal(await adapter.select("Data!C3"), true);
  assert.deepEqual(log, [["activate", "Data|C3"], ["select", "Data|C3"]]);
});

test("onChange listens to edits and recalculation", async () => {
  const { adapter, handlers } = fakeOffice();
  let n = 0;
  await adapter.onChange(() => n++);
  await handlers.changed[0]();
  await handlers.calculated[0]();
  assert.equal(n, 2);
});

test("page is kept in document settings", async () => {
  const { adapter, settings } = fakeOffice();
  assert.equal(await adapter.loadPage(), null);
  await adapter.savePage({ html: "<div></div>" });
  assert.equal(settings.get("xlhtml.page").html, "<div></div>");
  await adapter.savePage(null);
  assert.equal(settings.has("xlhtml.page"), false);
  assert.equal((await adapter.info()).platform, "PC");
});
