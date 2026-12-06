// Browser test of the runtime in preview mode (in-memory workbook) with the bundled samples.
import test, { before, after } from "node:test";
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { createRequire } from "node:module";
import path from "node:path";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const { chromium } = require("playwright");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const PORT = 3917;
const BASE = `http://localhost:${PORT}/runtime.html?mock=1`;
let server, browser;

before(async () => {
  server = spawn(process.execPath, [path.join(root, "scripts/serve.mjs"), "--http", "--port", String(PORT)], { stdio: ["ignore", "pipe", "inherit"] });
  await new Promise((resolve) => server.stdout.once("data", resolve));
  browser = await chromium.launch();
});

after(async () => {
  await browser?.close();
  server?.kill();
});

async function open(query) {
  const page = await browser.newPage({ viewport: { width: 900, height: 900 } });
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(BASE + query);
  return { page, frame: page.frameLocator("#page"), errors };
}

const cell = (page, a) => page.locator(`#grid input[data-addr="Sheet1!${a}"]`);

test("KPI sample renders from sheet values", async () => {
  const { page, frame, errors } = await open("&sample=kpi");
  await assert.doesNotReject(frame.locator(".ph-kpi").first().waitFor());
  assert.equal(await frame.locator(".ph-kpi").count(), 4);
  assert.equal(await frame.locator(".ph-kpi-value span").first().textContent(), "6,195");
  assert.equal(await frame.locator("#chart .bar").count(), 6);
  await page.screenshot({ path: path.join(root, "tests/e2e/kpi-preview.png") });
  assert.deepEqual(errors, []);
  await page.close();
});

test("editing a cell updates the page", async () => {
  const { page, frame } = await open("&sample=kpi");
  await frame.locator(".ph-kpi").first().waitFor();
  await cell(page, "B7").fill("2265");
  await cell(page, "B7").press("Enter");
  await assert.doesNotReject(frame.locator(".ph-kpi-value span", { hasText: "7,195" }).waitFor({ timeout: 3000 }));
  await page.close();
});

test("page writes back to cells and moves the selection", async () => {
  const { page, frame } = await open("&sample=kpi");
  await frame.locator(".ph-kpi").first().waitFor();
  await frame.locator("#pct").fill("10");
  await frame.locator("#adjust button").click();
  await assert.doesNotReject(frame.locator("#status", { hasText: "+10%" }).waitFor({ timeout: 3000 }));
  assert.equal(await cell(page, "C2").inputValue(), "990");
  assert.equal(await cell(page, "C7").inputValue(), "1265");

  await frame.locator('#chart .bar[data-row="4"]').click();
  await assert.doesNotReject(page.locator("#grid td.sel input[data-addr='Sheet1!B4']").waitFor({ timeout: 3000 }));
  await page.close();
});

test("empty sheet offers to insert example data", async () => {
  const { page, frame } = await open("&sample=kpi");
  await frame.locator(".ph-kpi").first().waitFor();
  for (const a of ["B2", "B3", "B4", "B5", "B6", "B7"]) { await cell(page, a).fill(""); await cell(page, a).press("Tab"); }
  await assert.doesNotReject(frame.locator("#empty").waitFor({ state: "visible", timeout: 3000 }));
  await frame.locator("#seed").click();
  await assert.doesNotReject(frame.locator("#board").waitFor({ state: "visible", timeout: 3000 }));
  await page.close();
});

test("setup flow: paste own HTML, it is stored and survives reload", async () => {
  const { page, frame } = await open("");
  await page.locator("#setup").waitFor();
  await assert.doesNotReject(page.locator(".sample").first().waitFor());
  await page.locator("#source").fill('<html><body><p id="v"></p><script>xl.watch("A2", function (v) { document.getElementById("v").textContent = v[0][0]; });</script></body></html>');
  await page.locator("#apply").click();
  await assert.doesNotReject(frame.locator("#v", { hasText: "1월" }).waitFor({ timeout: 3000 }));
  await page.reload();
  await assert.doesNotReject(frame.locator("#v", { hasText: "1월" }).waitFor({ timeout: 3000 }));
  await page.close();
});

test("page cannot reach the runtime directly (sandboxed)", async () => {
  const { page, frame } = await open("");
  await page.locator("#source").fill('<html><body><p id="r"></p><script>var r; try { r = String(parent.document.title); } catch (e) { r = "blocked"; } document.getElementById("r").textContent = r;</script></body></html>');
  await page.locator("#apply").click();
  await assert.doesNotReject(frame.locator("#r", { hasText: "blocked" }).waitFor({ timeout: 3000 }));
  await page.close();
});

test("rejects input that is not HTML", async () => {
  const { page } = await open("");
  await page.locator("#source").fill("just some words");
  await page.locator("#apply").click();
  await assert.doesNotReject(page.locator("#notice.bad").waitFor({ timeout: 3000 }));
  assert.equal(await page.locator("#stage").isHidden(), true);
  await page.close();
});
