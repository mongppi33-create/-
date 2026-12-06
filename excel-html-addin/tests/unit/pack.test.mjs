import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, writeFile } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { packHtml } from "../../scripts/pack.mjs";

test("inlines local stylesheets and scripts, keeps remote ones", async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), "pack-"));
  await writeFile(path.join(dir, "a.css"), "body{color:red}");
  await writeFile(path.join(dir, "b.js"), "var b = '</script>';");
  const html = '<link rel="stylesheet" href="a.css"><link rel="stylesheet" href="https://cdn/x.css"><script src="b.js"></script><script src="https://cdn/y.js"></script>';
  const out = await packHtml(html, dir);
  assert.match(out, /<style>\nbody\{color:red\}\n<\/style>/);
  assert.match(out, /href="https:\/\/cdn\/x.css"/);
  assert.match(out, /var b = '<\\\/script>';/);
  assert.match(out, /src="https:\/\/cdn\/y.js"/);
});

test("fails clearly when a linked file is missing", async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), "pack-"));
  await assert.rejects(packHtml('<script src="nope.js"></script>', dir), /linked file not found: nope.js/);
});
