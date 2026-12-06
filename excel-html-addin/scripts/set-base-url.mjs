#!/usr/bin/env node
// Writes manifest.prod.xml with every https://localhost:3000 replaced by the given HTTPS base URL.
//   node scripts/set-base-url.mjs https://example.github.io/excel-html-addin
import { readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const DEV = "https://localhost:3000";

const raw = process.argv[2];
let base;
try {
  base = new URL(raw);
} catch {
  process.stderr.write("usage: node scripts/set-base-url.mjs https://host/path\n");
  process.exit(2);
}
if (base.protocol !== "https:") {
  process.stderr.write("ERROR the add-in must be served over HTTPS\n");
  process.exit(2);
}
const baseUrl = base.href.replace(/\/$/, "");
const xml = await readFile(path.join(root, "manifest.xml"), "utf8");
const out = xml.split(DEV).join(baseUrl).replace(`<AppDomain>${baseUrl}</AppDomain>`, `<AppDomain>${base.origin}</AppDomain>`);
await writeFile(path.join(root, "manifest.prod.xml"), out, "utf8");
process.stdout.write(`wrote manifest.prod.xml for ${baseUrl}\n`);
