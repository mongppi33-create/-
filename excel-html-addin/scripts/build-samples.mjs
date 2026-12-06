#!/usr/bin/env node
// Packs every samples-src/*.html into public/samples/ and writes public/samples/index.json.
import { readdir, readFile, writeFile, mkdir } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { packHtml } from "./pack.mjs";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const srcDir = path.join(root, "samples-src");
const outDir = path.join(root, "public", "samples");
const ORDER = ["kpi", "starter"];

function meta(html, name) {
  const re = new RegExp(`<meta\\s+name=["']${name}["']\\s+content=["']([^"']*)["']`, "i");
  return re.exec(html)?.[1] ?? "";
}

async function main() {
  await mkdir(outDir, { recursive: true });
  const files = (await readdir(srcDir)).filter((f) => f.endsWith(".html"));
  const list = [];
  for (const file of files) {
    const id = file.replace(/\.html$/, "");
    const html = await readFile(path.join(srcDir, file), "utf8");
    const packed = await packHtml(html, srcDir);
    await writeFile(path.join(outDir, file), packed, "utf8");
    list.push({ id, name: /<title>([^<]*)<\/title>/i.exec(html)?.[1] ?? id, description: meta(html, "xlhtml-description") });
    process.stdout.write(`sample ${id}: ${Buffer.byteLength(packed)} bytes\n`);
  }
  list.sort((a, b) => (ORDER.indexOf(a.id) + 1 || 99) - (ORDER.indexOf(b.id) + 1 || 99));
  await writeFile(path.join(outDir, "index.json"), JSON.stringify(list, null, 2) + "\n", "utf8");
}

main().catch((err) => {
  process.stderr.write(`ERROR ${err.message}\n`);
  process.exit(1);
});
