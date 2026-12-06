#!/usr/bin/env node
// Packs an HTML page into one self-contained file: local <link rel="stylesheet"> and <script src>
// are inlined. Remote (https:) and data: references are left as they are.
//   node scripts/pack.mjs page.html [out.html]
import { readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

const LINK_RE = /<link\b[^>]*\brel=["']?stylesheet["']?[^>]*>/gi;
const SCRIPT_RE = /<script\b([^>]*)\bsrc=["']([^"']+)["']([^>]*)>\s*<\/script>/gi;
const HREF_RE = /\bhref=["']([^"']+)["']/i;

function isLocal(ref) {
  return !/^(?:[a-z]+:|\/\/)/i.test(ref);
}

async function readLocal(baseDir, ref) {
  const clean = decodeURIComponent(ref.split(/[?#]/)[0]);
  const full = path.resolve(baseDir, clean);
  try {
    return await readFile(full, "utf8");
  } catch {
    throw new Error(`linked file not found: ${ref} (looked at ${full})`);
  }
}

async function replaceAsync(text, re, fn) {
  const parts = [];
  let last = 0;
  for (const m of text.matchAll(re)) {
    parts.push(text.slice(last, m.index), await fn(...m));
    last = m.index + m[0].length;
  }
  parts.push(text.slice(last));
  return parts.join("");
}

export async function packHtml(html, baseDir) {
  let out = await replaceAsync(html, LINK_RE, async (tag) => {
    const href = HREF_RE.exec(tag)?.[1];
    if (!href || !isLocal(href)) return tag;
    const css = await readLocal(baseDir, href);
    return `<style>\n${css.replace(/<\/style/gi, "<\\/style")}\n</style>`;
  });
  out = await replaceAsync(out, SCRIPT_RE, async (tag, before, src, after) => {
    if (!isLocal(src)) return tag;
    const js = await readLocal(baseDir, src);
    return `<script${before}${after}>\n${js.replace(/<\/script/gi, "<\\/script")}\n</script>`;
  });
  return out;
}

async function main() {
  const [input, output] = process.argv.slice(2);
  if (!input) {
    process.stderr.write("usage: node scripts/pack.mjs page.html [out.html]\n");
    process.exit(2);
  }
  const html = await readFile(input, "utf8");
  const packed = await packHtml(html, path.dirname(path.resolve(input)));
  const target = output || input.replace(/\.html?$/i, ".packed.html");
  await writeFile(target, packed, "utf8");
  process.stdout.write(`packed ${input} -> ${target} (${Buffer.byteLength(packed)} bytes)\n`);
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  main().catch((err) => {
    process.stderr.write(`ERROR ${err.message}\n`);
    process.exit(1);
  });
}
