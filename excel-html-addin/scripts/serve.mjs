#!/usr/bin/env node
// Static server for public/. HTTPS with the Office dev certificate when it exists
// (npx office-addin-dev-certs install), plain HTTP otherwise (browser preview only).
//   node scripts/serve.mjs [--port 3000] [--http]
import { createServer as createHttps } from "node:https";
import { createServer as createHttp } from "node:http";
import { readFile, stat } from "node:fs/promises";
import { existsSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..", "public");
const args = process.argv.slice(2);
const port = Number(args[args.indexOf("--port") + 1]) || 3000;
const TYPES = { ".html": "text/html; charset=utf-8", ".js": "text/javascript; charset=utf-8", ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8", ".png": "image/png", ".svg": "image/svg+xml", ".xml": "application/xml" };
const certDir = path.join(os.homedir(), ".office-addin-dev-certs");

async function handler(req, res) {
  try {
    const url = new URL(req.url, "http://localhost");
    const rel = decodeURIComponent(url.pathname === "/" ? "/runtime.html" : url.pathname);
    const file = path.resolve(root, "." + rel);
    if (!file.startsWith(root + path.sep)) { res.writeHead(403).end("forbidden"); return; }
    if (!(await stat(file)).isFile()) throw new Error("not a file");
    res.writeHead(200, { "Content-Type": TYPES[path.extname(file)] || "application/octet-stream", "Cache-Control": "no-store" });
    res.end(await readFile(file));
  } catch {
    res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" }).end("not found");
  }
}

const useHttps = !args.includes("--http") && existsSync(path.join(certDir, "localhost.crt"));
const server = useHttps
  ? createHttps({ cert: await readFile(path.join(certDir, "localhost.crt")), key: await readFile(path.join(certDir, "localhost.key")) }, handler)
  : createHttp(handler);
server.listen(port, () => {
  const scheme = useHttps ? "https" : "http";
  process.stdout.write(`serving ${root} at ${scheme}://localhost:${port}/runtime.html\n`);
  if (!useHttps) process.stdout.write("note: plain HTTP. Excel needs HTTPS: run `npx office-addin-dev-certs install` first.\n");
});
