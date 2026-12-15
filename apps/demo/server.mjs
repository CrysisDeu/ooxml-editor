#!/usr/bin/env node
// Static server for the demo. Binds 127.0.0.1 only (no option to widen it):
// files open in the browser, nothing is uploaded, so there is no reason to
// reach this from another machine. PORT=0 picks a free port.
import http from "node:http";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const HOST = "127.0.0.1";
const here = path.dirname(fileURLToPath(import.meta.url));
const DIST = path.join(here, "dist");
const VENDOR = path.dirname(fileURLToPath(import.meta.resolve("@silurus/ooxml/pptx")));
const MIME = { ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".mjs": "text/javascript", ".map": "application/json", ".wasm": "application/wasm", ".json": "application/json", ".css": "text/css", ".woff2": "font/woff2", ".txt": "text/plain; charset=utf-8" };

function inside(root, rel) {
  const abs = path.resolve(root, "." + path.posix.normalize("/" + rel));
  return abs === root || abs.startsWith(root + path.sep) ? abs : null;
}

export function startServer(port = Number(process.env.PORT ?? 8780)) {
  const server = http.createServer((req, res) => {
    let p;
    try {
      p = decodeURIComponent(new URL(req.url ?? "/", "http://x").pathname);
    } catch {
      res.writeHead(400).end();
      return;
    }
    const abs = p.startsWith("/vendor/ooxml/") ? inside(VENDOR, p.slice("/vendor/ooxml/".length)) : inside(DIST, p === "/" ? "index.html" : p.slice(1));
    if (!abs || !fs.existsSync(abs) || !fs.statSync(abs).isFile()) {
      res.writeHead(404).end("not found");
      return;
    }
    res.writeHead(200, { "content-type": MIME[path.extname(abs)] ?? "application/octet-stream", "cache-control": "no-store", "x-content-type-options": "nosniff" });
    fs.createReadStream(abs).pipe(res);
  });
  return new Promise((resolve) => server.listen(port, HOST, () => resolve(server)));
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const server = await startServer();
  const { port } = server.address();
  console.log(`demo: http://${HOST}:${port}/   view only: http://${HOST}:${port}/?mode=view`);
}
