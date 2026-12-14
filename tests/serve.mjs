// Máy chủ tĩnh tối giản để xem thử add-in ngoài Excel: node tests/serve.mjs [port]  ->  http://localhost:8080/addin/taskpane.html?debug
import http from "node:http";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const T = { ".html": "text/html; charset=utf-8", ".mjs": "text/javascript", ".js": "text/javascript", ".css": "text/css", ".json": "application/json", ".png": "image/png", ".py": "text/plain; charset=utf-8", ".whl": "application/octet-stream", ".xlsx": "application/octet-stream", ".xml": "application/xml" };
const port = +process.argv[2] || 8080;
http.createServer(async (req, res) => {
  const p = path.join(ROOT, decodeURIComponent(new URL(req.url, "http://x").pathname));
  if (!p.startsWith(ROOT)) { res.writeHead(403); return res.end(); }
  try { const b = await readFile(p); res.writeHead(200, { "content-type": T[path.extname(p)] || "application/octet-stream", "cache-control": "no-cache" }); res.end(b); }
  catch { res.writeHead(404); res.end("404"); }
}).listen(port, "127.0.0.1", () => console.log(`http://localhost:${port}/addin/taskpane.html?debug`));
