/**
 * Localhost bridge: browser -> this server -> Google Apps Script -> Google Sheets.
 * Requires Node.js 18+ (no npm packages required).
 *
 * Paste your deployed Apps Script /exec URL into GAS_URL below.
 */
const http = require("node:http");
const fs = require("node:fs");
const path = require("node:path");

const PORT = 3000;
const GAS_URL =
  "https://script.google.com/macros/s/AKfycbw00lAoEcAsGBPX-kXYLUKCtWokQPhVvRv6jnFENnlcaRrY9WIGgG3VGX9R3HaQjirh/exec";
const ROOT = __dirname;

const mime = {
  ".html": "text/html; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".jpeg": "image/jpeg",
  ".jpg": "image/jpeg",
  ".png": "image/png",
  ".svg": "image/svg+xml",
};

async function proxy(req, res, url) {
  if (GAS_URL.startsWith("PASTE_")) {
    res.writeHead(503, { "Content-Type": "application/json; charset=utf-8" });
    res.end(
      JSON.stringify({
        ok: false,
        err: "URL Google Apps Script belum diisi di server.js.",
      }),
    );
    return;
  }
  try {
    let target = GAS_URL;
    if (req.method === "GET") {
      const params = new URLSearchParams();
      ["kode", "action", "token"].forEach((key) => {
        const value = url.searchParams.get(key);
        if (value) params.set(key, value);
      });
      if (params.size) target += "?" + params.toString();
    }
    const options = { method: req.method, redirect: "follow" };
    if (req.method === "POST") {
      const chunks = [];
      for await (const chunk of req) chunks.push(chunk);
      options.headers = { "Content-Type": "text/plain;charset=utf-8" };
      options.body = Buffer.concat(chunks).toString("utf8");
    }
    const upstream = await fetch(target, options);
    const body = await upstream.text();
    res.writeHead(upstream.ok ? 200 : upstream.status, {
      "Content-Type": "application/json; charset=utf-8",
      "Cache-Control": "no-store",
    });
    res.end(body);
  } catch (err) {
    res.writeHead(502, { "Content-Type": "application/json; charset=utf-8" });
    res.end(
      JSON.stringify({
        ok: false,
        err: "Gagal menghubungi Google Sheets: " + err.message,
      }),
    );
  }
}

const server = http.createServer(async (req, res) => {
  const url = new URL(req.url, `http://${req.headers.host}`);
  if (
    url.pathname === "/api/orders" &&
    (req.method === "GET" || req.method === "POST")
  ) {
    return proxy(req, res, url);
  }
  if (req.method !== "GET" && req.method !== "HEAD") {
    res.writeHead(405);
    res.end("Method Not Allowed");
    return;
  }
  let pathname = decodeURIComponent(url.pathname);
  if (pathname === "/") pathname = "/index.html";
  const file = path.resolve(ROOT, "." + pathname);
  if (
    !file.startsWith(ROOT + path.sep) &&
    file !== path.join(ROOT, "index.html")
  ) {
    res.writeHead(403);
    res.end("Forbidden");
    return;
  }
  fs.readFile(file, (err, data) => {
    if (err) {
      res.writeHead(404);
      res.end("File not found");
      return;
    }
    res.writeHead(200, {
      "Content-Type": mime[path.extname(file)] || "application/octet-stream",
    });
    if (req.method === "HEAD") res.end();
    else res.end(data);
  });
});

server.listen(PORT, () => {
  console.log(`10.06 CLUB berjalan di http://localhost:${PORT}`);
  console.log("Tekan Ctrl+C untuk menghentikan server.");
});
