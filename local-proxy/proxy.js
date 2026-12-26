/* Local HTTPS reverse proxy: https://localhost:8443/v1 -> http://127.0.0.1:8000/v1
 * Adds CORS headers for the Excel Companion task pane. Runs on this PC only.
 */
"use strict";
const https = require("https");
const http = require("http");
const fs = require("fs");
const path = require("path");

const PORT = 8443;
const UPSTREAM = { host: "127.0.0.1", port: 8000 };
const ALLOWED = [
  "https://mohamedabozaid24.github.io",
  "https://onedrive.live.com",
  "http://localhost:8123"
];

const options = {
  key: fs.readFileSync(path.join(__dirname, "localhost.key")),
  cert: fs.readFileSync(path.join(__dirname, "localhost.crt"))
};

function corsHeaders(req, res) {
  const origin = req.headers.origin;
  if (origin && (ALLOWED.includes(origin) || /\.sharepoint\.com$/.test(new URL(origin).hostname) || /\.office\.com$/.test(new URL(origin).hostname))) {
    res.setHeader("Access-Control-Allow-Origin", origin);
    res.setHeader("Vary", "Origin");
    res.setHeader("Access-Control-Allow-Methods", "GET, POST, OPTIONS");
    res.setHeader("Access-Control-Allow-Headers", "Content-Type, Authorization, x-api-key, anthropic-version, anthropic-dangerous-direct-browser-access");
    res.setHeader("Access-Control-Max-Age", "86400");
  }
}

const server = https.createServer(options, (req, res) => {
  corsHeaders(req, res);
  if (req.method === "OPTIONS") { res.writeHead(204); return res.end(); }

  const up = http.request({
    hostname: UPSTREAM.host,
    port: UPSTREAM.port,
    path: req.url,
    method: req.method,
    headers: req.headers,
    timeout: 600000
  }, (upRes) => {
    // Copy headers except content-length/encoding; let Node chunk it
    for (const [k, v] of Object.entries(upRes.headers)) {
      if (k === "content-length" || k === "transfer-encoding" || k.toLowerCase().startsWith("access-control-")) continue;
      res.setHeader(k, v);
    }
    res.writeHead(upRes.statusCode || 502);
    upRes.pipe(res);
  });

  up.on("error", (e) => {
    console.log("upstream error:", e.message);
    if (!res.headersSent) res.writeHead(502, { "Content-Type": "application/json" });
    res.end(JSON.stringify({ error: { message: "Local Brilliance server unreachable: " + e.message } }));
  });
  req.pipe(up);
});

server.listen(PORT, "127.0.0.1", () => console.log("Excel Companion HTTPS proxy on https://localhost:" + PORT));
