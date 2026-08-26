// Entry point for caden-prod.
// Placeholder skeleton: a health endpoint and nothing else. Replace the
// request handler below with the real application.

import { createServer } from "node:http";

const PORT = Number(process.env.PORT) || 3000;

export function handler(req, res) {
  if (req.url === "/health") {
    res.writeHead(200, { "content-type": "application/json" });
    res.end(JSON.stringify({ status: "ok" }));
    return;
  }
  res.writeHead(404, { "content-type": "application/json" });
  res.end(JSON.stringify({ error: "not found" }));
}

export function start(port = PORT) {
  const server = createServer(handler);
  server.listen(port, () => {
    console.log(`caden-prod listening on http://localhost:${port}`);
  });
  return server;
}

// Only start a server when run directly, so tests can import the handler.
if (import.meta.url === `file://${process.argv[1]}`) start();
