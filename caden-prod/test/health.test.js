import assert from "node:assert/strict";
import test from "node:test";
import { once } from "node:events";
import { start } from "../src/index.js";

test("GET /health returns ok", async (t) => {
  const server = start(0);
  await once(server, "listening");
  t.after(() => server.close());

  const { port } = server.address();
  const res = await fetch(`http://localhost:${port}/health`);

  assert.equal(res.status, 200);
  assert.deepEqual(await res.json(), { status: "ok" });
});

test("unknown routes return 404", async (t) => {
  const server = start(0);
  await once(server, "listening");
  t.after(() => server.close());

  const { port } = server.address();
  const res = await fetch(`http://localhost:${port}/nope`);

  assert.equal(res.status, 404);
});
