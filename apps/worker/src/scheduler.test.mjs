import { test } from "node:test";
import assert from "node:assert/strict";
import { scheduleReconciliation } from "./runtime.mjs";

test("only the lease owner calls the internal schedule and verifies its response", async () => {
  const config = { internalApiUrl: "http://localhost", internalApiKey: "test" };
  let held = false,
    calls = 0;
  const connection = {
    set: async (_key, _value, ...args) => {
      assert.deepEqual(args, ["EX", 240, "NX"]);
      if (held) return null;
      held = true;
      return "OK";
    },
  };
  const fetchImpl = async (url, options) => {
    calls++;
    assert.equal(url, "http://localhost/api/cron/outlook-reconcile");
    assert.equal(options.method, "POST");
    assert.equal(options.redirect, "error");
    assert.equal(options.headers["x-api-key"], "test");
    return Response.json({ queuedAccounts: 2 });
  };
  const schedule = () =>
    scheduleReconciliation({ connection, config, fetchImpl });
  assert.deepEqual(await Promise.all([schedule(), schedule()]), [true, false]);
  assert.equal(calls, 1);
  for (const response of [
    new Response(null, { status: 401 }),
    Response.json({}),
  ]) {
    held = false;
    await assert.rejects(
      scheduleReconciliation({
        connection,
        config,
        fetchImpl: async () => response,
      }),
    );
  }
  held = false;
  assert.equal(await schedule(), true);
});
