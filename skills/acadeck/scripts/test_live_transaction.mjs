import test from "node:test";
import assert from "node:assert/strict";
import {Drift, execute, replaceRange} from "../assets/live/transaction.mjs";

const states = text => ({"256": [{id: "2", name: "aca-live:test", fields: {text}}]});
const job = (before, after) => ({kind: "apply", slides: ["256"], baseline: states("基准"), changes: [
  {slide: "256", shape: "2", field: "text", before, after},
]});
const allow = async () => {};

test("a human edit is displayed and stale Agent work makes no write", async () => {
  const adapter = {read: async () => states("真人编辑"), write: async () => assert.fail()};
  const result = await execute(job("基准", "Agent"), adapter, allow);
  assert.equal(result.status, "conflict");
  assert.equal(result.details[0].before, "基准");
  assert.equal(result.details[0].after, "真人编辑");
});

test("apply returns actual object values after the native write", async () => {
  let value = "真人编辑", allowed = false;
  const adapter = {
    read: async () => states(value),
    write: async (rows, check) => {
      await check();
      assert.equal(allowed, true);
      value = rows[0].after;
    },
  };
  const result = await execute(job("真人编辑", "Agent"), adapter, async () => { allowed = true; });
  assert.equal(result.status, "applied");
  assert.equal(result.snapshot["256"][0].fields.text, "Agent");
});

test("latest re-read drift and uncertain post-write are separate results", async () => {
  let adapter = {read: async () => states("基准"), write: async () => { throw new Drift([{race: true}]); }};
  assert.equal((await execute(job("基准", "Agent"), adapter, allow)).status, "conflict");
  adapter = {read: async () => states("基准"), write: allow};
  assert.equal((await execute(job("基准", "Agent"), adapter, allow)).status, "needs-review");
});

test("common prefix and suffix are left in their native text ranges", () => {
  const got = [];
  const range = {getSubstring(start, length) {
    return {set text(text) { got.push([start, length, text]); }};
  }};
  replaceRange(range, "前缀蓝色后缀", "前缀红色后缀");
  assert.deepEqual(got, [[2, 1, "红"]]);
});



test("unrequested changes to another property of the same shape pause the writer", async () => {
  let value = "基准", height = 40;
  const adapter = {
    read: async () => {
      const snapshot = states(value);
      snapshot["256"][0].fields.height = height;
      return snapshot;
    },
    write: async () => { value = "Agent"; height = 77; },
  };
  const outcome = await execute(job("基准", "Agent"), adapter, allow);
  assert.equal(outcome.status, "needs-review");
  assert.ok(outcome.details.some(x => x.field === "height" && x.before === 40 && x.after === 77));
});
