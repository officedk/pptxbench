import assert from "node:assert/strict";
import { test } from "node:test";

import { createPhaseTimer } from "../scripts/phases.ts";

void test("adds repeated stage durations instead of overwriting the previous value", async () => {
  const ticks = [0n, 100n, 100n, 250n, 250n, 250n];
  const timer = createPhaseTimer(() => ticks.shift()!);
  await timer.time("generate", () => Promise.resolve());
  await timer.time("generate", () => Promise.resolve());
  await timer.time("validate", () => Promise.resolve());

  assert.deepEqual(timer.phases, {
    generate: 250,
    validate: 0,
    render: 0,
    inspect: 0,
  });
});
