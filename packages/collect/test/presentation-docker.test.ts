import assert from "node:assert/strict";
import { test } from "node:test";

import { failureSummary } from "../scripts/presentation-docker.ts";

void test("preserves a stdout-only diagnostic instead of the generic Docker failure", () => {
  const error = Object.assign(
    new Error(
      "Command failed: docker exec 0123456789ab python /opt/pptxbench/vendor/ppt-master/scripts/svg_to_pptx.py",
    ),
    {
      stdout: "SVG validation failed: native table payload is not valid JSON\n",
      stderr: "",
    },
  );

  const summary = failureSummary(error);
  assert.equal(
    summary,
    "SVG validation failed: native table payload is not valid JSON",
  );
  assert.doesNotMatch(summary, /docker exec/u);
});

void test("prefers a stderr diagnostic over stdout and the generic Docker failure", () => {
  const error = Object.assign(
    new Error("Command failed: docker exec 0123456789ab python"),
    {
      stdout: "Writing intermediate files\n",
      stderr:
        "Traceback (most recent call last):\nNativeConversionError: clipped placeholder\n",
    },
  );

  assert.equal(
    failureSummary(error),
    "NativeConversionError: clipped placeholder",
  );
});
