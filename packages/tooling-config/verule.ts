import { defineConfig } from "@boringparts/verule";

import { packageFsBoundary } from "./rules/package-fs-boundary.ts";

export default defineConfig({
  projects: [
    "tsconfig.json",
    "packages/tooling-config/tsconfig.json",
    "packages/core/tsconfig.json",
    "packages/collect/tsconfig.json",
    "packages/render-consistency/tsconfig.json",
    "packages/engine-host/tsconfig.json",
    "packages/roundtrip-fidelity/tsconfig.json",
    "packages/workflow-perf/tsconfig.json",
  ],
  rules: [packageFsBoundary],
});
