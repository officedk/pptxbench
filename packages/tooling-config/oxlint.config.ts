import { defineConfig } from "oxlint";

const internalPackageImportPatterns = [
  {
    group: [
      "@pptxbench/*/src/**",
      "@pptxbench/*/scripts/**",
      "@pptxbench/*/test/**",
      "@pptxbench/*/dist/**",
      "**/packages/*/**",
    ],
    message:
      "Import workspace packages only through their declared public exports.",
  },
];

// Oxc's erasing-op rule does not reject enums, runtime namespaces, or parameter
// properties; TypeScript 7's erasableSyntaxOnly check enforces erasable syntax.
export default defineConfig({
  categories: { correctness: "error", suspicious: "warn" },
  rules: {
    "no-warning-comments": [
      "error",
      { terms: ["@boundaries-ignore"], location: "anywhere" },
    ],
    "no-restricted-imports": [
      "error",
      {
        patterns: internalPackageImportPatterns,
      },
    ],
  },
  overrides: [
    {
      files: [
        "packages/render-consistency/src/**",
        "packages/roundtrip-fidelity/src/**",
        "packages/workflow-perf/src/**",
      ],
      rules: {
        "no-restricted-imports": [
          "error",
          {
            paths: [
              "@pptxbench/collect",
              "@pptxbench/engine-host",
              "node:child_process",
              "child_process",
              "node:http",
              "http",
              "node:https",
              "https",
              "node:net",
              "net",
            ],
            patterns: [
              ...internalPackageImportPatterns,
              {
                group: ["@pptxbench/collect/**", "@pptxbench/engine-host/**"],
                message:
                  "Pure scorer packages must remain offline libraries without engine, collector, or network dependencies.",
              },
            ],
          },
        ],
      },
    },
  ],
});
