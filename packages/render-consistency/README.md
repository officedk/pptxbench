# PPTX rendering consistency

Compare how different engines render the same PPTX. The primary score averages the 15 highest-error tiles in a 16 × 9 grid. The report outlines the selected tiles and includes the whole-page mean.

## CLI

Run from this package directory. Use a new or empty output directory, or rerun against an identical report.

```sh
pnpm run compare <input-dir> <output-dir>
```

## Input

- `source.pptx` — the presentation opened by every engine.
- `case.json` — the selected slides, pixel dimensions, and each engine’s name and version. Use an optional `note` for special export settings.
- `renders/<group>/<page>.png` — one capture per group and slide, numbered from 1 in the original deck.

See the [input definition and validation](src/input.ts).
