# PPTX rendering consistency

Compare how different engines render the same PPTX. The report shows where each pair differs on each slide.

## CLI (planned)

Run from this package directory.

```sh
pnpm run compare <input-dir> <output-dir>
```

## Input

- `source.pptx` — the presentation opened by every engine.
- `case.json` — the selected slides, pixel dimensions, and each engine’s name, version, and capture method.
- `renders/<group>/<page>.png` — one capture per group and slide, numbered from 1 in the original deck.

The input definition and validation will live together in `src/input.ts`.
