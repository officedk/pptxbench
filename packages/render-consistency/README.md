# PPTX rendering consistency

Compare how different engines render the same PPTX. The SPPD page distance measures perceptible differences in color, edge structure, and placement. The comparison figure shows an Inferno heatmap with outlines around significant hotspots.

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
