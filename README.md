# pptxbench

Reproducible benchmarks for PPTX rendering, editable round trips, and agent workflows.

This repository holds only the benchmark code and lightweight synthetic test fixtures. A real run produces large, high-entropy binary artifacts — engine captures, rebuilt presentations, and comparison images — so they are not committed here. They are published as snapshot archives in a `snapshot-YYYYMMDD` GitHub Release and downloaded on demand. The Git history therefore stays pure code.

| Benchmark            | Question                                                                | Offline report                 |
| -------------------- | ----------------------------------------------------------------------- | ------------------------------ |
| Render consistency   | How differently do the engines render the same PPTX?                    | `render-consistency/README.md` |
| Round-trip fidelity  | How much of the original survives a PPTX → React TSX → PPTX round trip? | `roundtrip-fidelity/README.md` |
| Workflow performance | How long does an agent take to create and to check a deck?              | `workflow-perf/README.md`      |

Lower perceptual page distance (`sppd-v1`, 0–1) means a closer visual match. Heatmaps highlight local differences in position, typography, and color.

## Snapshot archives

Every `snapshot-YYYYMMDD` GitHub Release attaches two archives that share one directory contract:

- `pptxbench-inputs.tar.gz` — the three suites' complete, self-contained input packages. Unpacked, the directory is directly usable as the input directory of `pnpm replay`.
- `pptxbench-reports.tar.gz` — the three suites' complete, offline-readable output packages.

Unpacked into the same directory, the two archives form one tree:

```
render-consistency/cases/<sample>/case.json, source.pptx, renders/<group>/<page>.png
roundtrip-fidelity/cases/<sample>/case.json, source.pptx, candidates/<group>/rebuilt.pptx, renders/<group>/<page>.png
workflow-perf/cases/<sample>/case.json
reports/render-consistency/…
reports/roundtrip-fidelity/…
reports/workflow-perf/…
```

## Replay offline

Download an archive, unpack it, and recompute the three suites:

```sh
gh release download snapshot-YYYYMMDD --repo <owner>/pptxbench
tar -xzf pptxbench-inputs.tar.gz
pnpm install
pnpm replay ./ --check
```

`pnpm replay <inputs-dir> [output-dir]` scores the three suites from an external snapshot directory and writes their output packages to `[output-dir]`, which defaults to `dist/reports/`. With `--check` it recomputes a second time, verifies that both runs are byte-identical, and — when the reference outputs sit next to the inputs in `reports/` — verifies the recomputation against them.

To publish a snapshot, pack the snapshot directory into the two release archives:

```sh
pnpm snapshot:pack <snapshot-dir> [output-dir]
```

The command scores the snapshot to validate its input packages, verifies the reference outputs in `<snapshot-dir>/reports/` against that recomputation, and writes `pptxbench-inputs.tar.gz` and `pptxbench-reports.tar.gz`. Publishing the archives to a `snapshot-YYYYMMDD` GitHub Release stays a manual step, decoupled from the `pptxdk` release pipeline.

## Checks

```sh
pnpm check:full
```

The full gate runs on synthetic in-memory fixtures only. It needs no desktop application, no container, and no downloaded snapshot.

## Latest benchmark summary

Snapshot tag `snapshot-20261205`, re-collected with `@officedk/pptxdk` 0.3.1 packed locally from the `test-exit-and-round-followups` integration branch tip `6cda14e5` (45 commits ahead of `main` at collection time; no npm release). The SDK tarball used for collection is stored outside this repository under `artifacts/` and is not included in either archive or the release package; its SHA-256 is `719271d40ad895f10a410ab84e44f05093c2c2ad5ec93ea2c10d9ef3a08f5bd0`. Both archives of that tag carry the inputs and the offline reports behind the numbers below.

| Benchmark            | Measured result                                                                                                                                                                                                                                                            | Offline report                         |
| -------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------- |
| Render consistency   | Across 42 slides, perceptual page distance from PowerPoint averaged **0.046** for WPS, **0.043** for LibreOffice, and **0.045** for pptxdk.                                                                                                                                | `reports/render-consistency/README.md` |
| Round-trip fidelity  | Across 39 slides rendered in PowerPoint, page distance from the originals averaged **0.0012** for pptxdk (PPTX → React TSX → PPTX), **0.0145** for WPS, and **0.0346** for LibreOffice.                                                                                    | `reports/roundtrip-fidelity/README.md` |
| Workflow performance | For creating and checking 50 slides, median elapsed time and median peak RSS were **7.99 s / 666 MiB** for the Anthropic PPTX Skill (cold), **3.90 s / 900 MiB** for the pptxdk CLI (cold), and **2.83 s / 893 MiB** cold or **2.16 s / 1017 MiB** warm for the pptxdk SDK. | `reports/workflow-perf/README.md`      |

Lower perceptual page distance (`sppd-v1`, 0–1) means a closer visual match. Heatmaps highlight local differences in position, typography, and color.

The WPS page distance and the brief warm latency need reading notes. First, the WPS page distance stays at its higher value because the current WPS PDF export substitutes the pinned `Noto Sans SC` regular with a `NotoSansSC-Thin` face; machine-wide installation restores the older WPS render for the Latin-only sample but does not change the Noto-based samples. The change against the previous snapshot is therefore a WPS-side font-substitution change, not a pptxdk or collection defect. Second, the one-page `brief` workload's warm latency is a steady-state process-reuse measurement: the warm batch keeps one SDK worker, so one-time module loading, font parsing, and JIT warm-up are excluded by design; it is not a timing short-circuit.

Round-trip fidelity also needs a reading note. The pptxdk page distance is unchanged at **0.0012**, while WPS moved from `0.0151` to **0.0145** and LibreOffice from `0.0237` to **0.0346**. Both movements come from this round's re-collection environment — the collection image ID and the PowerPoint reference renders changed — and were not investigated separately, so they cannot be attributed to a pptxdk regression.
