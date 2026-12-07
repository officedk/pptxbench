# pptxbench

Reproducible benchmarks for PPTX rendering, editable round trips, and agent workflows.

This repository holds only the benchmark code and lightweight synthetic test fixtures. A real run produces large, high-entropy binary artifacts — engine captures, rebuilt presentations, and comparison images — so they are not committed here. They are published as snapshot archives in a `snapshot-YYYYMMDD` GitHub Release and downloaded on demand. The Git history therefore stays pure code.

| Benchmark            | Question                                                                         | Offline report                 |
| -------------------- | -------------------------------------------------------------------------------- | ------------------------------ |
| Render consistency   | How differently do the engines render the same PPTX?                             | `render-consistency/README.md` |
| Round-trip fidelity  | How much of the original survives a PPTX → React TSX, SVG, or engine round trip? | `roundtrip-fidelity/README.md` |
| Workflow performance | How long does an agent take to create and to check a deck?                       | `workflow-perf/README.md`      |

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

Snapshot tag `snapshot-20261207`, re-collected with `@officedk/pptxdk` 0.3.1 packed locally from the `integration/verification-tightening-and-ppt-master-benchmark` branch tip `ef0a0ad3` (4 commits ahead of `main` at collection time; no npm release). The SDK tarball used for collection is stored outside this repository under `artifacts/` and is not included in either archive or the release package; its SHA-256 is `abb744ccf83892f26aab012b187bcab9f80aa1af543ab9e1acdffb6a8c27a9c9`. Both archives of that tag carry the inputs and the offline reports behind the numbers below.

| Benchmark            | Measured result                                                                                                                                                                                                                                                                                                              | Offline report                         |
| -------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------- |
| Render consistency   | Across 42 slides, perceptual page distance from PowerPoint averaged **0.044** for WPS, **0.043** for LibreOffice, and **0.045** for pptxdk.                                                                                                                                                                                  | `reports/render-consistency/README.md` |
| Round-trip fidelity  | Across 39 slides rendered in PowerPoint, page distance from the originals averaged **0.0011** for pptxdk (PPTX → React TSX → PPTX, 39/39), **0.0328** for PPT Master (PPTX → SVG → PPTX across 29/39 covered slides; 1 of 4 archives failed conversion), **0.0151** for WPS (39/39), and **0.0236** for LibreOffice (39/39). | `reports/roundtrip-fidelity/README.md` |
| Workflow performance | For creating and checking 50 slides, median elapsed time and median peak RSS were **11.13 s / 667 MiB** for the Anthropic PPTX Skill (cold), **9.51 s / 467 MiB** for PPT Master (cold), **3.99 s / 900 MiB** for the pptxdk CLI (cold), and **2.87 s / 889 MiB** cold or **2.22 s / 931 MiB** warm for the pptxdk SDK.      | `reports/workflow-perf/README.md`      |

Lower perceptual page distance (`sppd-v1`, 0–1) means a closer visual match. Heatmaps highlight local differences in position, typography, and color.

Several methodological and environment details are important when reading these numbers:

- **PPT Master round-trip coverage (`29/39`)**: `ppt-master` (`v6.10.1`) succeeded on 3 of the 4 archives (`DeepSeek Systems` 15/15 at **0.0188**, `Master & Motion` 4/4 at **0.0667**, and `Pour-over Coffee` 10/10 at **0.0402**) and exited cleanly with a black-box `conversionFailure` on `Aether Link` (`0/10`, nested crop `<svg>` placeholder attributes on slide 7; no `rebuilt.pptx` produced). Its **0.0328** perceptual distance averages the 29 rendered pages, while structural fidelity across all 39 source slides is **919/1211** exact paragraphs (**75.9%**), **1476/1794** script font families (**82.3%**), and **1155/1618** shape boxes within 1 pt (**71.4%**), compared with **100.0%** across all three structural metrics for `pptxdk` (**1211/1211**, **1794/1794**, **1618/1618**).
- **Neutral workflow image inspection**: Workflow content inspection verifies that every slide matches its planned `<p:pic>` count, that each `<a:blip r:embed>` resolves via the slide relationships part to a non-empty `ppt/media/*` asset, and that image shapes carry positive `<a:ext cx cy>` dimensions, without requiring optional `cNvPr@descr` accessibility text. Objectively, `pptxdk` and the Anthropic PPTX Skill populate `cNvPr@descr` on generated pictures whereas `PPT Master` leaves it unset; both pass structural image verification under neutral inspection.
- **WPS font substitution**: On render consistency, WPS averaged **0.044** overall (improving slightly on `Aether Link` at **0.038** and `Pour-over Coffee` at **0.035**), while `DeepSeek Systems` at **0.049** and `Mechanism Probes` at **0.056** remain elevated because WPS PDF export continues substituting `NotoSansSC-Thin` on `Noto Sans SC` text alongside the OS-bundled variable font despite machine-wide pinned font installation. On round-trip fidelity, WPS (**0.0151**) and LibreOffice (**0.0236**) match the baseline environment against PowerPoint 16.0.17932.21140 and WPS 12.2.0.23196, while `pptxdk` measured **0.0011**.
- **Cold pipeline and steady-state warm timing**: Cold workflow runs execute full creation and inspection end-to-end (including PPT Master's cold-start SVG pipeline), whereas the one-page `brief` warm run (**61.89 ms**) is a steady-state process-reuse measurement keeping one SDK worker alive so one-time module loading, font parsing, and JIT warm-up are excluded by design.
