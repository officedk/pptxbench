# pptxbench

Reproducible benchmarks for PPTX rendering, editable round trips, and agent workflows. The repository includes the captured inputs for all three suites.

| Benchmark | Measured result | Offline report |
| --- | --- | --- |
| Render consistency | Across 42 slides, perceptual page distance from PowerPoint averaged **0.032** for WPS, **0.043** for LibreOffice, and **0.050** for pptxdk. | [Render consistency](dist/reports/render-consistency/README.md) |
| Round-trip fidelity | Across 39 slides rendered in PowerPoint, page distance from the originals averaged **0.0096** for pptxdk (PPTX → React TSX → PPTX), **0.0151** for WPS, and **0.0236** for LibreOffice. | [Round-trip fidelity](dist/reports/roundtrip-fidelity/README.md) |
| Workflow performance | For creating and checking 50 slides, median time and median peak RSS were **8.57 s / 500 MiB** for the Anthropic PPTX Skill (cold), **4.28 s / 898 MiB** for the pptxdk CLI (cold), and **2.97 s / 847 MiB** cold or **2.26 s / 933 MiB** warm for the pptxdk SDK. | [Workflow performance](dist/reports/workflow-perf/README.md) |

Lower perceptual page distance (`sppd-v1`, 0–1) means a closer visual match. Heatmaps highlight local differences in position, typography, and color.

The OOXML checks found that pptxdk matched **1,784/1,794** resolved font selections by script and kept **1,618/1,618** shape boxes within 1 pt of their originals. On the Pour-over Coffee cover, the Chinese title switched from Noto Serif SC to Noto Sans SC, leaving **17/19** font selections matched and one hotspot on the comparison heatmap.

## Replay offline

```sh
pnpm replay
```

After workspace installation, this writes Markdown, JSON, SVG charts, and comparison PNGs to `dist/reports/` using the committed inputs.
