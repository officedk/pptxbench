# pptxbench

Reproducible benchmarks for PPTX rendering, editable round trips, and agent workflows. The repository includes the captured inputs for all three suites.

| Benchmark | Measured result | Offline report |
| --- | --- | --- |
| Render consistency | Across 42 slides, perceptual page distance from PowerPoint averaged **0.03174** for WPS, **0.04300** for LibreOffice, and **0.04535** for pptxdk. | [Render consistency](dist/reports/render-consistency/README.md) |
| Round-trip fidelity | Across 39 slides rendered in PowerPoint, page distance from the originals averaged **0.00082** for pptxdk (PPTX → React TSX → PPTX), **0.01513** for WPS, and **0.02364** for LibreOffice. | [Round-trip fidelity](dist/reports/roundtrip-fidelity/README.md) |
| Workflow performance | For creating and checking 50 slides, median elapsed time and median peak RSS were **9.05 s / 665 MiB** for the Anthropic PPTX Skill (cold), **4.66 s / 893 MiB** for the pptxdk CLI (cold), and **3.36 s / 890 MiB** cold or **2.59 s / 975 MiB** warm for the pptxdk SDK. | [Workflow performance](dist/reports/workflow-perf/README.md) |

Lower perceptual page distance (`sppd-v1`, 0–1) means a closer visual match. Heatmaps highlight local differences in position, typography, and color.

pptxdk matched **1,794/1,794** resolved font selections by script and kept **1,618/1,618** shape boxes within 1 pt of their originals. Pour-over Coffee matched **452/452** font selections, including **19/19** on the cover. Its Chinese cover title retained Noto Serif SC and the slide scored **0**, with no hotspots. All four Master & Motion slides also scored **0**. [Pour-over Coffee](dist/reports/roundtrip-fidelity/samples/4/README.md), [Master & Motion](dist/reports/roundtrip-fidelity/samples/3/README.md)

Across 17 chart-tagged slides, pptxdk's mean page distance from PowerPoint fell from **0.0667** to **0.0562**. Aether Link slides 3 and 6 fell from **0.130** to **0.065** and **0.164** to **0.086**, respectively. The Mechanism Probes chart slide fell from **0.091** to **0.074**. [Aether Link](dist/reports/render-consistency/samples/1/report.md), [Mechanism Probes](dist/reports/render-consistency/samples/3/report.md)

## Replay offline

```sh
pnpm replay
```

After workspace installation, this writes Markdown, JSON, SVG charts, and comparison PNGs to `dist/reports/` using the committed inputs.
