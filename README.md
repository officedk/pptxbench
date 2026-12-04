# pptxbench

Reproducible benchmarks for PPTX rendering, editable round trips, and agent workflows. The repository includes the captured inputs for all three suites.

| Benchmark | Measured result | Offline report |
| --- | --- | --- |
| Render consistency | Over 42 slides, page distance from PowerPoint was **0.107** for WPS, **0.119** for LibreOffice, and **0.134** for pptxdk. | [Render consistency](dist/reports/render-consistency/README.md) |
| Round-trip fidelity | Over 39 slides rendered in PowerPoint, page distance from the originals was **0.028** for pptxdk (PPTX → React TSX → PPTX), **0.035** for WPS, and **0.071** for LibreOffice. | [Round-trip fidelity](dist/reports/roundtrip-fidelity/README.md) |
| Workflow performance | Creating and checking a 50-slide deck took **8.09 s** with the Anthropic PPTX Skill, **6.29 s** with the pptxdk CLI, and **5.25 s cold / 2.83 s warm** with the pptxdk SDK (median). | [Workflow performance](dist/reports/workflow-perf/README.md) |

Lower page distance means a closer visual match. The round-trip report also counts editable OOXML features, including native tables, charts, animation clicks, and Morph. On the Pour-over Coffee cover, pptxdk renders the Chinese title in sans serif despite the original's serif font being available.

## Replay offline

```sh
pnpm replay
```

After workspace installation, this writes Markdown, JSON, and visual comparisons to `dist/reports/` using the committed inputs.
