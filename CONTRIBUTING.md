# Contributing to pptxbench

Design and verification invariants governing `pptxbench`. Apply these rules when adding benchmark cases, engine adapters, metrics, or repository tasks.

## 1. Handoff Architecture & Immutable Snapshots

1. **Self-contained input and output packages.** Decouple desktop/container capture from scoring. Collectors produce self-contained input packages carrying source decks, per-group artifacts, font license notices, and environment manifests; the three scorer packages stay pure libraries (`@pptxbench/core` only) that deterministically compute offline-viewable output packages (`report.json`, `README.md`, charts, heatmaps) with zero engine or network access. Root commands own all replay and release CLI orchestration.
2. **Code-only Git history & immutable GitHub Releases.** Track only code and lightweight synthetic test fixtures in Git; never commit measured data or hand-maintained result summaries into `README.md`. Pin every real run as a `snapshot-YYYYMMDD[-N]` GitHub Release (formal release for published `@officedk/pptxdk` baselines; pre-release for dev builds) attaching four assets—`pptxbench-inputs.tar.gz`, `pptxbench-reports.tar.gz`, `pptxdk.tgz`, and `SHA256SUMS`—with pure deterministic tables in the release body. Guard publication with double-scoring idempotence, tarball-to-manifest version parity, clean pushed `HEAD`, and post-release CI `replay --check`.
3. **Artifact-level consumption.** Benchmark `@officedk/pptxdk` strictly as an installed `.tgz` tarball rather than workspace source trees or internal build hooks.

## 2. Neutrality, Fairness & Metric Calibration

1. **Engine-neutral probes and perceptual distance.** Build rendering and round-trip probes from neutral OOXML structures rather than one SDK's abstractions. Calibrate page distance (`sppd-v1`) to human perceptual salience—penalizing layout shifts, glyph substitutions, and missing objects while discounting benign anti-aliasing—anchored to desktop PowerPoint exports on the controlled host.
2. **Equal workflow budgets and full verification.** Give every workflow track identical prompt context, model budget, and end-to-end verification (structural validation plus visual self-inspection) so timings compare equivalent quality bars.
3. **Fail-closed environment preflight.** Supply desktop host endpoints and SSH credentials exclusively through untracked environment variables (`PPTX_ENGINE_HOST`, `PPTX_ENGINE_SSH_KEY`). Verify OS version, engine version, code signatures, and machine-scope font installation before capture; fail closed on user-scope or missing fonts.

## 3. Verification & Task Hygiene

- **Synthetic offline gates.** Keep `check` and `check:full` fast, deterministic, and runnable without desktop engines, containers, or external snapshots by testing scorers, snapshot packing/release guards, and `engine-host` protocol/diff logic against synthetic fixtures.
- **Reusable desktop primitives.** Expose generic session, export, slideshow, COM evaluation, and normalized XML resave-diff operations in `@pptxbench/engine-host` so benchmark collection and `pptxdk` native acceptance share one implementation.
- **Mechanical task, boundary & cutover gates.** Enforce package dependency and `exports` boundaries via `turbo boundaries` and `oxlint`, and require a single `quality:*` or `work:*` role tag in `turbo.json` for every `package.json` script. Replace superseded modules, flags, and schemas in place without transitional shims, delete one-off migration checks before committing, and keep code, comments, CLI messages, reports, and commit messages concise and in English.
