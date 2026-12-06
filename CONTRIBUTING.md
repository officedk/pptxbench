# Contributing to pptxbench

This document states the design and verification principles that govern `pptxbench`. Use these rulings when adding benchmark cases, engine adapters, metrics, or repository tasks.

## 1. Handoff Architecture & Out-of-Git Snapshots

1. **Self-contained input and output packages.** Decouple desktop/container capture from scoring. Collectors produce self-contained input packages carrying source decks, per-group artifacts, font license notices, and environment manifests; scorers deterministically compute offline-viewable output packages (`report.json`, `README.md`, and visual comparisons) without contacting external engines or networks.
2. **Code-only Git history.** Track only scoring, collection, engine-host code, and lightweight synthetic unit-test fixtures in Git. Package real-run input and report snapshots into standalone archives (`pptxbench-inputs.tar.gz` and `pptxbench-reports.tar.gz`) distributed via out-of-band releases, and verify deterministic idempotence through on-demand `replay --check`.
3. **Artifact-level consumption.** Benchmark `@officedk/pptxdk` strictly as an installed `.tgz` release tarball rather than importing workspace source trees or invoking internal build hooks.

## 2. Neutrality, Fairness & Metric Calibration

1. **Engine-neutral probes and perceptual distance.** Construct rendering and round-trip probes from neutral OOXML structures rather than targeting a single SDK's abstractions. Calibrate page distance (`sppd-v1`) to human perceptual salience—penalizing layout shifts, glyph substitutions, and missing objects while discounting benign anti-aliasing noise—anchored to desktop PowerPoint exports on the controlled host.
2. **Equal workflow budgets and full verification.** Give every workflow track identical prompt context, model budget, and mandatory end-to-end verification (structural validation plus visual self-inspection) so timings measure comparable quality bars.
3. **Fail-closed environment preflight.** Supply desktop host endpoints and SSH credentials exclusively through untracked environment variables (`PPTX_ENGINE_HOST`, `PPTX_ENGINE_SSH_KEY`), never in tracked files. Verify OS version, engine version, code signatures, and machine-scope font installation before capture; fail closed on user-scope or missing fonts rather than recording silently degraded renders.

## 3. Verification & Task Hygiene

- **Synthetic offline gates.** Keep `check` and `check:full` fast, deterministic, and runnable without desktop engines, containers, or external snapshot directories by testing scorers, archive packers, and `engine-host` protocol/diff logic against synthetic in-memory fixtures.
- **Reusable desktop primitives.** Expose generic session, export, slideshow, COM evaluation, and normalized XML resave-diff operations in `@pptxbench/engine-host` so both benchmark collection and `pptxdk` native acceptance share one implementation.
- **Mechanical task, boundary & cutover gates.** Enforce package `exports` boundaries via `verule` and require a single `quality:*` or `work:*` responsibility tag in `turbo.json` for every `package.json` script. Replace superseded modules, flags, and schemas in place without transitional glue code or compatibility shims, and delete one-off migration-verification scripts before committing rather than retaining permanent removal tests. Keep code, comments, CLI messages, reports, and commit messages concise and in English.
