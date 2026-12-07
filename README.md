# pptxbench

Reproducible benchmarks for PPTX rendering, editable round trips, and agent workflows.

Git tracks code and synthetic fixtures only. Measured snapshots are pinned as immutable `snapshot-YYYYMMDD` [GitHub Releases](https://github.com/officedk/pptxbench/releases): formal releases track published `@officedk/pptxdk` versions (`releases/latest`); pre-releases track development builds.

| Suite                | Question                                                  | Report in snapshot                     |
| -------------------- | --------------------------------------------------------- | -------------------------------------- |
| `render-consistency` | How closely do engines render the same PPTX?              | `reports/render-consistency/README.md` |
| `roundtrip-fidelity` | What survives a PPTX → code/SVG/engine → PPTX round trip? | `reports/roundtrip-fidelity/README.md` |
| `workflow-perf`      | How fast and lean is an agent create/revise + QA loop?    | `reports/workflow-perf/README.md`      |

Visual page distance uses `sppd-v1` (0–1, lower is closer).

## Snapshot contract

Each `snapshot-YYYYMMDD` (or `snapshot-YYYYMMDD-<N>`) release body renders deterministic summary tables from the three `report.json` outputs and attaches four assets:

- `pptxbench-inputs.tar.gz` — complete input packages for all three suites
- `pptxbench-reports.tar.gz` — complete offline reports, charts, and heatmaps
- `pptxdk.tgz` — the exact `@officedk/pptxdk` tarball consumed during collection
- `SHA256SUMS` — checksums for the three tarballs

Unpacked together, the archives share one tree:

```text
render-consistency/cases/<sample>/case.json, source.pptx, renders/<group>/<page>.png
roundtrip-fidelity/cases/<sample>/case.json, source.pptx, candidates/<group>/rebuilt.pptx, renders/<group>/<page>.png
workflow-perf/cases/<sample>/case.json
reports/{render-consistency,roundtrip-fidelity,workflow-perf}/...
```

## Verify offline

```sh
gh release download snapshot-YYYYMMDD --repo officedk/pptxbench
sha256sum -c SHA256SUMS
tar -xzf pptxbench-inputs.tar.gz
tar -xzf pptxbench-reports.tar.gz
pnpm install --frozen-lockfile
pnpm replay ./ --pptxdk ./pptxdk.tgz --check
```

Pass `--suite <render-consistency|roundtrip-fidelity|workflow-perf>` to replay one suite; omit `--pptxdk` when verifying inputs without the SDK tarball.

## Publish a snapshot

```sh
pnpm snapshot:pack <snapshot-dir> --pptxdk <tarball.tgz> --tag snapshot-YYYYMMDD [--pptxdk-commit <sha>] [--out-dir <dir>]
pnpm snapshot:release <bundle-dir> --tag snapshot-YYYYMMDD [--prerelease]
```

`snapshot:pack` checks `@officedk/pptxdk` version parity across all manifests, enforces byte-identical double scoring, and emits the four assets plus `RELEASE.md`. `snapshot:release` verifies `SHA256SUMS`, requires a clean pushed `HEAD` with an unused tag, and publishes via `gh release create`. Release CI then checks out the tag, downloads the assets, verifies checksums, and runs `pnpm replay --check`.
