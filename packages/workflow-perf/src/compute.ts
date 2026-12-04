import { modes, phases, type WorkflowInput } from "./input.ts";

type Workload = WorkflowInput["tracks"][string]["workloads"][string];
type Sample = NonNullable<Workload["groups"][string]["cold"]>[number];
type Phase = (typeof phases)[number];

function sorted(values: number[]): number[] {
  return values.toSorted((a, b) => a - b);
}

// Interpolate at a fractional rank on the inclusive [minimum, maximum] range.
function percentile(values: number[], percent: number): number {
  const rank = (values.length - 1) * percent;
  const index = rank / 100;
  const lower = Math.floor(index);
  const value = values[lower]!;
  return value + ((values[Math.ceil(index)]! - value) * (rank % 100)) / 100;
}

function distribution(samples: number[]) {
  const values = sorted(samples);
  const p50 = percentile(values, 50);
  return {
    p50,
    p95: percentile(values, 95),
    mad: percentile(sorted(values.map((value) => Math.abs(value - p50))), 50),
  };
}

function stageDistribution(samples: Sample[], phase: Phase) {
  return {
    ...distribution(samples.map((sample) => sample.phases[phase])),
    share: percentile(
      sorted(samples.map((sample) => sample.phases[phase] / sample.totalNs)),
      50,
    ),
  };
}

function scoreWorkload(workload: Workload, input: WorkflowInput) {
  const raw = Object.entries(input.groups).flatMap(
    ([group, { modes: plans }]) =>
      modes.flatMap((mode) => {
        const plan = plans[mode];
        if (!plan) return [];
        const samples = workload.groups[group]![mode]!;
        const totalNs = distribution(samples.map((sample) => sample.totalNs));
        const rss = sorted(samples.map((sample) => sample.peakRssBytes));
        return [
          {
            group,
            mode,
            ...plan,
            totalNs,
            phases: {
              generate: stageDistribution(samples, "generate"),
              validate: stageDistribution(samples, "validate"),
              render: stageDistribution(samples, "render"),
              inspect: stageDistribution(samples, "inspect"),
            },
            pagesPerSecond: (workload.renderedPages.length * 1e9) / totalNs.p50,
            peakRssBytes: { p50: percentile(rss, 50), max: rss.at(-1)! },
          },
        ];
      }),
  );
  const { group, mode } = input.baseline;
  const baseline = raw.find(
    (result) => result.group === group && result.mode === mode,
  )!;
  const { name, slideCount, renderedPages, size, dpi } = workload;
  return {
    name,
    slideCount,
    renderedPages,
    size,
    dpi,
    results: raw.map((result) => ({
      ...result,
      speedup: baseline.totalNs.p50 / result.totalNs.p50,
    })),
  };
}

export function score(input: WorkflowInput, inputSha256: string) {
  const { case: name, environment, baseline, groups, tracks } = input;
  return {
    inputSha256,
    case: name,
    environment,
    baseline,
    groups,
    tracks: Object.fromEntries(
      Object.entries(tracks).map(([key, track]) => [
        key,
        {
          name: track.name,
          workloads: Object.fromEntries(
            Object.entries(track.workloads).map(([id, workload]) => [
              id,
              scoreWorkload(workload, input),
            ]),
          ),
        },
      ]),
    ),
  };
}

export type WorkflowReport = ReturnType<typeof score>;
