import { groupKeySchema, readInputTree, sizeSchema } from "@pptxbench/core";
import { z } from "zod";

export const phases = ["generate", "validate", "render", "inspect"] as const;
export const modes = ["cold", "warm"] as const;

const name = z.string().trim().min(1);
const positive = z.int().positive();
const environment = z.strictObject({
  cpu: name,
  logicalCores: positive,
  memoryBytes: positive,
  os: name,
  kernel: name,
  containerImageDigest: z.string().regex(/^(?:[^\s@]+@)?sha256:[a-f0-9]{64}$/u),
  toolVersions: z.record(groupKeySchema, name),
});
const plan = z.strictObject({
  warmupRuns: z.int().nonnegative(),
  sampleRuns: positive,
});
const sample = z.strictObject({
  totalNs: positive,
  phases: z.strictObject({
    generate: positive,
    validate: z.int().nonnegative(),
    render: positive,
    inspect: positive,
  }),
  peakRssBytes: positive,
  artifacts: z.strictObject({
    slideCount: positive,
    pages: z
      .array(z.strictObject({ page: positive, ...sizeSchema.shape }))
      .min(1),
  }),
});
const workload = z.strictObject({
  name,
  slideCount: positive,
  renderedPages: z.array(positive).min(1),
  size: z.strictObject(sizeSchema.shape),
  dpi: positive,
  groups: z.record(
    groupKeySchema,
    z.partialRecord(z.enum(modes), z.array(sample)),
  ),
});
const manifest = z.strictObject({
  case: name,
  environment,
  baseline: z.strictObject({ group: groupKeySchema, mode: z.enum(modes) }),
  groups: z.record(
    groupKeySchema,
    z.strictObject({
      name,
      version: name,
      modes: z.partialRecord(z.enum(modes), plan),
    }),
  ),
  tracks: z.record(
    groupKeySchema,
    z.strictObject({ name, workloads: z.record(groupKeySchema, workload) }),
  ),
});

/** The case.json manifest. Each workload contains the formal runs for every
 * declared group and mode. Durations and RSS bytes are positive integers.
 * A validation duration of zero denotes validation integrated into generation. */
export type WorkflowInput = z.infer<typeof manifest>;

type Workload = z.infer<typeof workload>;
type Sample = z.infer<typeof sample>;

function invalid(field: string, message: string): never {
  throw new Error(`case.json: ${field}: ${message}`);
}

function verifySample(
  run: Sample,
  expected: Workload,
  pages: Set<number>,
  field: string,
): void {
  const stageTotal = phases.reduce((sum, phase) => sum + run.phases[phase], 0);
  if (stageTotal > run.totalNs)
    invalid(`${field}.phases`, "Sum of stage durations exceeds totalNs");

  if (run.artifacts.slideCount !== expected.slideCount)
    invalid(
      `${field}.artifacts.slideCount`,
      `Expected ${expected.slideCount} slides`,
    );
  if (run.artifacts.pages.length !== pages.size)
    invalid(
      `${field}.artifacts.pages`,
      `Expected ${pages.size} rendered pages`,
    );
  const { width, height } = expected.size;
  const seen = new Set<number>();
  for (const [index, page] of run.artifacts.pages.entries()) {
    const location = `${field}.artifacts.pages[${index}]`;
    if (!pages.has(page.page))
      invalid(location, `Unexpected page ${page.page}`);
    if (seen.has(page.page))
      invalid(location, `Duplicate rendered page ${page.page}`);
    if (page.width !== width || page.height !== height)
      invalid(
        location,
        `Page ${page.page} is ${page.width} × ${page.height}, expected ${width} × ${height}`,
      );
    seen.add(page.page);
  }
}

function verifyWorkload(
  track: string,
  field: string,
  workload: Workload,
  groups: WorkflowInput["groups"],
): void {
  const pages = new Set(workload.renderedPages);
  if (pages.size !== workload.renderedPages.length)
    invalid(`${field}.renderedPages`, "Expected unique slide numbers");
  if (workload.renderedPages.some((page) => page > workload.slideCount))
    invalid(
      `${field}.renderedPages`,
      "A rendered page exceeds the declared slide count",
    );
  if (track === "create-and-qa" && pages.size !== workload.slideCount)
    invalid(
      `${field}.renderedPages`,
      "This track requires rendering every slide",
    );
  if (track === "revise-single-slide" && pages.size !== 1)
    invalid(
      `${field}.renderedPages`,
      "This track requires rendering exactly one slide",
    );

  for (const group of Object.keys(workload.groups)) {
    if (!Object.hasOwn(groups, group))
      invalid(`${field}.groups.${group}`, "Unknown group");
  }
  for (const [group, definition] of Object.entries(groups)) {
    const groupField = `${field}.groups.${group}`;
    if (!Object.hasOwn(workload.groups, group))
      invalid(groupField, "Missing samples for group");
    const runs = workload.groups[group]!;
    for (const mode of modes) {
      const modeField = `${groupField}.${mode}`;
      const plan = definition.modes[mode];
      const samples = runs[mode];
      if (!plan) {
        if (samples)
          invalid(modeField, "Unexpected samples for an undeclared mode");
        continue;
      }
      if (samples?.length !== plan.sampleRuns)
        invalid(
          modeField,
          `Expected ${plan.sampleRuns} formal runs, found ${samples?.length ?? 0}`,
        );
      for (const [index, run] of samples.entries()) {
        verifySample(run, workload, pages, `${modeField}[${index}]`);
      }
    }
  }
}

function verifyManifest(input: WorkflowInput): void {
  if (Object.keys(input.environment.toolVersions).length === 0)
    invalid("environment.toolVersions", "Expected at least one tool version");
  if (Object.keys(input.groups).length < 2)
    invalid("groups", "Expected at least two groups to compare");
  const { group, mode } = input.baseline;
  if (!Object.hasOwn(input.groups, group) || !input.groups[group]?.modes[mode])
    invalid("baseline", "Expected a declared group and mode");
  for (const [id, { modes: plans }] of Object.entries(input.groups)) {
    const field = `groups.${id}.modes`;
    if (!plans.cold && !plans.warm)
      invalid(field, "Expected at least one startup mode");
    if (plans.cold && plans.cold.warmupRuns !== 0)
      invalid(
        `${field}.cold.warmupRuns`,
        "A cold run must have zero warmup runs",
      );
    if (plans.warm?.warmupRuns === 0)
      invalid(
        `${field}.warm.warmupRuns`,
        "A warm plan must have at least one warmup run",
      );
  }
  if (Object.keys(input.tracks).length === 0)
    invalid("tracks", "Expected at least one workflow track");
  for (const [track, { workloads }] of Object.entries(input.tracks)) {
    if (Object.keys(workloads).length === 0)
      invalid(`tracks.${track}.workloads`, "Expected at least one workload");
    for (const [id, workload] of Object.entries(workloads)) {
      verifyWorkload(
        track,
        `tracks.${track}.workloads.${id}`,
        workload,
        input.groups,
      );
    }
  }
}

export async function readInput(directory: string) {
  const { files, inputSha256 } = await readInputTree(
    directory,
    (file) => file === "case.json",
  );
  const bytes = files.get("case.json");
  if (!bytes) throw new Error("Missing workflow input manifest case.json");
  let data: unknown;
  try {
    data = JSON.parse(bytes.toString("utf8"), (key, value: unknown) => {
      // Zod records skip this reserved property before validating their keys.
      if (key === "__proto__") throw new Error("Reserved property __proto__");
      return value;
    });
  } catch (cause) {
    throw new Error(`Invalid workflow manifest case.json: ${String(cause)}`, {
      cause,
    });
  }

  const parsed = manifest.safeParse(data);
  if (!parsed.success)
    throw new Error(
      `Invalid workflow manifest case.json\n${z.prettifyError(parsed.error)}`,
    );
  verifyManifest(parsed.data);
  return { input: parsed.data, inputSha256 };
}
