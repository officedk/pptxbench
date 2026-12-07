import type { WorkflowSample } from "../src/workflow.ts";

export type Phase = keyof WorkflowSample["phases"];
export type PhaseClock = () => bigint;

/** Measure sequential work under named phases. Repeated phases accumulate so a
 * stage that runs several commands reports its full duration. */
export function createPhaseTimer(
  now: PhaseClock = () => process.hrtime.bigint(),
) {
  const phases: WorkflowSample["phases"] = {
    generate: 0,
    validate: 0,
    render: 0,
    inspect: 0,
  };

  async function time<T>(phase: Phase, operation: () => Promise<T>) {
    const start = now();
    const result = await operation();
    phases[phase] += Number(now() - start);
    return result;
  }

  return { phases, time };
}
