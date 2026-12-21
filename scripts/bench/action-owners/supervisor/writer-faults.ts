// Fault controls of the writer family of the supervisor owner. Each control runs one fixed check
// against a harness-only step that has one genuine defect, and the check must observe another
// outcome than it expects. They live apart from `faults.ts` and `added-faults.ts`, which keep the
// controls of the earlier families unchanged; `runChecks` runs all three lists.
import type { Observation } from './observe.ts';
import { PREPARE_CASES, prepareChecks, REAL_STEPS, type PrepareSteps } from './prepare-checks.ts';
import { loadedWriterIdentity } from './writer-harness.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const WRITER_FAULTS_IDENTITY = loadedWriterIdentity('writer-faults');

export interface WriterFaultResult {
  /** The constant name of the control. */
  readonly control: string;
  readonly adapter: 'server';
  /** True when the check observed another outcome than it expects. */
  readonly detected: boolean;
}

const pick = (suffix: string) => {
  const found = PREPARE_CASES.filter((k) => k.check.endsWith(suffix));
  if (found.length !== 1) throw new Error('fault control names no single check');
  return found;
};

const detected = (o: readonly Observation[]) => o.length === 1 && o[0]!.actual !== o[0]!.expected;

/**
 * A write request that carries a copy of the caller's signal, which never aborts: the listener
 * then waits on the copy, and the caller's abort cancels nothing.
 */
const copiedSignal: PrepareSteps = {
  ...REAL_STEPS,
  signal: () => new AbortController().signal,
};

/** Runs every writer control of the `server` adapter. */
export async function writerFaultControls(
  include: (adapter: 'core' | 'server') => boolean
): Promise<WriterFaultResult[]> {
  if (!include('server')) return [];
  const out: WriterFaultResult[] = [];
  for (const [control, suffix] of [
    ['prepare-signal-copied', '.active.abort-queued'],
    ['prepare-reopen-signal-copied', '.reopened.second-write'],
    ['prepare-aborted-signal-copied', '.disposed.aborted-before'],
  ] as const)
    out.push({
      control,
      adapter: 'server',
      detected: detected(await prepareChecks(copiedSignal, pick(suffix))),
    });
  return out;
}
