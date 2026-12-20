// Fault controls of the families that the supervisor owner added: `upload` and `command`. Each
// control runs one fixed check against a harness-only double that has one genuine defect, and the
// check must observe another outcome than it expects. They live apart from `faults.ts`, which keeps
// the controls of the first families unchanged; `runChecks` runs both lists.
import { loadedAddedIdentity } from './added-harness.ts';
import { COMMAND_CASES, commandChecks, gateThenable, type SinkStep } from './command-checks.ts';
import type { Observation } from './observe.ts';
import {
  sourceMethods,
  UPLOAD_CASES,
  uploadChecks,
  type DisposeStep,
  type SourceStep,
} from './upload-checks.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const ADDED_FAULTS_IDENTITY = loadedAddedIdentity('added-faults');

export interface AddedFaultResult {
  /** The constant name of the control. */
  readonly control: string;
  readonly adapter: 'core' | 'server';
  /** True when the check observed another outcome than it expects. */
  readonly detected: boolean;
}

const pick = <T extends { check: string }>(cases: readonly T[], check: string): T[] => {
  const found = cases.filter((k) => k.check === check);
  if (found.length !== 1) throw new Error('fault control names no single check');
  return found;
};

const detected = (o: readonly Observation[]) => o.length === 1 && o[0]!.actual !== o[0]!.expected;

const expectedOf = (cases: readonly { check: string; expected: string }[], check: string) => {
  const k = cases.find((c) => c.check === check);
  if (!k) throw new Error('fault control names no check');
  return k.expected;
};

/** A deadline dispose that does nothing: the timer and the listener stay. */
const disposeSkipped: DisposeStep = () => undefined;

/**
 * A read input whose factory gives a copy of the host iterator's `next` and `return`: each then
 * runs on the copy, not on the iterator.
 */
const unboundSource: SourceStep = (input) => ({
  ...input,
  iterate(this: unknown) {
    const made = Reflect.apply(input.iterate, input.chunks, []) as Record<string, unknown>;
    return { next: made.next, return: made.return };
  },
});

/** A command sink passed as a copy of its methods: each then runs on the copy, not on the sink. */
const copiedSink: SinkStep = (sink) => {
  const { ended, reply } = sink as Record<string, unknown>;
  return { ended, reply };
};

/** Runs every added control of the selected adapters. */
export async function addedFaultControls(include: (adapter: 'core' | 'server') => boolean) {
  const out: AddedFaultResult[] = [];
  const add = (control: string, adapter: 'core' | 'server', ok: boolean) =>
    out.push({ control, adapter, detected: ok });
  add(
    'upload-dispose-skipped',
    'core',
    detected(
      await uploadChecks(
        () => true,
        disposeSkipped,
        pick(UPLOAD_CASES, 'supervisor.upload-deadline.dispose.active.pending')
      )
    )
  );
  if (include('server')) {
    add(
      'upload-listener-kept',
      'server',
      detected(
        await uploadChecks(
          () => true,
          disposeSkipped,
          pick(UPLOAD_CASES, 'supervisor.upload-deadline.listener.disposed.aborted-before')
        )
      )
    );
    add(
      'source-methods-unbound',
      'server',
      (await sourceMethods(unboundSource)) !==
        expectedOf(UPLOAD_CASES, 'supervisor.open-source.active.next-bound')
    );
    add(
      'sink-methods-copied',
      'server',
      detected(
        await commandChecks(copiedSink, pick(COMMAND_CASES, 'supervisor.command-sink.active.bound'))
      )
    );
    add(
      'gate-thenable-stripped',
      'server',
      (await gateThenable(() => ({}))) !==
        expectedOf(COMMAND_CASES, 'supervisor.gate-answer.active.thenable')
    );
  }
  return out;
}
