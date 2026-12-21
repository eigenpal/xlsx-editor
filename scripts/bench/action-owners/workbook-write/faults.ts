// Fault controls of the workbook write owner. Each control runs one fixed check against a
// harness-only step that has one genuine defect, and the check must observe another outcome than
// it expects. A control that the check does not detect fails the run, so a check that cannot see
// its defect never passes as evidence.
import type { WorkbookWriter } from '../../../../packages/server/src/workbook-writer/writer.ts';
import type { Observation } from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import { WINDOW_CASES, windowChecks, type CloseStep } from './window-checks.ts';
import { REAL_STEPS, WRITER_CASES, writerChecks, type WriterSteps } from './writer-checks.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const FAULTS_IDENTITY = loadedIdentity('faults');

export interface FaultResult {
  /** The constant name of the control. */
  readonly control: string;
  /** True when the check observed another outcome than it expects. */
  readonly detected: boolean;
}

const pick = <T extends { check: string }>(cases: readonly T[], suffix: string): T[] => {
  const found = cases.filter((k) => k.check.endsWith(suffix));
  if (found.length !== 1) throw new Error('fault control names no single check');
  return found;
};

const detected = (o: readonly Observation[]) => o.length === 1 && o[0]!.actual !== o[0]!.expected;

/** A window close that does nothing: the ticket stays in flight. */
const closeSkipped: CloseStep = () => undefined;

/** A commit that never reaches the writer: the staged change is never released. */
const commitSkipped: WriterSteps = { ...REAL_STEPS, commit: () => 'ok' };

/** An abandon that never reaches the writer: the writer stays pending and keeps its store. */
const abandonSkipped: WriterSteps = { ...REAL_STEPS, abandon: () => 'disposed' };

/**
 * A view that keeps the first committed view of each writer: the snapshot of a later commit is
 * never read.
 */
function firstViewOnly(): WriterSteps {
  const first = new WeakMap<WorkbookWriter, ReturnType<WorkbookWriter['view']>>();
  return {
    ...REAL_STEPS,
    view: (w) => {
      if (!first.has(w)) first.set(w, w.view());
      return first.get(w) ?? null;
    },
  };
}

/** A handler teardown that does nothing: the held command stays, and the confirm commits it. */
const handlersKept: WriterSteps = { ...REAL_STEPS, closeHandlers: () => undefined };

/** Runs every control. */
export async function faultControls(): Promise<FaultResult[]> {
  const out: FaultResult[] = [];
  const add = (control: string, ok: boolean) => out.push({ control, detected: ok });
  add(
    'window-close-skipped',
    detected(await windowChecks(closeSkipped, pick(WINDOW_CASES, '.active.ticket-dropped')))
  );
  add(
    'window-twice-skipped',
    detected(await windowChecks(closeSkipped, pick(WINDOW_CASES, '.disposed.twice')))
  );
  add(
    'writer-commit-skipped',
    detected(await writerChecks(commitSkipped, pick(WRITER_CASES, 'subscribe.active.accepted')))
  );
  add(
    'writer-reopen-commit-skipped',
    detected(await writerChecks(commitSkipped, pick(WRITER_CASES, 'subscribe.reopened.checkpoint')))
  );
  add(
    'writer-abandon-skipped',
    detected(await writerChecks(abandonSkipped, pick(WRITER_CASES, 'subscribe.disposed.abandoned')))
  );
  add(
    'writer-snapshot-unread',
    detected(await writerChecks(firstViewOnly(), pick(WRITER_CASES, 'snapshot.active.accepted')))
  );
  add(
    'handlers-close-skipped',
    detected(await writerChecks(handlersKept, pick(WRITER_CASES, 'handlers.close.active.held')))
  );
  return out;
}
