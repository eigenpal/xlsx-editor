// The contract between the writer study supervisor (`study-run.ts`) and the production exercise
// of server-workbook-calculation task 2.3 (`exercise.ts`). Development-only. It is the contract
// of the workbook study (`scripts/server-calculation/exercise-types.ts`) for the writer cases.
//
// The study owns the boundary: the executor, the store, the profile limits, the event recorders,
// the outside readings, the deadline and every cleanup. The exercise gets one composed production
// supervisor of editable sessions and returns fixed step codes and bounded counts. It never
// closes the supervisor, the executor or the store, and never starts a second supervisor.
import type { ResidencyEvent } from '../../packages/server/src/residency/manager-types';
import type { ProductionSupervisorOptions } from '../../packages/server/src/supervisor/linux-port';
import type { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import type { OutsideSample } from '../server-calculation/observations';
import type { WriterCaseId } from './cases';

export interface WriterRig {
  readonly caseId: WriterCaseId;
  /** Compose the production supervisor once. A second call throws. */
  compose(
    options: Pick<ProductionSupervisorOptions, 'handoff' | 'onIntakeOpen'>
  ): WorkbookSupervisor;
  /** The supervisor events since composition, in order. A frozen copy. */
  readonly events: readonly SupervisorEvent[];
  /** The residency events since composition, in order. A frozen copy. */
  readonly residencyEvents: readonly ResidencyEvent[];
  /** The launch requests of the executor so far. */
  launches(): number;
  /** One outside reading now, named by a label of `SAMPLE_PLAN[case]`. */
  sample(step: string): Promise<OutsideSample>;
  /** Supervisor monotonic microseconds since the case started. */
  now(): number;
  /** `recover` only: close the first resident worker while it is idle, once. */
  loseWorker(): Promise<void>;
  /** Aborts at the case deadline. The exercise stops and returns. */
  readonly signal: AbortSignal;
}

export interface WriterStep {
  /** A code of `CASE_STEPS[case]`, in order. */
  readonly step: string;
  /** A code of `OUTCOME_CODES`. */
  readonly outcome: string;
}

/** The result of one case: codes and bounded counts only. No value from a workbook. */
export interface WriterResult {
  readonly case: WriterCaseId;
  readonly steps: readonly WriterStep[];
  /** Exactly the keys of `COUNT_KEYS`, each a safe integer of at least 0. */
  readonly counts: Readonly<Record<string, number>>;
  /** The verdict of the exercise over its own steps and counts. */
  readonly pass: boolean;
}

export type WriterExercise = (rig: WriterRig) => Promise<WriterResult>;
