// The contract between the workbook study supervisor (`study-run.ts`) and the production
// exercise of server-workbook-calculation task 2.2 (`exercise.ts`). Development-only.
//
// The study owns the boundary: the executor, the store, the profile limits, the event recorders,
// the outside readings, the deadline and every cleanup. The exercise gets one composed production
// supervisor and returns fixed step codes and bounded counts. It never closes the supervisor, the
// executor or the store, and never starts a second supervisor.
import type { ResidencyEvent } from '../../packages/server/src/residency/manager-types';
import type { ProductionSupervisorOptions } from '../../packages/server/src/supervisor/linux-port';
import type { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import type { WorkbookCaseId } from './cases';
import type { OutsideSample } from './observations';

export interface ExerciseRig {
  readonly caseId: WorkbookCaseId;
  /**
   * Compose the production supervisor once. The study fixes the executor, the store, the profile
   * limits and the event callbacks, records the close report and closes it. A second call throws.
   */
  compose(
    options: Pick<ProductionSupervisorOptions, 'handoff' | 'onIntakeOpen'>
  ): WorkbookSupervisor;
  /**
   * The supervisor events since composition, in order, at most `maxEvents`. A frozen copy: the
   * study keeps its own recording, which the exercise cannot change.
   */
  readonly events: readonly SupervisorEvent[];
  /** The residency events since composition, in order, at most `maxEvents`. A frozen copy. */
  readonly residencyEvents: readonly ResidencyEvent[];
  /** The launch requests of the executor so far. */
  launches(): number;
  /**
   * One outside reading now, named by a label of `SAMPLE_PLAN[case]`; any other label rejects with
   * `sample-step`. At most `maxSamples` per case.
   */
  sample(step: string): Promise<OutsideSample>;
  /** Supervisor monotonic microseconds since the case started. */
  now(): number;
  /**
   * `recover` only: close the first resident worker of the case, while it is idle, through its
   * regular close (`worker-loss.ts`). The supervisor stays open. Once per case. A refusal rejects
   * with a fixed code (`LossRefusal`, or `loss-none` before composition) and closes nothing.
   */
  loseWorker(): Promise<void>;
  /** Aborts at the case deadline. The exercise stops and returns. */
  readonly signal: AbortSignal;
}

export interface ExerciseStep {
  /** A code of `CASE_STEPS[case]`, in order. */
  readonly step: string;
  /** A fixed outcome code (`STEP_CODE`). */
  readonly outcome: string;
}

/** The result of one case: codes and bounded counts only. No value from a workbook. */
export interface ExerciseResult {
  readonly case: WorkbookCaseId;
  readonly steps: readonly ExerciseStep[];
  /** At most `MAX_COUNTS` keys (`COUNT_KEY`), each a safe integer of at least 0. */
  readonly counts: Readonly<Record<string, number>>;
  /** The verdict of the exercise over its own steps and counts. */
  readonly pass: boolean;
}

export const MAX_COUNTS = 32;
export const COUNT_KEY = /^[a-zA-Z][a-zA-Z0-9]{0,47}$/;

export type Exercise = (rig: ExerciseRig) => Promise<ExerciseResult>;
