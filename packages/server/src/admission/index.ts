/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Admission for the server supervisor (server-workbook-calculation task 1.3). This barrel is
 * internal to the package. The public entry does not export it.
 */
export {
  CANCEL_REASONS,
  type CancelReason,
  END_CAUSES,
  type EndCause,
  JOB_PHASES,
  type JobPhase,
  type LimitEvent,
  type QueueKind,
  REFUSAL_REASONS,
  type RefusalReason,
  type WorkTrust,
} from './codes';
export { AdmissionController, type RetireResult, type WorkerResult } from './controller';
export type {
  AdmissionEffect,
  AdmissionRequest,
  AdmissionSizes,
  ControllerOptions,
  FinishOutcome,
  FinishReport,
  Intake,
  JobRecord,
  MonotonicClock,
  ProgressReport,
  ProgressResult,
  SubmitResult,
} from './controller-types';
export type { AdmissionCounterSnapshot } from './counters';
export {
  type IsolationEvidence,
  type IsolationFault,
  type ProvenIsolation,
  WORKER_PIDS_MAX,
} from './isolation-gate';
export {
  ADMISSION_PROFILE,
  type AdmissionLimits,
  type LimitsResult,
  resolveAdmissionLimits,
} from './limits';
export type { MemoryResult, MemorySample } from './memory-budget';
export type { LayerKey, PinHolder, PinResult } from './pin-ledger';
