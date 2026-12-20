// The fixed code lists and counter keys of the server supervisor boundaries
// (`openspec/changes/server-workbook-calculation/design.md`, section 6, and `diagnostics.md`,
// "Account for each boundary"). Test-side only.
//
// A list that production exports at run time is imported, never copied, so a changed code list
// changes the diagnostics with it. A list that production declares only as a type (a union or the
// keys of a counter interface) is written here once and checked by `exactly`: the type check fails
// when the list misses a member or names one that does not exist. `codes.test.ts` also compares
// every key list with a snapshot of the real owner class.

import {
  CANCEL_REASONS,
  END_CAUSES,
  JOB_PHASES,
  REFUSAL_REASONS as ADMISSION_REFUSALS,
  type LimitEvent,
  type QueueKind,
  type WorkTrust,
} from '../../packages/server/src/admission/codes.ts';
import type { JobRecord as AdmissionJobRecord } from '../../packages/server/src/admission/controller-types.ts';
import {
  EVENT_COUNTERS as ADMISSION_EVENT_COUNTERS,
  GAUGES as ADMISSION_GAUGES,
} from '../../packages/server/src/admission/counters.ts';
import { ADMISSION_PROFILE } from '../../packages/server/src/admission/limits.ts';
import {
  CLEANUP_CODES,
  EXIT_ATTRIBUTIONS,
  KILL_REASONS,
  REAP_CODES,
  REFUSAL_CODES as ISOLATION_REFUSALS,
  RUN_STATES,
  WORKER_PHASES,
} from '../../packages/server/src/isolation/codes.ts';
import {
  JOB_RING_SIZE as ISOLATION_JOB_RING_SIZE,
  type CounterSnapshot as IsolationCounterSnapshot,
  type JobRecord as IsolationJobRecord,
} from '../../packages/server/src/isolation/counters.ts';
import type { ResidencyCounters } from '../../packages/server/src/residency/manager-types.ts';
import { PHASES as SESSION_PHASES } from '../../packages/server/src/residency/session-record.ts';
import type { LedgerCounters } from '../../packages/server/src/residency/storage-ledger.ts';
import type { ResidencyReason, ResidencyStep } from '../../packages/server/src/residency/types.ts';
import {
  COMMAND_KINDS,
  OPERATION_ENDS,
  RETIRE_CAUSES,
  SUPERVISOR_REFUSALS,
} from '../../packages/server/src/supervisor/codes.ts';
import {
  EVENT_COUNTERS as SUPERVISOR_EVENT_COUNTERS,
  type SupervisorCounterSnapshot,
  type SupervisorEvent,
} from '../../packages/server/src/supervisor/telemetry.ts';
import type { BudgetCounters } from '../../packages/server/src/transport/budget.ts';
import { OPEN_FRAME_BYTES } from '../../packages/server/src/workbook/protocol.ts';
import type { CopyFailure } from '../../packages/server/src/workbook-wire/save-types.ts';
import {
  COMMAND_KINDS as WRITE_COMMAND_KINDS,
  HISTORY_EFFECTS,
  OUTCOMES as WRITE_OUTCOMES,
} from '../../packages/server/src/workbook-wire/write-codes.ts';

export {
  ADMISSION_EVENT_COUNTERS,
  ADMISSION_GAUGES,
  ADMISSION_REFUSALS,
  CANCEL_REASONS,
  CLEANUP_CODES,
  COMMAND_KINDS,
  END_CAUSES,
  EXIT_ATTRIBUTIONS,
  ISOLATION_JOB_RING_SIZE,
  ISOLATION_REFUSALS,
  JOB_PHASES,
  KILL_REASONS,
  OPEN_FRAME_BYTES,
  OPERATION_ENDS,
  REAP_CODES,
  RETIRE_CAUSES,
  RUN_STATES,
  SESSION_PHASES,
  SUPERVISOR_EVENT_COUNTERS,
  SUPERVISOR_REFUSALS,
  WORKER_PHASES,
};

/** The ended job records that admission keeps at most (`ADMISSION_PROFILE.records`). */
export const ADMISSION_RECORDS_MAX = ADMISSION_PROFILE.records;

/** Fails the type check unless `L` names every member of `U`. Extra members fail by `L extends U[]`. */
type Complete<U, L extends readonly unknown[]> = [Exclude<U, L[number]>] extends [never]
  ? unknown
  : { readonly missing: Exclude<U, L[number]> };

/** A list of exactly the members of `U`, checked at compile time. */
export const exactly =
  <U extends string>() =>
  <const L extends readonly U[]>(list: L & Complete<U, L>): L =>
    Object.freeze(list) as L;

/** Why the residency owner refused (`residency/types.ts`, a type-only union). */
export const RESIDENCY_REASONS = exactly<ResidencyReason>()([
  'invalid-argument',
  'invalid-profile',
  'profile-raises-limit',
  'duplicate-session',
  'unknown-session',
  'session-busy',
  'not-resident',
  'capacity',
  'active-storage-capacity',
  'idle-storage-capacity',
  'work-limit',
  'pin-limit',
  'save-too-large',
  'save-queue-full',
  'stale-lease',
  'handle-revoked',
  'region-full',
  'read-outside-region',
  'chunk-too-large',
  'store-failed',
  'checkpoint-failed',
  'checkpoint-invalid',
  'checkpoint-too-large',
  'transfer-verify-failed',
  'launch-failed',
  'isolation-unverified',
  'exit-unconfirmed',
  'handoff-failed',
  'worker-lost',
  'quarantined',
  'closed',
  'reentrant',
]);

/** The ordered steps of one residency action (`residency/types.ts`). */
export const RESIDENCY_STEPS = exactly<ResidencyStep>()([
  'activate-begin',
  'evict-begin',
  'idle-reserved',
  'checkpoint-durable',
  'transfer-verified',
  'exit-requested',
  'worker-reclaimed',
  'active-released',
  'idle-released',
  'slot-released',
  'active-reserved',
  'slot-reserved',
  'launch-begin',
  'launched',
  'restore-verified',
  'checkpoint-rolled-back',
  'handoff-confirmed',
  'save-queued',
  'save-acquired',
  'save-released',
  'worker-lost',
  'worker-discarded',
  'refused',
  'completed',
]);

export const QUEUE_KINDS = exactly<QueueKind>()(['calculation', 'edit']);
export const WORK_TRUST = exactly<WorkTrust>()(['untrusted', 'trusted-synthetic']);
/** The independent limit events, without `none`. */
export const LIMIT_EVENTS = exactly<Exclude<LimitEvent, 'none'>>()([
  'memory',
  'cpu',
  'pids',
  'elapsed',
]);

/** The number keys of the executor snapshot. Its tables and its `jobs` list are apart. */
export const ISOLATION_SCALARS = exactly<
  Exclude<
    keyof IsolationCounterSnapshot,
    'refusals' | 'exits' | 'kills' | 'cleanups' | 'reaps' | 'jobs'
  >
>()([
  'launchRequests',
  'releases',
  'slotsInUse',
  'slotsPeak',
  'quarantinedSlots',
  'cancelRequests',
  'cancelAcks',
  'cancelAckMsMax',
  'killWriteFailures',
  'stdoutBytes',
  'stderrBytesDiscarded',
  'cpuMicrosTotal',
  'memoryPeakMaxBytes',
]);

/** The fields of one executor job record. */
export const ISOLATION_JOB_FIELDS = exactly<keyof IsolationJobRecord>()([
  'job',
  'attempt',
  'worker',
  'state',
  'phase',
  'refusal',
  'kill',
  'attribution',
  'cleanup',
  'launchMs',
  'runMs',
  'cancelAckMs',
  'cpuMicros',
  'memoryPeakBytes',
  'oomKills',
  'pidsPeak',
  'pidsMaxEvents',
  'cpuThrottled',
  'result',
  'stdoutBytes',
  'stderrBytes',
]);

/** The fields of one ended admission record. */
export const ADMISSION_JOB_FIELDS = exactly<keyof AdmissionJobRecord>()([
  'job',
  'retryOf',
  'queue',
  'trust',
  'attempt',
  'phase',
  'cause',
  'cancelReason',
  'enqueuedAtMs',
  'startedAtMs',
  'endedAtMs',
  'queueWaitMs',
  'runMs',
  'cpuAttemptMicros',
  'cpuJobMicros',
  'elapsedJobMs',
  'contributors',
]);

/** The number keys of the supervisor snapshot. */
export const SUPERVISOR_SCALARS = exactly<
  Exclude<keyof SupervisorCounterSnapshot, 'events' | 'refusals' | 'operationEnds' | 'retires'>
>()(['residents', 'peakResidents', 'activeOperations', 'jobs', 'unconfirmedReclaims']);

/** The number keys of the residency counters. */
export const RESIDENCY_SCALARS = exactly<
  Exclude<keyof ResidencyCounters, 'sessions' | 'refusals' | 'storage'>
>()([
  'actions',
  'residentWorkers',
  'peakResidentWorkers',
  'activationsNew',
  'activationsRestore',
  'activationsRecover',
  'launches',
  'launchFailures',
  'evictionsStarted',
  'evictionsCompleted',
  'evictionsFailed',
  'expirations',
  'closes',
  'workerLosses',
  'workerDiscards',
  'savesGranted',
  'savesQueued',
  'savesReleased',
  'hookFailures',
  'diagnosticEvents',
  'diagnosticFailures',
]);

/** The keys of the storage ledger counters. */
export const LEDGER_KEYS = exactly<keyof LedgerCounters>()([
  'chargedBytes',
  'peakChargedBytes',
  'failedRegions',
  'bytesWritten',
  'bytesRead',
  'bytesCopied',
  'bytesZeroed',
  'releases',
  'storeFailures',
  'staleOperations',
  'rewinds',
]);

/** The keys of the transport in-flight budget counters. */
export const BUDGET_KEYS = exactly<keyof BudgetCounters>()([
  'limitBytes',
  'reservedBytes',
  'peakReservedBytes',
  'chargedBytes',
  'peakChargedBytes',
  'reservations',
  'releases',
  'refusals',
]);

/** The supervisor event of one completed and decoded open (`supervisor/telemetry.ts`). */
type WorkbookOpened = Extract<SupervisorEvent, { readonly kind: 'workbook-opened' }>;

/** The modes of a `workbook-opened` event (a type-only union). */
export const OPEN_MODES = exactly<WorkbookOpened['mode']>()(['new', 'restore', 'recover']);

/**
 * The keys of the work of a `workbook-opened` event: the protocol v2 open counts
 * (`workbook/protocol.ts`, `OpenCounts`) and `temporaryBytes`. A sink copies exactly these keys.
 */
export const OPEN_WORK_KEYS = exactly<keyof WorkbookOpened['work']>()([
  'compressedBytes',
  'entries',
  'expandedBytes',
  'xmlParts',
  'parsedElements',
  'cells',
  'peakXmlDecodeBytes',
  'temporaryBytes',
]);
export type OpenWorkKey = (typeof OPEN_WORK_KEYS)[number];

/** The modes of an open that replays a journal: every mode of `workbook-opened` but `new`. */
export const REPLAY_MODES = exactly<Exclude<WorkbookOpened['mode'], 'new'>>()([
  'restore',
  'recover',
]);

/**
 * The code of one write answer (`workbook-wire/write.ts`, `WriteReply`): the receipt outcome of a
 * committed answer, or the answer kind of a duplicate or a refusal.
 */
export const RECEIPT_CODES: readonly string[] = Object.freeze([
  ...WRITE_OUTCOMES,
  'duplicate',
  'refused',
]);

/** The history effect of one committed answer, after its command kind: `edit-added`, ... */
export const HISTORY_CODES: readonly string[] = Object.freeze(
  WRITE_COMMAND_KINDS.flatMap((kind) => HISTORY_EFFECTS.map((effect) => `${kind}-${effect}`))
);

/** The failures of a save header (`workbook-wire/save-types.ts`, a type-only union). */
export const COPY_FAILURES = exactly<CopyFailure>()([
  'calculation-required',
  'unattended-stale',
  'calculation-failed',
  'calculation-unavailable',
  'stale-revision',
  'lease-lost',
  'busy',
  'too-large',
  'unsupported',
  'save-failed',
]);

/**
 * The end of one save: `saved`, a save header failure, or `not-saved` for any other refusal
 * before a header (capacity, budget, authority or a broken reply).
 */
export const SAVE_COPY_CODES: readonly string[] = Object.freeze([
  'saved',
  ...COPY_FAILURES,
  'not-saved',
]);
