// The fixed vocabulary of the worker boundary diagnostics
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Correlation without
// authority", "Explain invalidation and memory" and "Local cases and expected diagnoses", case 5).
// Test-side only: no package imports this folder.
//
// Every value that leaves a recorder is a member of a list here, a run-local ordinal or a bounded
// number. A trace ordinal never authorizes work or changes routing, caching, retries or
// deduplication: nothing in this folder returns a value that production code reads.

import {
  ADMISSION_REFUSALS,
  CANCEL_REASONS,
  CLEANUP_CODES,
  COMMAND_KINDS,
  END_CAUSES,
  EXIT_ATTRIBUTIONS,
  ISOLATION_REFUSALS,
  JOB_PHASES,
  KILL_REASONS,
  LIMIT_EVENTS,
  HISTORY_CODES,
  OPEN_MODES,
  OPEN_WORK_KEYS,
  OPERATION_ENDS,
  RECEIPT_CODES,
  REPLAY_MODES,
  RESIDENCY_REASONS,
  RESIDENCY_STEPS,
  RETIRE_CAUSES,
  SAVE_COPY_CODES,
  SUPERVISOR_REFUSALS,
  WORKER_PHASES,
} from './codes.ts';

/** The version of the diagnostic export. A reader refuses another version. */
export const DIAGNOSTIC_VERSION = 1 as const;

/**
 * The limits of one instrumented process (diagnostics.md: "a proposed maximum of 4,096 event
 * records or 1 MiB per instrumented process, whichever comes first", and "Cap outbound
 * diagnostic pages at 64 KiB").
 */
export const DIAGNOSTIC_LIMITS = Object.freeze({
  events: 4096,
  bytes: 1024 * 1024,
  pageBytes: 64 * 1024,
  /** The causal links of one event, and the exact members of one coalesced job. */
  links: 8,
  /** The run-local identities of one kind in one namespace. */
  identities: 4096,
  /** The findings of one reconciliation. Later findings only add to a count. */
  findings: 64,
  /** The job summaries of one reconciliation or one export. */
  jobs: 256,
  /** The operations that a supervisor sink follows at once, past which it counts an overflow. */
  operations: 64,
});

/**
 * Who wrote a record. An author is a boundary owner, not a process: admission, isolation and the
 * supervisor share the supervisor process and its clock.
 */
export const AUTHORS = [
  'supervisor',
  'admission',
  'isolation',
  'residency',
  'transport',
  'worker',
  'client',
  'harness',
] as const;
export type Author = (typeof AUTHORS)[number];

/**
 * One monotonic clock for each process. Times on two clocks are never subtracted. Each worker
 * process has its own clock: worker times are monotonic and comparable only inside one worker.
 */
export const CLOCKS = ['supervisor', 'worker', 'client', 'harness'] as const;
export type Clock = (typeof CLOCKS)[number];

/** The clock of each author. The recorder reads it, so an author cannot supply its own time. */
export const AUTHOR_CLOCK: Readonly<Record<Author, Clock>> = Object.freeze({
  supervisor: 'supervisor',
  admission: 'supervisor',
  isolation: 'supervisor',
  residency: 'supervisor',
  transport: 'supervisor',
  worker: 'worker',
  client: 'client',
  harness: 'harness',
});

/**
 * The authors whose readings come from outside the worker (design.md, section 6: "A hard exit
 * reports worker loss unless the limit event proves its cause"). A worker record is a claim. It
 * can never prove a limit event, an exit cause or its own CPU use.
 */
export const EXTERNAL_AUTHORS: readonly Author[] = ['supervisor', 'isolation'];

/** The kinds of identity that the namespace maps to run-local ordinals. */
export const IDENTITY_KINDS = [
  'tenant',
  'workbook',
  'session',
  'revision',
  'request',
  'attempt',
  'job',
  'worker',
  'handoff',
  'operation',
  'action',
] as const;
export type IdentityKind = (typeof IDENTITY_KINDS)[number];

/** The kinds of event. Each kind fixes its codes, its value unit and its required fields. */
export const EVENT_KINDS = [
  'queue-enter',
  'queue-exit',
  'admit',
  'refuse',
  'start',
  'phase',
  'send',
  'receive',
  'cancel-request',
  'cancel-ack',
  'kill',
  'limit-event',
  'cpu',
  'exit',
  'cleanup',
  'end',
  'supersede',
  'retry',
  'coalesce',
  'operation-begin',
  'operation-end',
  'operation-skipped',
  'worker-ready',
  'retire',
  'reclaim',
  'memory-peak',
  'residency-step',
  'preempt',
  'elapsed',
  'memory-sampled',
  'contributors',
  'shutdown',
  'pids-observed',
  'worker-cpu',
  'worker-op',
  'workbook-open',
  'open-work',
  'synced-revision',
  'replay-summary',
  'write-attempt',
  'write-stopped',
  'journal-effect',
  'writer-open',
  'writer-checkpoint',
  'save-meta',
  'copy-delivery',
  'copy-release',
  'replay-commands',
  'journal-append',
  'edit-receipt',
  'edit-history',
  'save-copy',
  'writer-replay',
] as const;
export type EventKind = (typeof EVENT_KINDS)[number];

/**
 * What a worker reported about one of its operations, on its own clock (`worker-meter.ts`):
 * start, work done, the end it saw, or `dropped` records that it could not keep. A claim only.
 */
export const WORKER_OP_CODES = [
  'start',
  'work',
  'complete',
  'refused',
  'cancel',
  'fail',
  'dropped',
] as const;
export type WorkerOpCode = (typeof WORKER_OP_CODES)[number];

/** How a coalesced job names its contributors (diagnostics.md, "Correlation without authority"). */
export const COALESCE_CODES = ['exact', 'contiguous', 'incomplete'] as const;
export type CoalesceCode = (typeof COALESCE_CODES)[number];

const unique = <T extends string>(...lists: (readonly T[])[]): readonly T[] =>
  Object.freeze([...new Set(lists.flat())]);

/** The phase codes: the executor phases, then the admission job phases. */
export const PHASE_CODES = unique<string>(WORKER_PHASES, JOB_PHASES);
/** The refusal codes of every boundary. The author of a record names its boundary. */
export const REFUSAL_CODES = unique<string>(
  ADMISSION_REFUSALS,
  ISOLATION_REFUSALS,
  SUPERVISOR_REFUSALS,
  RESIDENCY_REASONS
);

/** The codes that each kind accepts. An empty list means the code must be null. */
export const KIND_CODES: Readonly<Record<EventKind, readonly string[]>> = Object.freeze({
  'queue-enter': [],
  'queue-exit': [],
  admit: [],
  refuse: REFUSAL_CODES,
  start: [],
  phase: PHASE_CODES,
  send: [],
  receive: [],
  'cancel-request': CANCEL_REASONS,
  'cancel-ack': [],
  kill: KILL_REASONS,
  'limit-event': LIMIT_EVENTS,
  cpu: [],
  exit: EXIT_ATTRIBUTIONS,
  cleanup: CLEANUP_CODES,
  end: END_CAUSES,
  supersede: [],
  retry: [],
  coalesce: COALESCE_CODES,
  'operation-begin': COMMAND_KINDS,
  'operation-end': OPERATION_ENDS,
  'operation-skipped': COMMAND_KINDS,
  'worker-ready': [],
  retire: RETIRE_CAUSES,
  reclaim: [],
  'memory-peak': [],
  'residency-step': RESIDENCY_STEPS,
  preempt: [],
  elapsed: [],
  'memory-sampled': [],
  contributors: [],
  shutdown: [],
  'pids-observed': [],
  'worker-cpu': [],
  'worker-op': WORKER_OP_CODES,
  'workbook-open': OPEN_MODES,
  'open-work': OPEN_WORK_KEYS,
  'synced-revision': [],
  'replay-summary': [],
  'write-attempt': [],
  'write-stopped': [
    ...SUPERVISOR_REFUSALS,
    'uncertain',
    'write-failed',
    'write-capacity',
    'cpu-budget',
    'elapsed-budget',
    'cpu-limit',
    'memory-limit',
  ],
  'journal-effect': HISTORY_CODES.flatMap((h) => ['accepted-' + h, 'no-op-' + h]),
  'writer-open': OPEN_MODES,
  'writer-checkpoint': ['durable', 'failed'],
  'save-meta': ['none', 'current', 'kept'],
  'copy-delivery': [
    'delivered',
    'invalid',
    'aborted',
    'timeout',
    'revoked',
    'lease-lost',
    'released',
    'read',
    'length',
    'digest',
    'consumed',
    'concurrent',
    'returned',
  ],
  'copy-release': ['released', 'failed'],
  'replay-commands': REPLAY_MODES,
  'journal-append': [],
  'edit-receipt': RECEIPT_CODES,
  'edit-history': HISTORY_CODES,
  'save-copy': SAVE_COPY_CODES,
  'writer-replay': REPLAY_MODES,
});

/**
 * The unit of the value of each kind. `none` means the value must be null. `ms` accepts a finite
 * nonnegative number on the clock of the author; the other units accept safe whole numbers.
 */
export const VALUE_UNITS = ['none', 'micros', 'bytes', 'count', 'ms'] as const;
export type ValueUnit = (typeof VALUE_UNITS)[number];

export const KIND_VALUE: Readonly<Record<EventKind, ValueUnit>> = Object.freeze({
  'queue-enter': 'none',
  'queue-exit': 'none',
  admit: 'none',
  refuse: 'none',
  start: 'none',
  phase: 'none',
  send: 'bytes',
  receive: 'bytes',
  'cancel-request': 'none',
  'cancel-ack': 'none',
  kill: 'none',
  'limit-event': 'none',
  /** The CPU of one attempt so far, from the group reading. It never decreases. */
  cpu: 'micros',
  exit: 'none',
  cleanup: 'none',
  /** The CPU of the whole job, across its attempts, as admission charged it. */
  end: 'micros',
  supersede: 'none',
  retry: 'none',
  /** The number of contributing requests. */
  coalesce: 'count',
  /** The wait from the admission start to the executor begin, on the supervisor clock. */
  'operation-begin': 'ms',
  /** The reply bytes of the operation. */
  'operation-end': 'bytes',
  'operation-skipped': 'none',
  'worker-ready': 'none',
  retire: 'none',
  /** The workers whose reclamation a clean reap confirmed. */
  reclaim: 'count',
  /**
   * The process-group high-water mark of a worker, read outside the worker when it retired. The
   * containment evidence (diagnostics.md: "Use the external process-group peak for containment").
   */
  'memory-peak': 'bytes',
  /** The storage bytes that residency charged after the step. */
  'residency-step': 'bytes',
  /** The supervisor stopped a running calculation so that an edit can run. No replacement job. */
  preempt: 'none',
  /** The executor elapsed time of one operation. Null when the operation record was missing. */
  elapsed: 'ms',
  /**
   * The highest group memory that the executor sampled during one operation. A short peak can
   * fall between two samples, so it never replaces `memory-peak`.
   */
  'memory-sampled': 'bytes',
  /** The number of requests that a job served. A count only: it proves no membership. */
  contributors: 'count',
  /** The job ended because the supervisor or its session closed. */
  shutdown: 'none',
  /** An outside count of `pids.max` events of a worker. An observation, never a cause. */
  'pids-observed': 'count',
  /** The group CPU of the whole worker life, read outside the worker when it retired. */
  'worker-cpu': 'micros',
  /** Work units for `work`, the dropped records for `dropped`, else 0. A 0 is measured. */
  'worker-op': 'count',
  /** A worker completed and decoded an open of this mode. Its counts follow as `open-work`. */
  'workbook-open': 'none',
  /**
   * One work count of the open just before it, named by the code: a count of items, or bytes for
   * a key that ends in `Bytes`. A whole number, read outside the package data.
   */
  'open-work': 'count',
  /**
   * One durable journal frame of a write (`writer-trace.ts`), before its answer: the frame
   * sequence, or null when the author cannot read it. A sequence is a count, never an identity.
   */
  'synced-revision': 'count',
  'replay-summary': 'count',
  'write-attempt': 'none',
  'write-stopped': 'none',
  'journal-effect': 'count',
  'writer-open': 'count',
  'writer-checkpoint': 'count',
  'save-meta': 'bytes',
  'copy-delivery': 'bytes',
  'copy-release': 'none',
  'replay-commands': 'count',
  'journal-append': 'count',
  /**
   * The answer of one write: the receipt revision of a committed or duplicate answer, or the
   * committed revision of a refusal. A revision is a count. A receipt key never crosses.
   */
  'edit-receipt': 'count',
  /** The history effect of one committed answer, named by the code. */
  'edit-history': 'none',
  /** The end of one save: the revision of its header, or null when no header came back. */
  'save-copy': 'count',
  /** A writer open that replayed its journal: the revision that the replay reached. */
  'writer-replay': 'count',
});

/**
 * The kinds whose value may be null: a supervisor job end carries no job CPU, an operation
 * without its record has no elapsed time, a journal frame of the harness has no sequence, and a
 * save that got no header has no revision. A null value is unavailable, never zero.
 */
export const VALUE_OPTIONAL: readonly EventKind[] = [
  'end',
  'elapsed',
  'journal-append',
  'writer-checkpoint',
  'save-copy',
];

/** The subject fields of an event. Each holds a run-local ordinal or null. */
export const SUBJECT_FIELDS = [
  'session',
  'receipt',
  'job',
  'attempt',
  'worker',
  'handoff',
  'related',
  'operation',
  'action',
] as const;
export type SubjectField = (typeof SUBJECT_FIELDS)[number];

/** The identity kind of each subject field. `related` names another job. */
export const SUBJECT_KIND: Readonly<Record<SubjectField, IdentityKind>> = Object.freeze({
  session: 'session',
  receipt: 'request',
  job: 'job',
  attempt: 'attempt',
  worker: 'worker',
  handoff: 'handoff',
  related: 'job',
  operation: 'operation',
  action: 'action',
});

/** The subject fields that each kind requires. Other subject fields are optional. */
export const KIND_REQUIRES: Readonly<Record<EventKind, readonly SubjectField[]>> = Object.freeze({
  'queue-enter': ['job', 'attempt'],
  'queue-exit': ['job', 'attempt'],
  admit: ['job', 'attempt'],
  refuse: [],
  start: ['job', 'attempt', 'worker'],
  phase: ['job', 'attempt'],
  send: ['handoff'],
  receive: ['handoff'],
  'cancel-request': ['job', 'attempt'],
  'cancel-ack': ['job', 'attempt'],
  kill: ['worker'],
  'limit-event': ['worker'],
  cpu: ['job', 'attempt'],
  exit: ['worker'],
  cleanup: ['worker'],
  end: ['job'],
  supersede: ['job', 'related'],
  retry: ['job', 'attempt'],
  coalesce: ['job'],
  'operation-begin': ['operation', 'worker'],
  'operation-end': ['operation', 'worker'],
  'operation-skipped': ['worker'],
  'worker-ready': ['worker'],
  retire: ['worker'],
  reclaim: [],
  'memory-peak': ['worker'],
  'residency-step': ['action'],
  preempt: ['job'],
  elapsed: ['operation', 'worker'],
  'memory-sampled': ['worker'],
  contributors: ['job'],
  shutdown: ['job'],
  'pids-observed': ['worker'],
  'worker-cpu': ['worker'],
  'worker-op': ['operation'],
  'workbook-open': ['worker'],
  'open-work': ['worker'],
  'synced-revision': [],
  'replay-summary': [],
  'write-attempt': ['action'],
  'write-stopped': ['action'],
  'journal-effect': ['action', 'session', 'receipt'],
  'writer-open': ['worker', 'session'],
  'writer-checkpoint': [],
  'save-meta': ['action', 'session'],
  'copy-delivery': ['action', 'session'],
  'copy-release': ['action', 'session'],
  'replay-commands': ['worker', 'session'],
  'journal-append': [],
  'edit-receipt': [],
  'edit-history': [],
  'save-copy': [],
  'writer-replay': [],
});

/**
 * What a reconciliation found. Each finding makes the evidence incomplete or wrong; none is a
 * pass. The codes name a check, never a value.
 */
export const FINDING_CODES = [
  'events-lost',
  'records-refused',
  'sequence-gap',
  'clock-regression',
  'unpaired-send',
  'unpaired-receive',
  'duplicate-handoff',
  'unknown-cause',
  'queue-unpaired',
  'queue-cross-clock',
  'supersede-unlinked',
  'retry-unlinked',
  'retry-reused-attempt',
  'cpu-regression',
  'cpu-unmeasured',
  'budget-mismatch',
  'unproven-limit',
  'self-reported-cause',
  'attribution-overflow',
  'job-unterminated',
  'job-ended-twice',
  'operation-unpaired',
  'preempt-unstarted',
  'memory-sample-above-peak',
  'memory-over-limit',
  'worker-op-unknown',
  'worker-op-order',
  'worker-end-missing',
  'worker-end-mismatch',
  'worker-records-dropped',
  'worker-interrupted',
  'worker-image-refused',
  'worker-evidence-unavailable',
  'worker-op-mismatch',
  'operation-worker-mismatch',
  'worker-unready',
  'owner-count-mismatch',
  'owner-count-unavailable',
  'owner-record-mismatch',
  'owner-record-missing',
  'retire-unmatched',
  'open-work-incomplete',
  'open-work-mismatch',
  'receipt-revision-gap',
  'attempt-mismatch',
  'delivery-mismatch',
  'checkpoint-mismatch',
  'writer-open-mismatch',
  'receipt-unjournaled',
  'mutation-duplicated',
  'append-unanswered',
  'duplicate-unlinked',
  'history-mismatch',
  'save-revision-mismatch',
  'replay-mismatch',
  'loss-unrecovered',
  'writer-source-mismatch',
  'count-overflow',
  'namespace-full',
  'findings-truncated',
] as const;
export type FindingCode = (typeof FINDING_CODES)[number];

/** Whether a value comes from a measurement. `unavailable` is never read as zero. */
export const AVAILABILITY = ['measured', 'unavailable'] as const;
/** Where a job's last attempt comes from: a verified owner record, or the trace alone. */
export const ATTEMPT_SOURCES = ['owner', 'trace'] as const;
export type AttemptSource = (typeof ATTEMPT_SOURCES)[number];
export type Availability = (typeof AVAILABILITY)[number];
