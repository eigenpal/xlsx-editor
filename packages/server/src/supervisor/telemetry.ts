/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Supervisor telemetry (server diagnostics, "Account for each boundary", supervisor row, and
 * "Correlation without authority"). Events and counters carry run-local ordinals, fixed codes,
 * counts and monotonic milliseconds only: no tenant, workbook, session or request identity and no
 * payload byte. A sink that throws is counted and ignored, so diagnostics cannot delay
 * cancellation, cleanup or reclamation. Counters never drive enforcement.
 */
import type { OpenCounts } from '../workbook/protocol';
import type { EndCause } from '../admission/codes';
import type { RefusalReason } from '../admission/codes';
import type { ResidencyReason } from '../residency/types';
import type { CleanupCode, ExitAttribution } from '../isolation/codes';
import type { SaveResult } from './save-types';
import type { ProcessorRefusalCode, WriteOutcome } from '../workbook-wire/write-codes';
import type { CommandKind as WriteCommandKind } from '../workbook-command';
import type { HistoryEffect } from '../workbook-writer/types';
import {
  type CommandKind,
  type OperationEnd,
  OPERATION_ENDS,
  type RetireCause,
  RETIRE_CAUSES,
  type SupervisorRefusal,
  SUPERVISOR_REFUSALS,
  saturatingAdd,
  zeroCounts,
} from './codes';

export type WriteStop = Extract<import('./writer-types').WriteResult, { ok: false }>['reason'];
export interface WriterScope {
  /** A supervisor ordinal assigned once per created workbook. */
  readonly writer: number | null;
  /** A fresh ordinal for each transport call, including an exact retry. */
  readonly action: number;
}
export type SupervisorEvent =
  | (WriterScope & {
      readonly kind: 'writer-attempt';
      readonly atMs: number;
      readonly worker: number | null;
    })
  | (WriterScope & {
      readonly kind: 'writer-stopped';
      readonly atMs: number;
      readonly reason: WriteStop;
      readonly job: number | null;
    })
  | (WriterScope & {
      readonly kind: 'delivery-ended';
      readonly atMs: number;
      readonly outcome: import('./save-delivery').DeliveryEnd;
      readonly released: boolean;
      readonly bytes: number;
    })
  | {
      readonly kind: 'checkpoint-ended';
      readonly atMs: number;
      readonly writer: number | null;
      readonly worker: number | null;
      readonly outcome: 'durable' | 'failed';
      readonly revision: number | null;
    }
  | {
      readonly kind: 'workbook-opened';
      readonly writer?: number;
      readonly revision?: number;
      readonly atMs: number;
      readonly worker: number;
      readonly mode: 'new' | 'restore' | 'recover';
      /** Fixed counts for one open. Temporary bytes account the framed input, inflated
       * entries and largest XML decode buffer. The outside memory peak is separate. */
      readonly work: Readonly<OpenCounts & { readonly temporaryBytes: number }>;
    }
  | {
      readonly kind: 'refused';
      readonly atMs: number;
      readonly reason: SupervisorRefusal;
      readonly admission: RefusalReason | 'none';
      readonly residency: ResidencyReason | 'none';
    }
  | {
      readonly kind: 'operation-began';
      readonly atMs: number;
      readonly worker: number;
      readonly op: number;
      /** The admission job ordinal, or 0 for a maintenance operation. */
      readonly job: number;
      readonly command: CommandKind;
      readonly attempt: number;
      /** Time from the admission start to the executor begin, on the supervisor clock. */
      readonly waitMs: number;
    }
  | {
      readonly kind: 'operation-ended';
      readonly atMs: number;
      readonly worker: number;
      readonly op: number;
      readonly job: number;
      readonly command: CommandKind;
      readonly end: OperationEnd;
      readonly cpuMicros: number | null;
      // An absent executor record never stands for an operation that took zero milliseconds.
      readonly elapsedMs: number | null;
      readonly replyBytes: number;
      readonly peakMemoryBytes: number | null;
      /** Completed samples during this operation, or null if a reading was lost. */
      readonly memorySampleCount?: number | null;
      /** Worker group readings before and after the operation, if available. */
      readonly memoryPeakAtBeginBytes?: number | null;
      readonly memoryPeakAtEndBytes?: number | null;
      /** Page fault deltas, or null if either reading was unavailable. */
      readonly pageFaults?: number | null;
      readonly majorPageFaults?: number | null;
    }
  | {
      readonly kind: 'job-ended';
      readonly atMs: number;
      readonly job: number;
      readonly cause: EndCause;
      readonly contributors: number;
      readonly shutdown: boolean;
    }
  | { readonly kind: 'preempted'; readonly atMs: number; readonly job: number }
  | { readonly kind: 'worker-ready'; readonly atMs: number; readonly worker: number }
  | {
      readonly kind: 'worker-retired';
      readonly atMs: number;
      readonly worker: number;
      readonly cause: RetireCause;
      /** `none`: the record carries no attribution. `refused`: the worker never released. */
      readonly attribution: ExitAttribution | 'refused' | 'none';
      readonly cleanup: CleanupCode;
      /** The limit that admission charged: `none` unless an outside event proved it. */
      readonly limit: 'none' | 'memory' | 'cpu' | 'elapsed';
      /** An outside observation of `pids.max` events. Never a cause by itself. */
      readonly pidsEvents: number | null;
      /** Outside readings. `null` when unavailable, never zero for missing. */
      readonly peakMemoryBytes: number | null;
      readonly cpuMicros: number | null;
    }
  | { readonly kind: 'reclaim-confirmed'; readonly atMs: number; readonly workers: number }
  /**
   * One durable journal frame of a write, after the sync and before the worker confirm. The
   * revision and the sequence are the journal's own, never the worker's claim.
   */
  | {
      readonly kind: 'journal-appended';
      readonly writer: number | null;
      readonly action: number;
      readonly job: number | null;
      readonly origin: number | null;
      readonly command: WriteCommandKind;
      readonly outcome: WriteOutcome;
      readonly history: HistoryEffect;
      readonly atMs: number;
      readonly worker: number;
      readonly revision: number;
      readonly sequence: number;
      readonly bytes: number;
    }
  /**
   * The answer that one write delivered: once for each `ok` write result. A committed answer
   * gives its durable revision. A duplicate gives the receipt revision that the journal found, a
   * refusal the committed revision. `command`, `outcome` and `history` are fixed codes that the
   * write codec decoded: worker claims, bounded to their lists. No request id, digest or record.
   */
  | {
      readonly kind: 'writer-answered';
      readonly writer: number | null;
      readonly action: number;
      readonly origin: number | null;
      readonly job: number | null;
      readonly atMs: number;
      readonly worker: number;
      readonly command: WriteCommandKind | 'none';
      readonly answer: 'committed' | 'duplicate' | 'refused';
      readonly outcome: WriteOutcome | 'none';
      readonly revision: number;
      readonly history: HistoryEffect | 'none';
      readonly code: ProcessorRefusalCode | 'none';
    }
  /** The end of one `save` call: `saved` with its fenced header, or the fixed refusal. */
  | {
      readonly kind: 'save-ended';
      readonly writer: number | null;
      readonly action: number;
      readonly atMs: number;
      readonly outcome: 'saved' | SaveEndReason;
      readonly revision: number | null;
      readonly bytes: number | null;
      readonly caches: 'none' | 'current' | 'kept' | null;
    }
  /** A writer open that replayed its journal: the revision that it reached and its frames. */
  | {
      readonly kind: 'writer-replayed';
      readonly writer: number | null;
      readonly atMs: number;
      readonly worker: number;
      readonly mode: 'restore' | 'recover';
      readonly revision: number;
      readonly commands: number;
    };

/** Why a save ended without a copy (`save-types.ts`, `SaveResult`). */
export type SaveEndReason = Extract<SaveResult, { readonly ok: false }>['reason'];

export const EVENT_COUNTERS = [
  'submitted',
  'accepted',
  'coalesced',
  'duplicates',
  'starts',
  'startsWaited',
  'preemptions',
  'beginRefused',
  'exchangeRefused',
  'cancelsSent',
  'terminates',
  'jobsEnded',
  'maintenanceOps',
  'checkpointsDurable',
  'checkpointsFailed',
  'restores',
  'restoresFailed',
  'launches',
  'launchRefused',
  'proofRejected',
  'proofReused',
  'memorySamples',
  'memoryUnsampled',
  'heapMissing',
  'pressureRecycles',
  'reaps',
  'reclaimConfirmed',
  'replyBytes',
  'repliesHeld',
  'repliesDelivered',
  'repliesWithheld',
  'replyBytesWithheld',
  'observerFailures',
  'sinkFailures',
  'inputBytes',
  'opens',
  'opensFailed',
  'views',
  'viewCells',
  'repliesInvalid',
  'writesAccepted',
  'writesNoOp',
  'writesDuplicate',
  'writesRefused',
  'writeAttempts',
  'writesStopped',
  'deliveriesEnded',
  'deliveredCopies',
  'journalAppends',
  'saves',
  'savesSaved',
  'replays',
  'replayedCommands',
] as const;
export type EventCounter = (typeof EVENT_COUNTERS)[number];

export interface SupervisorCounterSnapshot {
  readonly events: Readonly<Record<EventCounter, number>>;
  readonly refusals: Readonly<Record<SupervisorRefusal, number>>;
  readonly operationEnds: Readonly<Record<OperationEnd, number>>;
  readonly retires: Readonly<Record<RetireCause, number>>;
  readonly residents: number;
  readonly peakResidents: number;
  readonly activeOperations: number;
  readonly jobs: number;
  readonly unconfirmedReclaims: number;
}

export class SupervisorTelemetry {
  #notifying = false;

  get notifying(): boolean {
    return this.#notifying;
  }

  readonly #sink: ((event: SupervisorEvent) => void) | undefined;
  readonly #events = zeroCounts(EVENT_COUNTERS);
  readonly #refusals = zeroCounts(SUPERVISOR_REFUSALS);
  readonly #ends = zeroCounts(OPERATION_ENDS);
  readonly #retires = zeroCounts(RETIRE_CAUSES);
  #peakResidents = 0;

  constructor(sink: ((event: SupervisorEvent) => void) | undefined) {
    this.#sink = sink;
  }

  add(key: EventCounter, amount = 1): void {
    this.#events[key] = saturatingAdd(this.#events[key], amount);
  }

  emit(event: SupervisorEvent, fromObserver = false): void {
    if (event.kind === 'refused') this.#refusals[event.reason]++;
    else if (event.kind === 'operation-ended') this.#ends[event.end]++;
    else if (event.kind === 'worker-retired') this.#retires[event.cause]++;
    // Each writer counter moves with exactly one event, before the sink runs.
    else if (event.kind === 'writer-attempt') this.add('writeAttempts');
    else if (event.kind === 'writer-stopped') this.add('writesStopped');
    else if (event.kind === 'delivery-ended') {
      this.add('deliveriesEnded');
      if (event.outcome === 'delivered') this.add('deliveredCopies');
    } else if (event.kind === 'journal-appended') this.add('journalAppends');
    else if (event.kind === 'writer-answered')
      this.add(
        event.answer === 'duplicate'
          ? 'writesDuplicate'
          : event.answer === 'refused'
            ? 'writesRefused'
            : event.outcome === 'accepted'
              ? 'writesAccepted'
              : 'writesNoOp'
      );
    else if (event.kind === 'save-ended') {
      this.add('saves');
      if (event.outcome === 'saved') this.add('savesSaved');
    } else if (event.kind === 'writer-replayed') {
      this.add('replays');
      this.add('replayedCommands', event.commands);
    }
    if (this.#sink === undefined) return;
    // A sink may call the writer while handling an event. Count those calls,
    // but do not feed a sink its own observations, even after an await.
    if (this.#notifying || fromObserver) {
      this.add('observerFailures');
      return;
    }
    this.#notifying = true;
    try {
      this.#sink(event);
    } catch {
      this.add('observerFailures');
    } finally {
      this.#notifying = false;
    }
  }

  residents(count: number): void {
    if (count > this.#peakResidents) this.#peakResidents = count;
  }

  snapshot(gauges: {
    residents: number;
    activeOperations: number;
    jobs: number;
    unconfirmedReclaims: number;
  }): SupervisorCounterSnapshot {
    return Object.freeze({
      events: Object.freeze({ ...this.#events }),
      refusals: Object.freeze({ ...this.#refusals }),
      operationEnds: Object.freeze({ ...this.#ends }),
      retires: Object.freeze({ ...this.#retires }),
      residents: gauges.residents,
      peakResidents: this.#peakResidents,
      activeOperations: gauges.activeOperations,
      jobs: gauges.jobs,
      unconfirmedReclaims: gauges.unconfirmedReclaims,
    });
  }
}
