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

export type SupervisorEvent =
  | {
      readonly kind: 'workbook-opened';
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
  | { readonly kind: 'reclaim-confirmed'; readonly atMs: number; readonly workers: number };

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

  emit(event: SupervisorEvent): void {
    if (event.kind === 'refused') this.#refusals[event.reason]++;
    else if (event.kind === 'operation-ended') this.#ends[event.end]++;
    else if (event.kind === 'worker-retired') this.#retires[event.cause]++;
    if (this.#sink === undefined) return;
    try {
      this.#sink(event);
    } catch {
      this.add('observerFailures');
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
