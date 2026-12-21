/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Bounded operational counters for admission (server diagnostics, "Account for each boundary",
 * supervisor row). The set of keys is fixed, so memory stays constant whatever the load. A counter
 * holds a number only: no identifier, address or request value. Counters never drive enforcement.
 */
import {
  CANCEL_REASONS,
  type CancelReason,
  END_CAUSES,
  type EndCause,
  REFUSAL_REASONS,
  type RefusalReason,
  saturatingAdd,
} from './codes';

export const EVENT_COUNTERS = [
  'submitted',
  'admitted',
  'coalesced',
  'superseded',
  'dispatchedCalculation',
  'dispatchedEdit',
  'retries',
  'quarantinedRevisions',
  'quarantineEvicted',
  'progressForwarded',
  'progressSuppressed',
  'cancelRequested',
  'terminateRequested',
  'workerLosses',
  'intakePaused',
  'intakeResumed',
  'pinsTaken',
  'pinsShared',
  'pinsDropped',
  'pinRefused',
  'clockRegressions',
  'startsDeferred',
  'cpuUsefulMicros',
  'cpuDiscardedMicros',
  'queueWaitMs',
] as const;
export type EventCounter = (typeof EVENT_COUNTERS)[number];

export const GAUGES = [
  'queuedCalculations',
  'queuedEdits',
  'runningCalculations',
  'runningEdits',
  'reservedBytes',
  'pinnedLayers',
  'calculationRequests',
] as const;
export type Gauge = (typeof GAUGES)[number];

export interface AdmissionCounterSnapshot {
  readonly events: Readonly<Record<EventCounter, number>>;
  readonly refusals: Readonly<Record<RefusalReason, number>>;
  readonly cancels: Readonly<Record<CancelReason, number>>;
  readonly ends: Readonly<Record<EndCause, number>>;
  readonly gauges: Readonly<Record<Gauge, number>>;
  readonly peaks: Readonly<Record<Gauge, number>>;
}

function zeros<K extends string>(keys: readonly K[]): Record<K, number> {
  const out = Object.create(null) as Record<K, number>;
  for (const key of keys) out[key] = 0;
  return out;
}

export class AdmissionCounters {
  readonly #events = zeros(EVENT_COUNTERS);
  readonly #refusals = zeros(REFUSAL_REASONS);
  readonly #cancels = zeros(CANCEL_REASONS);
  readonly #ends = zeros(END_CAUSES);
  readonly #gauges = zeros(GAUGES);
  readonly #peaks = zeros(GAUGES);

  add(key: EventCounter, amount = 1): void {
    this.#events[key] = saturatingAdd(this.#events[key], amount);
  }

  refuse(reason: RefusalReason): void {
    this.#refusals[reason] = saturatingAdd(this.#refusals[reason], 1);
  }

  cancel(reason: CancelReason): void {
    this.#cancels[reason] = saturatingAdd(this.#cancels[reason], 1);
  }

  end(cause: EndCause): void {
    this.#ends[cause] = saturatingAdd(this.#ends[cause], 1);
  }

  /** Sets a gauge to its current value and keeps the high-water mark. */
  gauge(key: Gauge, value: number): void {
    this.#gauges[key] = value;
    if (value > this.#peaks[key]) this.#peaks[key] = value;
  }

  snapshot(): AdmissionCounterSnapshot {
    return Object.freeze({
      events: Object.freeze({ ...this.#events }),
      refusals: Object.freeze({ ...this.#refusals }),
      cancels: Object.freeze({ ...this.#cancels }),
      ends: Object.freeze({ ...this.#ends }),
      gauges: Object.freeze({ ...this.#gauges }),
      peaks: Object.freeze({ ...this.#peaks }),
    });
  }
}
