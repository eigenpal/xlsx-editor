/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The supervisor side of the test-only worker meter (server-workbook-calculation,
 * diagnostics.md, "Correlation without authority"; task 8.1). A worker run creates a receiver only
 * in a build with the define `__XLSX_TEST_METER__` set to true and only when the executor got an
 * `onWorkerMeter` callback. Otherwise a meter line stays a protocol violation.
 *
 * The receiver validates every line strictly and attaches the operation and attempt of its own
 * current operation, never values from the line. An invalid line drops the rest of the meter
 * records of that operation and counts them. It never stops the worker or fails the operation:
 * the meter is evidence only, and enforcement never reads it.
 */
import {
  MAX_METER_PER_OPERATION,
  MAX_METER_PER_WORKER,
  METER_DROPPED,
  METER_START,
  METER_WORK,
} from './gate-meter';

export type WorkerMeterKind = 1 | 2 | 3 | 4 | 5 | 6 | 7;

/** One worker meter record. `tMicros` is comparable only inside one worker. */
export interface WorkerMeterRecord {
  readonly worker: number;
  /** The executor job ordinal of the operation that the supervisor began. */
  readonly op: number;
  readonly attempt: number;
  readonly kind: WorkerMeterKind;
  readonly tMicros: number;
  readonly value: number;
}

export type WorkerMeterCallback = (record: WorkerMeterRecord) => void;

/** Totals over every worker of one executor. */
export interface WorkerMeterCounts {
  readonly accepted: number;
  readonly dropped: number;
  readonly callbackErrors: number;
}

/** The executor-wide sink: the callback and the shared totals. */
export class WorkerMeterSink {
  readonly #callback: WorkerMeterCallback;
  accepted = 0;
  dropped = 0;
  callbackErrors = 0;

  constructor(callback: WorkerMeterCallback) {
    this.#callback = callback;
  }

  /** Deliver one record synchronously. A throw is counted and ignored. */
  deliver(record: WorkerMeterRecord): void {
    this.accepted = Math.min(Number.MAX_SAFE_INTEGER, this.accepted + 1);
    try {
      this.#callback(record);
    } catch {
      this.callbackErrors = Math.min(Number.MAX_SAFE_INTEGER, this.callbackErrors + 1);
    }
  }

  drop(): void {
    this.dropped = Math.min(Number.MAX_SAFE_INTEGER, this.dropped + 1);
  }

  counts(): WorkerMeterCounts {
    return Object.freeze({
      accepted: this.accepted,
      dropped: this.dropped,
      callbackErrors: this.callbackErrors,
    });
  }
}

const LINE = /^W([1-7]):(0|[1-9]\d{0,15}):(0|[1-9]\d{0,15})$/;

/** The receiver of one worker. */
export class MeterReceiver {
  readonly #worker: number;
  readonly #sink: WorkerMeterSink;
  #op: { readonly job: number; readonly attempt: number } | null = null;
  #lastT = 0;
  #workerRecords = 0;
  #opRecords = 0;
  #started = false;
  #closed = false;
  #poisoned = false;

  constructor(worker: number, sink: WorkerMeterSink) {
    this.#worker = worker;
    this.#sink = sink;
  }

  /** The supervisor sends `B` for this operation next. */
  begin(job: number, attempt: number): void {
    this.#op = Object.freeze({ job, attempt });
    this.#opRecords = 0;
    this.#started = false;
    this.#closed = false;
    this.#poisoned = false;
  }

  /** The operation ended (its `E` arrived) or the worker stopped. */
  end(): void {
    this.#op = null;
  }

  /** One meter line. Always accepted by the channel: an invalid line only drops evidence. */
  line(text: string): void {
    const op = this.#op;
    if (op === null || this.#poisoned) return this.#sink.drop();
    const m = LINE.exec(text);
    const kind = m === null ? 0 : Number(m[1]);
    const t = m === null ? -1 : Number(m[2]);
    const value = m === null ? -1 : Number(m[3]);
    const valid =
      m !== null &&
      Number.isSafeInteger(t) &&
      Number.isSafeInteger(value) &&
      t >= this.#lastT &&
      !this.#closed &&
      this.#opRecords < MAX_METER_PER_OPERATION &&
      this.#workerRecords < MAX_METER_PER_WORKER &&
      // Kind 1 opens an operation once. Kind 7 alone may come without it: nothing else arrived.
      (kind === METER_START ? !this.#started : this.#started || kind === METER_DROPPED) &&
      (kind === METER_WORK || kind === METER_DROPPED ? true : value === 0) &&
      (kind !== METER_DROPPED || value >= 1);
    if (!valid) {
      this.#poisoned = true;
      return this.#sink.drop();
    }
    this.#lastT = t;
    this.#workerRecords++;
    this.#opRecords++;
    if (kind === METER_START) this.#started = true;
    if (kind === METER_DROPPED) this.#closed = true;
    this.#sink.deliver(
      Object.freeze({
        worker: this.#worker,
        op: op.job,
        attempt: op.attempt,
        kind: kind as WorkerMeterKind,
        tMicros: t,
        value,
      })
    );
  }
}
