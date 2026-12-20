/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The worker side of the test-only worker meter (server-workbook-calculation, diagnostics.md,
 * "Correlation without authority"; task 8.1). Only a gate bundle built with the define
 * `__XLSX_TEST_METER__` set to true reaches this module. A normal build removes it.
 *
 * A trusted test payload reports `(kind, value)`. The gate stamps a worker-local monotonic time
 * in microseconds and sends one control record `W<kind>:<t>:<value>` while an operation runs. The
 * supervisor attaches the operation and attempt. Every count is capped here, and a record past a
 * cap is dropped and counted. Before the end of the operation the gate reports the dropped count
 * as kind 7, in a slot that is always reserved. A record never reaches the payload transport and
 * never carries payload bytes. This module imports nothing, because the worker bundle includes it.
 */

/** 1 start, 2 work, 3 complete, 4 refused, 5 cancel, 6 fail. */
export const METER_START = 1;
export const METER_WORK = 2;
export const METER_FAIL = 6;
/** Records dropped in this operation: the evidence is unavailable, never zero. */
export const METER_DROPPED = 7;

/** Records of one operation, the reserved kind 7 slot included. */
export const MAX_METER_PER_OPERATION = 64;
/** Records of one worker life. */
export const MAX_METER_PER_WORKER = 4096;
/** Control payload bytes of all meter records of one worker. Separate from the control budget. */
export const MAX_METER_BYTES = 64 * 1024;
/** Longest meter line: `W7:` and two numbers of up to 16 digits with a separator. */
export const MAX_METER_LINE = 36;

const MAX_VALUE = Number.MAX_SAFE_INTEGER;

export interface GateMeterIo {
  /** Monotonic milliseconds of the worker process, such as `performance.now()`. */
  now(): number;
  /** Send one control line after release. */
  send(line: string): void;
}

export interface GateMeter {
  /** An operation starts: records may flow until `end`. */
  begin(): void;
  /** The payload hook. Returns false when the record was dropped. Never throws. */
  record(kind: unknown, value: unknown): boolean;
  /** The operation ends: report the dropped count, if any, in the reserved slot. */
  end(): void;
}

export function createGateMeter(io: GateMeterIo): GateMeter {
  const origin = io.now();
  let lastT = 0;
  let workerRecords = 0;
  let workerBytes = 0;
  let active = false;
  let opRecords = 0;
  let dropped = 0;

  const stamp = (): number => {
    const t = Math.floor((io.now() - origin) * 1000);
    const safe = Number.isFinite(t) ? Math.min(MAX_VALUE, Math.max(0, t)) : lastT;
    lastT = Math.max(lastT, safe);
    return lastT;
  };
  const emit = (line: string): void => {
    workerRecords++;
    workerBytes += line.length;
    opRecords++;
    io.send(line);
  };

  return {
    begin() {
      active = true;
      opRecords = 0;
      dropped = 0;
    },
    record(kind, value) {
      if (!active) return false;
      const valid =
        typeof kind === 'number' &&
        Number.isInteger(kind) &&
        kind >= METER_START &&
        kind <= METER_FAIL &&
        typeof value === 'number' &&
        Number.isSafeInteger(value) &&
        value >= 0 &&
        (kind === METER_WORK || value === 0);
      if (!valid) {
        dropped = Math.min(MAX_VALUE, dropped + 1);
        return false;
      }
      const line = `W${kind}:${stamp()}:${value}`;
      // Keep one record and one longest line free for the kind 7 report of this operation.
      if (
        opRecords >= MAX_METER_PER_OPERATION - 1 ||
        workerRecords >= MAX_METER_PER_WORKER - 1 ||
        workerBytes + line.length + MAX_METER_LINE > MAX_METER_BYTES
      ) {
        dropped = Math.min(MAX_VALUE, dropped + 1);
        return false;
      }
      emit(line);
      return true;
    },
    end() {
      if (!active) return;
      active = false;
      if (dropped > 0) {
        const line = `W${METER_DROPPED}:${stamp()}:${dropped}`;
        // An operation that sent a record always has room: its records kept the slot free. An
        // operation after the worker caps sent nothing, not even a start, so the supervisor
        // already sees its evidence as unavailable.
        if (workerRecords < MAX_METER_PER_WORKER && workerBytes + line.length <= MAX_METER_BYTES)
          emit(line);
      }
      dropped = 0;
    },
  };
}
