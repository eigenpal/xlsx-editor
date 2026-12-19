/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * A trusted synthetic payload for executor checks (server-workbook-calculation, task 1.3). It
 * reads no input and does a tiny, bounded amount of work. A mode selects one branch:
 *
 * - 0 `idle`: resolve with 0 at once.
 * - 1 `count`: count to 100,000 in chunks of 10,000, yielding between chunks and checking for
 *   cancellation. Resolves with 100,000.
 * - 2 `await-cancel`: wait until cancelled, at most 5 seconds. Resolves with 0.
 * - 3 `fail`: reject.
 * - 4 `spin`: block the event loop for at most 1 second of wall time, so the worker cannot
 *   acknowledge a cancellation. With a lowered CPU budget, the CPU watchdog stops it first. It
 *   uses at most one second of one CPU, inside the worker quota.
 * - 5 `echo`: start the payload link, write back every data byte it receives, and end the link
 *   when the supervisor ends its side. Resolves with the byte count. More than 1 MiB rejects.
 * - 6 `deny`: inside a live worker only, try the operations that the sandbox must deny and one
 *   that it must allow. Resolves with a bit mask: 1 network denied, 2 process creation denied,
 *   4 bundle write denied, 8 read outside the bundle denied, 16 thread worker denied, 32 scratch
 *   write allowed. The network attempt targets a documentation address (RFC 5737) and cannot leave
 *   a worker without a network. Unit tests never run this mode in process.
 * - 7 `resident`: take operations until the worker shuts down. The job ordinal modulo 10 selects
 *   the operation: 1 count as mode 1, 2 wait for cancellation as mode 2, 3 reject, 4 spin as
 *   mode 4, and any other value resolves with the job ordinal at once.
 *
 * Other modes reject. The payload never allocates in proportion to anything outside this file.
 */
import { spawn } from 'node:child_process';
import { readFileSync, unlinkSync, writeFileSync } from 'node:fs';
import { connect } from 'node:net';
import { Worker } from 'node:worker_threads';
import { PHASE_FINISHING, PHASE_WORKING } from './control';
import type { OperationRequest, PayloadControl } from './gate';

export const TEST_MODE_IDLE = 0;
export const TEST_MODE_COUNT = 1;
export const TEST_MODE_AWAIT_CANCEL = 2;
export const TEST_MODE_FAIL = 3;
export const TEST_MODE_SPIN = 4;
export const TEST_MODE_ECHO = 5;
export const ECHO_CAP_BYTES = 1024 * 1024;
export const TEST_MODE_DENY = 6;
export const DENY_ALL_EXPECTED = 63;
export const TEST_MODE_RESIDENT = 7;
/** Operation kinds of the resident mode: the job ordinal modulo 10. */
export const OP_COUNT = 1;
export const OP_AWAIT_CANCEL = 2;
export const OP_FAIL = 3;
export const OP_SPIN = 4;

const denied = (fn: () => void): boolean => {
  try {
    fn();
    return false;
  } catch {
    return true;
  }
};

function networkDenied(): Promise<boolean> {
  return new Promise((resolve) => {
    const socket = connect({ host: '192.0.2.1', port: 9 });
    const timer = setTimeout(() => {
      socket.destroy();
      resolve(false);
    }, 1_000);
    socket.once('connect', () => {
      clearTimeout(timer);
      socket.destroy();
      resolve(false);
    });
    socket.once('error', () => {
      clearTimeout(timer);
      resolve(true);
    });
  });
}

async function denyProbe(): Promise<number> {
  let mask = 0;
  if (await networkDenied()) mask |= 1;
  const child = await new Promise<boolean>((resolve) => {
    try {
      const c = spawn('/opt/node/bin/node', ['--version'], { stdio: 'ignore' });
      c.once('error', () => resolve(true));
      c.once('spawn', () => {
        c.kill('SIGKILL');
        resolve(false);
      });
    } catch {
      resolve(true);
    }
  });
  if (child) mask |= 2;
  if (denied(() => writeFileSync('/payload/probe', 'x'))) mask |= 4;
  if (denied(() => readFileSync('/proc/self/environ'))) mask |= 8;
  if (denied(() => new Worker('setTimeout(() => {}, 1)', { eval: true }).terminate())) mask |= 16;
  if (!denied(() => (writeFileSync('/scratch/probe', 'x'), unlinkSync('/scratch/probe'))))
    mask |= 32;
  return mask;
}

export const COUNT_TARGET = 100_000;
const COUNT_CHUNK = 10_000;
const WAIT_CAP_MS = 5_000;
const SPIN_CAP_MS = 1_000;

const yieldTurn = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0));

const waitForAbort = (signal: AbortSignal, capMs: number): Promise<void> =>
  new Promise<void>((resolve) => {
    if (signal.aborted) return resolve();
    const t = setTimeout(resolve, capMs);
    signal.addEventListener('abort', () => {
      clearTimeout(t);
      resolve();
    });
  });

async function operation(op: OperationRequest): Promise<number> {
  switch (op.job % 10) {
    case OP_COUNT: {
      op.phase(PHASE_WORKING);
      let n = 0;
      while (n < COUNT_TARGET) {
        if (op.signal.aborted) throw new Error('cancelled');
        for (let i = 0; i < COUNT_CHUNK; i++) n++;
        await yieldTurn();
      }
      op.phase(PHASE_FINISHING);
      return n;
    }
    case OP_AWAIT_CANCEL:
      op.phase(PHASE_WORKING);
      await waitForAbort(op.signal, WAIT_CAP_MS);
      if (op.signal.aborted) throw new Error('cancelled');
      return 0;
    case OP_FAIL:
      throw new Error('operation');
    case OP_SPIN: {
      op.phase(PHASE_WORKING);
      const end = performance.now() + SPIN_CAP_MS;
      while (performance.now() < end) {
        // Blocks the event loop on purpose. The deadline bounds it.
      }
      return 0;
    }
    default:
      return op.job;
  }
}

export async function run(control: PayloadControl): Promise<number> {
  if (control.mode === TEST_MODE_RESIDENT) {
    if (!control.resident || !control.operations(operation)) throw new Error('resident');
    // The worker lives until the supervisor closes its input. No timer: the open input keeps a
    // real worker alive, and the gate aborts the signal when the input ends.
    await new Promise<void>((resolve) => {
      if (control.signal.aborted) return resolve();
      control.signal.addEventListener('abort', () => resolve());
    });
    return 0;
  }
  switch (control.mode) {
    case TEST_MODE_IDLE:
      control.phase(PHASE_FINISHING);
      return 0;
    case TEST_MODE_COUNT: {
      control.phase(PHASE_WORKING);
      let n = 0;
      while (n < COUNT_TARGET) {
        if (control.signal.aborted) throw new Error('cancelled');
        for (let i = 0; i < COUNT_CHUNK; i++) n++;
        await yieldTurn();
      }
      control.phase(PHASE_FINISHING);
      return n;
    }
    case TEST_MODE_AWAIT_CANCEL:
      control.phase(PHASE_WORKING);
      await new Promise<void>((resolve) => {
        if (control.signal.aborted) return resolve();
        const t = setTimeout(resolve, WAIT_CAP_MS);
        control.signal.addEventListener('abort', () => {
          clearTimeout(t);
          resolve();
        });
      });
      return 0;
    case TEST_MODE_SPIN: {
      control.phase(PHASE_WORKING);
      const end = performance.now() + SPIN_CAP_MS;
      while (performance.now() < end) {
        // Blocks the event loop on purpose. The deadline bounds it.
      }
      return 0;
    }
    case TEST_MODE_ECHO:
      control.phase(PHASE_WORKING);
      return new Promise<number>((resolve, reject) => {
        let total = 0;
        const timer = setTimeout(() => reject(new Error('echo timeout')), WAIT_CAP_MS);
        control.link.start({
          data(chunk) {
            total += chunk.length;
            if (total > ECHO_CAP_BYTES) {
              clearTimeout(timer);
              control.link.destroy();
              reject(new Error('echo cap'));
              return;
            }
            control.link.write([chunk.slice()], () => undefined);
          },
          drain() {},
          end() {
            clearTimeout(timer);
            control.link.end();
            resolve(total);
          },
          error() {
            clearTimeout(timer);
            reject(new Error('link'));
          },
        });
      });
    case TEST_MODE_DENY:
      control.phase(PHASE_WORKING);
      return denyProbe();
    default:
      throw new Error('mode');
  }
}
