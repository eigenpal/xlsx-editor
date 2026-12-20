/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * A trusted synthetic capsule payload entry for the live harness (server-workbook-calculation
 * tasks 1.3 and 1.4). Test-only: it lives under `scripts/`, so no package build includes it.
 * Never pin it for untrusted work: the revision of a `compute` selects a synthetic branch. It
 * reads no workbook and allocates nothing in proportion to a request.
 *
 * - `compute`: revision modulo 10 selects 1 count to 100,000 in chunks of 10,000 with a yield and
 *   a cancellation check between chunks, 2 wait for cancellation (at most 5 s), 3 throw, 4 spin
 *   for at most 1 s of wall time without yielding (the CPU watchdog stops it under a lowered
 *   budget), and any other value returns at once.
 * - `checkpoint`: 64 fixed synthetic bytes at revision 1, replay boundary 1.
 * - `restore`: drains the body and checks its length against the 64-byte checkpoint.
 */
import type { CheckpointBody } from '../../packages/server/src/supervisor/capsule';
import { capsuleRun } from '../../packages/server/src/supervisor/capsule-payload';

const COUNT_TARGET = 100_000;
const COUNT_CHUNK = 10_000;
const WAIT_CAP_MS = 5_000;
const SPIN_CAP_MS = 1_000;
const CHECKPOINT_BYTES = 64;

function syntheticState(): Uint8Array {
  const out = new Uint8Array(CHECKPOINT_BYTES);
  for (let i = 0; i < out.length; i++) out[i] = (i * 31 + 7) & 0xff;
  return out;
}

const yieldTurn = (): Promise<void> => new Promise((resolve) => setImmediate(resolve));

async function compute(
  { revision, signal }: { revision: number; signal: AbortSignal },
  work?: (units: number) => void
) {
  switch (revision % 10) {
    case 1: {
      let n = 0;
      while (n < COUNT_TARGET) {
        if (signal.aborted) throw new Error('cancelled');
        const before = n;
        for (let i = 0; i < COUNT_CHUNK; i++) n++;
        work?.(n - before);
        await yieldTurn();
      }
      return n;
    }
    case 2:
      await new Promise<void>((resolve) => {
        if (signal.aborted) return resolve();
        const timer = setTimeout(resolve, WAIT_CAP_MS);
        signal.addEventListener(
          'abort',
          () => {
            clearTimeout(timer);
            resolve();
          },
          { once: true }
        );
      });
      return 0;
    case 3:
      throw new Error('synthetic failure');
    case 4: {
      const end = performance.now() + SPIN_CAP_MS;
      while (performance.now() < end) {
        // Blocks the event loop on purpose. The deadline bounds it.
      }
      return 0;
    }
    default:
      return 0;
  }
}

export function syntheticPayload(work?: (units: number) => void) {
  return capsuleRun({
    compute: (job) => compute(job, work),
    checkpoint: (): CheckpointBody => ({ revision: 1, replayBoundary: 1, body: syntheticState() }),
    restore: async ({ body }) => {
      let total = 0;
      for (;;) {
        const read = await body.next();
        if (read.kind === 'end') break;
        if (read.kind === 'aborted') throw new Error('aborted');
        total += read.page.length;
        read.page.release();
        if (total > CHECKPOINT_BYTES) throw new Error('restore too large');
      }
      if (total !== CHECKPOINT_BYTES) throw new Error('restore length');
    },
  });
}

export const run = syntheticPayload();
