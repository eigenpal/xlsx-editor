/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The trusted capsule payload of the failure harness (server-workbook-calculation task 1.4;
 * design.md section 6, "Resource limits and failure containment"; validation.md, "Checks to add
 * before release"). ECMA-376 is silent on server resources. Test-only: it lives under `scripts/`,
 * so no package build includes it. Never pin it for untrusted work.
 *
 * It accepts no input from outside this file. A `compute` revision only selects one entry of a
 * fixed table. Every size, count and time is a constant of this file. No value of a request, a
 * body or a workbook reaches an allocation, a loop bound or a timer.
 *
 * Default routing, for a revision below `CASE_REVISION_BASE`: the same branches as
 * `scripts/server-isolation/payload-synthetic.ts`, by `revision % 10`: 1 count to 100,000 with
 * work units, 2 wait for cancellation (at most 5 s), 3 throw, 4 block for at most 1 s, any other
 * value return at once. The queue, cleanup, refusal and capacity cases use these.
 *
 * Case routing, for a revision from `CASE_REVISION_BASE` to `MAX_REVISION`: `revision %
 * BRANCH_MODULUS` selects one `BRANCH`. An unknown code or a higher revision throws.
 * - `count`, `awaitCancel`: as the default branches 1 and 2.
 * - `spin`: block the event loop for at most `SPIN_CAP_MS`. A lowered CPU budget makes the
 *   executor watchdog kill it first. One worker core bounds its CPU.
 * - `ignoreCancel`: block for at most `IGNORE_CAP_MS`, so no cancellation can be acknowledged.
 * - `allocate`: touch fixed `ALLOCATE_CHUNK_BYTES` buffers, with a pause between chunks, up to
 *   `ALLOCATE_CAP_BYTES` in all: 1.5 times the reduced worker limit, so the kernel limit stops
 *   it first. If no limit stops it, it frees the buffers and throws at the cap. No unbounded path.
 * - `apply`: one synthetic accepted state change. The 64-byte state becomes the edited pattern.
 * - `verify`: completes only when the state is the edited pattern, else throws.
 *
 * `checkpoint` writes the 64-byte state at its revision (1 before any `apply`, the same bytes and
 * revision as the synthetic payload). `restore` accepts only exactly 64 bytes equal to the base or
 * the edited pattern. So a completed `verify` after a restore proves that the restored bytes hold
 * the applied change. This is synthetic state, not a workbook: it does not replace the typed
 * journal verification of a later step.
 *
 * Metering: `run` reports start, work, complete, refused, cancel and fail records through the
 * gate's test-only `meter`, as `scripts/server-diagnostics/metered-payload.ts` does. A normal gate
 * build has no `meter`, so the records are dropped there and the evidence stays incomplete.
 */
import type {
  OperationRequest,
  PayloadControl,
  PayloadModule,
} from '../../packages/server/src/isolation/gate';
import {
  type CapsuleHandlers,
  type CheckpointBody,
  OPERATION_OK,
} from '../../packages/server/src/supervisor/capsule';
import { capsuleRun } from '../../packages/server/src/supervisor/capsule-payload';
import { METER_KINDS } from '../server-diagnostics/worker-meter';

const MIB = 1024 * 1024;

/** The case branches, by fixed code. */
export const BRANCH = Object.freeze({
  count: 1,
  awaitCancel: 2,
  spin: 3,
  ignoreCancel: 4,
  allocate: 5,
  apply: 6,
  verify: 7,
} as const);
export type BranchName = keyof typeof BRANCH;
export const BRANCH_MODULUS = 16;
/** The lowest revision of case routing. Lower revisions take the default routing. */
export const CASE_REVISION_BASE = 0x1000;
/** The highest revision that the payload accepts. A higher one throws. */
export const MAX_REVISION = 0xffff;

export const COUNT_TARGET = 100_000;
const COUNT_CHUNK = 10_000;
export const WAIT_CAP_MS = 5_000;
/** The default branch 4 blocks for at most this long, as the synthetic payload does. */
export const DEFAULT_SPIN_CAP_MS = 1_000;
export const SPIN_CAP_MS = 2_000;
export const IGNORE_CAP_MS = 1_500;

/** The hard memory limit of the reduced test worker. The allocation cap depends on it. */
export const REDUCED_WORKER_MEMORY_BYTES = 256 * MIB;
export const ALLOCATE_CHUNK_BYTES = 8 * MIB;
export const ALLOCATE_CAP_BYTES = 384 * MIB;
export const ALLOCATE_PAUSE_MS = 20;

export const STATE_BYTES = 64;
/** The revision that the base state holds before any `apply`. */
export const BASE_STATE_REVISION = 1;

export type Route =
  | { readonly kind: 'default'; readonly code: number }
  | { readonly kind: 'case'; readonly branch: BranchName };

/** The route of a revision, or null for a revision that the payload refuses. */
export function routeOf(revision: unknown): Route | null {
  if (typeof revision !== 'number' || !Number.isSafeInteger(revision)) return null;
  if (revision < 1 || revision > MAX_REVISION) return null;
  if (revision < CASE_REVISION_BASE) return { kind: 'default', code: revision % 10 };
  const code = revision % BRANCH_MODULUS;
  for (const [name, value] of Object.entries(BRANCH)) {
    if (value === code) return { kind: 'case', branch: name as BranchName };
  }
  return null;
}

/** The work units that a completed operation of this revision reports. */
export function expectedWorkUnits(revision: number): number {
  const route = routeOf(revision);
  if (route === null) return 0;
  const counts = route.kind === 'default' ? route.code === 1 : route.branch === 'count';
  return counts ? COUNT_TARGET : 0;
}

/** The fixed state patterns. A new array on each call. The base equals the synthetic state. */
export function statePattern(kind: 'base' | 'edited'): Uint8Array {
  const seed = kind === 'base' ? 7 : 101;
  const out = new Uint8Array(STATE_BYTES);
  for (let i = 0; i < out.length; i++) out[i] = (i * 31 + seed) & 0xff;
  return out;
}

function same(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

/**
 * Touches fixed chunks until `ALLOCATE_CAP_BYTES`. `alloc` must hold each chunk; `pause` waits
 * between chunks. Returns the bytes touched when the cap is reached. Every bound is a constant.
 */
export async function allocateBounded(
  alloc: (bytes: number) => void,
  pause: () => Promise<void>,
  signal: AbortSignal
): Promise<number> {
  let total = 0;
  while (total + ALLOCATE_CHUNK_BYTES <= ALLOCATE_CAP_BYTES) {
    if (signal.aborted) throw new Error('cancelled');
    alloc(ALLOCATE_CHUNK_BYTES);
    total += ALLOCATE_CHUNK_BYTES;
    await pause();
  }
  return total;
}

/** The resource steps, injected so that a unit test never loads a resource. */
export interface PayloadHooks {
  /** `allocate` branch. Must end within the fixed cap. */
  allocate(signal: AbortSignal): Promise<number>;
  /** Blocking branches: block for at most `capMs` of wall time. */
  block(capMs: number): void | Promise<void>;
}

const sleep = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));
const yieldTurn = (): Promise<void> => new Promise((resolve) => setImmediate(resolve));

/** The live steps. Used only inside an isolated worker. */
export const LIVE_HOOKS: PayloadHooks = Object.freeze({
  async allocate(signal: AbortSignal): Promise<number> {
    const held: Uint8Array[] = [];
    try {
      const total = await allocateBounded(
        (bytes) => {
          const chunk = new Uint8Array(bytes);
          chunk.fill(1);
          held.push(chunk);
        },
        () => sleep(ALLOCATE_PAUSE_MS),
        signal
      );
      // No limit stopped the branch. Fail, so the case cannot pass.
      throw new Error(`allocation cap reached: ${total}`);
    } finally {
      held.length = 0;
    }
  },
  block(capMs: number): void {
    const end = performance.now() + Math.min(capMs, SPIN_CAP_MS);
    while (performance.now() < end) {
      // Blocks the event loop on purpose. The fixed deadline bounds it.
    }
  },
});

async function count(signal: AbortSignal, work?: (units: number) => void): Promise<number> {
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

async function awaitCancel(signal: AbortSignal, acknowledge: boolean): Promise<number> {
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
  if (acknowledge && signal.aborted) throw new Error('cancelled');
  return 0;
}

/**
 * The capsule handlers over one synthetic state. One state per call, so one per worker. `work`
 * receives the work units of the count branches.
 */
export function createLimitsHandlers(
  hooks: PayloadHooks = LIVE_HOOKS,
  work?: (units: number) => void
): CapsuleHandlers {
  let state = statePattern('base');
  let stateRevision = BASE_STATE_REVISION;
  return {
    async compute({ revision, signal }) {
      const route = routeOf(revision);
      if (route === null) throw new Error('revision');
      if (route.kind === 'default') {
        switch (route.code) {
          case 1:
            return count(signal, work);
          case 2:
            // The synthetic payload resolves after the wait; the capsule reports the abort.
            return awaitCancel(signal, false);
          case 3:
            throw new Error('synthetic failure');
          case 4:
            await hooks.block(DEFAULT_SPIN_CAP_MS);
            return 0;
          default:
            return 0;
        }
      }
      switch (route.branch) {
        case 'count':
          return count(signal, work);
        case 'awaitCancel':
          return awaitCancel(signal, true);
        case 'spin':
          await hooks.block(SPIN_CAP_MS);
          return 0;
        case 'ignoreCancel':
          await hooks.block(IGNORE_CAP_MS);
          return 0;
        case 'allocate':
          return hooks.allocate(signal);
        case 'apply':
          state = statePattern('edited');
          stateRevision = revision;
          return 0;
        case 'verify':
          if (!same(state, statePattern('edited'))) throw new Error('state not restored');
          return 0;
      }
    },
    checkpoint({ limitBytes }): CheckpointBody {
      if (STATE_BYTES > limitBytes) throw new Error('checkpoint limit');
      return { revision: stateRevision, replayBoundary: stateRevision, body: state.slice() };
    },
    async restore({ revision, body }) {
      const got = new Uint8Array(STATE_BYTES);
      let total = 0;
      for (;;) {
        const read = await body.next();
        if (read.kind === 'end') break;
        if (read.kind === 'aborted') throw new Error('aborted');
        const page = read.page.bytes;
        if (total + page.length > STATE_BYTES) {
          read.page.release();
          throw new Error('restore too large');
        }
        got.set(page, total);
        total += page.length;
        read.page.release();
      }
      if (total !== STATE_BYTES) throw new Error('restore length');
      const known = same(got, statePattern('base')) || same(got, statePattern('edited'));
      if (!known || !Number.isSafeInteger(revision) || revision < 1) throw new Error('restore');
      state = got;
      stateRevision = revision;
    },
  };
}

type MeterWrite = (op: OperationRequest, kind: 1 | 2 | 3 | 4 | 5 | 6, value: number) => void;

/**
 * The payload `run` with meter records around each operation, in the order of
 * `metered-payload.ts`: start, work units, then one end record.
 */
export function meteredLimitsRun(hooks: PayloadHooks, write: MeterWrite): PayloadModule['run'] {
  return (control: PayloadControl) => {
    let active: OperationRequest | undefined;
    const inner = capsuleRun(
      createLimitsHandlers(hooks, (units) => {
        if (active) write(active, METER_KINDS.work, units);
      })
    );
    return inner({
      ...control,
      operations: (handler) =>
        control.operations(async (op) => {
          active = op;
          write(op, METER_KINDS.start, 0);
          try {
            const code = await handler(op);
            write(op, code === OPERATION_OK ? METER_KINDS.complete : METER_KINDS.refused, 0);
            return code;
          } catch (error) {
            const cancelled = error instanceof Error && error.message === 'cancelled';
            write(op, cancelled ? METER_KINDS.cancel : METER_KINDS.fail, 0);
            throw error;
          } finally {
            active = undefined;
          }
        }),
    });
  };
}

/** The bundle entry. Records reach the gate meter only in a test-meter gate build. */
export const run: PayloadModule['run'] = (control) =>
  meteredLimitsRun(LIVE_HOOKS, (_op, kind, value) => {
    control.meter?.(kind, value);
  })(control);
