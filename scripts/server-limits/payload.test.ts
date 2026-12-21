// The trusted limits payload without any resource load (server-workbook-calculation task 1.4).
// The resource hooks are fakes: no test allocates a chunk, blocks a loop or starts a process.
import { describe, expect, test } from 'bun:test';
import type { IncomingBody } from '../../packages/server/src/transport/incoming';
import {
  ALLOCATE_CAP_BYTES,
  ALLOCATE_CHUNK_BYTES,
  BRANCH,
  BRANCH_MODULUS,
  CASE_REVISION_BASE,
  COUNT_TARGET,
  IGNORE_CAP_MS,
  MAX_REVISION,
  REDUCED_WORKER_MEMORY_BYTES,
  SPIN_CAP_MS,
  STATE_BYTES,
  type PayloadHooks,
  allocateBounded,
  createLimitsHandlers,
  expectedWorkUnits,
  routeOf,
  statePattern,
} from './payload';

const caseRevision = (code: number, seq = 1): number =>
  CASE_REVISION_BASE + seq * BRANCH_MODULUS + code;

/** Hooks that record calls and never load a resource. */
function fakeHooks() {
  const calls: string[] = [];
  const hooks: PayloadHooks = {
    allocate: async () => {
      calls.push('allocate');
      return 0;
    },
    block: (capMs) => {
      calls.push(`block:${capMs}`);
    },
  };
  return { hooks, calls };
}

/** A body of fixed pages, as the transport gives it. */
function body(bytes: Uint8Array, page = 16): IncomingBody {
  let at = 0;
  return {
    next: async () => {
      if (at >= bytes.length) return { kind: 'end' } as const;
      const slice = bytes.slice(at, at + page);
      at += page;
      return {
        kind: 'page',
        page: { bytes: slice, length: slice.length, release: () => true },
      } as const;
    },
  } as unknown as IncomingBody;
}

const signal = (): AbortSignal => new AbortController().signal;

describe('routing', () => {
  test('low revisions take the default routing of the synthetic payload', () => {
    expect(routeOf(1)).toEqual({ kind: 'default', code: 1 });
    expect(routeOf(2)).toEqual({ kind: 'default', code: 2 });
    expect(routeOf(100)).toEqual({ kind: 'default', code: 0 });
    expect(expectedWorkUnits(11)).toBe(COUNT_TARGET);
    expect(expectedWorkUnits(2)).toBe(0);
  });

  test('case revisions select exactly one fixed branch', () => {
    for (const [name, code] of Object.entries(BRANCH)) {
      expect(routeOf(caseRevision(code)) as unknown).toEqual({ kind: 'case', branch: name });
    }
    expect(routeOf(caseRevision(0))).toBeNull();
    expect(routeOf(caseRevision(15))).toBeNull();
  });

  test('values outside the table are refused', () => {
    for (const v of [0, -1, MAX_REVISION + 1, 1.5, Number.NaN, '5', null]) {
      expect(routeOf(v)).toBeNull();
    }
  });

  test('every bound is a constant within the reduced worker', () => {
    expect(ALLOCATE_CAP_BYTES).toBeGreaterThan(REDUCED_WORKER_MEMORY_BYTES);
    expect(ALLOCATE_CAP_BYTES).toBeLessThanOrEqual(2 * REDUCED_WORKER_MEMORY_BYTES);
    expect(IGNORE_CAP_MS).toBeLessThan(SPIN_CAP_MS);
    // The ignore branch outlasts the acknowledgement window and the kill slack.
    expect(IGNORE_CAP_MS).toBeGreaterThan(500);
  });
});

describe('bounded allocation', () => {
  test('fixed chunks stop at the cap', async () => {
    const sizes: number[] = [];
    let pauses = 0;
    const total = await allocateBounded(
      (n) => sizes.push(n),
      async () => {
        pauses++;
      },
      signal()
    );
    expect(total).toBe(ALLOCATE_CAP_BYTES);
    expect(sizes.every((n) => n === ALLOCATE_CHUNK_BYTES)).toBe(true);
    expect(sizes.length * ALLOCATE_CHUNK_BYTES).toBe(ALLOCATE_CAP_BYTES);
    expect(pauses).toBe(sizes.length);
  });

  test('a cancellation stops it before the next chunk', async () => {
    const abort = new AbortController();
    let n = 0;
    const run = allocateBounded(
      () => {
        if (++n === 3) abort.abort();
      },
      async () => undefined,
      abort.signal
    );
    await expect(run).rejects.toThrow('cancelled');
    expect(n).toBe(3);
  });
});

describe('handlers', () => {
  test('adverse branches only call their hooks with fixed bounds', async () => {
    const { hooks, calls } = fakeHooks();
    const h = createLimitsHandlers(hooks);
    await h.compute?.({ revision: caseRevision(BRANCH.spin), signal: signal() });
    await h.compute?.({ revision: caseRevision(BRANCH.ignoreCancel), signal: signal() });
    await h.compute?.({ revision: caseRevision(BRANCH.allocate), signal: signal() });
    await h.compute?.({ revision: 4, signal: signal() });
    expect(calls).toEqual([
      `block:${SPIN_CAP_MS}`,
      `block:${IGNORE_CAP_MS}`,
      'allocate',
      'block:1000',
    ]);
  });

  test('an unknown revision throws without calling a hook', async () => {
    const { hooks, calls } = fakeHooks();
    const h = createLimitsHandlers(hooks);
    await expect(
      Promise.resolve(h.compute?.({ revision: MAX_REVISION + 1, signal: signal() }))
    ).rejects.toThrow();
    expect(calls).toEqual([]);
  });

  test('count reports its work units', async () => {
    let units = 0;
    const h = createLimitsHandlers(fakeHooks().hooks, (n) => {
      units += n;
    });
    expect(await h.compute?.({ revision: 1, signal: signal() })).toBe(COUNT_TARGET);
    expect(units).toBe(COUNT_TARGET);
  });

  test('await-cancel acknowledges on the case route', async () => {
    const h = createLimitsHandlers(fakeHooks().hooks);
    const abort = new AbortController();
    const run = Promise.resolve(
      h.compute?.({ revision: caseRevision(BRANCH.awaitCancel), signal: abort.signal })
    );
    abort.abort();
    await expect(run).rejects.toThrow('cancelled');
  });

  test('the default checkpoint equals the synthetic payload state at revision 1', async () => {
    const h = createLimitsHandlers(fakeHooks().hooks);
    const cp = await h.checkpoint?.({ signal: signal(), limitBytes: 1024 });
    expect(cp?.revision).toBe(1);
    const synthetic = new Uint8Array(STATE_BYTES).map((_, i) => (i * 31 + 7) & 0xff);
    expect(cp?.body).toEqual(synthetic);
  });

  test('apply, checkpoint and restore into a new state verify the change', async () => {
    const first = createLimitsHandlers(fakeHooks().hooks);
    const apply = caseRevision(BRANCH.apply);
    await first.compute?.({ revision: apply, signal: signal() });
    const cp = await first.checkpoint?.({ signal: signal(), limitBytes: 1024 });
    expect(cp?.revision).toBe(apply);
    const second = createLimitsHandlers(fakeHooks().hooks);
    const verify = { revision: caseRevision(BRANCH.verify, 2), signal: signal() };
    await expect(Promise.resolve(second.compute?.(verify))).rejects.toThrow('state not restored');
    await second.restore?.({
      revision: apply,
      body: body(cp?.body as Uint8Array),
      signal: signal(),
    });
    expect(await second.compute?.(verify)).toBe(0);
  });

  test('restore refuses unknown bytes, a short body and a long body', async () => {
    const h = createLimitsHandlers(fakeHooks().hooks);
    const bad = statePattern('edited');
    bad[0] ^= 1;
    for (const bytes of [bad, statePattern('base').slice(0, 32), new Uint8Array(STATE_BYTES + 1)]) {
      await expect(
        Promise.resolve(h.restore?.({ revision: 1, body: body(bytes), signal: signal() }))
      ).rejects.toThrow();
    }
  });

  test('a checkpoint larger than the limit is refused', () => {
    const h = createLimitsHandlers(fakeHooks().hooks);
    expect(() => h.checkpoint?.({ signal: signal(), limitBytes: STATE_BYTES - 1 })).toThrow();
  });
});
