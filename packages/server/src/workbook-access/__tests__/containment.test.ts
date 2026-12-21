/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Failure containment: host and backend faults are typed refusals that release everything,
// work is recorded before any callback, uploads are bounded, and one facade owns one backend.

import { describe, expect, test } from 'bun:test';
import { countingRandom } from '../../authority/__tests__/support.ts';
import { createWorkbookReadAccess } from '../access.ts';
import { DEFAULT_WORKBOOK_ACCESS_LIMITS, resolveAccessLimits } from '../limits.ts';
import { BACKEND_FAILURES, type BackendFailure } from '../types.ts';
import { chunks, deferred, FakeBackend, failed, ok, setup, tick, type Setup } from './support.ts';

/** No session, no decision and no read left, and the document opens again. */
async function expectReleased(s: Setup): Promise<void> {
  s.expectSettled();
  expect(s.access.counters().sessionsOpen).toBe(0);
  ok(await s.access.open(s.input()));
}

describe('host faults', () => {
  test('a host stream whose next and return both throw is upload-failed', async () => {
    const s = setup();
    const stream: AsyncIterable<Uint8Array> = {
      [Symbol.asyncIterator]: () => ({
        next: () => Promise.reject(new Error('synthetic interruption')),
        return: () => Promise.reject(new Error('synthetic disconnect')),
      }),
    };
    failed(
      await s.access.open(s.input({ upload: { declaredBytes: 4, chunks: stream } })),
      'upload-failed',
      'staging'
    );
    expect(s.backend.closes).toHaveLength(1);
    await expectReleased(s);
  });

  test('a host stream whose iterator factory throws is upload-failed', async () => {
    const s = setup();
    const stream = {
      [Symbol.asyncIterator]: () => {
        throw new Error('synthetic factory fault');
      },
    } as unknown as AsyncIterable<Uint8Array>;
    failed(
      await s.access.open(s.input({ upload: { declaredBytes: 4, chunks: stream } })),
      'upload-failed'
    );
    await expectReleased(s);
  });

  test('a failing or malformed generation source is host-failed', async () => {
    for (const source of [
      () => {
        throw new Error('synthetic generation fault');
      },
      () => 7 as unknown as string,
      () => '',
      () => 'x'.repeat(129),
    ]) {
      const s = setup();
      const backend = new FakeBackend();
      let broken = true;
      const access = createWorkbookReadAccess({
        host: s.f.authority,
        backend,
        random: () => (broken ? source() : 'ok'),
      });
      failed(await access.open(s.input()), 'host-failed', 'publication');
      expect(backend.closes).toHaveLength(1);
      s.expectSettled();
      broken = false;
      ok(await access.open(s.input()));
    }
  });

  test('a throwing input accessor is invalid-request, never a rejection', async () => {
    const s = setup();
    const input = {
      ...s.input(),
      get token(): string {
        throw new Error('synthetic accessor fault');
      },
    };
    failed(await s.access.open(input), 'invalid-request', 'admission');
    await expectReleased(s);
  });

  test('a dispose from inside the generation source refuses the open', async () => {
    const s = setup();
    const backend = new FakeBackend();
    let disposing: Promise<unknown> | null = null;
    const access = createWorkbookReadAccess({
      host: s.f.authority,
      backend,
      random: () => {
        disposing = access.dispose();
        return 'ok';
      },
    });
    failed(await access.open(s.input()), 'session-closed', 'publication');
    await disposing;
    expect(backend.closes).toHaveLength(1);
    expect(access.counters().sessionsOpen).toBe(0);
    s.expectSettled();
  });
});

describe('disposal and close during pending work', () => {
  test('dispose during a pull that never settles returns the host iterator and finishes', async () => {
    const s = setup();
    let returned = 0;
    const stream: AsyncIterable<Uint8Array> = {
      [Symbol.asyncIterator]: () => ({
        next: () => new Promise<IteratorResult<Uint8Array>>(() => {}),
        return: () => {
          returned += 1;
          return new Promise<IteratorResult<Uint8Array>>(() => {});
        },
      }),
    };
    const opening = s.access.open(s.input({ upload: { declaredBytes: 4, chunks: stream } }));
    await tick();
    const disposing = s.access.dispose();
    expect(returned).toBe(1);
    await disposing;
    failed(await opening, 'session-closed', 'staging');
    expect(s.backend.closes).toHaveLength(1);
    s.expectSettled();
  });

  test('a synchronous dispose inside backend.open waits for the open', async () => {
    const s = setup();
    const hold = deferred();
    const open = s.backend.open.bind(s.backend);
    let disposing: Promise<unknown> | null = null;
    s.backend.open = async (key, upload, signal) => {
      disposing = s.access.dispose();
      await hold.promise;
      return open(key, upload, signal);
    };
    let disposed = false;
    const opening = s.access.open(s.input());
    void disposing!.then(() => (disposed = true));
    await tick();
    expect(disposed).toBe(false);
    hold.resolve();
    failed(await opening, 'session-closed');
    await disposing;
    expect(s.backend.log.at(-1)).toBe('close:1');
    s.expectSettled();
  });

  test('a close inside backend.read waits for the read before the backend close', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    const hold = deferred();
    let closing: Promise<unknown> | null = null;
    s.backend.read = async (key, request) => {
      closing = s.access.close(handle);
      await hold.promise;
      s.backend.log.push('replied');
      return { ok: true, epoch: 1, revision: 7, page: { row: request.row, session: key.session } };
    };
    const reading = s.access.read(handle, s.token, { row: 1 });
    await tick();
    expect(s.backend.closes).toHaveLength(0);
    hold.resolve();
    failed(await reading, 'session-closed', 'publication');
    await closing;
    expect(s.backend.log.slice(-2)).toEqual(['replied', 'close:1']);
    s.expectSettled();
  });

  test('a close during request parsing starts no backend work', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    let closing: Promise<unknown> | null = null;
    const request = {
      get row(): number {
        closing = s.access.close(handle);
        return 1;
      },
    };
    const admissions = s.access.counters().stageChecks.admission;
    failed(await s.access.read(handle, s.token, request), 'session-closed', 'admission');
    await closing;
    expect(s.backend.reads).toHaveLength(0);
    // The read stops before admission: no grant check for a closed session.
    expect(s.access.counters().stageChecks.admission).toBe(admissions);
    s.expectSettled();
  });

  test('a close from an abort listener does not close twice', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    let inner: Promise<unknown> | null = null;
    s.backend.signals[0]!.addEventListener('abort', () => {
      inner = s.access.close(handle);
    });
    ok(await s.access.close(handle));
    failed((await inner!) as never, 'session-closed');
    expect(s.access.counters().closes).toBe(1);
    expect(s.backend.closes).toHaveLength(1);
  });

  test('a nested read from a synchronous backend callback takes no second slot', async () => {
    const s = setup({ limits: { maxReadsPerSession: 1 } });
    const { handle } = ok(await s.access.open(s.input()));
    const hold = deferred();
    let nested: Promise<{ ok: boolean }> | null = null;
    let peak = 0;
    s.backend.read = async (key, request) => {
      if (request.row === 1) nested = s.access.read(handle, s.token, { row: 2 });
      peak = Math.max(peak, s.access.counters().readsInFlight);
      await hold.promise;
      return { ok: true, epoch: 1, revision: 7, page: { row: request.row, session: key.session } };
    };
    const first = s.access.read(handle, s.token, { row: 1 });
    await tick();
    hold.resolve();
    ok(await first);
    failed((await nested!) as never, 'busy', 'admission');
    expect(peak).toBe(1);
    s.expectSettled();
  });
});

describe('upload bounds', () => {
  test('a backend that stops at exactly the declared size, before the end, is incomplete', async () => {
    const s = setup();
    s.backend.stopEarly = true;
    const upload = { declaredBytes: 4, chunks: chunks([4, 1]) };
    failed(await s.access.open(s.input({ upload })), 'upload-incomplete', 'staging');
    s.backend.stopEarly = false;
    await expectReleased(s);
  });

  test('empty chunks are refused at the first one', async () => {
    const s = setup({ limits: { maxUploadBytes: 1, maxUploadChunkBytes: 1 } });
    const upload = { declaredBytes: 1, chunks: chunks([...Array<number>(128).fill(0), 1]) };
    failed(await s.access.open(s.input({ upload })), 'upload-chunk-empty', 'staging');
    // One check before the iterator factory, then one before and one after the first pull.
    expect(s.access.counters().stageChecks.staging).toBe(3);
    expect(s.access.counters().uploadChunks).toBe(0);
  });

  test('chunk type and length come from internal slots, not from properties', async () => {
    const s = setup({ limits: { maxUploadChunkBytes: 2 } });
    const lying = new Uint8Array(5);
    Object.defineProperty(lying, 'byteLength', { value: 1 });
    const wrapped = new Proxy(new Uint8Array(1), {});
    for (const value of [lying, wrapped, new DataView(new ArrayBuffer(1)), [1]]) {
      async function* one(): AsyncGenerator<unknown> {
        yield value;
      }
      const upload = { declaredBytes: 5, chunks: one() as AsyncIterable<Uint8Array> };
      failed(await s.access.open(s.input({ upload })), 'upload-chunk-too-large', 'staging');
    }
    expect(s.access.counters().uploadBytes).toBe(0);
    s.expectSettled();
  });
});

describe('limits and ownership', () => {
  test('a host can lower a limit, never raise it', () => {
    for (const key of Object.keys(
      DEFAULT_WORKBOOK_ACCESS_LIMITS
    ) as (keyof typeof DEFAULT_WORKBOOK_ACCESS_LIMITS)[]) {
      const design = DEFAULT_WORKBOOK_ACCESS_LIMITS[key];
      expect(resolveAccessLimits({ [key]: design })[key]).toBe(design);
      expect(resolveAccessLimits({ [key]: 1 })[key]).toBe(1);
      expect(() => resolveAccessLimits({ [key]: design + 1 })).toThrow(RangeError);
    }
    expect(() => resolveAccessLimits({ maxReadsPerSession: 5 })).toThrow(RangeError);
  });

  test('a second facade on the same backend is refused, also after dispose', async () => {
    const s = setup();
    expect(() => createWorkbookReadAccess({ host: s.f.authority, backend: s.backend })).toThrow(
      TypeError
    );
    await s.access.dispose();
    expect(() => createWorkbookReadAccess({ host: s.f.authority, backend: s.backend })).toThrow(
      TypeError
    );
    // A refused limit does not take the backend.
    const backend = new FakeBackend();
    expect(() =>
      createWorkbookReadAccess({ host: s.f.authority, backend, limits: { maxSessions: 0 } })
    ).toThrow(RangeError);
    createWorkbookReadAccess({ host: s.f.authority, backend, random: countingRandom() });
  });
});

describe('backend reasons', () => {
  const expected: Record<BackendFailure, string> = {
    'cpu-limit': 'cpu-limit',
    'memory-limit': 'memory-limit',
    'pids-limit': 'pids-limit',
    'cpu-budget': 'cpu-budget',
    'elapsed-budget': 'elapsed-budget',
    'budget-exhausted': 'budget-exhausted',
    'maintenance-budget': 'maintenance-budget',
    'memory-soft-limit': 'memory-soft-limit',
    'memory-unmeasured': 'memory-unmeasured',
    quarantined: 'quarantined',
    attempts: 'attempts',
    'retry-rate': 'retry-rate',
    'ledger-full': 'ledger-full',
    refused: 'backend-failed',
    busy: 'busy',
    package: 'backend-failed',
    limits: 'limit-exceeded',
    capacity: 'capacity',
    storage: 'backend-failed',
    worker: 'backend-failed',
    cancelled: 'cancelled',
  };

  test('typed reasons reach the host on open and read, with the same cleanup', async () => {
    for (const failure of BACKEND_FAILURES) {
      const s = setup();
      s.backend.openReply = { ok: false, failure };
      failed(await s.access.open(s.input()), expected[failure] as never, 'execution');
      expect(s.backend.closes).toHaveLength(1);
      s.backend.openReply = null;
      const { handle } = ok(await s.access.open(s.input()));
      s.backend.read = async () => ({ ok: false, failure });
      failed(
        await s.access.read(handle, s.token, { row: 1 }),
        expected[failure] as never,
        'execution'
      );
      s.expectSettled();
    }
  });

  test('an absent or unknown reply is backend-failed with the same cleanup', async () => {
    for (const reply of [undefined, null, 'ok', { ok: false, failure: 'other text' }]) {
      const s = setup();
      const open = s.backend.open.bind(s.backend);
      s.backend.open = async (key, upload, signal) => {
        await open(key, upload, signal);
        return reply as never;
      };
      failed(await s.access.open(s.input()), 'backend-failed', 'execution');
      expect(s.backend.closes).toHaveLength(1);
      s.backend.open = open;
      await expectReleased(s);
    }
  });
});
