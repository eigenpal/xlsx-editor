/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Host callbacks inside the gate and the upload: the clock, the iterator factory and the backend
// retry check. A close, dispose, nested open, revocation or fault inside any of them is seen
// before the next backend call, pull, publication or delivery.

import { describe, expect, test } from 'bun:test';
import { deferred, failed, ok, setup, tick, type Setup } from './support.ts';

/** Runs `action` at the `n`-th clock reading from now on, and counts the readings. */
function onClock(s: Setup, n: number, action: () => void): () => number {
  let calls = 0;
  const clock = s.f.clock;
  clock.now = () => {
    calls += 1;
    if (calls === n) action();
    return clock.time;
  };
  return () => calls;
}

/** A host stream of two 2-byte chunks that counts pulls and returns. */
function countedStream(): {
  readonly stream: AsyncIterable<Uint8Array>;
  readonly pulls: () => number;
  readonly returns: () => number;
} {
  let pulls = 0;
  let returns = 0;
  const stream: AsyncIterable<Uint8Array> = {
    [Symbol.asyncIterator]: () => ({
      next: async () => {
        pulls += 1;
        return pulls <= 2
          ? { done: false, value: new Uint8Array(2) }
          : { done: true, value: undefined };
      },
      return: async () => {
        returns += 1;
        return { done: true, value: undefined };
      },
    }),
  };
  return { stream, pulls: () => pulls, returns: () => returns };
}

// One open with two chunks: admission, execution, a staging check before the iterator factory,
// a staging check before and after each of three pulls, then publication and delivery. One read:
// admission, execution, publication and delivery.
const OPEN_READINGS = 11;
const READ_READINGS = 4;
/** The stage that refuses when the session closes inside each reading. */
const OPEN_STAGES = [
  'admission',
  'execution',
  ...Array<'staging'>(7).fill('staging'),
  'publication',
  'delivery',
] as const;
const READ_STAGES = ['admission', 'execution', 'publication', 'delivery'] as const;

describe('clock readings', () => {
  test(`an open reads the clock ${OPEN_READINGS} times and a read ${READ_READINGS} times`, async () => {
    const s = setup();
    const opened = onClock(s, 0, () => {});
    const { handle } = ok(await s.access.open(s.input()));
    expect(opened()).toBe(OPEN_READINGS);
    const read = onClock(s, 0, () => {});
    ok(await s.access.read(handle, s.token, { row: 1 }));
    expect(read()).toBe(READ_READINGS);
  });
});

describe('a dispose or close inside each clock reading', () => {
  for (let n = 1; n <= OPEN_READINGS; n += 1) {
    test(`dispose at open reading ${n} opens nothing and closes what started`, async () => {
      const s = setup();
      let disposing: Promise<unknown> | null = null;
      onClock(s, n, () => {
        disposing = s.access.dispose();
      });
      failed(await s.access.open(s.input()), 'session-closed', OPEN_STAGES[n - 1]);
      await disposing;
      expect(s.access.counters().sessionsOpen).toBe(0);
      expect(s.backend.closes).toHaveLength(s.backend.opens.length);
      // Admission and execution come before the backend call.
      if (n <= 2) expect(s.backend.opens).toHaveLength(0);
      s.expectSettled();
    });
  }

  for (let n = 1; n <= READ_READINGS; n += 1) {
    test(`close at read reading ${n} delivers nothing`, async () => {
      const s = setup();
      const { handle } = ok(await s.access.open(s.input()));
      let closing: Promise<unknown> | null = null;
      onClock(s, n, () => {
        closing = s.access.close(handle);
      });
      failed(
        await s.access.read(handle, s.token, { row: 1 }),
        'session-closed',
        READ_STAGES[n - 1]
      );
      await closing;
      expect(s.access.counters().pagesDelivered).toBe(0);
      expect(s.backend.reads).toHaveLength(n <= 2 ? 0 : 1);
      expect(s.backend.discarded).toHaveLength(n <= 2 ? 0 : 1);
      expect(s.backend.closes).toHaveLength(1);
      s.expectSettled();
    });
  }

  for (let n = 3; n <= 9; n += 1) {
    test(`dispose at staging reading ${n} stops before the next pull`, async () => {
      const s = setup();
      const host = countedStream();
      let disposing: Promise<unknown> | null = null;
      onClock(s, n, () => {
        disposing = s.access.dispose();
      });
      const upload = { declaredBytes: 4, chunks: host.stream };
      failed(await s.access.open(s.input({ upload })), 'session-closed', 'staging');
      await disposing;
      // Reading 3 is before the factory, 4 is right before pull 1, then after each pull and
      // before the next. No iterator exists at reading 3, and the host ended at reading 9.
      expect(host.pulls()).toBe(Math.floor((n - 3) / 2));
      expect(s.access.counters().uploadChunks).toBe(
        Math.max(0, Math.min(2, Math.floor((n - 4) / 2)))
      );
      expect(host.returns()).toBe(n === 3 || n === 9 ? 0 : 1);
      s.expectSettled();
    });
  }

  test('a nested open inside admission cannot pass the session limit or own a document twice', async () => {
    for (const maxSessions of [1, 2]) {
      const s = setup({ limits: { maxSessions } });
      let nested: Promise<{ ok: boolean }> | null = null;
      onClock(s, 1, () => {
        nested = s.access.open(s.input());
      });
      const outer = await s.access.open(s.input());
      const inner = await nested!;
      expect([outer.ok, inner.ok]).toEqual([false, true]);
      failed(outer, maxSessions === 1 ? 'limit-exceeded' : 'document-busy', 'admission');
      expect(s.backend.opens).toHaveLength(1);
      expect(s.access.counters().sessionsOpen).toBe(1);
      s.expectSettled();
    }
  });
});

describe('a throwing clock is a typed refusal', () => {
  for (let n = 1; n <= OPEN_READINGS; n += 1) {
    test(`throw at open reading ${n}`, async () => {
      const s = setup();
      onClock(s, n, () => {
        throw new Error('synthetic clock fault');
      });
      failed(await s.access.open(s.input()), 'clock-invalid');
      expect(s.backend.closes).toHaveLength(s.backend.opens.length);
      s.expectSettled();
      ok(await s.access.open(s.input()));
    });
  }

  for (let n = 1; n <= READ_READINGS; n += 1) {
    test(`throw at read reading ${n} discards any page`, async () => {
      const s = setup();
      const { handle } = ok(await s.access.open(s.input()));
      onClock(s, n, () => {
        throw new Error('synthetic clock fault');
      });
      failed(await s.access.read(handle, s.token, { row: 1 }), 'clock-invalid');
      expect(s.backend.discarded).toHaveLength(n >= 3 ? 1 : 0);
      expect(s.access.counters().pagesDelivered).toBe(0);
      s.expectSettled();
      ok(await s.access.read(handle, s.token, { row: 1 }));
    });
  }
});

describe('the upload source factory', () => {
  test('a dispose inside the factory closes the new iterator once and never pulls', async () => {
    const s = setup();
    const hold = deferred();
    let pulls = 0;
    let returns = 0;
    let disposing: Promise<unknown> | null = null;
    const stream: AsyncIterable<Uint8Array> = {
      [Symbol.asyncIterator]: () => {
        disposing = s.access.dispose();
        return {
          next: async () => {
            pulls += 1;
            await hold.promise;
            return { done: true, value: undefined };
          },
          return: () => {
            returns += 1;
            return new Promise<IteratorResult<Uint8Array>>(() => {});
          },
        };
      },
    };
    const opening = s.access.open(s.input({ upload: { declaredBytes: 4, chunks: stream } }));
    await tick();
    await disposing;
    failed(await opening, 'session-closed', 'staging');
    expect({ pulls, returns }).toEqual({ pulls: 0, returns: 1 });
    expect(s.backend.closes).toHaveLength(1);
    s.expectSettled();
  });

  test('a revocation inside the factory refuses before the first pull', async () => {
    const s = setup();
    let pulls = 0;
    let returns = 0;
    const stream: AsyncIterable<Uint8Array> = {
      [Symbol.asyncIterator]: () => {
        s.f.authority.revokeGrant(s.token);
        return {
          next: async () => {
            pulls += 1;
            return { done: true, value: undefined };
          },
          return: async () => {
            returns += 1;
            return { done: true, value: undefined };
          },
        };
      },
    };
    const upload = { declaredBytes: 4, chunks: stream };
    failed(await s.access.open(s.input({ upload })), 'revoked', 'staging');
    expect({ pulls, returns }).toEqual({ pulls: 0, returns: 1 });
    s.expectSettled();
  });
});

describe('backend replies and requests', () => {
  test('a success without its summary or page is backend-failed', async () => {
    const s = setup();
    s.backend.openReply = { ok: true, epoch: 1, revision: 7 } as never;
    failed(await s.access.open(s.input()), 'backend-failed', 'execution');
    expect(s.backend.closes).toHaveLength(1);
    s.backend.openReply = null;
    const { handle } = ok(await s.access.open(s.input()));
    for (const reply of [
      { ok: true, epoch: 1, revision: 7 },
      { ok: true, epoch: 1, revision: 7, page: undefined },
    ]) {
      s.backend.read = async () => reply as never;
      failed(await s.access.read(handle, s.token, { row: 1 }), 'backend-failed', 'execution');
    }
    expect(s.access.counters().pagesDelivered).toBe(0);
    s.expectSettled();
  });

  test('parseRead receives the session key', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    ok(await s.access.read(handle, s.token, { row: 1 }));
    expect(s.backend.parsedKeys).toEqual([s.backend.opens[0]!]);
  });
});

describe('checkExecution before each retry', () => {
  test('control: live retries deliver, and each one is an execution check', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.retries = 2;
    const before = s.access.counters().stageChecks.execution;
    ok(await s.access.read(handle, s.token, { row: 1 }));
    expect(s.access.counters().stageChecks.execution - before).toBe(3);
    // The check is valid only while its read is in flight, and then checks nothing.
    expect(s.backend.lastCheck!()).toBe(false);
    expect(s.access.counters().stageChecks.execution - before).toBe(3);
  });

  test('a change at a recovery gives the exact refusal, not the backend reason', async () => {
    const changes: [string, (s: Setup) => void, string][] = [
      ['revoked', (s) => s.f.authority.revokeGrant(s.token), 'revoked'],
      ['expired', (s) => s.f.clock.advance(2 * 60 * 60 * 1000), 'expired'],
      [
        'clock fault',
        (s) => {
          s.f.clock.now = () => {
            throw new Error('synthetic clock fault');
          };
        },
        'clock-invalid',
      ],
    ];
    for (const [, change, code] of changes) {
      const s = setup();
      const { handle } = ok(await s.access.open(s.input()));
      s.backend.retries = 2;
      s.backend.onRecovery = () => change(s);
      failed(await s.access.read(handle, s.token, { row: 1 }), code as never, 'execution');
      expect(s.backend.log.filter((line) => line.startsWith('retry'))).toHaveLength(1);
      expect(s.access.counters().refusals.cancelled).toBe(0);
      s.expectSettled();
    }
  });

  test('a close at a recovery stops the read and delivers nothing', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.retries = 1;
    let closing: Promise<unknown> | null = null;
    s.backend.onRecovery = () => {
      closing = s.access.close(handle);
    };
    failed(await s.access.read(handle, s.token, { row: 1 }), 'session-closed');
    await closing;
    expect(s.access.counters().pagesDelivered).toBe(0);
    expect(s.backend.closes).toHaveLength(1);
    s.expectSettled();
  });

  test('a refused check stays refused, also when the backend still replies with a page', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    const clock = s.f.clock;
    const time = clock.now.bind(clock);
    s.backend.read = async (key, request, _signal, check) => {
      // A clock fault that recovers: the first refusal still holds for the rest of the read.
      clock.now = () => {
        throw new Error('synthetic clock fault');
      };
      expect(check!()).toBe(false);
      clock.now = time;
      const checks = s.access.counters().stageChecks.execution;
      expect(check!()).toBe(false);
      expect(s.access.counters().stageChecks.execution).toBe(checks);
      return { ok: true, epoch: 1, revision: 7, page: { row: request.row, session: key.session } };
    };
    failed(await s.access.read(handle, s.token, { row: 1 }), 'clock-invalid', 'execution');
    expect(s.backend.discarded).toHaveLength(1);
    s.expectSettled();
  });
});

describe('host values are read once', () => {
  for (const field of ['summary', 'page'] as const) {
    test(`a ${field} accessor is read once and its first value is delivered`, async () => {
      const s = setup();
      const stable = field === 'summary' ? { bytes: 4 } : { row: 1, session: 1 };
      let reads = 0;
      const reply = {
        ok: true,
        epoch: 1,
        revision: 7,
        get [field]() {
          reads += 1;
          return reads === 1 ? stable : undefined;
        },
      };
      if (field === 'summary') s.backend.openReply = reply as never;
      const opened = ok(await s.access.open(s.input()));
      if (field === 'summary') {
        expect(opened.summary).toBe(stable as never);
      } else {
        s.backend.read = async () => reply as never;
        expect(ok(await s.access.read(opened.handle, s.token, { row: 1 })).page).toBe(
          stable as never
        );
        expect(s.access.counters().pagesDelivered).toBe(1);
      }
      expect(reads).toBe(1);
      s.expectSettled();
    });
  }

  for (const effect of ['dispose', 'revoke'] as const) {
    test(`a ${effect} in the next or return accessor stops the upload before any pull`, async () => {
      for (const accessor of ['next', 'return'] as const) {
        const s = setup();
        let pulls = 0;
        let returns = 0;
        let reads = 0;
        let disposing: Promise<unknown> | null = null;
        const act = (): void => {
          reads += 1;
          if (effect === 'dispose') disposing = s.access.dispose();
          else s.f.authority.revokeGrant(s.token);
        };
        const stream: AsyncIterable<Uint8Array> = {
          [Symbol.asyncIterator]: () => ({
            get next() {
              if (accessor === 'next') act();
              return async () => {
                pulls += 1;
                return { done: false as const, value: new Uint8Array(4) };
              };
            },
            get return() {
              if (accessor === 'return') act();
              return async () => {
                returns += 1;
                return { done: true as const, value: undefined };
              };
            },
          }),
        };
        const upload = { declaredBytes: 4, chunks: stream };
        const result = await s.access.open(s.input({ upload }));
        await disposing;
        failed(result, effect === 'dispose' ? 'session-closed' : 'revoked', 'staging');
        expect({ pulls, returns, reads }).toEqual({ pulls: 0, returns: 1, reads: 1 });
        s.expectSettled();
      }
    });
  }

  test('a grant lost before the first pull never runs the iterator factory', async () => {
    const s = setup();
    let factories = 0;
    const open = s.backend.open.bind(s.backend);
    s.backend.open = async (key, upload, signal) => {
      s.f.authority.revokeGrant(s.token);
      return open(key, upload, signal);
    };
    const stream: AsyncIterable<Uint8Array> = {
      [Symbol.asyncIterator]: () => {
        factories += 1;
        return { next: async () => ({ done: true as const, value: undefined }) };
      },
    };
    const upload = { declaredBytes: 4, chunks: stream };
    failed(await s.access.open(s.input({ upload })), 'revoked', 'staging');
    expect(factories).toBe(0);
    expect(s.access.counters().stageChecks.staging).toBe(1);
    s.expectSettled();
  });

  test('next and return are read once for the whole upload', async () => {
    const s = setup();
    let nextReads = 0;
    let returnReads = 0;
    let pulls = 0;
    const stream: AsyncIterable<Uint8Array> = {
      [Symbol.asyncIterator]: () => ({
        get next() {
          nextReads += 1;
          return async () => {
            pulls += 1;
            return pulls <= 2
              ? { done: false as const, value: new Uint8Array(2) }
              : { done: true as const, value: undefined };
          };
        },
        get return() {
          returnReads += 1;
          return async () => ({ done: true as const, value: undefined });
        },
      }),
    };
    ok(await s.access.open(s.input({ upload: { declaredBytes: 4, chunks: stream } })));
    expect({ nextReads, returnReads, pulls }).toEqual({ nextReads: 1, returnReads: 1, pulls: 3 });
  });

  test('a payload inherited from the prototype is not a payload', async () => {
    const s = setup();
    const inherited = Object.assign(Object.create({ summary: { bytes: 4 } }) as object, {
      ok: true,
      epoch: 1,
      revision: 7,
    });
    s.backend.openReply = inherited as never;
    failed(await s.access.open(s.input()), 'backend-failed', 'execution');
    s.backend.openReply = null;
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.read = async () =>
      Object.assign(Object.create({ page: { row: 1, session: 2 } }) as object, {
        ok: true,
        epoch: 1,
        revision: 7,
      }) as never;
    failed(await s.access.read(handle, s.token, { row: 1 }), 'backend-failed', 'execution');
    expect(s.access.counters().pagesDelivered).toBe(0);
    s.expectSettled();
  });

  test('a failed iterator setup releases the host iterator once', async () => {
    type Fault = 'absent' | 'not-a-function' | 'throws' | 'disposes-and-throws';
    const faults: [Fault, string][] = [
      ['absent', 'upload-failed'],
      ['not-a-function', 'upload-failed'],
      ['throws', 'upload-failed'],
      ['disposes-and-throws', 'session-closed'],
    ];
    for (const [fault, failure] of faults) {
      const s = setup();
      let returns = 0;
      let receiver: unknown = null;
      let disposing: Promise<unknown> | null = null;
      const iterator = {
        return(this: unknown) {
          returns += 1;
          receiver = this;
          return Promise.resolve({ done: true as const, value: undefined });
        },
        get next(): unknown {
          if (fault === 'absent') return undefined;
          if (fault === 'not-a-function') return 7;
          if (fault === 'disposes-and-throws') disposing = s.access.dispose();
          throw new Error('synthetic setup fault');
        },
      };
      const stream = {
        [Symbol.asyncIterator]: () => iterator,
      } as unknown as AsyncIterable<Uint8Array>;
      const upload = { declaredBytes: 4, chunks: stream };
      failed(await s.access.open(s.input({ upload })), failure as never, 'staging');
      await disposing;
      expect(returns).toBe(1);
      expect(receiver).toBe(iterator);
      expect(s.backend.closes).toHaveLength(1);
      expect(s.access.counters().uploadChunks).toBe(0);
      s.expectSettled();
      if (fault !== 'disposes-and-throws') ok(await s.access.open(s.input()));
    }
  });

  test('a host return that throws, rejects or never settles changes no outcome', async () => {
    const returns: (() => unknown)[] = [
      () => {
        throw new Error('synthetic return fault');
      },
      () => Promise.reject(new Error('synthetic return rejection')),
      () => new Promise(() => {}),
    ];
    for (const returnMethod of returns) {
      const s = setup();
      let calls = 0;
      const stream = {
        [Symbol.asyncIterator]: () => ({
          return: () => {
            calls += 1;
            return returnMethod();
          },
        }),
      } as unknown as AsyncIterable<Uint8Array>;
      const upload = { declaredBytes: 4, chunks: stream };
      failed(await s.access.open(s.input({ upload })), 'upload-failed', 'staging');
      expect(calls).toBe(1);
      s.expectSettled();
      ok(await s.access.open(s.input()));
    }
  });

  test('a factory that gives no object is upload-failed', async () => {
    for (const created of [undefined, null, 7]) {
      const s = setup();
      const stream = {
        [Symbol.asyncIterator]: () => created,
      } as unknown as AsyncIterable<Uint8Array>;
      const upload = { declaredBytes: 4, chunks: stream };
      failed(await s.access.open(s.input({ upload })), 'upload-failed', 'staging');
      s.expectSettled();
    }
  });

  test('a host iterator without next is upload-failed', async () => {
    const s = setup();
    const stream = { [Symbol.asyncIterator]: () => ({}) } as unknown as AsyncIterable<Uint8Array>;
    failed(
      await s.access.open(s.input({ upload: { declaredBytes: 4, chunks: stream } })),
      'upload-failed',
      'staging'
    );
    s.expectSettled();
  });
});
