/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Host iterators read as the async iteration protocol reads them, late host replies that reach
// no reader, a throwing optional backend property, and one result for an expired close.

import { describe, expect, test } from 'bun:test';
import type { BackendUpload } from '../types.ts';
import { deferred, failed, ok, setup, tick } from './support.ts';

/** Counts the host reads of a result's `done` and `value`. */
interface Reads {
  done: number;
  value: number;
  returns: number;
}

/** A host iterator of one chunk of 4 bytes, whose results count each property read. */
function counted(reads: Reads, last: () => object): AsyncIterable<Uint8Array> {
  let pulls = 0;
  return hostIterable(() => ({
    async next() {
      pulls += 1;
      if (pulls > 1) return last();
      return {
        get done() {
          reads.done += 1;
          return false;
        },
        get value() {
          reads.value += 1;
          return new Uint8Array(4);
        },
      };
    },
    async return() {
      reads.returns += 1;
      return { done: true, value: undefined };
    },
  }));
}

/** A host iterable whose results the type system cannot describe: getters, or a truthy `done`. */
function hostIterable(create: () => object): AsyncIterable<Uint8Array> {
  return { [Symbol.asyncIterator]: () => create() as AsyncIterator<Uint8Array> };
}

describe('the upload reads host results as the protocol does', () => {
  test('the value of the final result is never read, and the ended iterator is not returned', async () => {
    const reads: Reads = { done: 0, value: 0, returns: 0 };
    const chunks = counted(reads, () => ({
      done: true,
      get value(): unknown {
        throw new Error('synthetic final value fault');
      },
    }));
    const s = setup();
    ok(await s.access.open(s.input({ upload: { declaredBytes: 4, chunks } })));
    expect(reads).toEqual({ done: 1, value: 1, returns: 0 });
  });

  test('done is read once per pull, before value', async () => {
    const order: string[] = [];
    const chunks = hostIterable(() => {
      let pulls = 0;
      return {
        async next() {
          pulls += 1;
          const end = pulls > 1;
          return {
            get done() {
              order.push(`done:${pulls}`);
              return end;
            },
            get value() {
              order.push(`value:${pulls}`);
              return end ? undefined : new Uint8Array(4);
            },
          };
        },
      };
    });
    const s = setup();
    ok(await s.access.open(s.input({ upload: { declaredBytes: 4, chunks } })));
    expect(order).toEqual(['done:1', 'value:1', 'done:2']);
  });

  test('a truthy done ends the stream, as for-await ends it', async () => {
    const reads: Reads = { done: 0, value: 0, returns: 0 };
    const s = setup();
    const chunks = counted(reads, () => ({ done: 1, value: new Uint8Array(4) }));
    ok(await s.access.open(s.input({ upload: { declaredBytes: 4, chunks } })));
    expect(s.access.counters().uploadBytes).toBe(4);
  });

  test('a factory with its own call property is still called through the intrinsic', async () => {
    const factory = async function* (): AsyncGenerator<Uint8Array> {
      yield new Uint8Array(4);
    };
    Object.defineProperty(factory, 'call', { value: undefined });
    Object.defineProperty(factory, 'apply', { value: undefined });
    const s = setup();
    const upload = { declaredBytes: 4, chunks: { [Symbol.asyncIterator]: factory } };
    ok(await s.access.open(s.input({ upload })));
  });
});

describe('a close inside the done getter', () => {
  test('stops the upload before the value is read', async () => {
    const s = setup();
    const reads: Reads = { done: 0, value: 0, returns: 0 };
    let disposing: Promise<unknown> | null = null;
    const chunks = hostIterable(() => ({
      async next() {
        return {
          get done() {
            reads.done += 1;
            disposing ??= s.access.dispose();
            return false;
          },
          get value() {
            reads.value += 1;
            return new Uint8Array(4);
          },
        };
      },
      async return() {
        reads.returns += 1;
        return { done: true, value: undefined };
      },
    }));
    failed(
      await s.access.open(s.input({ upload: { declaredBytes: 4, chunks } })),
      'session-closed',
      'staging'
    );
    expect(await disposing!).toEqual({ retained: 0 });
    expect(reads).toEqual({ done: 1, value: 0, returns: 1 });
    expect(s.access.counters().uploadBytes).toBe(0);
  });
});

describe('a late host reply reaches no reader', () => {
  for (const ending of ['finish', 'return'] as const) {
    test(`a pull in flight ends at ${ending}, and its late result is never read`, async () => {
      const reads: Reads = { done: 0, value: 0, returns: 0 };
      const late = deferred();
      const chunks: AsyncIterable<Uint8Array> = {
        [Symbol.asyncIterator]: () => ({
          async next() {
            await late.promise;
            return {
              get done() {
                reads.done += 1;
                return false;
              },
              get value() {
                reads.value += 1;
                return new Uint8Array(4);
              },
            };
          },
          async return() {
            reads.returns += 1;
            return { done: true, value: undefined };
          },
        }),
      };
      const s = setup();
      let pending: Promise<unknown> | null = null;
      // A backend that gives up while a pull is in flight, as after a timeout.
      s.backend.open = async (_key, upload: BackendUpload) => {
        const iterator = upload.chunks[Symbol.asyncIterator]();
        pending = iterator.next().then(
          () => 'resolved',
          () => 'stopped'
        );
        await tick();
        if (ending === 'return') await iterator.return?.();
        return { ok: false, failure: 'busy' };
      };
      failed(await s.access.open(s.input({ upload: { declaredBytes: 4, chunks } })), 'busy');
      // The pull ended at once, before the host answered.
      expect(await pending!).toBe('stopped');
      expect(reads.returns).toBe(1);
      late.resolve();
      await tick();
      expect(reads).toEqual({ done: 0, value: 0, returns: 1 });
      expect(s.access.counters().uploadBytes).toBe(0);
    });
  }
});

describe('return ends a pull in flight', () => {
  test('a backend return stops the pending pull before the host answers', async () => {
    const late = deferred();
    const chunks: AsyncIterable<Uint8Array> = {
      [Symbol.asyncIterator]: () => ({
        async next() {
          await late.promise;
          return { done: false, value: new Uint8Array(4) };
        },
      }),
    };
    const s = setup();
    let seen: string | null = null;
    s.backend.open = async (_key, upload: BackendUpload) => {
      const iterator = upload.chunks[Symbol.asyncIterator]();
      const pending = iterator.next().then(
        () => 'resolved',
        () => 'stopped'
      );
      await tick();
      await iterator.return?.();
      // Before the facade ends the upload: only the return stopped the pull.
      seen = await Promise.race([pending, tick().then(() => 'pending')]);
      return { ok: false, failure: 'busy' };
    };
    failed(await s.access.open(s.input({ upload: { declaredBytes: 4, chunks } })), 'busy');
    expect(seen as string | null).toBe('stopped');
    late.resolve();
  });
});

describe('a throwing optional backend property', () => {
  test('an isReleased getter that throws is "no release check"', async () => {
    const s = setup();
    Object.defineProperty(s.backend, 'isReleased', {
      configurable: true,
      get() {
        throw new Error('synthetic getter fault');
      },
    });
    const { handle } = ok(await s.access.open(s.input()));
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 1, releasesConfirmed: 0 });
    ok(await s.access.read(handle, s.token, { row: 1 }));
    ok(await s.access.close(handle));
    expect(s.backend.closes).toHaveLength(1);
    s.expectSettled();
  });
});

describe('an expired session gives one close result', () => {
  for (const first of ['nothing', 'counters', 'read underway'] as const) {
    test(`after ${first}: close and read both give session-released`, async () => {
      const s = setup();
      const { handle } = ok(await s.access.open(s.input()));
      let reading: Promise<unknown> | null = null;
      if (first === 'read underway') {
        s.backend.holdRead = deferred();
        reading = s.access.read(handle, s.token, { row: 1 });
        await tick();
      }
      s.backend.releasedSessions.add(1);
      if (first === 'counters') s.access.counters();
      const closing = s.access.close(handle);
      s.backend.holdRead?.resolve();
      if (reading !== null) await reading;
      failed(await closing, 'session-released', 'admission');
      failed(await s.access.read(handle, s.token, { row: 1 }), 'session-released', 'admission');
      failed(await s.access.close(handle), 'session-released', 'admission');
      expect(s.backend.closes).toHaveLength(0);
      expect(s.access.counters()).toMatchObject({ sessionsOpen: 0, releasesConfirmed: 1 });
      s.expectSettled();
    });
  }
});
