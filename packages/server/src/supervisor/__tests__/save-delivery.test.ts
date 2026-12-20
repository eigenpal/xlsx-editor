/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Delivery of a saved copy from the save slot (server task 2.4). A real residency manager over the
// 16 KiB test layout gives the save lease; the copy is small synthetic bytes. A manual clock drives
// the deadline. No worker process, no transport.
import { describe, expect, test } from 'bun:test';
import type { SaveLease } from '../../residency/manager-types';
import type { RegionAccess } from '../../residency/storage-ledger';
import { harness, key, sha256 } from '../../residency/__tests__/doubles';
import { createManualClock } from '../../transport/clock';
import type { SavedHeader } from '../../workbook-wire/save-types';
import { type DeliveryPlan, deliverCopy } from '../save-delivery';

const CHUNK = 256;
const TIMEOUT = 5_000;
const MARK = 'PRIVATE-CELL-TEXT';
/** Synthetic file bytes that carry a marker, so a leak into an error message is visible. */
const FILE = new TextEncoder().encode(`${MARK} `.repeat(60)).subarray(0, 1000);

const CODES = new Set([
  'invalid',
  'aborted',
  'timeout',
  'revoked',
  'lease-lost',
  'released',
  'read',
  'length',
  'digest',
  'consumed',
  'concurrent',
]);

function headerOf(bytes: Uint8Array, lower: Partial<SavedHeader> = {}): SavedHeader {
  return {
    ok: true,
    revision: 2,
    caches: 'none',
    incomplete: null,
    written: 0,
    unresolved: null,
    listed: [],
    uncached: 0,
    bytes: bytes.byteLength,
    sha256: sha256(bytes),
    ...lower,
  };
}

/** A resident session that holds the save slot with `bytes` written and synced. */
async function setup(bytes: Uint8Array = FILE) {
  const h = harness();
  const active = await h.manager.activate(key(1));
  if (!active.ok) throw new Error(active.reason);
  const acquired = await h.manager.acquireSave(key(1).session, 4096);
  if (!acquired.ok) throw new Error(acquired.reason);
  const lease = acquired.value;
  for (let at = 0; at < bytes.byteLength; at += CHUNK) {
    const r = await lease.access.append(bytes.subarray(at, at + CHUNK));
    if (!r.ok) throw new Error(r.reason);
  }
  expect((await lease.access.sync()).ok).toBe(true);
  const clock = createManualClock();
  const abort = new AbortController();
  const state = { allow: true, ends: [] as boolean[] };
  const plan = (lower: Partial<DeliveryPlan> = {}): DeliveryPlan => ({
    lease,
    header: headerOf(bytes),
    ioChunkBytes: CHUNK,
    signal: abort.signal,
    clock,
    timeoutMs: TIMEOUT,
    allowed: () => state.allow,
    ended: (released) => {
      state.ends.push(released);
    },
    ...lower,
  });
  const saving = () => h.manager.inspect(key(1).session)?.saving;
  return { h, lease, clock, abort, state, plan, saving };
}

/** A lease whose reads wait for `open()`, over the real access. */
function gatedLease(lease: SaveLease) {
  let release = () => {};
  let gate = Promise.resolve();
  const real = lease.access;
  const access: RegionAccess = {
    get kind() {
      return real.kind;
    },
    get capacity() {
      return real.capacity;
    },
    get size() {
      return real.size;
    },
    get revoked() {
      return real.revoked;
    },
    append: (b) => real.append(b),
    sync: () => real.sync(),
    read: async (offset, length) => {
      await gate;
      return real.read(offset, length);
    },
  };
  return {
    lease: { access, outputBoundBytes: lease.outputBoundBytes, release: () => lease.release() },
    close() {
      gate = new Promise((r) => {
        release = r;
      });
    },
    open: () => release(),
  };
}

/** The fixed code of a rejection; it must carry no file bytes. */
async function codeOf(p: Promise<unknown>): Promise<string> {
  try {
    await p;
  } catch (e) {
    const message = (e as Error).message;
    expect(CODES.has(message)).toBe(true);
    expect(String(e)).not.toContain(MARK);
    return message;
  }
  throw new Error('expected a rejection');
}

async function collect(chunks: AsyncIterable<Uint8Array>) {
  const out: Uint8Array[] = [];
  for await (const c of chunks) out.push(c);
  return out;
}

const join = (parts: Uint8Array[]) => {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.byteLength, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.byteLength;
  }
  return out;
};

describe('a delivery gives the exact copy and releases the slot once', () => {
  test('bounded chunks, the exact bytes, one release, and the next save gets a zeroed slot', async () => {
    const s = await setup();
    const d = deliverCopy(s.plan());
    const parts = await collect(d.chunks);
    expect(parts.every((p) => p.byteLength <= CHUNK)).toBe(true);
    expect(parts).toHaveLength(Math.ceil(FILE.byteLength / CHUNK));
    expect(join(parts)).toEqual(FILE);
    expect(s.state.ends).toEqual([true]);
    expect(s.saving()).toBe(false);
    expect(s.clock.pending).toBe(0);
    await d.release();
    expect(s.state.ends).toEqual([true]);
    expect(s.h.manager.counters()).toMatchObject({ savesGranted: 1, savesReleased: 1 });
    expect(s.h.store.regionIsZero(0)).toBe(true);
    expect((await s.h.manager.acquireSave(key(1).session, 4096)).ok).toBe(true);
  });

  test('an empty copy is outside the codec range: no chunk, and the slot is released', async () => {
    const s = await setup(new Uint8Array(0));
    const d = deliverCopy(s.plan());
    expect(await codeOf(collect(d.chunks))).toBe('invalid');
    expect(s.state.ends).toEqual([true]);
    expect(s.saving()).toBe(false);
  });

  test('chunks are copies: a reader that reuses its buffer changes none of them', async () => {
    const s = await setup();
    const scratch = new Uint8Array(CHUNK);
    const real = s.lease.access;
    const access = Object.create(real) as RegionAccess;
    Object.defineProperty(access, 'read', {
      value: async (offset: number, length: number) => {
        const r = await real.read(offset, length);
        if (!r.ok) return r;
        scratch.set(r.value);
        return { ok: true, value: scratch.subarray(0, length) };
      },
    });
    for (const name of ['size', 'revoked', 'kind', 'capacity'] as const)
      Object.defineProperty(access, name, { get: () => real[name] });
    const lease = { access, outputBoundBytes: s.lease.outputBoundBytes, release: s.lease.release };
    const parts = await collect(deliverCopy(s.plan({ lease })).chunks);
    expect(join(parts)).toEqual(FILE);
  });
});

describe('the lease is released on every path, and `ended` runs once', () => {
  test('the deadline releases a delivery whose iteration never started', async () => {
    const s = await setup();
    const d = deliverCopy(s.plan());
    s.clock.advance(TIMEOUT - 1);
    expect(s.state.ends).toEqual([]);
    s.clock.advance(1);
    await Promise.resolve();
    await d.release();
    expect(s.state.ends).toEqual([true]);
    expect(s.saving()).toBe(false);
    expect(await codeOf(d.chunks[Symbol.asyncIterator]().next())).toBe('timeout');
  });

  test('the deadline during the delivery stops it before the next chunk', async () => {
    const s = await setup();
    const it = deliverCopy(s.plan()).chunks[Symbol.asyncIterator]();
    expect((await it.next()).done).toBe(false);
    s.clock.advance(TIMEOUT);
    expect(await codeOf(it.next())).toBe('timeout');
    expect(s.state.ends).toEqual([true]);
  });

  test('a release before the first next gives no byte', async () => {
    const s = await setup();
    const d = deliverCopy(s.plan());
    await d.release();
    expect(s.state.ends).toEqual([true]);
    expect(s.saving()).toBe(false);
    expect(await codeOf(d.chunks[Symbol.asyncIterator]().next())).toBe('released');
    expect(s.clock.pending).toBe(0);
  });

  test('an early return releases the slot, and the iteration then ends', async () => {
    const s = await setup();
    const d = deliverCopy(s.plan());
    for await (const chunk of d.chunks) {
      expect(chunk.byteLength).toBe(CHUNK);
      break;
    }
    expect(s.state.ends).toEqual([true]);
    expect(s.saving()).toBe(false);
  });

  test('a return while a read runs releases at once, and the read gives no byte', async () => {
    const s = await setup();
    const g = gatedLease(s.lease);
    const it = deliverCopy(s.plan({ lease: g.lease })).chunks[Symbol.asyncIterator]();
    g.close();
    const pending = it.next();
    await it.return?.();
    expect(s.state.ends).toEqual([true]);
    expect(s.saving()).toBe(false);
    g.open();
    expect(await pending).toEqual({ done: true, value: undefined });
  });

  test('a read that never settles cannot hold the slot past the deadline', async () => {
    const s = await setup();
    const g = gatedLease(s.lease);
    const it = deliverCopy(s.plan({ lease: g.lease })).chunks[Symbol.asyncIterator]();
    g.close();
    const pending = it.next();
    s.clock.advance(TIMEOUT);
    await Promise.resolve();
    await new Promise((r) => setTimeout(r, 0));
    expect(s.state.ends).toEqual([true]);
    expect(s.saving()).toBe(false);
    g.open();
    expect(await codeOf(pending)).toBe('timeout');
  });

  test('a read that throws at once is a read fault', async () => {
    const s = await setup();
    const real = s.lease.access;
    const access = Object.create(real) as RegionAccess;
    Object.defineProperty(access, 'read', {
      value: () => {
        throw new Error(MARK);
      },
    });
    for (const name of ['size', 'revoked', 'kind', 'capacity'] as const)
      Object.defineProperty(access, name, { get: () => real[name] });
    const lease = { access, outputBoundBytes: s.lease.outputBoundBytes, release: s.lease.release };
    const it = deliverCopy(s.plan({ lease })).chunks[Symbol.asyncIterator]();
    expect(await codeOf(it.next())).toBe('read');
    expect(s.state.ends).toEqual([true]);
  });

  test('an abort during a read rejects without the chunk and releases', async () => {
    const s = await setup();
    const g = gatedLease(s.lease);
    const it = deliverCopy(s.plan({ lease: g.lease })).chunks[Symbol.asyncIterator]();
    g.close();
    const pending = it.next();
    s.abort.abort();
    g.open();
    expect(await codeOf(pending)).toBe('aborted');
    expect(s.state.ends).toEqual([true]);
    expect(s.saving()).toBe(false);
  });

  test('an abort with no read pending releases the slot without the consumer', async () => {
    const s = await setup();
    const d = deliverCopy(s.plan());
    s.abort.abort();
    await d.release();
    expect(s.state.ends).toEqual([true]);
    expect(s.h.manager.counters()).toMatchObject({ savesReleased: 1 });
    expect(s.clock.pending).toBe(0);
    expect(await codeOf(d.chunks[Symbol.asyncIterator]().next())).toBe('aborted');
  });

  test('an abort before the call releases at once', async () => {
    const s = await setup();
    s.abort.abort();
    const d = deliverCopy(s.plan());
    expect(await codeOf(d.chunks[Symbol.asyncIterator]().next())).toBe('aborted');
    expect(s.state.ends).toEqual([true]);
    expect(s.clock.pending).toBe(0);
  });

  test('a callback that throws changes nothing', async () => {
    const s = await setup();
    let calls = 0;
    const d = deliverCopy(
      s.plan({
        ended: () => {
          calls++;
          throw new Error('owner');
        },
      })
    );
    expect(join(await collect(d.chunks))).toEqual(FILE);
    await d.release();
    expect(calls).toBe(1);
  });
});

describe('authority: no byte leaves after a revocation or a lease loss', () => {
  test('a grant revoked before the first chunk gives no byte and reads nothing', async () => {
    const s = await setup();
    const real = s.lease.access;
    let reads = 0;
    const access = Object.create(real) as RegionAccess;
    Object.defineProperty(access, 'read', {
      value: (offset: number, length: number) => {
        reads++;
        return real.read(offset, length);
      },
    });
    for (const name of ['size', 'revoked', 'kind', 'capacity'] as const)
      Object.defineProperty(access, name, { get: () => real[name] });
    const lease = { access, outputBoundBytes: s.lease.outputBoundBytes, release: s.lease.release };
    s.state.allow = false;
    const d = deliverCopy(s.plan({ lease }));
    expect(await codeOf(d.chunks[Symbol.asyncIterator]().next())).toBe('revoked');
    expect(reads).toBe(0);
    expect(s.state.ends).toEqual([true]);
  });

  test('a grant revoked during a read withholds that chunk', async () => {
    const s = await setup();
    const g = gatedLease(s.lease);
    const it = deliverCopy(s.plan({ lease: g.lease })).chunks[Symbol.asyncIterator]();
    expect((await it.next()).done).toBe(false);
    g.close();
    const pending = it.next();
    s.state.allow = false;
    g.open();
    expect(await codeOf(pending)).toBe('revoked');
    expect(await codeOf(it.next())).toBe('revoked');
    expect(s.state.ends).toEqual([true]);
  });

  test('a grant check that throws is a revocation', async () => {
    const s = await setup();
    const d = deliverCopy(
      s.plan({
        allowed: () => {
          throw new Error('authority store down');
        },
      })
    );
    expect(await codeOf(d.chunks[Symbol.asyncIterator]().next())).toBe('revoked');
  });

  test('a grant revoked while the lease is released withholds the last chunk', async () => {
    const s = await setup();
    const lease: SaveLease = {
      access: s.lease.access,
      outputBoundBytes: s.lease.outputBoundBytes,
      release: async () => {
        s.state.allow = false;
        return s.lease.release();
      },
    };
    const it = deliverCopy(s.plan({ lease })).chunks[Symbol.asyncIterator]();
    let received = 0;
    for (;;) {
      const step = it.next();
      if (received + CHUNK >= FILE.byteLength) {
        expect(await codeOf(step)).toBe('revoked');
        break;
      }
      const r = await step;
      received += (r.value as Uint8Array).byteLength;
    }
    expect(await codeOf(it.next())).toBe('revoked');
    expect(s.state.ends).toEqual([true]);
  });

  /** Reads to the last chunk; `change` runs inside the lease release. */
  async function lastChunk(change: (s: Awaited<ReturnType<typeof setup>>) => Promise<unknown>) {
    const s = await setup();
    const lease: SaveLease = {
      access: s.lease.access,
      outputBoundBytes: s.lease.outputBoundBytes,
      release: async () => {
        const r = await s.lease.release();
        const again = await change(s);
        return (again ?? r) as Awaited<ReturnType<SaveLease['release']>>;
      },
    };
    const it = deliverCopy(s.plan({ lease })).chunks[Symbol.asyncIterator]();
    for (let at = 0; at + CHUNK < FILE.byteLength; at += CHUNK)
      expect((await it.next()).done).toBe(false);
    return { s, last: it.next(), it };
  }

  test('an abort while the lease is released withholds the last chunk', async () => {
    const { s, last, it } = await lastChunk(async (x) => x.abort.abort());
    expect(await codeOf(last)).toBe('aborted');
    expect(await codeOf(it.next())).toBe('aborted');
    expect(s.state.ends).toEqual([true]);
  });

  test('a release that fails withholds the last chunk and reports it', async () => {
    // The second release of the real lease is refused `stale-lease`, as after a lost grant.
    const { s, last, it } = await lastChunk((x) => x.lease.release());
    expect(await codeOf(last)).toBe('lease-lost');
    expect(await codeOf(it.next())).toBe('lease-lost');
    expect(s.state.ends).toEqual([false]);
    expect(s.saving()).toBe(false);
  });

  test('a worker loss revokes the lease: the delivery stops and reports the failed release', async () => {
    const s = await setup();
    const it = deliverCopy(s.plan()).chunks[Symbol.asyncIterator]();
    expect((await it.next()).done).toBe(false);
    const lost = await s.h.manager.reportWorkerLost(key(1).session, {
      launch: s.h.hooks.launchOf(key(1).session),
      reclaimed: true,
      revision: 2,
    });
    expect(lost.ok).toBe(true);
    expect(await codeOf(it.next())).toBe('lease-lost');
    expect(s.state.ends).toEqual([false]);
    expect(s.h.store.regionIsZero(0)).toBe(true);
  });
});

describe('integrity: the exact length and digest, or no last chunk', () => {
  test('a digest mismatch withholds the last chunk', async () => {
    const s = await setup();
    const other = Uint8Array.from(FILE);
    other[other.length - 1] ^= 1;
    const d = deliverCopy(s.plan({ header: headerOf(FILE, { sha256: sha256(other) }) }));
    const it = d.chunks[Symbol.asyncIterator]();
    const parts: Uint8Array[] = [];
    let code = '';
    for (;;) {
      try {
        const r = await it.next();
        if (r.done) break;
        parts.push(r.value);
      } catch (e) {
        code = (e as Error).message;
        break;
      }
    }
    expect(code).toBe('digest');
    expect(join(parts).byteLength).toBe(FILE.byteLength - (FILE.byteLength % CHUNK || CHUNK));
    expect(s.state.ends).toEqual([true]);
  });

  test('a slot that holds more or fewer bytes than the header gives no byte', async () => {
    for (const bytes of [FILE.byteLength - 1, FILE.byteLength + 1]) {
      const s = await setup();
      const d = deliverCopy(s.plan({ header: headerOf(FILE, { bytes }) }));
      expect(await codeOf(d.chunks[Symbol.asyncIterator]().next())).toBe('length');
      expect(s.state.ends).toEqual([true]);
    }
  });

  const invalid: [string, Partial<DeliveryPlan> | ((h: SavedHeader) => SavedHeader)][] = [
    ['a digest that is not hex', (h) => ({ ...h, sha256: 'Z'.repeat(64) })],
    ['a negative length', (h) => ({ ...h, bytes: -1 })],
    ['a zero length', (h) => ({ ...h, bytes: 0 })],
    ['a shape outside the codec rules', (h) => ({ ...h, incomplete: false })],
    ['a length above the slot bound', (h) => ({ ...h, bytes: 4097 })],
    ['a refused header', (h) => ({ ...h, ok: false }) as unknown as SavedHeader],
    ['a zero chunk size', { ioChunkBytes: 0 }],
    ['a zero deadline', { timeoutMs: 0 }],
    ['an infinite deadline', { timeoutMs: Number.POSITIVE_INFINITY }],
  ];
  for (const [name, change] of invalid)
    test(`${name} is refused and the slot released`, async () => {
      const s = await setup();
      const base = s.plan();
      const plan =
        typeof change === 'function'
          ? { ...base, header: change(base.header) }
          : { ...base, ...change };
      const d = deliverCopy(plan);
      expect(await codeOf(d.chunks[Symbol.asyncIterator]().next())).toBe('invalid');
      expect(s.state.ends).toEqual([true]);
      expect(s.saving()).toBe(false);
      expect(s.clock.pending).toBe(0);
    });
});

describe('one consumer, one read at a time', () => {
  test('a second iteration gives no byte and ends the delivery', async () => {
    const s = await setup();
    const d = deliverCopy(s.plan());
    const first = d.chunks[Symbol.asyncIterator]();
    const second = d.chunks[Symbol.asyncIterator]();
    expect(await codeOf(second.next())).toBe('consumed');
    expect(await codeOf(first.next())).toBe('consumed');
    await d.release();
    expect(s.state.ends).toEqual([true]);
  });

  test('a concurrent next refuses both reads and releases once', async () => {
    const s = await setup();
    const it = deliverCopy(s.plan()).chunks[Symbol.asyncIterator]();
    const a = it.next();
    const b = it.next();
    expect(await codeOf(b)).toBe('concurrent');
    expect(await codeOf(a)).toBe('concurrent');
    expect(s.state.ends).toEqual([true]);
    expect(s.saving()).toBe(false);
  });

  test('a concurrent next while the last chunk waits for its release refuses both reads', async () => {
    const s = await setup();
    let open = () => {};
    let releasing = false;
    const gate = new Promise<void>((resolve) => {
      open = resolve;
    });
    const lease: SaveLease = {
      access: s.lease.access,
      outputBoundBytes: s.lease.outputBoundBytes,
      release: async () => {
        releasing = true;
        await gate;
        return s.lease.release();
      },
    };
    const it = deliverCopy(s.plan({ lease })).chunks[Symbol.asyncIterator]();
    for (let n = Math.ceil(FILE.byteLength / CHUNK) - 1; n > 0; n--)
      expect((await it.next()).done).toBe(false);
    const last = it.next();
    while (!releasing) await new Promise<void>((resolve) => setImmediate(resolve));
    const second = it.next();
    open();
    expect(await codeOf(second)).toBe('concurrent');
    expect(await codeOf(last)).toBe('concurrent');
    expect(s.state.ends).toEqual([true]);
    expect(s.saving()).toBe(false);
  });
});
