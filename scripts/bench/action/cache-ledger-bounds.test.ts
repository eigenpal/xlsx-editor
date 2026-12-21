// The bounds of the reference cache ledger (`cache-ledger.ts`): hidden key storage, unknown
// forms, reader holds, holds of superseded builds, primitive key maps, build slots and joins.
// Each check has a control that passes the same path with a bounded input.

import { describe, expect, test } from 'bun:test';
import {
  chargeOf,
  createCacheLedger,
  LEDGER_LIMITS,
  readerBytes,
  UNIDENTIFIED_INPUT,
  type Charge,
} from './cache-ledger.ts';
import { createActionCollector, type ActionCollector } from './collector.ts';
import { checkReport } from './reconcile.ts';
import type { ActionReport } from './schema.ts';
import { RUN } from './test-support.ts';

const owner = 'layout' as const;
const read = 'layout.test-cache';
const MiB = 1024 * 1024;

const setup = <K = unknown, V = unknown>(
  limits: { entries?: number; bytes?: number; charge?: (v: V) => Charge } = {}
) => {
  const c = createActionCollector({ run: RUN });
  const ledger = createCacheLedger<K, V>({
    owner,
    read,
    collector: c,
    limitEntries: limits.entries ?? 8,
    limitBytes: limits.bytes ?? 4096,
    ...(limits.charge ? { charge: limits.charge } : {}),
  });
  const a = c.startAction('grid.commit');
  const s = c.openSpan(a, { owner, caller: 'layout.window', phase: 'layout' });
  return { c, ledger, a, s };
};

const finish = (c: ActionCollector, a: number): ActionReport => {
  for (const s of c.openSpans()) c.closeSpan(s);
  c.endAction(a, 'completed');
  const r = c.report();
  expect(checkReport(r)).toEqual({ ok: true, errors: [] });
  return r;
};

const collectable = async (ref: WeakRef<object>) => {
  for (let i = 0; i < 8 && ref.deref(); i += 1) {
    Bun.gc(true);
    await Bun.sleep(0);
  }
  return ref.deref() === undefined;
};

describe('the structural charge reads every own property and refuses unknown forms', () => {
  test('a buffer under a symbol or a nonenumerable key is charged; the bare key is the control', () => {
    const payload = new ArrayBuffer(4 * MiB);
    const bySymbol = { [Symbol('storage')]: payload };
    const hidden = Object.defineProperty({}, 'stored', { value: payload });
    for (const key of [bySymbol, hidden]) {
      const c = chargeOf(key);
      expect(c.complete).toBe(true);
      expect(c.own + [...c.shared.values()].reduce((x, y) => x + y, 0)).toBeGreaterThan(4 * MiB);
    }
    expect(chargeOf({}).shared.size).toBe(0);
  });

  test('a key with hidden storage is never admitted under a 4 KiB limit; a small key is', () => {
    const { c, ledger, a, s } = setup();
    let ref: WeakRef<object> | undefined;
    (() => {
      const key = { [Symbol('storage')]: new ArrayBuffer(4 * MiB) };
      ref = new WeakRef(key);
      expect(ledger.get(key, { span: s, generation: 1, build: () => 42 })).toBe(42);
    })();
    expect([ledger.entries, ledger.retainedBytes, ledger.refusedAdmissions]).toEqual([0, 0, 1]);
    const control = { [Symbol('small')]: 1 };
    ledger.get(control, { span: s, generation: 1, build: () => 42 });
    expect([ledger.entries, ledger.refusedAdmissions]).toEqual([1, 1]);
    finish(c, a);
    return collectable(ref!).then((gone) => expect(gone).toBe(true));
  });

  test('accessors, proxies, weak maps, registries, promises and class instances are incomplete', () => {
    let calls = 0;
    const big = new ArrayBuffer(MiB);
    const getter = {
      get bytes() {
        calls += 1;
        return big;
      },
    };
    const proxy = new Proxy(
      {},
      {
        ownKeys() {
          calls += 1;
          return [];
        },
        getPrototypeOf() {
          calls += 1;
          return Object.prototype;
        },
      }
    );
    const weak = new WeakMap([[getter, big]]);
    const registry = new FinalizationRegistry(() => {});
    registry.register(getter, big);
    const disguised = Object.setPrototypeOf(new FinalizationRegistry(() => {}), Object.prototype);
    const disguisedMap = Object.setPrototypeOf(new Map([[1, big]]), Object.prototype);
    class Holder {
      constructor(readonly data: ArrayBuffer) {}
    }
    const values = [
      getter,
      proxy,
      weak,
      new WeakSet([getter]),
      registry,
      disguised,
      disguisedMap,
      Promise.resolve(big),
      new Holder(big),
      Object.create({ inherited: big }),
      Object.defineProperty([], 0, { get: () => big }),
    ];
    for (const v of values) expect(chargeOf(v).complete).toBe(false);
    expect(calls).toBe(0);
    // Controls: the same storage in the known forms is complete and charged.
    for (const v of [{ bytes: big }, new Map([[1, big]]), [big], new WeakRef(getter)])
      expect(chargeOf(v).complete).toBe(true);
  });

  test('a container past the node budget is incomplete before its loop; a small one is complete', () => {
    // A small budget keeps a regression cheap: no container here holds more than 8,193 slots.
    const BUDGET = 8192;
    const sparse: unknown[] = [];
    sparse.length = BUDGET + 1;
    expect(chargeOf(sparse, BUDGET).complete).toBe(false);
    expect(chargeOf(new Uint8Array(BUDGET + 1), BUDGET).complete).toBe(false);
    const wide = new Map(Array.from({ length: BUDGET / 2 + 1 }, (_, i) => [i, i]));
    expect(chargeOf(wide, BUDGET).complete).toBe(false);
    expect(
      chargeOf(new Set(Array.from({ length: BUDGET + 1 }, (_, i) => i)), BUDGET).complete
    ).toBe(false);
    // Controls: the same forms within the budget are complete.
    sparse.length = 8;
    expect(chargeOf(sparse, BUDGET).complete).toBe(true);
    expect(chargeOf(new Uint8Array(BUDGET - 2), BUDGET).complete).toBe(true);
    expect(chargeOf(new Map([[1, 2]]), BUDGET).complete).toBe(true);
    // A budget never rises above the default, and an invalid one proves nothing.
    expect(chargeOf(new Uint8Array(BUDGET), Infinity).complete).toBe(false);
    expect(chargeOf(1, Number.NaN).complete).toBe(false);
    // An `ArrayBuffer` is one node, charged in full.
    expect([...chargeOf(new ArrayBuffer(4 * MiB), 4).shared.values()]).toEqual([4 * MiB]);
    // A small view with a hidden named property is charged with it.
    const view = Object.defineProperty(new Uint8Array(8), 'extra', { value: new ArrayBuffer(MiB) });
    expect(chargeOf(view).shared.size).toBe(2);
  });

  test('a bigint or a symbol description of unbounded size is charged or refused', () => {
    expect(chargeOf(2n ** 4096n).complete).toBe(false);
    expect(chargeOf(Symbol('x'.repeat(MiB))).own).toBeGreaterThan(2 * MiB);
    expect(chargeOf(12n).complete).toBe(true);
  });
});

describe('reader holds are bounded and charged', () => {
  test('a reader identity over the limit is refused on a miss, a hit and a join', async () => {
    const { c, ledger, a, s } = setup();
    const long = 'x'.repeat(LEDGER_LIMITS.readerChars + 1);
    const build = () => 42;
    expect(ledger.get('k', { span: s, generation: 1, reader: long, build })).toBeUndefined();
    ledger.get('k', { span: s, generation: 1, build });
    const before = ledger.retainedBytes;
    expect(ledger.get('k', { span: s, generation: 1, reader: long, build })).toBeUndefined();
    const p = Promise.withResolvers<number>();
    const miss = ledger.get('j', { span: s, generation: 1, build: () => p.promise });
    expect(ledger.get('j', { span: s, generation: 1, reader: long, build })).toBeUndefined();
    p.resolve(1);
    await miss;
    expect([ledger.readers('k'), ledger.readers('j')]).toEqual([0, 0]);
    expect(ledger.retainedBytes - before).toBe(chargeOf('j').own + chargeOf(1).own);
    const r = finish(c, a);
    expect(r.caches[0]).toMatchObject({ requests: 5, refusals: 3, misses: 2 });
    for (const e of r.cache.filter((x) => x.outcome === 'refusal'))
      expect(e.input).toBe(UNIDENTIFIED_INPUT);
  });

  test('a hold on a hit is charged and its release returns the bytes', () => {
    const { c, ledger, a, s } = setup();
    const reader = 'r'.repeat(LEDGER_LIMITS.readerChars);
    ledger.get('k', { span: s, generation: 1, build: () => 1 });
    const base = ledger.retainedBytes;
    ledger.get('k', { span: s, generation: 1, reader, build: () => 1 });
    expect(ledger.retainedBytes - base).toBe(readerBytes(reader));
    ledger.release('k', reader);
    expect([ledger.retainedBytes, ledger.readers('k')]).toEqual([base, 0]);
    const r = finish(c, a);
    expect(r.caches[0]!.chargedBytes - r.caches[0]!.releasedBytes).toBe(base);
  });

  test('a hold past the reader limit or the byte limit is refused; the limit itself is held', () => {
    const { c, ledger, a, s } = setup({ bytes: 1 << 20 });
    ledger.get('k', { span: s, generation: 1, build: () => 1 });
    for (let i = 0; i < LEDGER_LIMITS.readers; i += 1)
      expect(ledger.get('k', { span: s, generation: 1, reader: `r${i}`, build: () => 1 })).toBe(1);
    expect(ledger.get('k', { span: s, generation: 1, reader: 'extra', build: () => 1 })).toBe(
      undefined
    );
    expect(ledger.readers('k')).toBe(LEDGER_LIMITS.readers);
    finish(c, a);
    const tight = setup({ bytes: chargeOf('k').own + chargeOf(1).own + readerBytes('a') });
    tight.ledger.get('k', { span: tight.s, generation: 1, reader: 'a', build: () => 1 });
    expect(tight.ledger.readers('k')).toBe(1);
    expect(
      tight.ledger.get('k', { span: tight.s, generation: 1, reader: 'b', build: () => 1 })
    ).toBeUndefined();
    finish(tight.c, tight.a);
  });
});

describe('holds belong to the build that they joined', () => {
  test('a join of a dropped build never holds the replacement entry', async () => {
    const { c, ledger, a, s } = setup();
    const p = Promise.withResolvers<string>();
    const first = ledger.get('k', { span: s, generation: 1, build: () => p.promise });
    const joined = ledger.get('k', { span: s, generation: 1, reader: 'stale', build: () => 'x' });
    expect(ledger.readers('k')).toBe(1);
    expect(ledger.invalidate('k', 'permission')).toBe(true);
    expect(ledger.get('k', { span: s, generation: 1, reader: 'new', build: () => 'new' })).toBe(
      'new'
    );
    p.resolve('old');
    expect([await first, await joined]).toEqual(['old', 'old']);
    expect(ledger.readers('k')).toBe(1);
    ledger.release('k', 'new');
    expect(ledger.readers('k')).toBe(0);
    finish(c, a);
  });

  test('holds released during the build are gone after admission; kept holds are the control', async () => {
    const run = async (releaseEarly: boolean) => {
      const { c, ledger, a, s } = setup();
      const p = Promise.withResolvers<string>();
      const miss = ledger.get('k', {
        span: s,
        generation: 1,
        reader: 'outer',
        build: () => p.promise,
      });
      const join = ledger.get('k', { span: s, generation: 1, reader: 'inner', build: () => 'x' });
      if (releaseEarly) {
        ledger.release('k', 'outer');
        ledger.release('k', 'inner');
      }
      p.resolve('v');
      await Promise.all([miss, join]);
      const held = ledger.readers('k');
      const bytes = ledger.retainedBytes;
      finish(c, a);
      return { held, bytes };
    };
    const released = await run(true);
    const kept = await run(false);
    expect([released.held, kept.held]).toEqual([0, 2]);
    expect(kept.bytes - released.bytes).toBe(readerBytes('outer') + readerBytes('inner'));
  });

  test('the joins of one build are bounded', async () => {
    const { c, ledger, a, s } = setup();
    const p = Promise.withResolvers<number>();
    const waits = [ledger.get('k', { span: s, generation: 1, build: () => p.promise })];
    for (let i = 0; i < LEDGER_LIMITS.joins; i += 1)
      waits.push(ledger.get('k', { span: s, generation: 1, build: () => 0 }));
    expect(ledger.get('k', { span: s, generation: 1, build: () => 0 })).toBeUndefined();
    p.resolve(1);
    expect(new Set(await Promise.all(waits))).toEqual(new Set([1]));
    expect(finish(c, a).caches[0]).toMatchObject({ joins: LEDGER_LIMITS.joins, refusals: 1 });
  });
});

describe('the maps that the ledger keeps are bounded', () => {
  test('undefined is a key that can be evicted', () => {
    const { c, ledger, a, s } = setup({ entries: 1 });
    ledger.get(undefined, { span: s, generation: 1, build: () => 0 });
    expect(ledger.get(1, { span: s, generation: 1, build: () => 1 })).toBe(1);
    expect(ledger.get(1, { span: s, generation: 1, build: () => 2 })).toBe(1);
    expect([ledger.entries, ledger.refusedAdmissions]).toEqual([1, 0]);
    expect(finish(c, a).caches[0]).toMatchObject({ evicted: 1, hits: 1 });
  });

  test('a symbol or an overlong string key is refused and never retained; a short key is held', async () => {
    const { c, ledger, a, s } = setup();
    // The library types do not admit a symbol in a weak reference; the runtime does.
    let ref: WeakRef<object> | undefined;
    (() => {
      const key = Symbol('key');
      ref = new WeakRef(key as unknown as object);
      expect(ledger.get(key, { span: s, generation: 1, build: () => 1 })).toBeUndefined();
    })();
    const long = 'k'.repeat(LEDGER_LIMITS.keyChars + 1);
    expect(ledger.get(long, { span: s, generation: 1, build: () => 1 })).toBeUndefined();
    expect(ledger.get(long.slice(1), { span: s, generation: 1, build: () => 1 })).toBe(1);
    expect(await collectable(ref!)).toBe(true);
    expect(finish(c, a).caches[0]).toMatchObject({ refusals: 2, misses: 1, entries: 1 });
  });

  test('primitive inputs and drop reasons stop at their limit and never claim a cold miss', () => {
    const { c, ledger, a, s } = setup({ entries: 1, bytes: 1 << 20 });
    const n = LEDGER_LIMITS.primitiveKeys + 10;
    for (let i = 0; i < n; i += 1) ledger.get(`k${i}`, { span: s, generation: 1, build: () => i });
    // The first key was evicted, then its reason forgotten: the miss names missing proof.
    ledger.get('k0', { span: s, generation: 1, build: () => 0 });
    ledger.get('fresh', { span: s, generation: 1, build: () => 0 });
    const r = finish(c, a);
    const inputs = r.cache.map((e) => e.input);
    expect(new Set(inputs).size).toBe(LEDGER_LIMITS.primitiveKeys + 1);
    expect(inputs.at(-1)).toBe(UNIDENTIFIED_INPUT);
    expect(r.cache.at(-2)!.reason).toBe('missing-proof');
    expect(r.cache[1]!.reason).toBe('cold');
    ledger.dispose();
  });

  test('a request after close stores no key: its input is unidentified', () => {
    const { c, ledger, a, s } = setup();
    ledger.get('k', { span: s, generation: 1, build: () => 1 });
    ledger.dispose();
    ledger.get('late', { span: s, generation: 1, build: () => 1 });
    expect(finish(c, a).cache.at(-1)).toMatchObject({
      outcome: 'refusal',
      input: UNIDENTIFIED_INPUT,
    });
  });

  test('builds that own admission are bounded; the extra misses are served and refused', async () => {
    const { c, ledger, a, s } = setup({ entries: 1000, bytes: 1 << 24 });
    const n = LEDGER_LIMITS.pending + 3;
    const gates = Array.from({ length: n }, () => Promise.withResolvers<number>());
    const out = gates.map((g, i) =>
      ledger.get(i, { span: s, generation: 1, build: () => g.promise })
    );
    gates.forEach((g, i) => g.resolve(i));
    expect(await Promise.all(out)).toEqual(gates.map((_, i) => i));
    expect([ledger.entries, ledger.refusedAdmissions]).toEqual([LEDGER_LIMITS.pending, 3]);
    finish(c, a);
  });

  test('a lost visit identity leaves the split unknown; bounded identities are the control', () => {
    const run = (items: readonly unknown[]) => {
      const { c, ledger, a, s } = setup({ bytes: 1 << 20 });
      const walk = () => items;
      ledger.get('k', { span: s, generation: 1, build: () => 1, walk });
      ledger.get('k', { span: s, generation: 1, build: () => 1, walk });
      return finish(c, a).caches[0]!;
    };
    for (const lost of ['w'.repeat(LEDGER_LIMITS.keyChars + 1), Symbol('item')])
      expect(run([lost, lost])).toMatchObject({ visits: 4, distinctVisits: 0, repeatVisits: 0 });
    expect(run(['short', 'short'])).toMatchObject({
      visits: 4,
      distinctVisits: 1,
      repeatVisits: 3,
    });
  });
});

describe('admission charges the key as it is, and holds fit the byte limit', () => {
  test('a key that grows during a synchronous or a pending build is charged at admission', async () => {
    const run = async (mode: 'none' | 'sync' | 'async') => {
      const { c, ledger, a, s } = setup<Record<string, unknown>, number>({ bytes: 128 });
      const key: Record<string, unknown> = {};
      const grow = () => (key.payload = new ArrayBuffer(512));
      if (mode === 'async') {
        const gate = Promise.withResolvers<number>();
        const out = ledger.get(key, { span: s, generation: 1, build: () => gate.promise });
        grow();
        gate.resolve(42);
        await out;
      } else
        ledger.get(key, {
          span: s,
          generation: 1,
          build: () => {
            if (mode === 'sync') grow();
            return 42;
          },
        });
      const out = [ledger.entries, ledger.refusedAdmissions];
      finish(c, a);
      return out;
    };
    expect(await run('sync')).toEqual([0, 1]);
    expect(await run('async')).toEqual([0, 1]);
    expect(await run('none')).toEqual([1, 0]);
  });

  test('the holds of a build in flight never exceed the byte limit with its key', async () => {
    const { c, ledger, a, s } = setup({ bytes: 128 });
    const gate = Promise.withResolvers<number>();
    const out = [
      ledger.get('key', { span: s, generation: 1, reader: '1', build: () => gate.promise }),
    ];
    for (let i = 2; i < 12; i += 1)
      out.push(ledger.get('key', { span: s, generation: 1, reader: String(i), build: () => 0 }));
    expect(ledger.readers('key')).toBe(1);
    expect(out.filter((x) => x === undefined)).toHaveLength(10);
    gate.resolve(42);
    await Promise.all(out);
    expect([ledger.entries, ledger.readers('key'), ledger.refusedAdmissions]).toEqual([1, 1, 0]);
    expect(ledger.retainedBytes).toBe(chargeOf('key').own + chargeOf(42).own + readerBytes('1'));
    // A miss whose own hold cannot fit with its key is refused before its build.
    let builds = 0;
    const wide = 'w'.repeat(LEDGER_LIMITS.readerChars);
    expect(
      ledger.get('other', { span: s, generation: 1, reader: wide, build: () => ++builds })
    ).toBeUndefined();
    expect(builds).toBe(0);
    expect(finish(c, a).caches[0]).toMatchObject({ refusals: 11, joins: 0, misses: 1 });
  });
});

describe('each request carries the bytes that it charged and released', () => {
  test('misses carry admission and eviction; a hit without a new hold carries none', async () => {
    const { c, ledger, a, s } = setup({ entries: 1, bytes: 128 });
    const records: Record<string, unknown>[] = [];
    const record = c.cacheRequest.bind(c);
    c.cacheRequest = (span, req) => {
      records.push({ ...req });
      record(span, req);
    };
    const first = chargeOf('key').own + chargeOf(42).own;
    const second = chargeOf('new').own + chargeOf(42).own;
    ledger.get('key', { span: s, generation: 1, build: () => 42 });
    ledger.get('key', { span: s, generation: 1, build: () => 42 });
    ledger.get('key', { span: s, generation: 1, reader: 'r', build: () => 42 });
    const gate = Promise.withResolvers<number>();
    const miss = ledger.get('new', { span: s, generation: 1, build: () => gate.promise });
    const join = ledger.get('new', { span: s, generation: 1, build: () => 0 });
    gate.resolve(42);
    await Promise.all([miss, join]);
    const charges = records.map((r) => [r.outcome, r.chargedBytes, r.releasedBytes]);
    expect(charges).toEqual([
      ['miss', first, 0],
      ['hit', undefined, undefined],
      ['hit', readerBytes('r'), 0],
      ['miss', second, first + readerBytes('r')],
      ['join', undefined, undefined],
    ]);
    expect(records.map((r) => r.chargeMethod)).toEqual([
      'structural-v1',
      undefined,
      'structural-v1',
      'structural-v1',
      undefined,
    ]);
    finish(c, a);
  });

  test('a generation change that releases the old entry names the method without admission', () => {
    const { c, ledger, a, s } = setup({ bytes: 128 });
    const records: Record<string, unknown>[] = [];
    const record = c.cacheRequest.bind(c);
    c.cacheRequest = (span, req) => {
      records.push({ ...req });
      record(span, req);
    };
    ledger.get('key', { span: s, generation: 1, build: () => 42 });
    const old = ledger.retainedBytes;
    // An oversized replacement is served and never admitted; a throwing one fails with its error.
    expect(
      ledger.get('key', { span: s, generation: 2, build: () => 'x'.repeat(200) })
    ).toHaveLength(200);
    ledger.get('key', { span: s, generation: 3, build: () => 42 });
    expect(() =>
      ledger.get('key', {
        span: s,
        generation: 4,
        build: () => {
          throw new Error('build failed');
        },
      })
    ).toThrow('build failed');
    const charges = records.map((r) => [r.chargedBytes, r.releasedBytes, r.chargeMethod]);
    expect(charges).toEqual([
      [old, 0, 'structural-v1'],
      [0, old, 'structural-v1'],
      [old, 0, 'structural-v1'],
      [0, old, 'structural-v1'],
    ]);
    expect([ledger.entries, ledger.retainedBytes, ledger.refusedAdmissions]).toEqual([0, 0, 1]);
    finish(c, a);
  });
});

describe('estimates run no ledger call', () => {
  test('a charge that calls the ledger proves nothing; the request still counts once', () => {
    let inner: unknown;
    const { c, ledger, a, s } = setup<string, number>({
      bytes: 1 << 20,
      charge: (v) => {
        try {
          ledger.get('other', { span: s, generation: 1, build: () => 0 });
        } catch (error) {
          inner = error;
        }
        return chargeOf(v);
      },
    });
    expect(ledger.get('k', { span: s, generation: 1, build: () => 1 })).toBe(1);
    expect(String(inner)).toContain('called its cache ledger');
    // The estimate caught the error and returned a proven charge: admission still holds.
    expect([ledger.entries, ledger.refusedAdmissions]).toEqual([1, 0]);
    expect(finish(c, a).caches[0]).toMatchObject({ requests: 1, misses: 1 });
  });

  test('a charge that throws refuses admission; the request still counts once', () => {
    const { c, ledger, a, s } = setup<string, number>({
      charge: () => {
        throw new Error('estimate failed');
      },
    });
    expect(ledger.get('k', { span: s, generation: 1, build: () => 1 })).toBe(1);
    expect([ledger.entries, ledger.refusedAdmissions]).toEqual([0, 1]);
    expect(finish(c, a).caches[0]).toMatchObject({ requests: 1, misses: 1, admitted: 0 });
  });
});
