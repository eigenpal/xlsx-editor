// The bounded collector (`collector.ts`): event and byte limits, loss accounting, disposal, input
// identities that retain nothing, lifecycle pairing, and work of a cancelled action that ends
// during the next action (spec, "A late response").

import { describe, expect, test } from 'bun:test';
import { createActionCollector, DROPPED, type CollectorOptions } from './collector.ts';
import { checkReport } from './reconcile.ts';
import { RUN } from './test-support.ts';

const fresh = (opts: Omit<CollectorOptions, 'run' | 'clock'> = {}) => {
  let t = 0;
  return createActionCollector({ run: RUN, clock: () => (t += 1), ...opts });
};

describe('bounded recording', () => {
  test('past its event limit, a collector counts the loss and marks the report incomplete', () => {
    const c = fresh({ maxEvents: 4 });
    const a = c.startAction('grid.commit');
    const s = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    for (let i = 0; i < 10; i += 1) c.work(s, 'cells', 'cell', 1, { read: 'store.sheet-index' });
    c.closeSpan(s);
    c.endAction(a, 'completed');
    const r = c.report();
    expect(r.work.length).toBeLessThanOrEqual(4);
    expect(r.loss.events).toBeGreaterThan(0);
    expect(r.complete).toBe(false);
    expect(r.gaps).toContain('lost-event');
    // An incomplete report is consistent: its loss explains its sequence gaps.
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
  });

  test('the fixed cache summaries keep counting after a loss', () => {
    const c = fresh({ maxEvents: 2 });
    const a = c.startAction('grid.scroll');
    const s = c.openSpan(a, { owner: 'layout', caller: 'layout.window', phase: 'layout' });
    const input = c.inputId({});
    c.cacheBuild('layout', 'layout.sorted-keys', 'started');
    c.cacheBuild('layout', 'layout.sorted-keys', 'completed');
    for (let i = 0; i < 50; i += 1)
      c.cacheRequest(s, {
        owner: 'layout',
        read: 'layout.sorted-keys',
        input,
        outcome: i === 0 ? 'miss' : 'hit',
        reason: i === 0 ? 'cold' : null,
        visits: 3,
      });
    c.closeSpan(s);
    c.endAction(a, 'completed');
    const r = c.report();
    expect(r.caches[0]).toMatchObject({ requests: 50, hits: 49, misses: 1, visits: 150 });
    expect(r.complete).toBe(false);
    expect(checkReport(r).ok).toBe(true);
  });

  test('past its byte limit, a collector drops records, and ordinary work continues', () => {
    const c = fresh({ maxBytes: 600 });
    const a = c.startAction('grid.commit');
    const s = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    let done = 0;
    for (let i = 0; i < 100; i += 1) {
      c.work(s, 'cells', 'cell', i, { read: 'store.sheet-index' });
      done += 1;
    }
    expect(done).toBe(100);
    const r = c.report();
    expect(r.loss.bytes).toBeGreaterThan(0);
    expect(JSON.stringify(r.work).length).toBeLessThanOrEqual(600 + 2 * r.work.length);
    expect(r.gaps).toContain('lost-event');
  });

  test('an identifier outside the contract is a programming error', () => {
    const c = fresh();
    expect(() => c.startAction('Sheet 1')).toThrow(TypeError);
    const a = c.startAction('grid.commit');
    expect(() => c.openSpan(a, { owner: 'store', caller: '/tmp/x', phase: 'transact' })).toThrow(
      TypeError
    );
    const s = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    expect(() => c.work(s, 'cells', 'cell', -1)).toThrow(TypeError);
    expect(() => c.work(s, 'cells', 'cell', Number.NaN)).toThrow(TypeError);
    expect(() =>
      c.cacheRequest(s, {
        owner: 'store',
        read: 'store.sheet-index',
        input: 0,
        outcome: 'hit',
        reason: 'cold',
      })
    ).toThrow(TypeError);
    expect(() =>
      c.cacheRequest(s, { owner: 'store', read: 'store.sheet-index', input: 0, outcome: 'miss' })
    ).toThrow(TypeError);
  });
});

describe('every registry is bounded (stress controls)', () => {
  test.each([0, 1, 2])(
    'missing visit identities in request %i make the total split unknown',
    (missing) => {
      const c = fresh();
      const a = c.startAction('grid.commit');
      const span = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
      for (let i = 0; i < 3; i++)
        c.cacheRequest(span, {
          owner: 'store',
          read: 'store.lookup',
          input: i,
          outcome: 'bypass',
          visits: 2,
          ...(missing === i ? {} : { distinctVisits: 1, repeatVisits: 1 }),
        });
      c.closeSpan(span);
      c.endAction(a, 'completed');
      expect(c.report().caches[0]).toMatchObject({ visits: 6, distinctVisits: 0, repeatVisits: 0 });
    }
  );

  /** Runs an ordinary action against `c` with ids that may be dropped; it must never throw. */
  const ordinary = (c: ReturnType<typeof fresh>) => {
    const a = c.startAction('grid.commit');
    const s = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    c.work(s, 'cells', 'cell', 1, { read: 'store.sheet-index' });
    c.cacheBuild('store', 'store.sheet-index', 'started');
    c.cacheBuild('store', 'store.sheet-index', 'completed');
    c.cacheRequest(s, {
      owner: 'store',
      read: 'store.sheet-index',
      input: 0,
      outcome: 'miss',
      reason: 'cold',
    });
    c.cacheEntries({
      owner: 'store',
      read: 'store.sheet-index',
      admitted: 1,
      chargedBytes: 8,
      chargeMethod: 'structural-v1',
    });
    c.mark(a, 'firstResponse');
    c.transition(s, 'resumed');
    c.closeSpan(s);
    c.endAction(a, 'completed');
    return { a, s };
  };

  test('past the action limit, a new action is dropped and its calls only count a loss', () => {
    const c = fresh({ maxActions: 3 });
    const ids = Array.from({ length: 10 }, () => ordinary(c).a);
    expect(ids.slice(0, 3)).toEqual([0, 1, 2]);
    expect(ids.slice(3).every((id) => id === DROPPED)).toBe(true);
    const r = c.report();
    expect(r.actions).toHaveLength(3);
    expect(r.complete).toBe(false);
    expect(r.gaps).toContain('lost-event');
    expect(r.loss.events).toBeGreaterThan(0);
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
  });

  test('past the span limit, a new span is dropped and its work only counts a loss', () => {
    const c = fresh({ maxSpans: 2 });
    for (let i = 0; i < 6; i += 1) ordinary(c);
    const r = c.report();
    expect(r.actions).toHaveLength(6);
    expect(new Set(r.work.map((w) => w.span)).size).toBe(2);
    expect(r.gaps).toContain('lost-event');
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
  });

  test('past the read limit, a new cacheable read gets no summary and no event', () => {
    const c = fresh({ maxReads: 2 });
    const a = c.startAction('grid.commit');
    const s = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    for (let i = 0; i < 5; i += 1) {
      c.cacheLimits('store', `store.read-${i}`, { entries: 4, bytes: 64 });
      c.cacheRequest(s, { owner: 'store', read: `store.read-${i}`, input: i, outcome: 'bypass' });
    }
    c.closeSpan(s);
    c.endAction(a, 'completed');
    const r = c.report();
    expect(r.caches).toHaveLength(2);
    expect(r.cache.every((e) => r.caches.some((x) => x.read === e.read))).toBe(true);
    expect(r.gaps).toContain('lost-event');
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
  });

  test('a long list of contributors or causes is read up to its cap, never copied whole', () => {
    const c = fresh();
    const first = c.startAction('grid.commit');
    const s0 = c.openSpan(first, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    let reads = 0;
    const long = new Proxy(new Array<number>(10_000_000), {
      get(target, key, recv) {
        if (key === 'length') return 10_000_000;
        if (typeof key === 'string' && /^[0-9]+$/.test(key)) {
          reads += 1;
          return 0;
        }
        return Reflect.get(target, key, recv);
      },
    });
    const a = c.startAction('grid.commit', { contributors: long });
    const s = c.openSpan(a, {
      owner: 'layout',
      caller: 'layout.window',
      phase: 'layout',
      causes: long,
    });
    expect(s).not.toBe(DROPPED);
    expect(reads).toBe(2 * 64);
    c.closeSpan(s);
    c.closeSpan(s0);
    c.endAction(a, 'completed');
    c.endAction(first, 'completed');
    const r = c.report();
    expect(r.actions[1]!.contributors).toHaveLength(64);
    expect(r.gaps).toEqual(['truncated-list']);
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
  });

  test('a long list of dropped identifiers is still read only up to its cap', () => {
    const c = fresh();
    let reads = 0;
    const dropped = new Proxy(new Array<number>(10_000_000), {
      get(target, key, recv) {
        if (key === 'length') return 10_000_000;
        if (typeof key === 'string' && /^[0-9]+$/.test(key)) {
          reads += 1;
          return DROPPED;
        }
        return Reflect.get(target, key, recv);
      },
    });
    const a = c.startAction('grid.commit', { contributors: dropped });
    c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact', causes: dropped });
    expect(reads).toBe(2 * 64);
  });

  test('a dropped parent or cause is a loss, never a throw', () => {
    const c = fresh();
    const a = c.startAction('grid.commit', { parent: DROPPED, contributors: [DROPPED] });
    const s = c.openSpan(a, {
      owner: 'store',
      caller: 'store.transact',
      phase: 'transact',
      causes: [DROPPED],
    });
    c.closeSpan(s);
    c.endAction(a, 'completed');
    c.endAction(DROPPED, 'completed');
    c.work(DROPPED, 'cells', 'cell', 1);
    expect(c.actionOf(DROPPED)).toBe(DROPPED);
    const r = c.report();
    expect(r.actions[0]!.parent).toBeNull();
    expect(r.gaps).toEqual(['lost-event']);
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
  });
});

describe('lifecycle', () => {
  test('a span or an action left open makes the report incomplete', () => {
    const c = fresh();
    const a = c.startAction('grid.commit');
    c.openSpan(a, { owner: 'layout', caller: 'layout.window', phase: 'deferred' });
    const r = c.report();
    expect(r.complete).toBe(false);
    expect(r.gaps).toEqual(['open-action', 'open-span']);
    expect(r.actions[0]!.outstanding).toBe(1);
    expect(checkReport(r).ok).toBe(true);
  });

  test('a second close and work after close are unpaired events', () => {
    const c = fresh();
    const a = c.startAction('grid.commit');
    const s = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    c.closeSpan(s);
    c.closeSpan(s);
    c.endAction(a, 'completed');
    expect(c.report().gaps).toEqual(['unpaired-event']);
    c.work(s, 'cells', 'cell', 1);
    expect(c.report().complete).toBe(false);
  });

  test('a late response keeps its original action (spec, "A late response")', () => {
    const c = fresh();
    const first = c.startAction('grid.commit');
    const deferred = c.openSpan(first, {
      owner: 'layout',
      caller: 'layout.window',
      phase: 'deferred',
    });
    c.transition(deferred, 'scheduled');
    // A newer edit supersedes the first action while its deferred work still runs.
    const second = c.startAction('grid.commit', { parent: undefined });
    c.endAction(first, 'superseded', second);
    const own = c.openSpan(second, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    c.work(own, 'builds', 'build', 1, { read: 'store.sheet-index' });
    // The old work finishes during the second action: it stays charged to the first.
    c.transition(deferred, 'resumed');
    c.work(deferred, 'measured', 'row', 3, { read: 'layout.row-height' });
    c.closeSpan(deferred, 'cancelled', second);
    c.closeSpan(own, 'published');
    c.endAction(second, 'completed');
    const r = c.report();
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
    const late = r.work.find((w) => w.read === 'layout.row-height')!;
    expect(late.action).toBe(first);
    expect(r.actions[first]!.state).toBe('superseded');
    // Exactly one terminal state of the old span, after the newer action started.
    const states = r.lifecycle.filter((l) => l.span === deferred).map((l) => l.state);
    expect(states).toEqual(['started', 'scheduled', 'resumed', 'cancelled']);
    // Nothing of the obsolete work was published.
    expect(r.lifecycle.some((l) => l.span === deferred && l.state === 'published')).toBe(false);
  });

  test('marks of the first response and the next input are kept once', () => {
    const c = fresh();
    const a = c.startAction('grid.type');
    c.mark(a, 'firstResponse');
    c.mark(a, 'nextInput');
    c.endAction(a, 'completed');
    const r = c.report();
    expect(r.actions[0]!.firstResponse).toBeGreaterThan(r.actions[0]!.start);
    expect(r.actions[0]!.nextInput).toBeGreaterThan(r.actions[0]!.firstResponse!);
    c.mark(a, 'firstResponse');
    expect(c.report().gaps).toContain('unpaired-event');
  });
});

describe('identity and disposal', () => {
  test('input ordinals are stable and retain no input', async () => {
    const c = fresh();
    const a = {};
    expect(c.inputId(a)).toBe(c.inputId(a));
    expect(c.inputId({})).not.toBe(c.inputId(a));
    let ref: WeakRef<object> | undefined;
    (() => {
      const big = { payload: new Uint8Array(1024) };
      c.inputId(big);
      ref = new WeakRef(big);
    })();
    for (let i = 0; i < 5 && ref!.deref(); i += 1) {
      Bun.gc(true);
      await Bun.sleep(0);
    }
    expect(ref!.deref()).toBeUndefined();
  });

  test('after dispose, calls are ignored, counted, and a report refuses', () => {
    const c = fresh();
    const a = c.startAction('grid.commit');
    c.dispose();
    expect(c.disposed).toBe(true);
    expect(() => c.endAction(a, 'completed')).not.toThrow();
    expect(c.startAction('grid.commit')).toBe(-1);
    expect(() => c.report()).toThrow(/disposed/);
  });

  test('a report shares no mutable state with the collector', () => {
    const c = fresh();
    const a = c.startAction('grid.commit');
    const s = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    c.work(s, 'cells', 'cell', 1);
    const r = c.report();
    c.work(s, 'cells', 'cell', 2);
    expect(r.work).toHaveLength(1);
    (r.work as unknown as unknown[]).length = 0;
    expect(c.report().work).toHaveLength(2);
  });
});
