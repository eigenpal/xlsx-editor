// Task 5.2 without a browser: shared builds, traversal, invalidation and disposal through the
// reference cache ledger (`cache-ledger.ts`), the same checks on the real worksheet index cache of
// the store, calibration of the `structural-v1` charge against the Bun heap, and the injected
// faults of diagnostics.md: missing work, inconsistent totals and a retained object. The browser
// profile measures again in its own task: an estimate never transfers between runtimes.

import { describe, expect, test } from 'bun:test';
import {
  sheetIndex,
  readXlsx,
  saveXlsx,
  workbookIndex,
  xmlPartOf,
  sheetByName,
} from '../../../packages/core/src/store/index.ts';
import type { XlsxPackage } from '../../../packages/core/src/store/index.ts';
import { WorkbookDocumentStore } from '../../../packages/core/src/store/store/document-store.ts';
import { clearRangeBlocker } from '../../../packages/core/src/store/store/clear-range.ts';
import type { SheetIndex } from '../../../packages/core/src/store/workbook/sheet-index.ts';
import { sheetsWorkbook } from '../workbooks.ts';
import {
  calibrate,
  chargeOf,
  createCacheLedger,
  noiseAllowance,
  observeHeap,
  type Charge,
} from './cache-ledger.ts';
import { createActionCollector, type ActionCollector } from './collector.ts';
import { createProbe, type ProbeResult } from './probe.ts';
import { readInventory } from './reads.ts';
import { checkReport, reconcile } from './reconcile.ts';
import type { ActionReport } from './schema.ts';
import { RUN } from './test-support.ts';

const owner = 'layout' as const;
const read = 'layout.test-cache';

const setup = (limits: { entries?: number; bytes?: number } = {}) => {
  const c = createActionCollector({ run: RUN });
  const ledger = createCacheLedger<string, number[]>({
    owner,
    read,
    collector: c,
    limitEntries: limits.entries ?? 8,
    limitBytes: limits.bytes ?? 1 << 20,
  });
  const a = c.startAction('grid.commit');
  const span = (caller: string) => c.openSpan(a, { owner, caller, phase: 'layout' });
  return { c, ledger, a, span };
};

/** Closes every open span and the action, and returns the checked report. */
const finish = (c: ActionCollector, a: number): ActionReport => {
  for (const s of c.openSpans()) c.closeSpan(s);
  c.endAction(a, 'completed');
  const r = c.report();
  expect(checkReport(r)).toEqual({ ok: true, errors: [] });
  return r;
};

const items = (n: number) => Array.from({ length: n }, (_, i) => i);

describe('shared builds and traversal', () => {
  test('two callers during one build: one build, one join, both requests attributed', async () => {
    const { c, ledger, a, span } = setup();
    let builds = 0;
    const build = async () => {
      builds += 1;
      await Bun.sleep(1);
      return items(10);
    };
    const s1 = span('editor.snapshot');
    const s2 = span('layout.window');
    const [x, y] = await Promise.all([
      ledger.get('k', { span: s1, generation: 1, build }),
      ledger.get('k', { span: s2, generation: 1, build }),
    ]);
    expect(builds).toBe(1);
    expect(x).toBe(y!);
    const r = finish(c, a);
    expect(r.caches[0]).toMatchObject({
      requests: 2,
      misses: 1,
      joins: 1,
      builds: 1,
      buildsCompleted: 1,
    });
    const callers = r.cache.map((e) => r.lifecycle.find((l) => l.span === e.span)!.span);
    expect(new Set(callers).size).toBe(2);
  });

  test('two complete walks of a cached list count twice, though both requests hit', () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    const walk = (v: number[]) => v;
    ledger.get('k', { span: s, generation: 1, build: () => items(50) });
    ledger.get('k', { span: s, generation: 1, build: () => items(50), walk });
    ledger.get('k', { span: s, generation: 1, build: () => items(50), walk });
    const r = finish(c, a);
    expect(r.caches[0]).toMatchObject({
      hits: 2,
      visits: 100,
      distinctVisits: 50,
      repeatVisits: 50,
    });
  });
});

describe('invalidation and eviction', () => {
  test('a changed generation and an explicit invalidation name their reasons', () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    ledger.get('k', { span: s, generation: 1, build: () => items(3) });
    ledger.get('k', { span: s, generation: 2, build: () => items(4) });
    expect(ledger.invalidate('k', 'style')).toBe(true);
    ledger.get('k', { span: s, generation: 2, build: () => items(4) });
    const r = finish(c, a);
    expect(r.cache.map((e) => [e.outcome, e.reason, e.invalidation])).toEqual([
      ['miss', 'cold', null],
      ['miss', 'changed-input', 'revision'],
      ['miss', 'changed-input', 'style'],
    ]);
    expect(r.caches[0]).toMatchObject({ invalidated: 2, admitted: 3, entries: 1 });
  });

  test('capacity eviction keeps entries and bytes within their limits', () => {
    const { c, ledger, a, span } = setup({ entries: 2, bytes: 4096 });
    const s = span('layout.window');
    for (const k of ['a', 'b', 'c'])
      ledger.get(k, { span: s, generation: 1, build: () => items(10) });
    expect(ledger.entries).toBe(2);
    ledger.get('a', { span: s, generation: 1, build: () => items(10) });
    // A value over the byte limit is served, never admitted.
    const big = ledger.get('big', { span: s, generation: 1, build: () => items(2000) });
    expect((big as number[]).length).toBe(2000);
    expect(ledger.retainedBytes).toBeLessThanOrEqual(4096);
    const r = finish(c, a);
    const evictedMiss = r.cache.find((e) => e.reason === 'evicted');
    expect(evictedMiss?.invalidation).toBe('capacity');
    expect(r.caches[0]!.entries).toBeLessThanOrEqual(2);
  });

  test('a miss gives exactly the answer of an uncached read, in both request orders', () => {
    const build = () => items(7).map((i) => i * 3);
    for (const order of [
      ['cached', 'bypass'],
      ['bypass', 'cached'],
    ] as const) {
      const { c, ledger, a, span } = setup();
      const s = span('layout.window');
      const got = order.map((mode) =>
        ledger.get('k', { span: s, generation: 1, build, bypass: mode === 'bypass' })
      );
      expect(got[0]).toEqual(got[1]!);
      finish(c, a);
    }
  });

  test('a failed build is still a request, its build is abandoned, and nothing is admitted', async () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    expect(() =>
      ledger.get('k', {
        span: s,
        generation: 1,
        build: () => {
          throw new Error('bad input');
        },
      })
    ).toThrow('bad input');
    await expect(
      ledger.get('j', {
        span: s,
        generation: 1,
        build: () => Promise.reject(new Error('late')),
      }) as Promise<unknown>
    ).rejects.toThrow('late');
    const r = finish(c, a);
    expect(r.caches[0]).toMatchObject({
      requests: 2,
      misses: 2,
      builds: 2,
      buildsAbandoned: 2,
      entries: 0,
    });
  });
});

describe('shared storage and disposal', () => {
  test('a buffer that two entries share is charged once and released after both leave', () => {
    const c = createActionCollector({ run: RUN });
    const ledger = createCacheLedger<string, { view: Uint8Array }>({
      owner,
      read,
      collector: c,
      limitEntries: 8,
      limitBytes: 1 << 20,
    });
    const a = c.startAction('grid.commit');
    const s = c.openSpan(a, { owner, caller: 'layout.window', phase: 'layout' });
    const buffer = new ArrayBuffer(64 * 1024);
    ledger.get('x', {
      span: s,
      generation: 1,
      build: () => ({ view: new Uint8Array(buffer, 0, 10) }),
    });
    const one = ledger.retainedBytes;
    ledger.get('y', {
      span: s,
      generation: 1,
      build: () => ({ view: new Uint8Array(buffer, 10, 10) }),
    });
    expect(one).toBeGreaterThan(64 * 1024);
    expect(ledger.retainedBytes - one).toBeLessThan(1024);
    ledger.invalidate('x', 'close');
    expect(ledger.retainedBytes).toBeGreaterThan(64 * 1024);
    ledger.invalidate('y', 'close');
    expect(ledger.retainedBytes).toBe(0);
    finish(c, a);
  });

  test('one reader closes and the other keeps the entry; disposal releases every charge', () => {
    const { c, ledger, a, span } = setup();
    const s = span('editor.snapshot');
    ledger.get('k', { span: s, generation: 1, reader: 'pane.one', build: () => items(5) });
    ledger.get('k', { span: s, generation: 1, reader: 'pane.two', build: () => items(5) });
    ledger.release('k', 'pane.one');
    expect(ledger.readers('k')).toBe(1);
    expect(ledger.get('k', { span: s, generation: 1, build: () => items(5) })).toEqual(items(5));
    ledger.dispose();
    expect(ledger.retainedBytes).toBe(0);
    expect(ledger.get('k', { span: s, generation: 1, build: () => items(5) })).toBeUndefined();
    const r = finish(c, a);
    expect(r.caches[0]).toMatchObject({ retainedBytes: 0, entries: 0, refusals: 1, hits: 2 });
  });

  test('a released value is collectable; an injected retained object is detected', async () => {
    const collectable = async (ref: WeakRef<object>) => {
      for (let i = 0; i < 6 && ref.deref(); i += 1) {
        Bun.gc(true);
        await Bun.sleep(0);
      }
      return ref.deref() === undefined;
    };
    const run = async (leak: unknown[] | null) => {
      const { c, ledger, a, span } = setup();
      let ref: WeakRef<object> | undefined;
      (() => {
        const value = items(1000);
        ref = new WeakRef(value);
        ledger.get('k', { span: span('layout.window'), generation: 1, build: () => value });
        leak?.push(value);
      })();
      ledger.dispose();
      finish(c, a);
      c.dispose();
      return collectable(ref!);
    };
    expect(await run(null)).toBe(true);
    // The fault: a hidden holder keeps the value after disposal.
    const holder: unknown[] = [];
    expect(await run(holder)).toBe(false);
    holder.length = 0;
  });
});

describe('injected faults in the accounting', () => {
  test('a lost cache event and an uncharged retention are both refused', () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    ledger.get('k', { span: s, generation: 1, build: () => items(3) });
    ledger.get('k', { span: s, generation: 1, build: () => items(3) });
    const r = structuredClone(finish(c, a)) as unknown as {
      cache: unknown[];
      caches: { retainedBytes: number }[];
    };
    const lost = structuredClone(r);
    lost.cache.splice(1, 1);
    expect(reconcile(lost as unknown as ActionReport).errors.join('\n')).toMatch(
      /sequence gap|events/
    );
    const uncharged = structuredClone(r);
    uncharged.caches[0]!.retainedBytes += 1 << 20;
    expect(reconcile(uncharged as unknown as ActionReport).ok).toBe(false);
  });
});

describe('the real worksheet index cache of the store', () => {
  const open = (bytes: Uint8Array): XlsxPackage => {
    const r = readXlsx(bytes);
    if (!r.ok) throw new Error('the workbook did not open');
    return r.pkg;
  };
  const indexOf = (pkg: XlsxPackage, sheet: string): SheetIndex =>
    sheetIndex(xmlPartOf(pkg, sheetByName(workbookIndex(pkg)!, sheet)!.partName)!);
  /** The parts of an index that a fresh read must equal: order, cells, rows and problems. */
  const shape = (ix: SheetIndex) => ({
    order: [...ix.order],
    cells: [...ix.cells.values()].map((e) => [e.row, e.col]),
    problems: ix.problems,
    formulas: ix.formulas,
  });
  const inv = readInventory();

  test('callers share one build; an edit rebuilds its sheet only; results equal a fresh read', () => {
    const c = createActionCollector({ run: RUN });
    const probe = createProbe(c, inv);
    const store = new WorkbookDocumentStore(open(sheetsWorkbook(3)));
    const names = workbookIndex(store.package)!.sheets.map((s) => s.name);
    const [first, second] = [names[0]!, names[1]!];
    const a = c.startAction('grid.commit');
    const results: ProbeResult[] = [];
    const run = (caller: string, fn: () => void) =>
      probe.run(a, { owner: 'store', caller, phase: 'index' }, fn, (r) => results.push(r));
    const builds = () =>
      results.at(-1)!.deltas.find((d) => d.read === 'store.sheet-index' && d.counter === 'builds')!
        .count;

    // Cold, then a second caller of the same revision: one build, then a hit.
    run('editor.snapshot', () => indexOf(store.package, first));
    expect(builds()).toBe(1);
    run('layout.window', () => indexOf(store.package, first));
    expect(builds()).toBe(0);
    const otherBefore = indexOf(store.package, second);

    // One edit: its sheet derives a new index from the changed row (`row-delta.ts`) with no full
    // build, and the unrelated sheet keeps its index.
    const ok = store.transact([
      { op: 'setCellValue', sheet: first, ref: 'B3', value: { type: 'number', value: 4321 } },
    ]);
    expect(ok.ok).toBe(true);
    run('editor.snapshot', () => indexOf(store.package, first));
    expect(builds()).toBe(0);
    expect(indexOf(store.package, second)).toBe(otherBefore);

    // The incremental read equals a fresh read of the saved bytes, in both orders.
    const incremental = shape(indexOf(store.package, first));
    const fresh = shape(indexOf(open(saveXlsx(store.package)), first));
    expect(incremental).toEqual(fresh);
    expect(shape(indexOf(open(saveXlsx(store.package)), first))).toEqual(
      shape(indexOf(store.package, first))
    );

    // Undo restores an index equal to a fresh read of the original bytes.
    expect(store.undo().ok).toBe(true);
    expect(shape(indexOf(store.package, first))).toEqual(
      shape(indexOf(open(sheetsWorkbook(3)), first))
    );
    c.endAction(a, 'completed');
    expect(checkReport(c.report()).ok).toBe(true);
  });

  test('the blocked cell scan is shared by two callers of one index revision', () => {
    const c = createActionCollector({ run: RUN });
    const probe = createProbe(c, inv);
    const pkg = open(sheetsWorkbook(1));
    const sheet = workbookIndex(pkg)!.sheets[0]!;
    const part = xmlPartOf(pkg, sheet.partName)!;
    const a = c.startAction('grid.select');
    const results: ProbeResult[] = [];
    const blocked = () =>
      results.at(-1)!.deltas.find((d) => d.counter === 'blocked-cells-builds')!.count;
    for (const caller of ['editor.snapshot', 'toolbar.state'])
      probe.run(
        a,
        { owner: 'store', caller, phase: 'snapshot' },
        () => clearRangeBlocker(part, sheet.name, [0, 0, 2, 2]),
        (r) => results.push(r)
      );
    expect(results.map(() => 0)).toHaveLength(2);
    expect(results[0]!.deltas.find((d) => d.counter === 'blocked-cells-builds')!.count).toBe(1);
    expect(blocked()).toBe(0);
    c.endAction(a, 'completed');
  });
});

describe('calibration of the charge against the Bun heap', () => {
  const ENTRIES = 8;
  const ENTRY_BYTES = 512 * 1024;
  const HIDDEN_BYTES = 8 * 1024 * 1024;

  /** The growth of heap plus buffers while a ledger holds the filled entries. */
  const fill = async (opts: { hidden: boolean; charge?: (v: { data: ArrayBuffer }) => Charge }) => {
    const c = createActionCollector({ run: RUN });
    const ledger = createCacheLedger<number, { data: ArrayBuffer; hidden?: ArrayBuffer }>({
      owner,
      read,
      collector: c,
      limitEntries: 64,
      limitBytes: 64 * 1024 * 1024,
      ...(opts.charge ? { charge: opts.charge } : {}),
    });
    const a = c.startAction('grid.open');
    const s = c.openSpan(a, { owner, caller: 'layout.window', phase: 'layout' });
    const before = await observeHeap();
    for (let i = 0; i < ENTRIES; i += 1)
      ledger.get(i, {
        span: s,
        generation: 1,
        build: () => ({
          data: new Uint8Array(ENTRY_BYTES).fill(i + 1).buffer,
          ...(opts.hidden && i === 0
            ? { hidden: new Uint8Array(HIDDEN_BYTES).fill(1).buffer }
            : {}),
        }),
      });
    const after = await observeHeap();
    const charged = ledger.retainedBytes;
    const growth = after.heapBytes + after.bufferBytes - (before.heapBytes + before.bufferBytes);
    c.addMemory({
      profile: 'bun',
      phase: 'layout',
      point: 'cold-fill',
      chargedBytes: charged,
      chargeMethod: 'structural-v1',
      observedHeapBytes: Math.max(0, after.heapBytes),
      observedBufferBytes: Math.max(0, after.bufferBytes),
      peakProcessBytes: null,
      uncertaintyBytes: null,
      calibration: 'incomplete',
    });
    ledger.dispose();
    c.closeSpan(s);
    c.endAction(a, 'completed');
    expect(checkReport(c.report()).ok).toBe(true);
    return { charged, growth };
  };

  test('honest charges pass; an uncharged buffer above the allowance fails; an insensitive control is incomplete', async () => {
    // A finite allowance from repeated runs with the same setting, frozen before the comparison.
    const noise: number[] = [];
    for (let i = 0; i < 5; i += 1) {
      const { charged, growth } = await fill({ hidden: false });
      noise.push(growth - charged);
    }
    const allowance = noiseAllowance(noise, { floorBytes: 256 * 1024 });
    expect(allowance.complete).toBe(true);
    expect(allowance.bytes).toBeLessThan(HIDDEN_BYTES);

    const honest = await fill({ hidden: false });
    expect(honest.charged).toBeGreaterThanOrEqual(ENTRIES * ENTRY_BYTES);
    expect(
      calibrate({
        observedGrowth: honest.growth,
        chargedGrowth: honest.charged,
        allowance,
        controlDetected: true,
      })
    ).toEqual({
      outcome: 'pass',
    });

    // The fault: a charge that skips the hidden buffer of one entry.
    const skipHidden = (v: { data: ArrayBuffer }) => chargeOf({ data: v.data });
    const faulty = await fill({ hidden: true, charge: skipHidden });
    const verdict = calibrate({
      observedGrowth: faulty.growth,
      chargedGrowth: faulty.charged,
      allowance,
      controlDetected: true,
    });
    expect(verdict.outcome).toBe('fail');

    // The structural charge sees the same hidden buffer, so the same run passes with it.
    const seen = await fill({ hidden: true });
    expect(
      calibrate({
        observedGrowth: seen.growth,
        chargedGrowth: seen.charged,
        allowance,
        controlDetected: true,
      }).outcome
    ).toBe('pass');

    // A control that did not detect its injected buffer never yields a pass.
    expect(
      calibrate({ observedGrowth: 0, chargedGrowth: 0, allowance, controlDetected: false })
    ).toEqual({
      outcome: 'incomplete',
      reason: 'insensitive-control',
    });
  });

  test('an allowance from too few or non-finite samples is incomplete, never a pass', () => {
    expect(noiseAllowance([1, 2, 3]).complete).toBe(false);
    expect(noiseAllowance([1, 2, 3, 4, Number.NaN]).complete).toBe(false);
    const incomplete = noiseAllowance([1]);
    expect(
      calibrate({
        observedGrowth: 0,
        chargedGrowth: 0,
        allowance: incomplete,
        controlDetected: true,
      })
    ).toEqual({
      outcome: 'incomplete',
      reason: 'noise',
    });
  });

  test('the structural charge counts shared objects once and stops at its node budget', () => {
    const shared = { s: 'x'.repeat(100) };
    const one = chargeOf({ a: shared }).own;
    const two = chargeOf({ a: shared, b: shared }).own;
    expect(two - one).toBeLessThan(40);
    const buf = new ArrayBuffer(1000);
    const c = chargeOf([new Uint8Array(buf), new Uint8Array(buf)]);
    expect([...c.shared.values()]).toEqual([1000]);
    const wide = chargeOf(items(200_000));
    expect(wide.complete).toBe(false);
    expect(chargeOf(() => 1).complete).toBe(false);
  });
});

/** True when the object behind `ref` is collected within a few full collections. */
const collectable = async (ref: WeakRef<object>) => {
  for (let i = 0; i < 8 && ref.deref(); i += 1) {
    Bun.gc(true);
    await Bun.sleep(0);
  }
  return ref.deref() === undefined;
};

describe('generation and ownership of builds in flight', () => {
  for (const order of ['old first', 'new first'] as const)
    test(`a new generation never joins an old build in flight (${order})`, async () => {
      const { c, ledger, a, span } = setup();
      const s = span('layout.window');
      const old = Promise.withResolvers<number[]>();
      const neu = Promise.withResolvers<number[]>();
      const one = ledger.get('k', { span: s, generation: 1, build: () => old.promise });
      const two = ledger.get('k', { span: s, generation: 2, build: () => neu.promise });
      if (order === 'old first') {
        old.resolve(items(1));
        await one;
        // The superseded build completes without admission.
        expect(ledger.entries).toBe(0);
        neu.resolve(items(2));
      } else {
        neu.resolve(items(2));
        await two;
        old.resolve(items(1));
      }
      // Each caller receives the generation that it asked for.
      expect(await one).toEqual(items(1));
      expect(await two).toEqual(items(2));
      // Only the newest build owns the entry: a hit of generation 2, a miss of generation 1.
      expect(ledger.get('k', { span: s, generation: 2, build: () => [99] })).toEqual(items(2));
      const r = finish(c, a);
      expect(r.caches[0]).toMatchObject({ requests: 3, misses: 2, joins: 0, hits: 1, builds: 2 });
      expect(r.caches[0]).toMatchObject({ admitted: 1, entries: 1 });
      const second = r.cache.find((e) => e.generation === 2 && e.outcome === 'miss');
      expect([second?.reason, second?.invalidation]).toEqual(['changed-input', 'revision']);
    });

  test('a superseded build that fails leaves the ownership of the new build intact', async () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    const old = Promise.withResolvers<number[]>();
    const neu = Promise.withResolvers<number[]>();
    const one = ledger.get('k', { span: s, generation: 1, build: () => old.promise });
    const two = ledger.get('k', { span: s, generation: 2, build: () => neu.promise });
    old.reject(new Error('old failed'));
    await expect(one as Promise<unknown>).rejects.toThrow('old failed');
    // A third caller of generation 2 still joins the new build.
    const three = ledger.get('k', { span: s, generation: 2, build: () => [99] });
    neu.resolve(items(2));
    expect(await two).toEqual(items(2));
    expect(await three).toBe((await two)!);
    const r = finish(c, a);
    expect(r.caches[0]).toMatchObject({
      requests: 3,
      misses: 2,
      joins: 1,
      builds: 2,
      buildsAbandoned: 1,
      entries: 1,
    });
  });

  test('an asynchronous bypass never removes the build in flight of another request', async () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    const first = Promise.withResolvers<number[]>();
    const one = ledger.get('k', { span: s, generation: 1, build: () => first.promise });
    const by = await ledger.get('k', {
      span: s,
      generation: 1,
      bypass: true,
      build: () => Promise.resolve([7]),
    });
    expect(by).toEqual([7]);
    let shadowBuilds = 0;
    const two = ledger.get('k', {
      span: s,
      generation: 1,
      build: () => {
        shadowBuilds += 1;
        return Promise.resolve([8]);
      },
    });
    first.resolve(items(3));
    expect(await one).toEqual(items(3));
    expect(await two).toEqual(items(3));
    expect(shadowBuilds).toBe(0);
    const r = finish(c, a);
    expect(r.caches[0]).toMatchObject({
      requests: 3,
      misses: 1,
      bypasses: 1,
      joins: 1,
      builds: 2,
      admitted: 1,
    });
  });

  test('a rejected build counts every joined request once, and admits nothing', async () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    const p = Promise.withResolvers<number[]>();
    const got = [1, 2, 3].map(() =>
      ledger.get('k', { span: s, generation: 1, build: () => p.promise })
    );
    p.reject(new Error('control'));
    const settled = await Promise.allSettled(got);
    expect(settled.map((x) => x.status)).toEqual(['rejected', 'rejected', 'rejected']);
    // Nothing stays in flight: the next request builds again.
    expect(ledger.get('k', { span: s, generation: 1, build: () => items(2) })).toEqual(items(2));
    const r = finish(c, a);
    expect(r.caches[0]).toMatchObject({
      requests: 4,
      misses: 2,
      joins: 2,
      builds: 2,
      buildsAbandoned: 1,
      buildsCompleted: 1,
      entries: 1,
    });
  });
});

describe('cancellation and invalidation of builds in flight', () => {
  test('invalidating a build in flight is reported, and its result is never admitted', async () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    const p = Promise.withResolvers<number[]>();
    const one = ledger.get('k', { span: s, generation: 1, build: () => p.promise });
    expect(ledger.invalidate('k', 'permission')).toBe(true);
    // A request after the invalidation never joins the dropped build.
    const two = ledger.get('k', { span: s, generation: 1, build: () => Promise.resolve(items(4)) });
    p.resolve(items(1));
    expect(await one).toEqual(items(1));
    expect(await two).toEqual(items(4));
    expect(ledger.get('k', { span: s, generation: 1, build: () => [99] })).toEqual(items(4));
    const r = finish(c, a);
    expect(r.cache.map((e) => [e.outcome, e.reason, e.invalidation])).toEqual([
      ['miss', 'changed-input', 'permission'],
      ['miss', 'cold', null],
      ['hit', null, null],
    ]);
    expect(r.caches[0]).toMatchObject({ admitted: 1, entries: 1, joins: 0 });
  });

  test('a cancelled build with no later request leaves no entry and names its reason', async () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    const p = Promise.withResolvers<number[]>();
    const one = ledger.get('k', { span: s, generation: 1, build: () => p.promise });
    expect(ledger.invalidate('k', 'cancellation')).toBe(true);
    expect(ledger.invalidate('k', 'cancellation')).toBe(false);
    p.resolve(items(1));
    await one;
    expect([ledger.entries, ledger.retainedBytes]).toEqual([0, 0]);
    ledger.get('k', { span: s, generation: 1, build: () => items(1) });
    const r = finish(c, a);
    expect(r.cache.map((e) => [e.reason, e.invalidation])).toEqual([
      ['cold', null],
      ['changed-input', 'cancellation'],
    ]);
  });

  test('a key with nothing to drop is not invalidated', () => {
    const { c, ledger, a } = setup();
    expect(ledger.invalidate('none', 'style')).toBe(false);
    expect(finish(c, a).caches[0]).toMatchObject({ invalidated: 0, entries: 0 });
  });

  test('a synchronous build that invalidates or disposes its own ledger admits nothing', () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    ledger.get('k', {
      span: s,
      generation: 1,
      build: () => {
        ledger.invalidate('k', 'cancellation');
        return items(2);
      },
    });
    expect(ledger.entries).toBe(0);
    ledger.get('j', {
      span: s,
      generation: 1,
      build: () => {
        ledger.dispose();
        return items(2);
      },
    });
    expect([ledger.entries, ledger.retainedBytes]).toEqual([0, 0]);
    const r = finish(c, a);
    expect(r.caches[0]).toMatchObject({ requests: 2, misses: 2, admitted: 0, entries: 0 });
  });
});

describe('disposal with work in flight', () => {
  test('a build that completes after disposal is counted and never admitted', async () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    const p = Promise.withResolvers<number[]>();
    const one = ledger.get('k', { span: s, generation: 1, build: () => p.promise });
    const joined = ledger.get('k', { span: s, generation: 1, build: () => p.promise });
    ledger.dispose();
    expect(ledger.get('k', { span: s, generation: 1, build: () => items(1) })).toBeUndefined();
    p.resolve(items(5));
    expect(await one).toEqual(items(5));
    expect(await joined).toEqual(items(5));
    expect([ledger.entries, ledger.retainedBytes]).toEqual([0, 0]);
    const r = finish(c, a);
    expect(r.caches[0]).toMatchObject({
      requests: 3,
      misses: 1,
      joins: 1,
      refusals: 1,
      buildsCompleted: 1,
      admitted: 0,
      retainedBytes: 0,
    });
  });

  test('disposal holds no object key: neither an evicted nor a disposed key stays alive', async () => {
    const { c, ledger, a, span } = (() => {
      const c = createActionCollector({ run: RUN });
      const ledger = createCacheLedger<object, number>({
        owner,
        read,
        collector: c,
        limitEntries: 1,
        limitBytes: 1 << 20,
      });
      const a = c.startAction('grid.commit');
      return {
        c,
        ledger,
        a,
        span: c.openSpan(a, { owner, caller: 'layout.window', phase: 'layout' }),
      };
    })();
    const refs: WeakRef<object>[] = [];
    (() => {
      for (const n of [1, 2]) {
        const key = { n, payload: 'x'.repeat(64) };
        refs.push(new WeakRef(key));
        ledger.get(key, { span, generation: 1, build: () => n });
      }
      // The first key was evicted by the second; its miss reason must not keep it alive.
      expect(ledger.entries).toBe(1);
    })();
    expect(await collectable(refs[0]!)).toBe(true);
    ledger.dispose();
    expect(await collectable(refs[1]!)).toBe(true);
    finish(c, a);
  });
});

describe('the charge of keys and the refusal of unproven charges', () => {
  const objectLedger = (limitBytes: number, charge?: (v: unknown) => Charge) => {
    const c = createActionCollector({ run: RUN });
    const ledger = createCacheLedger<unknown, unknown>({
      owner,
      read,
      collector: c,
      limitEntries: 8,
      limitBytes,
      ...(charge ? { charge } : {}),
    });
    const a = c.startAction('grid.commit');
    const s = c.openSpan(a, { owner, caller: 'layout.window', phase: 'layout' });
    return { c, ledger, a, s };
  };

  test('the key is charged with its value; a key over the byte limit is never admitted', async () => {
    const { c, ledger, a, s } = objectLedger(64 * 1024);
    const small = { buffer: new Uint8Array(16 * 1024) };
    ledger.get(small, { span: s, generation: 1, build: () => 1 });
    expect(ledger.retainedBytes).toBeGreaterThanOrEqual(16 * 1024);
    let ref: WeakRef<object> | undefined;
    (() => {
      const big = { buffer: new Uint8Array(4 * 1024 * 1024) };
      ref = new WeakRef(big);
      expect(ledger.get(big, { span: s, generation: 1, build: () => 42 })).toBe(42);
    })();
    expect(ledger.entries).toBe(1);
    expect(ledger.refusedAdmissions).toBe(1);
    expect(await collectable(ref!)).toBe(true);
    ledger.invalidate(small, 'close');
    expect(ledger.retainedBytes).toBe(0);
    finish(c, a);
  });

  test('a function value, whose closure the walk skips, is served and never admitted', async () => {
    const { c, ledger, a, s } = objectLedger(64 * 1024);
    let ref: WeakRef<object> | undefined;
    (() => {
      const payload = new Uint8Array(4 * 1024 * 1024);
      ref = new WeakRef(payload);
      const value = () => payload.length;
      expect(chargeOf(value).complete).toBe(false);
      expect(ledger.get('k', { span: s, generation: 1, build: () => value })).toBe(value);
    })();
    expect([ledger.entries, ledger.retainedBytes, ledger.refusedAdmissions]).toEqual([0, 0, 1]);
    expect(await collectable(ref!)).toBe(true);
    finish(c, a);
  });

  const bad: readonly [string, Charge][] = [
    ['incomplete', { own: 8, shared: new Map(), complete: false }],
    ['NaN', { own: Number.NaN, shared: new Map(), complete: true }],
    ['infinite', { own: Infinity, shared: new Map(), complete: true }],
    ['negative', { own: -1, shared: new Map(), complete: true }],
    ['fractional', { own: 1.5, shared: new Map(), complete: true }],
    ['infinite shared', { own: 8, shared: new Map([[{}, Infinity]]), complete: true }],
    ['negative shared', { own: 8, shared: new Map([[{}, -64]]), complete: true }],
  ];
  for (const [name, charge] of bad)
    test(`an unproven charge (${name}) is never admitted, and the request still counts`, () => {
      const { c, ledger, a, s } = objectLedger(1 << 20, () => charge);
      expect(ledger.get('k', { span: s, generation: 1, build: () => items(3) })).toEqual(items(3));
      expect([ledger.entries, ledger.retainedBytes, ledger.refusedAdmissions]).toEqual([0, 0, 1]);
      expect(finish(c, a).caches[0]).toMatchObject({
        requests: 1,
        misses: 1,
        admitted: 0,
        chargedBytes: 0,
      });
    });
});

describe('caller walks that throw', () => {
  const boom = () => {
    throw new Error('walk failed');
  };
  /** Visits two items, then throws. */
  function* partial(v: number[]) {
    yield v[0];
    yield v[1];
    throw new Error('walk failed');
  }

  test('a walk that throws on a miss, a hit or a join still counts its request once', async () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    expect(() =>
      ledger.get('k', { span: s, generation: 1, build: () => items(5), walk: boom })
    ).toThrow('walk failed');
    // The value was valid: the miss admitted it, and the hit serves it to a failing walk too.
    expect(() =>
      ledger.get('k', { span: s, generation: 1, build: () => items(5), walk: partial })
    ).toThrow('walk failed');
    const p = Promise.withResolvers<number[]>();
    const miss = ledger.get('j', { span: s, generation: 1, build: () => p.promise });
    const join = ledger.get('j', {
      span: s,
      generation: 1,
      build: () => p.promise,
      walk: () => 5 as unknown as Iterable<unknown>,
    });
    p.resolve(items(2));
    await miss;
    await expect(join as Promise<unknown>).rejects.toThrow(TypeError);
    const r = finish(c, a);
    expect(r.caches[0]).toMatchObject({
      requests: 4,
      misses: 2,
      hits: 1,
      joins: 1,
      visits: 2,
      distinctVisits: 2,
      repeatVisits: 0,
    });
  });

  test('a walk that throws on an asynchronous miss counts the request once', async () => {
    const { c, ledger, a, span } = setup();
    const s = span('layout.window');
    await expect(
      ledger.get('k', {
        span: s,
        generation: 1,
        build: () => Promise.resolve(items(3)),
        walk: boom,
      }) as Promise<unknown>
    ).rejects.toThrow('walk failed');
    expect(finish(c, a).caches[0]).toMatchObject({ requests: 1, misses: 1, entries: 1 });
  });
});

describe('calibration refuses values that are not finite', () => {
  const allowance = { bytes: 16, complete: true } as const;
  for (const n of [Number.NaN, Infinity, -Infinity]) {
    test(`a growth, charge or allowance of ${n} is incomplete, never a pass or a fail`, () => {
      const verdicts = [
        calibrate({ observedGrowth: n, chargedGrowth: 0, allowance, controlDetected: true }),
        calibrate({ observedGrowth: 1000, chargedGrowth: n, allowance, controlDetected: true }),
        calibrate({
          observedGrowth: 1000,
          chargedGrowth: 0,
          allowance: { bytes: n, complete: true },
          controlDetected: true,
        }),
      ];
      for (const v of verdicts)
        expect(v).toEqual({ outcome: 'incomplete', reason: 'invalid-sample' });
    });
  }

  test('a negative allowance is incomplete', () => {
    expect(
      calibrate({
        observedGrowth: 0,
        chargedGrowth: 0,
        allowance: { bytes: -1, complete: true },
        controlDetected: true,
      })
    ).toEqual({ outcome: 'incomplete', reason: 'invalid-sample' });
  });

  test('an allowance needs two finite samples and a finite floor', () => {
    expect(noiseAllowance([], { minSamples: 0 }).complete).toBe(false);
    expect(noiseAllowance([5], { minSamples: 1 }).complete).toBe(false);
    expect(noiseAllowance([5, 6], { minSamples: Number.NaN }).complete).toBe(false);
    expect(noiseAllowance([1, 2, 3, 4, 5], { floorBytes: Number.NaN }).complete).toBe(false);
    expect(noiseAllowance([1, 2, 3, 4, 5], { floorBytes: Infinity }).complete).toBe(false);
    expect(noiseAllowance([1, 2, 3, 4, Infinity]).complete).toBe(false);
    expect(noiseAllowance([1, 2], { minSamples: 2, floorBytes: 0 })).toEqual({
      bytes: 2,
      complete: true,
    });
  });
});
