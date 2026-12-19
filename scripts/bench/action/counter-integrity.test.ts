// Counter integrity of the action work checks (`probe.ts`, `reads.ts`, `subscriptions.ts`). Each
// fault here once gave a wrong count with a complete report: a child probe that outlives its
// parent, two probe objects that overlap, a sampled counter that disappears, and a tracker that
// changed how often a listener runs. Each must now give the right count, or refuse the count and
// mark the report incomplete. It never guesses (diagnostics.md, "A probe that cannot detect its
// own injected regression cannot provide evidence").

import { afterAll, afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { createXlsxEditor } from '../../../packages/core/src/editor/create-editor.ts';
import { buildXlsx, c as cell, row } from '../../fixtures/builder.ts';
import { gridWorkbook } from '../workbooks.ts';
import { createActionCollector, type ActionCollector } from './collector.ts';
import { createProbe, type ProbeResult } from './probe.ts';
import { diffSamples, readInventory, type ReadEntry, type ReadSample } from './reads.ts';
import { checkReport } from './reconcile.ts';
import type { SpanInput } from './collector.ts';
import { trackSubscriptions } from './subscriptions.ts';
import { substituteFont, TestEditor } from './test-editor.ts';
import { RUN } from './test-support.ts';

/** A synthetic read whose counter the test sets. */
function fakeRead(): { set(v: Record<string, unknown>): void; entry: ReadEntry } {
  let value: Record<string, unknown> = { cells: 0 };
  return {
    set: (v) => (value = v),
    entry: {
      id: 'store.scan',
      owner: 'store',
      source: 'test',
      counters: [{ counter: 'cells', unit: 'cell' }],
      input: 'revision',
      callers: [],
      invalidation: [],
      release: 'weak-key',
      status: 'measured',
      sample: () => value as Record<string, number>,
    },
  };
}

const outerInput: SpanInput = { owner: 'editor', phase: 'transact', caller: 'test.outer' };
const innerInput: SpanInput = { owner: 'store', phase: 'index', caller: 'test.inner' };

/** The work records of a report, as caller and count. */
const workOf = (c: ActionCollector) => c.report().work.map((w) => [w.caller, w.count]);

describe('probe attribution', () => {
  test('a child that outlives its parent is ambiguous: no double count, an incomplete report', async () => {
    const read = fakeRead();
    const inv = readInventory([read.entry]);
    const c = createActionCollector({ run: RUN });
    const probe = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    const results: ProbeResult[] = [];
    const gate = Promise.withResolvers<void>();
    let task: Promise<void> | undefined;
    probe.run(
      a,
      outerInput,
      () => {
        task = probe.run(
          a,
          innerInput,
          async () => {
            read.set({ cells: 1 });
            await gate.promise;
            read.set({ cells: 2 });
          },
          (r) => results.push(r)
        );
      },
      (r) => results.push(r)
    );
    gate.resolve();
    await task;
    c.endAction(a, 'completed');
    expect(results.map((r) => [r.ambiguous, r.deltas.length])).toEqual([
      [true, 0],
      [true, 0],
    ]);
    const r = c.report();
    expect(r.work).toEqual([]);
    expect(r.gaps).toContain('overlapping-probe');
    expect(r.complete).toBe(false);
    expect(checkReport(r).ok).toBe(true);
    expect(probe.open).toBe(0);
  });

  test('work between starting and awaiting a child cannot be assigned to that child', async () => {
    const read = fakeRead();
    const c = createActionCollector({ run: RUN });
    const probe = createProbe(c, readInventory([read.entry]));
    const a = c.startAction('grid.commit');
    const results: ProbeResult[] = [];
    await probe.run(
      a,
      outerInput,
      async () => {
        const child = probe.run(
          a,
          innerInput,
          async () => {
            await Promise.resolve();
            read.set({ cells: 2 });
          },
          (r) => results.push(r)
        );
        read.set({ cells: 1 });
        await child;
      },
      (r) => results.push(r)
    );
    c.endAction(a, 'completed');
    expect(results.map((r) => r.ambiguous)).toEqual([true, true]);
    expect(c.report().work).toEqual([]);
    expect(c.report().gaps).toContain('overlapping-probe');
  });

  test('a child that outlives its parent makes each outer probe ambiguous too', async () => {
    const read = fakeRead();
    const inv = readInventory([read.entry]);
    const c = createActionCollector({ run: RUN });
    const probe = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    const results: ProbeResult[] = [];
    const gate = Promise.withResolvers<void>();
    await probe.run(
      a,
      { ...outerInput, caller: 'test.root' },
      async () => {
        let task: Promise<void> | undefined;
        probe.run(
          a,
          outerInput,
          () => {
            task = probe.run(
              a,
              innerInput,
              () => gate.promise,
              (r) => results.push(r)
            );
          },
          (r) => results.push(r)
        );
        read.set({ cells: 4 });
        gate.resolve();
        await task;
      },
      (r) => results.push(r)
    );
    c.endAction(a, 'completed');
    expect(results.map((r) => r.ambiguous)).toEqual([true, true, true]);
    expect(c.report().work).toEqual([]);
  });

  test('two probe objects that overlap are ambiguous: no double count', async () => {
    const read = fakeRead();
    const inv = readInventory([read.entry]);
    const c = createActionCollector({ run: RUN });
    const first = createProbe(c, inv);
    const second = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    const results: ProbeResult[] = [];
    const gate = Promise.withResolvers<void>();
    const task = first.run(
      a,
      outerInput,
      async () => {
        read.set({ cells: 1 });
        await gate.promise;
      },
      (r) => results.push(r)
    );
    second.run(
      a,
      innerInput,
      () => read.set({ cells: 2 }),
      (r) => results.push(r)
    );
    gate.resolve();
    await task;
    c.endAction(a, 'completed');
    expect(results.map((r) => r.ambiguous)).toEqual([true, true]);
    const r = c.report();
    expect(r.work).toEqual([]);
    expect(r.gaps).toContain('overlapping-probe');
  });

  test('a probe of one object inside a probe of another is nested, with exclusive counts', () => {
    const read = fakeRead();
    const inv = readInventory([read.entry]);
    const outerCollector = createActionCollector({ run: RUN });
    const innerCollector = createActionCollector({ run: RUN });
    const outer = createProbe(outerCollector, inv);
    const inner = createProbe(innerCollector, inv);
    const a = outerCollector.startAction('grid.commit');
    const b = innerCollector.startAction('grid.commit');
    outer.run(a, outerInput, () => {
      read.set({ cells: 1 });
      inner.run(b, innerInput, () => read.set({ cells: 3 }));
    });
    outerCollector.endAction(a, 'completed');
    innerCollector.endAction(b, 'completed');
    expect(workOf(outerCollector)).toEqual([['test.outer', 1]]);
    expect(workOf(innerCollector)).toEqual([['test.inner', 2]]);
    expect(outerCollector.report().complete).toBe(true);
    expect(innerCollector.report().complete).toBe(true);
  });

  test('a reset inside an inner probe makes that counter unknown for both probes', () => {
    const read = fakeRead();
    const other = {
      ...fakeRead().entry,
      id: 'store.other',
      sample: () => ({ cells: 5 }),
    } satisfies ReadEntry;
    const inv = readInventory([read.entry, other]);
    const c = createActionCollector({ run: RUN });
    const probe = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    read.set({ cells: 6 });
    probe.run(a, outerInput, () => {
      read.set({ cells: 9 });
      probe.run(a, innerInput, () => read.set({ cells: 1 }));
    });
    c.endAction(a, 'completed');
    const r = c.report();
    expect(r.gaps).toContain('counter-reset');
    // The reset counter has no record; the counter of the other read keeps its measured zero.
    expect(r.work.map((w) => [w.caller, w.read, w.count])).toEqual([
      ['test.inner', 'store.other', 0],
      ['test.outer', 'store.other', 0],
    ]);
  });

  test('a counter that disappears is refused, never read as zero', () => {
    const read = fakeRead();
    const inv = readInventory([read.entry]);
    const c = createActionCollector({ run: RUN });
    const probe = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    expect(() => probe.run(a, outerInput, () => read.set({}))).toThrow(/lacks the counter cells/);
    expect(probe.open).toBe(0);
    c.endAction(a, 'completed');
    const r = c.report();
    expect(r.work).toEqual([]);
    expect(r.gaps).toContain('failed-setup');
    expect(r.lifecycle.some((l) => l.span !== null && l.state === 'failed')).toBe(true);
    // A broken counter before the measured function opens no span.
    let ran = false;
    expect(() => probe.run(a, outerInput, () => (ran = true))).toThrow(/lacks the counter/);
    expect(ran).toBe(false);
    expect(probe.open).toBe(0);
  });

  test('a throwing result callback never hides the error of the measured function', async () => {
    const read = fakeRead();
    const inv = readInventory([read.entry]);
    const c = createActionCollector({ run: RUN });
    const probe = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    const original = new Error('measured');
    const callback = new Error('callback');
    const fail = () => {
      throw callback;
    };
    let caught: unknown;
    try {
      probe.run(
        a,
        outerInput,
        () => {
          throw original;
        },
        fail
      );
    } catch (error) {
      caught = error;
    }
    expect(caught).toBeInstanceOf(AggregateError);
    expect((caught as AggregateError).errors).toEqual([original, callback]);
    const late = await probe
      .run(a, outerInput, () => Promise.reject(original), fail)
      .catch((e: unknown) => e);
    expect((late as AggregateError).errors).toEqual([original, callback]);
    // With no error of its own, the callback error goes on as it is.
    expect(() => probe.run(a, outerInput, () => 0, fail)).toThrow(callback);
    expect(probe.open).toBe(0);
  });
});

describe('sample checks', () => {
  const read = fakeRead();
  const inv = readInventory([read.entry]);
  const sample = (v: Record<string, number>): ReadSample => new Map([['store.scan', v]]);

  test('a missing, extra or broken counter, or a missing or unknown read, throws', () => {
    const ok = sample({ cells: 1 });
    expect(diffSamples(inv, ok, sample({ cells: 3 })).map((d) => d.count)).toEqual([2]);
    expect(() => diffSamples(inv, ok, sample({}))).toThrow(/lacks the counter cells/);
    expect(() => diffSamples(inv, sample({}), ok)).toThrow(/lacks the counter cells/);
    expect(() => diffSamples(inv, ok, sample({ cells: 1, rows: 1 }))).toThrow(/unknown counters/);
    for (const bad of [Number.NaN, -1, 1.5, Number.POSITIVE_INFINITY])
      expect(() => diffSamples(inv, ok, sample({ cells: bad }))).toThrow(/whole nonnegative/);
    expect(() => diffSamples(inv, ok, new Map())).toThrow(/after sample lacks the read/);
    expect(() =>
      diffSamples(inv, ok, new Map([...sample({ cells: 1 }), ['store.other', { cells: 1 }]]))
    ).toThrow(/no measured entry: store.other/);
  });

  test('an inventory sample refuses a sample function that breaks its entry', () => {
    read.set({ cells: 2, rows: 1 });
    expect(() => inv.sample()).toThrow(/unknown counters rows/);
    read.set({ cells: '2' });
    expect(() => inv.sample()).toThrow(/whole nonnegative/);
    read.set({ cells: 2 });
    expect(inv.sample().get('store.scan')).toEqual({ cells: 2 });
  });
});

describe('probes over a real editor', () => {
  let h: TestEditor;
  const inv = readInventory();

  beforeAll(async () => {
    h = new TestEditor();
    await h.open(gridWorkbook(50, 8));
    h.commit(5, 2, '1');
    h.paint();
  });
  afterAll(() => h.close());

  test('two probe objects, nested over a commit and its paint: totals equal the counters', () => {
    const outerCollector = createActionCollector({ run: RUN });
    const innerCollector = createActionCollector({ run: RUN });
    const a = outerCollector.startAction('grid.commit');
    const b = innerCollector.startAction('grid.commit');
    const before = inv.sample();
    createProbe(outerCollector, inv).run(a, outerInput, () => {
      h.commit(7, 2, '4321');
      createProbe(innerCollector, inv).run(b, { ...innerInput, owner: 'layout' }, () => h.paint());
    });
    const total = diffSamples(inv, before, inv.sample());
    outerCollector.endAction(a, 'completed');
    innerCollector.endAction(b, 'completed');
    expect(h.content(7, 2)).toBe('4321');
    const reports = [outerCollector.report(), innerCollector.report()];
    for (const r of reports) {
      expect(checkReport(r)).toEqual({ ok: true, errors: [] });
      expect(r.complete).toBe(true);
    }
    const sum = new Map<string, number>();
    for (const w of reports.flatMap((r) => r.work))
      sum.set(`${w.read}|${w.counter}`, (sum.get(`${w.read}|${w.counter}`) ?? 0) + w.count);
    for (const t of total) expect(sum.get(`${t.read}|${t.counter}`)).toBe(t.count);
    expect(total.some((t) => t.count > 0)).toBe(true);
  });

  test('a paint left running after its commit probe returns is refused, not split', async () => {
    const c = createActionCollector({ run: RUN });
    const probe = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    let paint: Promise<void> | undefined;
    probe.run(a, outerInput, () => {
      h.commit(8, 2, '55');
      paint = probe.run(a, { ...innerInput, owner: 'layout' }, async () => {
        await Promise.resolve();
        h.paint();
      });
    });
    await paint;
    c.endAction(a, 'completed');
    expect(h.content(8, 2)).toBe('55');
    const r = c.report();
    expect(r.work).toEqual([]);
    expect(r.gaps).toContain('overlapping-probe');
    expect(checkReport(r).ok).toBe(true);
  });
});

describe('subscription tracking keeps the listener rules of the editor', () => {
  test.each(['attach', 'before', 'after', 'complete'])(
    'a synchronous first delivery and a lifecycle result of %s',
    (mode) => {
      const active = new Set<() => void>();
      const host = {
        subscribe(listener: () => void) {
          active.add(listener);
          listener();
          if (mode === 'attach') throw new Error('attach');
          return () => {
            if (mode === 'before') throw new Error('before');
            active.delete(listener);
            if (mode === 'after') throw new Error('after');
          };
        },
      };
      const tracker = trackSubscriptions(host);
      const run = () => tracker.as('host.pane', () => host.subscribe(() => {}))();
      if (mode === 'complete') run();
      else expect(run).toThrow(mode);
      expect(tracker.byCaller().get('host.pane')).toMatchObject({
        notified: 1,
        ambiguous: mode !== 'complete',
      });
      expect(active.size).toBe(mode === 'attach' || mode === 'before' ? 1 : 0);
      const c = createActionCollector({ run: RUN });
      const a = c.startAction('pane.open');
      const span = c.openSpan(a, outerInput);
      const record = () => tracker.record(c, span);
      if (mode === 'complete') expect(record).not.toThrow();
      else {
        expect(record).toThrow(/host.pane are unknown/);
        expect(c.report().gaps).toContain('unmeasured-read');
      }
      tracker.restore();
    }
  );
  const workbook = buildXlsx({
    sheets: [{ name: 'Data', rows: row(1, [cell('A1', 1), cell('B1', 2)]) }],
  });
  let editors: ReturnType<typeof createXlsxEditor>[] = [];
  afterEach(() => {
    for (const e of editors) e.destroy();
    editors = [];
  });

  async function opened() {
    const editor = createXlsxEditor({ fonts: substituteFont() });
    editors.push(editor);
    const status = await editor.load(workbook);
    if (status.status !== 'ready') throw new Error('the workbook did not open');
    return editor;
  }

  /** The calls of one listener, subscribed twice, before and after one release. */
  async function duplicate(track: boolean, method: 'subscribe' | 'on') {
    const editor = await opened();
    const tracker = track ? trackSubscriptions(editor) : undefined;
    let calls = 0;
    const fn = () => void (calls += 1);
    const add = () =>
      tracker
        ? tracker.as('host.pane', () =>
            method === 'subscribe' ? editor.subscribe(fn) : editor.on('selectionChange', fn)
          )
        : method === 'subscribe'
          ? editor.subscribe(fn)
          : editor.on('selectionChange', fn);
    const one = add();
    const two = add();
    editor.select({ row: 0, col: 1 });
    const first = calls;
    one();
    editor.select({ row: 0, col: 0 });
    const second = calls;
    two();
    editor.select({ row: 0, col: 1 });
    return { calls: [first, second, calls], tracker };
  }

  test('a duplicate subscribe(fn) runs as often as with no tracker', async () => {
    const plain = await duplicate(false, 'subscribe');
    const tracked = await duplicate(true, 'subscribe');
    expect(plain.calls).toEqual([1, 1, 1]);
    expect(tracked.calls).toEqual(plain.calls);
  });

  test('a duplicate on(event, fn) runs as often as with no tracker', async () => {
    const plain = await duplicate(false, 'on');
    const tracked = await duplicate(true, 'on');
    expect(plain.calls).toEqual([2, 3, 3]);
    expect(tracked.calls).toEqual(plain.calls);
  });

  test('a listener with two live subscriptions is ambiguous, and its counts are refused', async () => {
    const { tracker } = await duplicate(true, 'subscribe');
    const counts = tracker!.byCaller().get('host.pane')!;
    expect(counts).toMatchObject({ added: 2, removed: 2, ambiguous: true });
    expect(tracker!.ambiguous).toBe(true);
    const c = createActionCollector({ run: RUN });
    const a = c.startAction('pane.open');
    const s = c.openSpan(a, { owner: 'adapter', caller: 'host.pane', phase: 'notify' });
    expect(() => tracker!.record(c, s)).toThrow(/host.pane are unknown/);
  });

  test('one listener subscribed again after its release stays attributable', async () => {
    const editor = await opened();
    const tracker = trackSubscriptions(editor);
    const fn = () => {};
    for (let open = 0; open < 2; open += 1) {
      const off = tracker.as('host.pane', () => editor.subscribe(fn));
      editor.select({ row: 0, col: open % 2 === 0 ? 1 : 0 });
      off();
    }
    editor.select({ row: 0, col: 1 });
    expect(tracker.byCaller().get('host.pane')).toEqual({
      added: 2,
      removed: 2,
      active: 0,
      peak: 1,
      notified: 2,
      duplicateReleases: 0,
      ambiguous: false,
    });
  });

  test('a subscribe call that throws counts no subscription', () => {
    const target = {
      subscribe(): () => void {
        throw new Error('closed');
      },
    };
    const tracker = trackSubscriptions(target);
    expect(() => tracker.as('host.pane', () => target.subscribe())).toThrow('closed');
    expect(tracker.added).toBe(0);
    expect(tracker.byCaller().size).toBe(0);
  });
});
