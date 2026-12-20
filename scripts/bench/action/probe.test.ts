// Caller attribution over the real recorders of the engine (`reads.ts`, `probe.ts`): the read
// inventory and its link to the store work probe, measured zeros, exclusive attribution of nested
// probes, overlapping probes, a reset counter, a failed action, and an injected extra traversal
// that the probe must detect (diagnostics.md, "A probe that cannot detect its own injected
// regression cannot provide evidence").

import { afterAll, beforeAll, describe, expect, test } from 'bun:test';
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { workCounterNames, type WorkCounter } from '../../../packages/core/src/store/work-probe.ts';
import {
  readXlsx,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
} from '../../../packages/core/src/store/index.ts';
import { sheetIndexTestRecorder } from '../../../packages/core/src/store/workbook/sheet-index.ts';
import { gridWorkbook } from '../workbooks.ts';
import { createActionCollector, type ActionCollector } from './collector.ts';
import { createProbe, type ProbeResult } from './probe.ts';
import {
  counterId,
  diffSamples,
  MEASURED_READS,
  readInventory,
  UNMEASURED_WORK_PROBE_READS,
  WORK_PROBE_COUNTERS,
  workProbeReads,
  type ReadDelta,
} from './reads.ts';
import { checkReport } from './reconcile.ts';
import { ID_PATTERN, UNITS } from './schema.ts';
import { TestEditor } from './test-editor.ts';
import { RUN } from './test-support.ts';

const ROOT = join(import.meta.dir, '../../..');
const ROWS = 200;
const COLS = 20;

/** The count of one counter of one read in a probe result. A missing counter throws. */
function countOf(deltas: readonly ReadDelta[], read: string, counter: string): number {
  const d = deltas.find((x) => x.read === read && x.counter === counter);
  if (!d) throw new Error(`no measurement of ${read} ${counter}`);
  return d.count;
}

const collector = (): ActionCollector => createActionCollector({ run: RUN });

describe('the read inventory', () => {
  test('the work probe table names exactly the counters of the store work probe', () => {
    expect(Object.keys(WORK_PROBE_COUNTERS).sort()).toEqual([...workCounterNames()].sort());
    const reads = workProbeReads();
    const counters = reads.flatMap((r) => r.counters.map((c) => c.counter));
    expect(counters.sort()).toEqual([...workCounterNames()].sort());
  });

  test('a snapshot key with no entry, or an entry with no key, refuses the link', () => {
    const all = Object.fromEntries(workCounterNames().map((k) => [k, 0])) as Record<string, number>;
    expect(() => workProbeReads({ snapshot: () => ({ ...all, newCounter: 0 }) })).toThrow(
      /no read entry: newCounter/
    );
    const { blockedCellsBuilds: _, ...lacking } = all;
    expect(() => workProbeReads({ snapshot: () => lacking })).toThrow(
      /lacks or breaks counters: blockedCellsBuilds/
    );
    expect(() =>
      workProbeReads({ snapshot: () => ({ ...all, formulaScans: Number.NaN }) })
    ).toThrow(/formulaScans/);
    // A counter that disappears after the link is refused at the next sample, never read as 0.
    let snap: Record<string, number> = all;
    const reads = workProbeReads({ snapshot: () => snap });
    snap = lacking;
    expect(() => readInventory(reads).sample()).toThrow(/blockedCellsBuilds/);
  });

  test('each read has a unique identifier, allowed units and a source that exists', () => {
    const inv = readInventory();
    const ids = inv.reads.map((r) => r.id);
    expect(new Set(ids).size).toBe(ids.length);
    for (const r of inv.reads) {
      expect(ID_PATTERN.test(r.id)).toBe(true);
      expect(r.status).toBe('measured');
      for (const c of r.counters) {
        expect(UNITS).toContain(c.unit);
        expect(ID_PATTERN.test(counterId(c.counter))).toBe(true);
      }
      const [path, symbol] = r.source.split('#');
      expect(existsSync(join(ROOT, path!))).toBe(true);
      if (symbol) expect(readFileSync(join(ROOT, path!), 'utf8')).toContain(symbol);
    }
    const sample = inv.sample();
    for (const r of inv.reads)
      for (const c of r.counters)
        expect(Number.isSafeInteger(sample.get(r.id)![c.counter])).toBe(true);
  });

  test('a read with no recorder is unmeasured and gets no work record', () => {
    const inv = readInventory([...MEASURED_READS, ...UNMEASURED_WORK_PROBE_READS]);
    const c = collector();
    const a = c.startAction('grid.select');
    let result: ProbeResult | undefined;
    createProbe(c, inv).run(
      a,
      { owner: 'editor', caller: 'editor.select', phase: 'dispatch' },
      () => 0,
      (r) => (result = r)
    );
    c.endAction(a, 'completed');
    const r = c.report();
    expect(result!.unmeasured).toContain('store.blocked-cells');
    expect(r.work.some((w) => w.read === 'store.blocked-cells')).toBe(false);
    // A measured read gets a record even at 0: a measured zero is not an unknown.
    expect(
      r.work.find((w) => w.read === 'store.sheet-index' && w.counter === 'builds')?.count
    ).toBe(0);
  });
});

describe('probes over a real editor', () => {
  let h: TestEditor;
  const inv = readInventory();

  beforeAll(async () => {
    h = new TestEditor();
    await h.open(gridWorkbook(ROWS, COLS));
    // A warm commit, so the measured commits reuse the fonts and caches of a used editor.
    h.commit(10, 3, '7001');
    h.paint();
  });
  afterAll(() => h.close());

  const commitOnce = (row: number, value: string) => () => {
    h.commit(row, 3, value);
    h.paint();
  };

  test('a commit of one number: its counts by read, and a valid complete report', () => {
    const c = collector();
    const probe = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    let result: ProbeResult | undefined;
    probe.run(
      a,
      { owner: 'editor', caller: 'editor.commit', phase: 'transact' },
      commitOnce(20, '7123'),
      (r) => (result = r)
    );
    c.endAction(a, 'completed');
    // Check the result before accepting the counts.
    expect(h.content(20, 3)).toBe('7123');
    const d = result!.deltas;
    // The pins of `edit-bench-gates.test.ts` at this size: one row measured, no other row read,
    // and no full index build: the index and the row axis of the new revision are derived from
    // the changed row (`row-delta.ts`, `layout/row-axis-delta.ts`).
    expect(countOf(d, 'layout.row-height', 'measured')).toBe(1);
    expect(countOf(d, 'layout.row-height', 'cached')).toBe(0);
    expect(countOf(d, 'layout.row-axis', 'row-axis-deltas')).toBe(1);
    expect(countOf(d, 'layout.row-axis', 'row-axis-builds')).toBe(0);
    expect(countOf(d, 'store.sheet-index', 'builds')).toBe(0);
    expect(countOf(d, 'store.sheet-index', 'cells')).toBe(0);
    expect(countOf(d, 'store.sheet-index-delta', 'sheet-index-deltas')).toBe(1);
    expect(countOf(d, 'store.sheet-index-delta', 'sheet-index-rows-reindexed')).toBe(1);
    expect(countOf(d, 'store.touched-parts', 'touched-part-checks')).toBeGreaterThanOrEqual(1);
    const r = c.report();
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
    expect(r.complete).toBe(true);
    // Every measured counter has one record for the span, zeros included.
    const counters = inv.reads.reduce((n, x) => n + x.counters.length, 0);
    expect(r.work).toHaveLength(counters);
    expect(r.work.every((w) => w.caller === 'editor.commit' && w.owner === 'editor')).toBe(true);
  });

  test('an injected extra index build is detected (negative control)', () => {
    const c = collector();
    const probe = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    const fault = () => {
      commitOnce(21, '7124')();
      // The fault: a second, unneeded index build of an equal worksheet part.
      const pkg = readXlsx(gridWorkbook(4, 2));
      if (!pkg.ok) throw new Error('the fault workbook did not open');
      const part = xmlPartOf(pkg.pkg, workbookIndex(pkg.pkg)!.sheets[0]!.partName);
      sheetIndex(part!);
    };
    let result: ProbeResult | undefined;
    probe.run(
      a,
      { owner: 'editor', caller: 'editor.commit', phase: 'transact' },
      fault,
      (r) => (result = r)
    );
    c.endAction(a, 'completed');
    expect(h.content(21, 3)).toBe('7124');
    // The commit derives its index; the fault is the only full build.
    expect(countOf(result!.deltas, 'store.sheet-index', 'builds')).toBe(1);
  });

  test('a warm selection move does no counted read work, at four times the rows', async () => {
    const moveWork = async (rows: number): Promise<readonly ReadDelta[]> => {
      const e = new TestEditor();
      try {
        await e.open(gridWorkbook(rows, COLS));
        e.editor.select({ row: 5, col: 2 });
        e.paint();
        const c = collector();
        const a = c.startAction('grid.select');
        let result: ProbeResult | undefined;
        createProbe(c, inv).run(
          a,
          { owner: 'editor', caller: 'editor.select', phase: 'dispatch' },
          () => {
            e.editor.select({ row: 6, col: 3 });
            e.paint();
          },
          (r) => (result = r)
        );
        c.endAction(a, 'completed');
        expect(e.editor.snapshot().activeCell?.ref).toBe('D7');
        return result!.deltas;
      } finally {
        e.close();
      }
    };
    const small = await moveWork(ROWS);
    const large = await moveWork(4 * ROWS);
    for (const [read, counter] of [
      ['store.sheet-index', 'builds'],
      ['layout.row-height', 'measured'],
      ['layout.row-height', 'cached'],
      ['store.formula-scan', 'formula-scans'],
      ['editor.sheet-facts', 'sheet-facts-builds'],
    ] as const) {
      expect(countOf(small, read, counter)).toBe(0);
      expect(countOf(large, read, counter)).toBe(0);
    }
    // No counter grows with the unrelated rows, except the steps of each binary search of the
    // sorted cell keys, which grow with the logarithm of the stored cells: each search takes at
    // most ceil(log2(n + 1)) steps (`scripts/hang/engine-run.ts`).
    const LOG_STEPS = 'search-steps';
    const flat = (x: readonly ReadDelta[]) =>
      x.filter((d) => d.counter !== LOG_STEPS).map((d) => [d.read, d.counter, d.count]);
    expect(flat(large)).toEqual(flat(small));
    const searches = countOf(large, 'layout.window', 'searches');
    expect(searches).toBe(countOf(small, 'layout.window', 'searches'));
    expect(countOf(large, 'layout.window', LOG_STEPS)).toBeLessThanOrEqual(
      searches * Math.ceil(Math.log2(4 * ROWS * COLS + 1))
    );
  });

  test('nested probes attribute work exclusively, with no double count', () => {
    const c = collector();
    const probe = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    const before = inv.sample();
    let outer: ProbeResult | undefined;
    let inner: ProbeResult | undefined;
    probe.run(
      a,
      { owner: 'editor', caller: 'editor.commit', phase: 'transact' },
      () => {
        h.commit(22, 3, '7125');
        probe.run(
          a,
          { owner: 'layout', caller: 'editor.render', phase: 'layout' },
          () => h.paint(),
          (r) => (inner = r)
        );
      },
      (r) => (outer = r)
    );
    const total = diffSamples(inv, before, inv.sample());
    c.endAction(a, 'completed');
    expect(h.content(22, 3)).toBe('7125');
    for (const t of total)
      expect(
        countOf(outer!.deltas, t.read, t.counter) + countOf(inner!.deltas, t.read, t.counter)
      ).toBe(t.count);
    // One row measured in all, by one of the two spans, never by both.
    expect(
      countOf(inner!.deltas, 'layout.row-height', 'measured') +
        countOf(outer!.deltas, 'layout.row-height', 'measured')
    ).toBe(1);
    // The render span owns the window lookups of its frame.
    expect(countOf(inner!.deltas, 'layout.window', 'looked')).toBeGreaterThan(0);
    expect(checkReport(c.report()).ok).toBe(true);
  });
});

describe('probe faults', () => {
  const inv = readInventory();
  const spanInput = { owner: 'test', caller: 'test.probe', phase: 'deferred' } as const;

  test('two async probes that overlap, neither inside the other, are ambiguous', async () => {
    const c = collector();
    const probe = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    const b = c.startAction('grid.commit');
    const results: ProbeResult[] = [];
    await Promise.all([
      probe.run(
        a,
        spanInput,
        () => Bun.sleep(5),
        (r) => results.push(r)
      ),
      probe.run(
        b,
        spanInput,
        () => Bun.sleep(5),
        (r) => results.push(r)
      ),
    ]);
    c.endAction(a, 'completed');
    c.endAction(b, 'completed');
    expect(results.map((r) => r.ambiguous)).toEqual([true, true]);
    const r = c.report();
    expect(r.complete).toBe(false);
    expect(r.gaps).toContain('overlapping-probe');
  });

  test('an async probe inside another, and probes in sequence, are not ambiguous', async () => {
    const c = collector();
    const probe = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    const results: ProbeResult[] = [];
    await probe.run(
      a,
      spanInput,
      async () => {
        await Bun.sleep(1);
        await probe.run(
          a,
          spanInput,
          () => Bun.sleep(1),
          (r) => results.push(r)
        );
      },
      (r) => results.push(r)
    );
    await probe.run(
      a,
      spanInput,
      () => Bun.sleep(1),
      (r) => results.push(r)
    );
    c.endAction(a, 'completed');
    expect(results.map((r) => r.ambiguous)).toEqual([false, false, false]);
    expect(c.report().complete).toBe(true);
    expect(probe.open).toBe(0);
  });

  test('a counter reset inside a probe makes the report incomplete', () => {
    const c = collector();
    const a = c.startAction('grid.commit');
    createProbe(c, inv).run(a, spanInput, () => {
      const pkg = readXlsx(gridWorkbook(4, 2));
      if (pkg.ok) sheetIndex(xmlPartOf(pkg.pkg, workbookIndex(pkg.pkg)!.sheets[0]!.partName)!);
      sheetIndexTestRecorder().reset();
    });
    c.endAction(a, 'completed');
    const r = c.report();
    expect(r.gaps).toContain('counter-reset');
    expect(r.work.every((w) => w.count >= 0)).toBe(true);
  });

  test('a measured function that throws closes its span as failed and passes the error on', async () => {
    const c = collector();
    const probe = createProbe(c, inv);
    const a = c.startAction('grid.commit');
    expect(() =>
      probe.run(a, spanInput, () => {
        throw new Error('refused');
      })
    ).toThrow('refused');
    await expect(probe.run(a, spanInput, () => Promise.reject(new Error('late')))).rejects.toThrow(
      'late'
    );
    c.endAction(a, 'failed');
    const r = c.report();
    expect(r.lifecycle.filter((l) => l.span !== null && l.state === 'failed')).toHaveLength(2);
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
    expect(r.complete).toBe(true);
  });

  test('every work probe counter has a read entry with the unit of its table', () => {
    for (const [key, entry] of Object.entries(WORK_PROBE_COUNTERS) as [
      WorkCounter,
      (typeof WORK_PROBE_COUNTERS)[WorkCounter],
    ][]) {
      const read = inv.entry(entry.read)!;
      expect(read.counters.find((c) => c.counter === key)?.unit).toBe(entry.unit);
    }
  });
});
