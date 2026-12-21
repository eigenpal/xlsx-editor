/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Views of the host bridge: deterministic bounded pages within the client's credit, the result
// generation and writer token of each read (protocol version 3), reader recovery, typed view
// refusals, and the manual quantity case of the acceptance plan (section 2).
import { describe, expect, test } from 'bun:test';
import type { ViewCell } from '../../workbook/protocol';
import type { BridgeCell, PageMessage } from '../contract';
import type { BridgeCalculate, BridgeCalculationResult } from '../ports';
import {
  AREA,
  GEN,
  TOKEN,
  ack,
  calculate,
  edit,
  hello,
  items,
  setup,
  view,
  type Setup,
} from './harness';

/** Acknowledge every page of `viewId` until the last one; the cells, in order. */
async function readAll(h: Setup, viewId: number): Promise<BridgeCell[]> {
  const cells: BridgeCell[] = [];
  let next = 0;
  for (let round = 0; round < 64; round += 1) {
    const pages = h.of('page').filter((p) => p.viewId === viewId && p.sequence >= next);
    if (pages.length === 0) break;
    for (const p of pages) {
      expect(p.sequence).toBe(next);
      next += 1;
      cells.push(...p.cells);
      // As the core client does, the last page is acknowledged too.
      await h.send(ack(viewId, p.sequence, p.runId));
      if (p.last) return cells;
    }
  }
  throw new Error('no last page');
}

const totals = (cells: readonly BridgeCell[]) =>
  cells.filter((c) => c.col === 3 && c.row > 0).map((c) => [c.text, c.state]);

describe('pages within credit', () => {
  for (const pageBytes of [30, 58]) {
    test(`refuse a page when its first cell or header exceeds ${pageBytes} bytes`, async () => {
      const h = setup({ limits: { pageBytes } });
      await h.send(view(1, 1, 4));
      expect(h.of('page')).toEqual([]);
      expect(h.of('view-refused')).toMatchObject([{ viewId: 1, revision: 1, code: 'too-large' }]);
    });
  }
  test('one read ahead, exact last page, sequences from 0, never past the credit', async () => {
    const h = setup({ limits: { readCells: 4, pageCells: 4 } });
    await h.send(view(1, 1, 2));
    // 13 cells in reads and pages of 4: a read ahead before each draining page finds the end.
    let pages = h.of('page');
    expect(pages.map((p) => [p.sequence, p.last, p.cells.length])).toEqual([
      [0, false, 4],
      [1, false, 4],
    ]);
    expect(h.access.reads.length).toBe(3);
    // No acknowledgement: no more pages, whatever else arrives.
    await h.send(ack(1, 5));
    await h.send(ack(2, 0));
    expect(h.of('page').length).toBe(2);
    expect(h.bridge.counters().badAcks).toBe(2);
    await h.send(ack(1, 0));
    await h.send(ack(1, 1));
    pages = h.of('page');
    expect(pages.map((p) => [p.sequence, p.last, p.cells.length])).toEqual([
      [0, false, 4],
      [1, false, 4],
      [2, false, 4],
      [3, true, 1],
    ]);
    expect(pages.every((p) => p.revision === 1 && p.runId === 0 && p.generation === GEN)).toBe(
      true
    );
    expect(pages.every((p) => p.bytes >= 40 && p.bytes <= 256 * 1024)).toBe(true);
    // Each read named the view's revision and generation 0, with no writer token.
    expect(h.access.reads.every((q) => q.revision === 1 && q.generation === 0)).toBe(true);
    expect(h.access.reads.some((q) => 'writerToken' in q)).toBe(false);
  });

  test('a credit above four is held to four', async () => {
    const h = setup({ limits: { readCells: 1, pageCells: 1 } });
    await h.send(view(1, 1, 16));
    expect(h.of('page').length).toBe(4);
  });

  test('an empty area gives one empty last page', async () => {
    const h = setup();
    await h.send(view(1, 1, 4, 'Items', { top: 100, left: 0, bottom: 101, right: 3 }));
    expect(h.of('page')).toEqual([
      {
        kind: 'page',
        generation: GEN,
        revision: 1,
        runId: 0,
        viewId: 1,
        sequence: 0,
        last: true,
        bytes: 40,
        cells: [],
      },
    ]);
  });

  test('a page never passes its byte bound: long texts split one read into pages', async () => {
    const h = setup({ limits: { pageBytes: 30_000 } });
    const text = (row: number): ViewCell => ({
      row,
      col: 0,
      value: { kind: 'string', value: 'x'.repeat(10_000) },
      formula: false,
      stale: false,
      origin: 'stored',
    });
    h.access.cells = () => [text(0), text(1), text(2), text(3), text(4)];
    await h.send(view(1, 1, 4, 'Items', { top: 0, left: 0, bottom: 9, right: 0 }));
    const cells = await readAll(h, 1);
    expect(cells.length).toBe(5);
    expect(h.of('page').map((p) => p.cells.length)).toEqual([2, 2, 1]);
    expect(h.of('page').every((p) => p.bytes <= 30_000)).toBe(true);
    expect(h.access.reads.length).toBe(1);
  });

  test('a text past the client bound is an error cell with no text', async () => {
    const h = setup();
    h.access.cells = () => [
      {
        row: 0,
        col: 0,
        value: { kind: 'string', value: 'y'.repeat(40_000) },
        formula: false,
        stale: false,
        origin: 'stored',
      },
      {
        row: 0,
        col: 1,
        value: { kind: 'unknown' },
        formula: false,
        stale: false,
        origin: 'stored',
      },
    ];
    await h.send(view(1, 1));
    expect(h.of('page')[0]!.cells).toEqual([
      { row: 0, col: 0, text: '', state: 'error' },
      { row: 0, col: 1, text: '', state: 'error' },
    ]);
  });
});

describe('typed view refusals and reader recovery', () => {
  test('an unknown sheet, a large area and a read refusal are typed refusals', async () => {
    const h = setup();
    await h.send(view(1, 1, 4, 'Nope'));
    await h.send(view(2, 1, 4, 'Items', { top: 0, left: 0, bottom: 1_000, right: 100 }));
    await h.send(view(3, 1, 4, 'Other'));
    expect(h.of('view-refused')).toEqual([
      { kind: 'view-refused', generation: GEN, viewId: 1, revision: 1, code: 'unknown-sheet' },
      { kind: 'view-refused', generation: GEN, viewId: 2, revision: 1, code: 'too-large' },
      { kind: 'view-refused', generation: GEN, viewId: 3, revision: 1, code: 'unknown-sheet' },
    ]);
    // Only the third view reached the facade, once.
    expect(h.access.reads.length).toBe(1);
  });

  test('a transient read failure is retried on the host timer, from the same cursor', async () => {
    const h = setup({ limits: { readCells: 8 } });
    h.access.readScript = ['pass', { ok: false, failure: 'busy' }];
    await h.send(view(1, 1, 4));
    // The first read passed; the read ahead failed and waits for the timer.
    expect(h.of('page').length).toBe(0);
    expect(h.scheduler.pending).toBe(1);
    h.scheduler.advance(100);
    await h.bridge.settled();
    const cells = await readAll(h, 1);
    expect(cells.length).toBe(13);
    expect(h.access.reads[2]!.after).toBe(h.access.reads[1]!.after);
    expect(h.bridge.counters().readRetries).toBe(1);
  });

  test('retries are bounded, then the view is refused as unavailable', async () => {
    const h = setup({ limits: { readRetries: 2 } });
    h.access.readScript = Array(3).fill({ ok: false, failure: 'cpu-budget' });
    await h.send(view(1, 1));
    h.scheduler.advance(100);
    await h.bridge.settled();
    h.scheduler.advance(200);
    await h.bridge.settled();
    expect(h.of('view-refused')).toMatchObject([{ viewId: 1, code: 'unavailable' }]);
    expect(h.access.reads.length).toBe(3);
    expect(h.scheduler.pending).toBe(0);
  });

  test('forbidden, closed and denied reads', async () => {
    const h = setup();
    h.access.readScript = [
      { ok: false, failure: 'operation-not-granted' },
      { ok: false, failure: 'session-released' },
      { ok: false, failure: 'expired' },
    ];
    await h.send(view(1, 1));
    await h.send(view(2, 1));
    await h.send(view(3, 1));
    expect(h.sent.map((m) => (m.kind === 'view-refused' ? m.code : m.kind))).toEqual([
      'forbidden',
      'closed',
      'denied',
    ]);
  });

  test('an uncertain session parks the view until a write is delivered', async () => {
    const h = setup();
    h.access.writeScript = ['uncertain-commit'];
    await h.send(edit(1, 1));
    h.access.readScript = [{ ok: false, failure: 'uncertain' }];
    await h.send(view(1, 1));
    expect(h.sent).toEqual([]);
    expect(h.bridge.counters().parked).toBe(1);
    // The client's retry gets the duplicate receipt; the parked view of revision 1 is obsolete.
    await h.send(edit(1, 1));
    expect(h.of('receipt')).toMatchObject([{ duplicate: true }]);
    expect(h.of('page').length).toBe(0);
    await h.send(view(2, 2));
    expect(h.of('page').length).toBeGreaterThan(0);
  });

  test('a view of an older revision is told the current one; a later revision is announced', async () => {
    const h = setup();
    await h.send(edit(1, 1));
    h.clear();
    await h.send(view(1, 1));
    expect(h.sent).toEqual([
      { kind: 'invalidated', generation: GEN, revision: 2, invalidation: { scope: 'workbook' } },
    ]);
    // A write on another path: the read finds a later revision and announces it.
    h.clear();
    h.access.revision = 3;
    await h.send(view(2, 2));
    expect(h.sent).toEqual([
      { kind: 'invalidated', generation: GEN, revision: 3, invalidation: { scope: 'workbook' } },
    ]);
  });

  test('late views and other generations are dropped', async () => {
    const h = setup();
    await h.send(view(2, 1));
    const count = h.sent.length;
    await h.send(view(1, 1));
    await h.send({ ...view(3, 1), generation: 'e'.repeat(32) });
    expect(h.sent.length).toBe(count);
    expect(h.bridge.counters().lateMessages).toBe(2);
  });
});

describe('results: generations, runs and the manual quantity case', () => {
  /** A host calculation that publishes one result generation for the revision. */
  function calculator(token: number) {
    const runs: { revision: number; resolve: (r: BridgeCalculationResult) => void }[] = [];
    const signals: AbortSignal[] = [];
    let generation = 0;
    const port: BridgeCalculate = (req, signal, progress) => {
      signals.push(signal);
      progress('calculating');
      return new Promise((resolve) => runs.push({ revision: req.revision, resolve }));
    };
    return {
      port,
      runs,
      signals,
      publish(h: Setup) {
        const run = runs.shift()!;
        generation += 1;
        h.access.served.set(run.revision, { generation, writerToken: token });
        run.resolve({ ok: true, revision: run.revision, generation, writerToken: token });
      },
    };
  }

  test('31 becomes 41 only after one explicit calculation; D3 stays 21', async () => {
    const calc = calculator(7);
    const h = setup({ calculate: calc.port });
    await h.send(hello());
    await h.send(view(1, 1));
    expect(totals(await readAll(h, 1))).toEqual([
      ['10', 'stored'],
      ['21', 'stored'],
      ['31', 'stored'],
    ]);
    // B2 2 → 4 in manual mode: a receipt, and the stored totals, stale. No calculation.
    await h.send(edit(1, 1));
    await h.send(hello(1));
    await h.send(view(2, 2));
    expect(totals(await readAll(h, 2))).toEqual([
      ['10', 'stale'],
      ['21', 'stale'],
      ['31', 'stale'],
    ]);
    expect(h.calls.calculate).toBe(0);
    // One explicit calculation of revision 2: queued, calculating, then current.
    h.clear();
    await h.send(calculate(2));
    calc.publish(h);
    await h.bridge.settled();
    expect(h.sent).toEqual([
      { kind: 'calculation', generation: GEN, revision: 2, runId: 1, state: 'queued' },
      { kind: 'calculation', generation: GEN, revision: 2, runId: 1, state: 'calculating' },
      { kind: 'calculation', generation: GEN, revision: 2, runId: 1, state: 'current' },
    ]);
    await h.send(view(3, 2));
    expect(totals(await readAll(h, 3))).toEqual([
      ['20', 'current'],
      ['21', 'current'],
      ['41', 'current'],
    ]);
    expect(
      h
        .of('page')
        .filter((p) => p.viewId === 3)
        .every((p) => p.runId === 1)
    ).toBe(true);
    // The read named the result generation and its writer token; no client message holds it.
    const proven = h.access.reads.filter((q) => q.generation === 1);
    expect(proven.length).toBeGreaterThan(0);
    expect(proven.every((q) => q.writerToken === 7)).toBe(true);
    expect(JSON.stringify(h.sent)).not.toContain('writerToken');
    expect(JSON.stringify(h.sent)).not.toContain(TOKEN);
    expect(h.calls.calculate).toBe(1);
    // Diagnostics hold counts of fixed names only: no text, name, value or token.
    const counters = h.bridge.counters();
    expect(Object.values(counters).every((v) => Number.isSafeInteger(v) && v >= 0)).toBe(true);
    const report = JSON.stringify(counters);
    for (const secret of ['Items', 'Qty', TOKEN, GEN, '41', 'writerToken'])
      expect(report.includes(`"${secret}"`) || report.includes(secret + '"')).toBe(false);
    expect(counters).toMatchObject({ writes: 1, receipts: 1, runs: 1, calculations: 1 });
  });

  for (const [writerToken, generation, reset, newer] of [
    [6, 3, false, false],
    [7, 2, false, false],
    [7, 3, true, false],
    [7, 4, false, true],
    [8, 2, false, true],
  ] as const)
    test(`a different publication settles the view (token ${writerToken}, result ${generation}, reset ${reset})`, async () => {
      const h = setup();
      h.bridge.observe({ revision: 1, generation: 3, writerToken: 7 });
      await h.bridge.settled();
      if (reset) {
        h.bridge.observe({ revision: 1, generation: 0 });
        await h.bridge.settled();
      }
      h.clear();
      h.access.served.set(1, { generation, writerToken });
      await h.send(view(1, 1));
      expect(h.sent).toMatchObject(
        newer
          ? [{ kind: 'calculation', revision: 1, state: 'current' }]
          : [{ kind: 'view-refused', revision: 1, viewId: 1, code: 'unavailable' }]
      );
    });

  test('a read that finds a newer result announces it as a current run', async () => {
    const h = setup();
    await h.send(edit(1, 1));
    h.access.served.set(2, { generation: 3, writerToken: 9 });
    h.clear();
    await h.send(view(1, 2));
    expect(h.sent).toEqual([
      { kind: 'calculation', generation: GEN, revision: 2, runId: 1, state: 'current' },
    ]);
    // The client asks again: the read names the generation and the token.
    await h.send(view(2, 2));
    expect(totals(await readAll(h, 2))).toEqual([
      ['20', 'current'],
      ['21', 'current'],
      ['41', 'current'],
    ]);
    // A replacement writer serves the same generation number with another token: a new result.
    h.access.served.set(2, { generation: 3, writerToken: 10 });
    h.clear();
    await h.send(view(3, 2));
    expect(h.sent).toEqual([
      { kind: 'calculation', generation: GEN, revision: 2, runId: 2, state: 'current' },
    ]);
    // The result is gone: stored values again, announced as an invalidation.
    h.access.served.delete(2);
    h.clear();
    await h.send(view(4, 2));
    expect(h.sent).toEqual([
      { kind: 'invalidated', generation: GEN, revision: 2, invalidation: { scope: 'workbook' } },
    ]);
    await h.send(view(5, 2));
    expect(totals(await readAll(h, 5))).toEqual([
      ['10', 'stale'],
      ['21', 'stale'],
      ['31', 'stale'],
    ]);
  });

  test('one running and one pending run; an edit cancels the run and its result is stale', async () => {
    const calc = calculator(5);
    const h = setup({ calculate: calc.port });
    await h.send(calculate(1));
    await h.send(calculate(1));
    await h.send(calculate(1));
    expect(calc.runs.length).toBe(1);
    calc.publish(h);
    await h.bridge.settled();
    // The pending request runs after the first one.
    expect(calc.runs.length).toBe(1);
    expect(h.of('calculation').map((m) => [m.runId, m.state])).toEqual([
      [1, 'queued'],
      [1, 'calculating'],
      [1, 'current'],
      [2, 'queued'],
      [2, 'calculating'],
    ]);
    await h.send(edit(1, 1));
    expect(calc.signals[1]!.aborted).toBe(true);
    calc.runs.shift()!.resolve({ ok: false, state: 'cancelled' });
    await h.bridge.settled();
    // Nothing more for revision 1: the run is stale.
    expect(h.of('calculation').length).toBe(5);
    await h.send(calculate(1));
    expect(calc.runs.length).toBe(0);
  });

  test('no calculation port: unsupported; a refused run names its reason', async () => {
    const h = setup();
    await h.send(calculate(1));
    expect(h.of('calculation')).toEqual([
      { kind: 'calculation', generation: GEN, revision: 1, runId: 1, state: 'unsupported' },
    ]);
    const k = setup({
      calculate: async () => ({ ok: false, state: 'failed', code: 'operation-not-granted' }),
    });
    await k.send(calculate(1));
    expect(k.of('calculation').at(-1)).toEqual({
      kind: 'calculation',
      generation: GEN,
      revision: 1,
      runId: 1,
      state: 'failed',
      reason: 'forbidden',
    });
  });

  test('a run that starts during a view restarts it as a newer result at sequence 0', async () => {
    const calc = calculator(3);
    const h = setup({ calculate: calc.port, limits: { readCells: 4, pageCells: 4 } });
    await h.send(view(1, 1, 2));
    expect(h.of('page').map((p) => [p.sequence, p.runId])).toEqual([
      [0, 0],
      [1, 0],
    ]);
    await h.send(calculate(1));
    const pages = h.of('page');
    expect(pages.slice(2).map((p) => [p.sequence, p.runId])).toEqual([
      [0, 1],
      [1, 1],
    ]);
    expect(h.bridge.counters().viewRestarts).toBe(1);
  });

  test('a step that a step starts waits its turn: the facade never sees two calls at once', async () => {
    const h = setup({
      calculate: () => new Promise(() => {}),
      limits: { readCells: 4, pageCells: 4 },
    });
    await h.send(view(1, 1, 2));
    let release = () => {};
    h.access.gate = new Promise((r) => (release = r));
    // The run restarts the unfinished view; its read waits at the gate.
    h.bridge.receive(calculate(1));
    for (let i = 0; i < 16; i += 1) await null;
    // The edit arrives while the read is in flight: it waits for it.
    h.bridge.receive(edit(1, 1));
    for (let i = 0; i < 16; i += 1) await null;
    expect(h.access.writes.length).toBe(0);
    release();
    h.access.gate = null;
    await h.bridge.settled();
    expect(h.access.writes.length).toBe(1);
    expect(h.access.maxInflight).toBe(1);
  });

  test('cell states come from the page origin, never from the text', async () => {
    const h = setup();
    const cell = (col: number, origin: 'stored' | 'proven', stale: boolean): ViewCell => ({
      row: 0,
      col,
      value: { kind: 'number', value: -0 },
      formula: true,
      stale,
      origin,
    });
    h.access.served.set(1, { generation: 1, writerToken: 2 });
    h.access.cells = () => [
      cell(0, 'stored', false),
      cell(1, 'stored', true),
      cell(2, 'proven', false),
    ];
    await h.send(view(1, 1));
    await h.send(view(2, 1));
    expect((h.of('page')[0] as PageMessage).cells).toEqual([
      { row: 0, col: 0, text: '0', state: 'stored' },
      { row: 0, col: 1, text: '0', state: 'stale' },
      { row: 0, col: 2, text: '0', state: 'current', valueKind: 'number' },
    ]);
  });

  test('the quantity case items fixture is the acceptance case', () => {
    expect(
      items(2, 'stored')
        .filter((c) => c.col === 3 && c.row > 0)
        .map((c) => c.value)
    ).toEqual([10, 21, 31].map((value) => ({ kind: 'number', value })));
    expect(AREA).toEqual({ top: 0, left: 0, bottom: 3, right: 3 });
  });
});
