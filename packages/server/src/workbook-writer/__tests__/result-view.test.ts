/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The result-aware view of a committed writer revision (server tasks 3.7 and 8.3): the manual
// quantity case of the acceptance plan. Items: B2 = 2, C2 = 5, D2 = B2*C2 (cache 10); B3 = 3,
// C3 = 7, D3 = B3*C3 (cache 21); D4 = SUM(D2:D3) (cache 31). The cached `x:v` of a formula cell
// (ECMA-376 Part 1, 18.3.1.96) is an imported cache; `x:calcPr/@calcMode="manual"` (`CT_CalcPr`,
// 18.2.2). Every result is supplied by the test through the real ledger: no evaluator runs, and the
// view never runs the graph.
import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { replayBody } from '../../supervisor/replay-body';
import type { SessionGeneration } from '../../workbook-command/types';
import { createResultLedger, type ResultLedger } from '../../workbook-results/ledger';
import type { ResultGeneration, SuppliedResult } from '../../workbook-results/types';
import {
  type ReadableWorkbook,
  serveView,
  type ViewCounters,
  type ViewTarget,
} from '../../workbook/handlers';
import {
  encodeViewQuery,
  type ViewCell,
  type ViewCursor,
  type ViewQuery,
} from '../../workbook/protocol';
import { decodeViewPage } from '../../workbook/view-page';
import { readableRevision } from '../reader';
import { openWriter, type WorkbookWriter } from '../writer';

const ITEMS = buildXlsx({
  calcPr: 'calcId="191029" calcMode="manual"',
  sheets: [
    {
      name: 'Items',
      rows:
        row(1, [c('A1', 'Item'), c('B1', 'Qty'), c('C1', 'Price'), c('D1', 'Total')]) +
        row(2, [c('A2', 'A'), c('B2', 2), c('C2', 5), c('D2', 10, { f: 'B2*C2' })]) +
        row(3, [c('A3', 'B'), c('B3', 3), c('C3', 7), c('D3', 21, { f: 'B3*C3' })]) +
        row(4, [c('D4', 31, { f: 'SUM(D2:D3)' })]),
    },
  ],
});
const SESSION = 'items-session' as SessionGeneration;
const AREA = { r0: 0, c0: 0, r1: 3, c1: 3 };
const signal = new AbortController().signal;

let sequence = 0;
function writer(): WorkbookWriter {
  const opened = openWriter(ITEMS, 1);
  if (!opened.ok) throw new Error(opened.refusal);
  return opened.writer;
}
function setB2(w: WorkbookWriter, value: number) {
  const p = w.prepare({
    kind: 'edit',
    baseRevision: w.revision,
    ops: [{ op: 'setCellValue', sheet: 'Items', ref: 'B2', value: { type: 'number', value } }],
    selectionBefore: null,
    selectionAfter: null,
  });
  if (!p.ok) throw new Error(p.code);
  const done = w.commit(p.ticket, { sequence: (sequence += 1) });
  if (!done.ok) throw new Error(done.fault);
}
function ledgerOf(w: WorkbookWriter): ResultLedger {
  const made = createResultLedger({ generation: SESSION, writerToken: 1, view: w.view()! });
  if (!made.ok) throw new Error(made.code);
  return made.ledger;
}
const at = (r: number, formula: string, value: number): SuppliedResult => ({
  sheet: 'Items',
  row: r,
  col: 3,
  formula,
  result: { kind: 'number', value },
});
/** One explicit run: request, begin, stage the supplied results and publish. */
function calculate(ledger: ResultLedger, results: SuppliedResult[]): ResultGeneration {
  const asked = ledger.request();
  if (!asked.ok) throw new Error(asked.code);
  const begun = ledger.begin();
  if (!begun.ok) throw new Error(begun.code);
  const staged = ledger.stage(begun.ticket, results);
  if (!staged.ok) throw new Error(staged.code);
  const done = ledger.publish(begun.ticket);
  if (!done.ok) throw new Error(done.code);
  return done.generation;
}

/** D2, D3 and D4 of a workbook: value, origin and stale. */
function totals(w: WorkbookWriter, generation?: ResultGeneration | null) {
  const book = readableRevision(w.view()!, generation);
  const page = book.cells(0, AREA, { row: 0, col: 0 }, 100, 64 * 1024);
  if (typeof page === 'string') throw new Error(page);
  const cell = (r: number, col: number) => page.cells.find((x) => x.row === r && x.col === col)!;
  const show = (r: number) => {
    const x = cell(r, 3);
    return [x.value.kind === 'number' ? x.value.value : x.value.kind, x.origin, x.stale];
  };
  return {
    generation: book.generation,
    evaluations: book.facts().evaluations,
    b2: cell(1, 1).value,
    b2Stale: cell(1, 1).stale,
    d: [show(1), show(2), show(3)],
  };
}

describe('the manual quantity case', () => {
  test('open keeps the imported caches as stored values, with no evaluation', () => {
    const w = writer();
    expect(totals(w)).toEqual({
      generation: 0,
      evaluations: 0,
      b2: { kind: 'number', value: 2 },
      b2Stale: false,
      d: [
        [10, 'stored', false],
        [21, 'stored', false],
        [31, 'stored', false],
      ],
    });
  });

  test('31 becomes 41: stale before the calculation, proven after it, D3 stays 21', () => {
    const w = writer();
    const ledger = ledgerOf(w);
    const g1 = calculate(ledger, [at(1, 'B2*C2', 10), at(2, 'B3*C3', 21), at(3, 'SUM(D2:D3)', 31)]);
    expect(totals(w, ledger.published())).toMatchObject({
      generation: g1.sequence,
      d: [
        [10, 'proven', false],
        [21, 'proven', false],
        [31, 'proven', false],
      ],
    });
    // B2 changes from 2 to 4 in manual mode: no run starts, and the published generation is of
    // revision 1, so it proves nothing for revision 2. Each total shows its imported cache, stale.
    setB2(w, 4);
    expect(ledger.observe(w.view()!)).toEqual({ ok: true, advanced: true });
    expect(ledger.counters()).toMatchObject({ runs: 1, published: 1 });
    expect(totals(w, ledger.published())).toEqual({
      generation: 0,
      evaluations: 0,
      b2: { kind: 'number', value: 4 },
      b2Stale: false,
      d: [
        [10, 'stored', true],
        [21, 'stored', true],
        [31, 'stored', true],
      ],
    });
    // The explicit calculation: D2 and D4 are evaluated, D3 is carried as 21.
    const g2 = calculate(ledger, [at(1, 'B2*C2', 20), at(2, 'B3*C3', 21), at(3, 'SUM(D2:D3)', 41)]);
    expect(totals(w, ledger.published())).toEqual({
      generation: g2.sequence,
      evaluations: 0,
      b2: { kind: 'number', value: 4 },
      b2Stale: false,
      d: [
        [20, 'proven', false],
        [21, 'proven', false],
        [41, 'proven', false],
      ],
    });
    // A second reader of the same generation reads the same values, and the ledger runs nothing.
    expect(totals(w, g2).d).toEqual(totals(w, ledger.published()).d);
    expect(ledger.counters()).toMatchObject({ runs: 2, published: 2 });
  });

  test('a generation that proves only D2 and D4 leaves D3 a stale stored value, never current', () => {
    const w = writer();
    const ledger = ledgerOf(w);
    setB2(w, 4);
    ledger.observe(w.view()!);
    const g = calculate(ledger, [at(1, 'B2*C2', 20), at(3, 'SUM(D2:D3)', 41)]);
    expect(totals(w, g).d).toEqual([
      [20, 'proven', false],
      [21, 'stored', true],
      [41, 'proven', false],
    ]);
  });
});

describe('a supplied generation is trusted only when it serves the view', () => {
  test('a generation of another snapshot, revision, or a forged proof proves nothing', () => {
    const w = writer();
    const ledger = ledgerOf(w);
    setB2(w, 4);
    ledger.observe(w.view()!);
    const g = calculate(ledger, [at(1, 'B2*C2', 20), at(2, 'B3*C3', 21), at(3, 'SUM(D2:D3)', 41)]);
    const stored = [
      [10, 'stored', true],
      [21, 'stored', true],
      [31, 'stored', true],
    ];
    // Another writer of the same bytes and revision: another snapshot.
    const other = writer();
    setB2(other, 4);
    expect(totals(other, g)).toMatchObject({ generation: 0, d: stored });
    // A copy whose proof is not the layer of the ledger, or whose sequence is not the proof's.
    expect(totals(w, { ...g, proof: { ...g.proof } })).toMatchObject({ generation: 0, d: stored });
    expect(totals(w, { ...g, sequence: g.sequence + 1 })).toMatchObject({ generation: 0 });
    expect(
      totals(w, { ...g, identity: { ...g.identity, revision: 1 } } as ResultGeneration)
    ).toMatchObject({ generation: 0 });
    expect(totals(w, null)).toMatchObject({ generation: 0, d: stored });
    // The same generation of the ledger serves it.
    expect(totals(w, g)).toMatchObject({ generation: g.sequence });
  });
});

// ---- The wire: revision and generation guards of each query and cursor. ------------------------

const counters = (): ViewCounters => ({
  views: 0,
  viewRefusals: 0,
  emptyPages: 0,
  pagesCut: 0,
  cellsSent: 0,
  pageBytes: 0,
});
const body = (bytes: Uint8Array) => replayBody('job', new Uint8Array(28), [bytes]);

async function view(target: () => ViewTarget | null, query: ViewQuery) {
  const bytes = encodeViewQuery(query)!;
  const reply = await serveView(
    { revision: query.revision, body: body(bytes), signal, limitBytes: 64 * 1024 },
    target,
    64 * 1024,
    counters()
  );
  if (!reply.ok) throw new Error(reply.reason);
  return decodeViewPage(reply.bytes, query);
}
const query = (
  revision: number,
  generation: number,
  after: ViewCursor | null = null,
  maxCells = 2
): ViewQuery => ({
  revision,
  generation,
  ...(generation ? { writerToken: 1 } : {}),
  sheet: 0,
  area: AREA,
  maxCells,
  after,
});

describe('the pages of a result-aware view', () => {
  test('a query must name the generation that the target serves, and so must each cursor', async () => {
    const w = writer();
    const ledger = ledgerOf(w);
    setB2(w, 4);
    ledger.observe(w.view()!);
    // A first run proves D2 and D4 only: work remains, so a second request runs again.
    const first = calculate(ledger, [at(1, 'B2*C2', 20), at(3, 'SUM(D2:D3)', 41)]);
    let book = readableRevision(w.view()!, ledger.published());
    // The edit set `x:calcPr/@fullCalcOnLoad` (`CT_CalcPr`, 18.2.2): the target is stale, and only
    // a proven value of the generation is current.
    const target = (): ViewTarget => ({
      workbook: book,
      stale: book.facts().workbookStale,
      generation: book.generation,
    });
    expect(book.generation).toBe(first.sequence);
    expect(target().stale).toBe(true);
    // Generation 0, or another one, is refused with the generation that the target serves.
    expect(await view(target, query(2, 0))).toEqual({
      ok: false,
      refusal: 'stale-generation',
      revision: 2,
      generation: first.sequence,
      writerToken: 1,
    });
    const p1 = await view(target, query(2, first.sequence));
    if (!p1?.ok || p1.next === null) throw new Error('page');
    expect(p1.generation).toBe(first.sequence);
    expect(p1.next.generation).toBe(first.sequence);
    // A new publication of the same revision: the cursor of the old generation is refused.
    const second = calculate(ledger, [
      at(1, 'B2*C2', 20),
      at(2, 'B3*C3', 21),
      at(3, 'SUM(D2:D3)', 41),
    ]);
    book = readableRevision(w.view()!, ledger.published());
    expect(await view(target, query(2, first.sequence, p1.next))).toEqual({
      ok: false,
      refusal: 'stale-generation',
      revision: 2,
      generation: second.sequence,
      writerToken: 1,
    });
    // Read the whole area again at the new generation: every total is proven.
    const cells = [];
    let after: ViewCursor | null = null;
    for (let i = 0; i < 20; i += 1) {
      const page = await view(target, query(2, second.sequence, after));
      if (!page?.ok) throw new Error('page');
      cells.push(...page.cells);
      after = page.next;
      if (after === null) break;
    }
    expect(cells.filter((x) => x.col === 3 && x.row > 0).map((x) => [x.origin, x.stale])).toEqual([
      ['proven', false],
      ['proven', false],
      ['proven', false],
    ]);
    // A later edit: a query or a cursor of revision 2 is refused with the new revision.
    setB2(w, 6);
    ledger.observe(w.view()!);
    book = readableRevision(w.view()!, ledger.published());
    expect(await view(target, query(2, second.sequence))).toEqual({
      ok: false,
      refusal: 'stale-revision',
      revision: 3,
    });
    const page3 = await view(target, query(3, 0, null, 64));
    expect(page3?.ok && page3.cells.find((x) => x.row === 3 && x.col === 3)).toMatchObject({
      origin: 'stored',
      stale: true,
    });
  });

  test('full calculation on load: only a proven value may be current', async () => {
    // `x:calcPr/@fullCalcOnLoad` (`CT_CalcPr`, 18.2.2): the target is stale. A proven formula
    // value of the generation reaches the page; a stored one that is not stale is a reader fault.
    const page = (cells: ViewCell[]): ReadableWorkbook => ({
      revision: 1,
      generation: 3,
      writerToken: 1,
      facts: () => {
        throw new Error('unused');
      },
      cells: () => ({ cells, next: null }),
    });
    const proven: ViewCell = {
      row: 1,
      col: 3,
      value: { kind: 'number', value: 20 },
      formula: true,
      stale: false,
      origin: 'proven',
    };
    let book = page([proven]);
    const target = (): ViewTarget => ({ workbook: book, stale: true });
    expect(await view(target, query(1, 3))).toMatchObject({ ok: true, cells: [proven] });
    book = page([{ ...proven, origin: 'stored' }]);
    await expect(view(target, query(1, 3))).rejects.toThrow('reader page');
  });

  test('a target that names another generation than its workbook is a writer fault', async () => {
    const w = writer();
    const book = readableRevision(w.view()!);
    const target = (): ViewTarget => ({ workbook: book, stale: false, generation: 4 });
    await expect(view(target, query(1, 0))).rejects.toThrow('view target generation');
  });
});

// ---- No runtime path from open or read to an evaluator. ----------------------------------------

/** The relative runtime imports of a module, transitively: `import type` lines are erased. */
function runtimeImports(entry: string): Set<string> {
  const seen = new Set<string>();
  const todo = [resolve(entry)];
  while (todo.length > 0) {
    const file = todo.pop()!;
    if (seen.has(file)) continue;
    seen.add(file);
    const text = readFileSync(file, 'utf8');
    const statements = text.match(/^(?:import|export)\s[^;]*?from\s+'(\.[^']+)';/gms) ?? [];
    for (const s of statements) {
      if (/^(?:import|export)\s+type\s/.test(s)) continue;
      const spec = /from\s+'(\.[^']+)'/.exec(s)![1]!;
      const base = resolve(dirname(file), spec);
      todo.push(base.endsWith('.ts') ? base : `${base}.ts`);
    }
  }
  return seen;
}

describe('the read path', () => {
  test('open and read import no evaluator, graph, or calculation module at run time', () => {
    const src = join(import.meta.dir, '..', '..');
    const reached = new Set<string>();
    for (const entry of [
      'workbook-writer/reader.ts',
      'workbook/handlers.ts',
      'workbook/snapshot-reader.ts',
    ])
      for (const f of runtimeImports(join(src, entry))) reached.add(f.slice(src.length + 1));
    const forbidden = [...reached].filter(
      (f) =>
        f.startsWith('formula-engine/') ||
        f.startsWith('workbook-calculation/') ||
        f.startsWith('workbook-results/') ||
        f === 'formula/functions.ts'
    );
    expect(reached.has('workbook-source/read-pages.ts')).toBe(true);
    expect(forbidden).toEqual([]);
  });
});
