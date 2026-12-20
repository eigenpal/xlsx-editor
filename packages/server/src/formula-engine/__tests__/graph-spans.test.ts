/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The skip index of the interval lists and the spans of dynamic references (design D6 of the
// change `workbook-formulas`, tasks 5.1 and 5.2). The references are those of ECMA-376 Part 1,
// 18.17.2.3, and the reference operators those of 18.17.2.2. The spans take the cells that
// `INDEX` (18.17.7.166), `IF` (18.17.7.147), `IFERROR` (18.17.7.148), and `CHOOSE` (18.17.7.39)
// can return from their arguments, the sheet of the `reference` of `OFFSET` (18.17.7.245), and
// any cell for `INDIRECT` (18.17.7.167). A name (18.17.2.5, `CT_DefinedName` 18.2.5) or a
// structured reference whose cells the build cannot know gives a reader of every cell; a simple
// name, an undefined name (18.17.3), and a name whose `ST_Formula` text (18.18.35) holds
// constants only do not. Synthetic workbooks only.
import { describe, expect, test } from 'bun:test';
import { formatCellRef, parseCellRef } from '@xlsx-editor.dev/core/store';
import {
  buildAreaIndex,
  compareAreas,
  innerNodes,
  visitAreas,
  type IndexedArea,
} from '../graph-areas';
import { buildFormulaGraph, reachFormulas, type FormulaGraph } from '../graph';
import type { CellRef } from '../source';
import { memorySource, type MemoryCell, type MemoryName, type MemorySheet } from './memory-source';

const f = (text: string): MemoryCell => ({ f: text });
const at = (row: number, col: number) => formatCellRef({ row, col });

function ref(text: string): CellRef {
  const bang = text.lastIndexOf('!');
  const cell = parseCellRef(text.slice(bang + 1))!;
  return { sheet: text.slice(0, bang), row: cell.row, col: cell.col };
}
const names = (refs: readonly CellRef[]) => refs.map((r) => `${r.sheet}!${formatCellRef(r)}`);

function graphOf(
  sheets: readonly MemorySheet[],
  defined: readonly MemoryName[] = [],
  tables: readonly string[] = []
) {
  const built = buildFormulaGraph(memorySource(sheets, defined, tables));
  if (built.status !== 'done') throw new Error(built.cap);
  return built.graph;
}

function reach(graph: FormulaGraph, dirty: readonly string[]) {
  const result = reachFormulas(graph, dirty.map(ref));
  if (result.status !== 'done') throw new Error(result.cap);
  return {
    order: names(result.order),
    circular: names(result.circular),
    blocked: names(result.blocked),
    steps: result.steps,
  };
}

/** The smallest reference cap with which the build is done. */
function minimumBuildCap(sheets: readonly MemorySheet[]): number {
  const source = memorySource(sheets);
  let lo = 1;
  let hi = 1_000_000;
  while (lo < hi) {
    const mid = Math.floor((lo + hi) / 2);
    if (buildFormulaGraph(source, { maxGraphReferences: mid }).status === 'limit') lo = mid + 1;
    else hi = mid;
  }
  return hi;
}

/** The spans of a graph as text, and the readers of every cell. */
function spansOf(graph: FormulaGraph): string[] {
  const reader = (id: number) => names([graph.formulas[id]!.ref])[0];
  const out: string[] = [];
  for (const [sheet, entries] of graph.entries)
    for (const s of entries.spans)
      out.push(`${sheet}!${at(s.top, s.left)}:${at(s.bottom, s.right)} ~ ${reader(s.reader)}`);
  for (const id of graph.anywhere) out.push(`* ~ ${reader(id)}`);
  return out.sort();
}

/** A small seeded generator (mulberry32), inline: no new dependency. */
function mulberry32(seed: number) {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

describe('the skip index (design D6)', () => {
  test('a lookup gives the areas of a scan, in list order, and reads no entry before its step', () => {
    let lookups = 0;
    for (let seed = 1; seed <= 40; seed += 1) {
      const random = mulberry32(seed);
      const count = 1 + Math.floor(random() * 24);
      const areas: (IndexedArea & { id: number })[] = [];
      for (let id = 0; id < count; id += 1) {
        const kind = random();
        const top = Math.floor(random() * 10);
        const left = Math.floor(random() * 6);
        // Mixed overlapping areas, with a whole column and a whole row now and then.
        if (kind < 0.1) areas.push({ id, top: 0, left, bottom: 1048575, right: left });
        else if (kind < 0.2) areas.push({ id, top, left: 0, bottom: top, right: 16383 });
        else
          areas.push({
            id,
            top,
            left,
            bottom: top + Math.floor(random() * 4),
            right: left + Math.floor(random() * 3),
          });
      }
      areas.sort((a, b) => compareAreas(a, b) || a.id - b.id);
      const index = buildAreaIndex(areas);
      expect(index.top.length).toBe(innerNodes(count));
      let reads = 0;
      const tracked = new Proxy(areas, {
        get(list, key, receiver) {
          if (typeof key === 'string' && /^\d+$/.test(key)) reads += 1;
          return Reflect.get(list, key, receiver);
        },
      });
      for (let row = 0; row < 16; row += 1)
        for (let col = 0; col < 10; col += 1) {
          let steps = 0;
          reads = 0;
          const seen: number[] = [];
          visitAreas(
            tracked,
            index,
            row,
            col,
            () => {
              // Each read of an entry comes after its step.
              expect(reads).toBeLessThanOrEqual(steps);
              steps += 1;
            },
            (area) => seen.push(area.id)
          );
          const want = areas
            .filter((a) => a.top <= row && a.bottom >= row && a.left <= col && a.right >= col)
            .map((a) => a.id);
          expect(seen).toEqual(want);
          expect(reads).toBeLessThanOrEqual(steps);
          expect(steps).toBeLessThanOrEqual(count + innerNodes(count));
          lookups += 1;
        }
    }
    expect(lookups).toBe(40 * 16 * 10);
  });

  test('disjoint rows: the build cap is linear, 6n + 3 for n formulas that read rows', () => {
    for (const n of [8, 64, 256]) {
      const cells: Record<string, MemoryCell> = {};
      for (let i = 0; i < n; i += 1) cells[at(i, 2)] = f(`SUM(${at(i, 0)}:${at(i, 1)})`);
      const sheets: MemorySheet[] = [
        { name: 'Store', cells: { A1: 1, B1: f('A1+1') } },
        { name: 'Calcs', cells },
      ];
      // 1 + n entries, n - 1 inner nodes; the order reads n + 1 formulas, checks 1 node for
      // each of the n readers, queues and orders n + 1 cells, and has no edge.
      expect(minimumBuildCap(sheets)).toBe(6 * n + 3);
      const graph = graphOf(sheets);
      expect(reach(graph, ['Store!A1'])).toEqual({
        order: ['Store!B1'],
        circular: [],
        blocked: [],
        steps: 3,
      });
    }
  });

  test('disjoint rows with a whole column first, and 128 disjoint columns in both orders', () => {
    // The quadratic scan of the list gave 141 a formula for 256 rows and 138 for 128 columns.
    const outlier = (n: number) => {
      const cells: Record<string, MemoryCell> = { Z1: f('SUM(B:B)') };
      for (let i = 0; i < n; i += 1) {
        cells[at(i, 1)] = f(`${at(i, 0)}+1`);
        cells[at(i, 3)] = f(`SUM(${at(i, 0)}:${at(i, 2)})`);
      }
      return [{ name: 'S', cells }];
    };
    const cap = minimumBuildCap(outlier(256));
    expect(cap).toBeLessThanOrEqual(21 * (2 * 256 + 1));
    const graph = graphOf(outlier(256));
    // The order of a full run: Z1, in row 1, before D256.
    expect(reach(graph, ['S!A256'])).toMatchObject({ order: ['S!B256', 'S!Z1', 'S!D256'] });
    for (const reverse of [false, true]) {
      const cells: Record<string, MemoryCell> = {};
      for (let j = 0; j < 128; j += 1) {
        const next = reverse ? j - 1 : j + 1;
        cells[at(4, j)] = next < 0 || next >= 128 ? 1 : f(`SUM(${at(0, next)}:${at(9, next)})`);
      }
      expect(minimumBuildCap([{ name: 'S', cells }])).toBeLessThanOrEqual(20 * 127);
    }
  });
});

describe('spans of dynamic references (design D6)', () => {
  const sheets: MemorySheet[] = [
    {
      name: 'S',
      cells: {
        D1: f('SUM(A1:INDEX(C:C,1))'),
        D2: f('SUM(A1:IF(TRUE,C1,A1))'),
        D3: f('SUM(A1:CHOOSE(2,B5,C1))'),
        D4: f('SUM(A1:IFERROR(E2,A1))'),
        D5: f('SUM((A1:INDEX(C:C,1)) B:B)'),
        D6: f('SUM(A1:INDIRECT("C1"))'),
        D7: f('SUM(OFFSET(A1,1,1))'),
        D8: f('SUM(INDIRECT("A1"):INDIRECT("B1"))'),
        D9: f('SUM((A1,INDEX(C:C,1)))'),
        D10: f('SUM(A1:INDEX(T!C:C,1))'),
        D11: f('SUM(A1:INDEX(C1:C2,1):E5)'),
        D12: f('SUM(A1:C1)'),
      },
    },
    { name: 'T', cells: { A1: 1 } },
  ];

  test('each dynamic range at the top of its chain, and each OFFSET, gives its bounding box', () => {
    expect(spansOf(graphOf(sheets))).toEqual([
      '* ~ S!D8',
      'S!A1:C1 ~ S!D2',
      'S!A1:C1048576 ~ S!D1',
      'S!A1:C5 ~ S!D3',
      'S!A1:E2 ~ S!D4',
      'S!A1:E5 ~ S!D11',
      'S!A1:XFD1048576 ~ S!D6',
      'S!A1:XFD1048576 ~ S!D7',
      'S!B1:B1048576 ~ S!D5',
    ]);
  });

  test('a change in a span reaches its formula, and a change outside it does not', () => {
    const graph = graphOf(sheets);
    // B1 is in no entry of D1 to D4, D11: only their spans hold it.
    expect(reach(graph, ['S!B1']).order).toEqual([
      'S!D1',
      'S!D2',
      'S!D3',
      'S!D4',
      'S!D5',
      'S!D6',
      'S!D7',
      'S!D8',
      'S!D11',
      'S!D12',
    ]);
    // A change on T reaches the reader of every cell, and D10 by its entry T!C:C. D10 spans no
    // cell (18.17.2.2), but it is in the sheet spans of D6 and D7.
    expect(reach(graph, ['T!C9']).order).toEqual(['S!D6', 'S!D7', 'S!D8', 'S!D10']);
    // D8 is a formula of S: its change reaches the sheet spans of D6 and D7.
    expect(reach(graph, ['T!Z9']).order).toEqual(['S!D6', 'S!D7', 'S!D8']);
    expect(reach(graph, ['S!Z9']).order).toEqual(['S!D6', 'S!D7', 'S!D8']);
  });

  test('a span is no edge: a span that holds its formula or its reader makes no cycle', () => {
    const graph = graphOf([
      {
        name: 'S',
        cells: { A1: 1, D1: f('SUM(A1:IF(TRUE,A2,F1))'), E1: f('D1+1'), F2: f('E1*2') },
      },
    ]);
    expect(spansOf(graph)).toEqual(['S!A1:F2 ~ S!D1']);
    expect(reach(graph, ['S!D1', 'S!E1', 'S!F2'])).toMatchObject({
      order: ['S!D1', 'S!E1', 'S!F2'],
      circular: [],
      blocked: [],
    });
    // A change to E1 reaches D1 by its span, then E1 and F2 by their edges, in the full order.
    expect(reach(graph, ['S!E1'])).toMatchObject({ order: ['S!D1', 'S!E1', 'S!F2'] });
  });

  test('unrelated rows and sheets are not reached', () => {
    const graph = graphOf([
      {
        name: 'S',
        cells: {
          D1: f('SUM(A1:IF(TRUE,C1,A1))'),
          E1: f('D1+1'),
          D5: f('SUM(A5:IF(TRUE,C5,A5))'),
          E5: f('D5+1'),
          F9: f('SUM(OFFSET(A1,1,1))'),
        },
      },
      { name: 'T', cells: { D1: f('SUM(A1:IF(TRUE,C1,A1))'), E1: f('D1+1') } },
    ]);
    // F9 can read any cell of S, so each change on S reaches it, and no change on T does.
    expect(reach(graph, ['S!B1']).order).toEqual(['S!D1', 'S!E1', 'S!F9']);
    expect(reach(graph, ['S!B5']).order).toEqual(['S!D5', 'S!E5', 'S!F9']);
    expect(reach(graph, ['T!B1']).order).toEqual(['T!D1', 'T!E1']);
    expect(reach(graph, ['T!Z9']).order).toEqual([]);
  });

  test('the readers of every cell count once for each reach', () => {
    const cells: Record<string, MemoryCell> = {};
    for (let i = 1; i <= 3; i += 1) cells[`X${i}`] = f('SUM(INDIRECT("A1"):INDIRECT("B1"))');
    const graph = graphOf([
      { name: 'S', cells },
      { name: 'U', cells: {} },
    ]);
    // 1 dirty cell, 3 readers of every cell, and 3 cells ordered. S has no entry.
    expect(reach(graph, ['U!A1']).steps).toBe(1 + 3 + 3);
    expect(reach(graph, ['U!A1', 'U!A2']).steps).toBe(2 + 3 + 3);
  });

  test('the reference cap counts the work of a span before it, and an index of spans', () => {
    const build = (text: string, maxGraphReferences: number) =>
      buildFormulaGraph(memorySource([{ name: 'S', cells: { Z1: f(text) } }]), {
        maxGraphReferences,
      }).status;
    // 2 entries (A1 and C:C); the hull reads C:C for INDEX, then A1 and 2 boxes for the range;
    // 1 span; the full order: 1 formula read, 1 index node, 1 cell queued, 1 cell ordered.
    const total = 2 + 1 + 1 + 2 + 1 + 4;
    expect(build('SUM(A1:INDEX(C:C,1))', total)).toBe('done');
    expect(build('SUM(A1:INDEX(C:C,1))', total - 1)).toBe('limit');
    // Two spans on S: 1 inner node of the index of spans.
    const twice = 2 * (2 + 1 + 1 + 2 + 1) + 1;
    const two = (cap: number) =>
      buildFormulaGraph(
        memorySource([
          {
            name: 'S',
            cells: { Y1: f('SUM(A1:INDEX(C:C,1))'), Z1: f('SUM(A1:INDEX(C:C,1))') },
          },
        ]),
        { maxGraphReferences: cap }
      ).status;
    // The order: 2 formulas read, 2 lookups of 1 inner node each (Y1 and Z1 are outside the
    // range entries), 2 cells queued, and 2 ordered.
    const order = 2 + 2 + 2 + 2;
    // The 2 range entries have 1 inner node too.
    expect(two(twice + 1 + order)).toBe('done');
    expect(two(twice + order)).toBe('limit');
  });
});

describe('names and structured references with no known cells (design D6)', () => {
  const sheets: MemorySheet[] = [
    {
      name: 'S',
      cells: {
        A1: 1,
        B1: 2,
        C1: f('Self+0'),
        D1: f('Complex+0'),
        D2: f('Dup+0'),
        D3: f('SUM(Sales)'),
        D4: f('Sales[Qty]+0'),
        D5: f('S!Missing+0'),
        D6: f('Nowhere!Rate+0'),
        D7: f('Konst+Text+Arr'),
        D8: f('NoName+1'),
        D9: f('Rate*2'),
        D10: f('[1]S!Ext+1'),
        D11: f('Fn+0'),
        D12: f('IF(TRUE,1,Complex)'),
        D13: f('A1:Complex'),
      },
    },
    { name: 'T', cells: { A1: 1 } },
  ];
  const defined: MemoryName[] = [
    { name: 'Complex', text: 'S!$A$1*2' },
    { name: 'Self', text: 'S!$C$1*2' },
    { name: 'Dup', text: 'S!$A$1', scope: 'S' },
    { name: 'Dup', text: 'S!$B$1', scope: 'S' },
    { name: 'Konst', text: '0.2' },
    { name: 'Text', text: '"a"&"b"' },
    { name: 'Arr', text: '{1,2;3,4}*-1%' },
    { name: 'Rate', text: 'S!$B$1' },
    { name: 'Fn', text: 'TODAY()' },
  ];
  const graph = graphOf(sheets, defined, ['Sales']);

  test('each name that can read a cell, and each structured reference, reads every cell', () => {
    expect(spansOf(graph)).toEqual([
      '* ~ S!C1',
      '* ~ S!D1',
      '* ~ S!D11',
      '* ~ S!D12',
      '* ~ S!D13',
      '* ~ S!D2',
      '* ~ S!D3',
      '* ~ S!D4',
      '* ~ S!D5',
      '* ~ S!D6',
    ]);
  });

  test('any change reaches them; a simple name stays exact; constants and #NAME? are not reached', () => {
    const opaque = ['S!C1', 'S!D1', 'S!D2', 'S!D3', 'S!D4', 'S!D5', 'S!D6', 'S!D11', 'S!D12'];
    expect(reach(graph, ['T!Z9']).order).toEqual([...opaque, 'S!D13']);
    // D13 reads A1 by its entry too. D9 reads B1 by the simple name Rate.
    expect(reach(graph, ['S!B1']).order).toEqual([
      ...opaque.slice(0, 7),
      'S!D9',
      ...opaque.slice(7),
      'S!D13',
    ]);
    for (const dirty of ['S!A1', 'S!B1', 'S!Z9', 'T!A1'])
      for (const cell of ['S!D7', 'S!D8', 'S!D10'])
        expect(reach(graph, [dirty]).order).not.toContain(cell);
  });

  test('a name that reads its own cell is no cycle: the reader of every cell has no edge', () => {
    const full = reach(graph, names(graph.formulas.map((x) => x.ref)));
    expect([full.circular, full.blocked]).toEqual([[], []]);
  });

  test('the caps count the second read of a name text, and the reader of every cell', () => {
    const build = (text: string, name: MemoryName, limits: Record<string, number>) =>
      buildFormulaGraph(memorySource([{ name: 'S', cells: { Z1: f(text) } }], [name]), limits)
        .status;
    const complex = { name: 'Complex', text: 'S!$A$1*2' };
    const units = 'Complex+0'.length + 'Complex'.length + 2 * complex.text.length;
    expect(build('Complex+0', complex, { maxBuildCodeUnits: units })).toBe('done');
    expect(build('Complex+0', complex, { maxBuildCodeUnits: units - 1 })).toBe('limit');
    // 1 reader of every cell; the order: 1 formula read, 1 cell queued, 1 cell ordered.
    expect(build('Complex+0', complex, { maxGraphReferences: 4 })).toBe('done');
    expect(build('Complex+0', complex, { maxGraphReferences: 3 })).toBe('limit');
    // A constant: no reader of every cell.
    const konst = { name: 'Konst', text: '0.2' };
    expect(build('Konst+1', konst, { maxGraphReferences: 3 })).toBe('done');
    expect(build('Konst+1', konst, { maxGraphReferences: 2 })).toBe('limit');
  });
});
