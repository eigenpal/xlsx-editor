/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The graph of design D6 (workbook-formulas task 5.1): the entries of the references of
// ECMA-376 Part 1, 18.17.2.3, and of the reference operators of 18.17.2.2, simple names (18.2.5,
// design D4), the reach of a change, the order, the cycles, and the caps of the build and of the
// reach.
import { describe, expect, test } from 'bun:test';
import { formatCellRef, parseCellRef } from '@xlsx-editor.dev/core/store';
import type { EngineLimits } from '../engine-limits';
import { buildFormulaGraph, reachFormulas, type FormulaGraph } from '../graph';
import type { CellRef } from '../source';
import { memorySource, type MemoryCell, type MemoryName, type MemorySheet } from './memory-source';

const f = (text: string): MemoryCell => ({ f: text });

/** A cell reference from `S!B1` text. */
function ref(text: string): CellRef {
  const bang = text.lastIndexOf('!');
  const at = parseCellRef(text.slice(bang + 1))!;
  return { sheet: text.slice(0, bang), row: at.row, col: at.col };
}
const names = (refs: readonly CellRef[]) => refs.map((r) => `${r.sheet}!${formatCellRef(r)}`);

function graphOf(
  sheets: readonly MemorySheet[],
  defined: readonly MemoryName[] = [],
  tables: string[] = []
) {
  const built = buildFormulaGraph(memorySource(sheets, defined, tables));
  if (built.status !== 'done') throw new Error(built.cap);
  return built.graph;
}

function reach(graph: FormulaGraph, dirty: readonly string[], limits?: Partial<EngineLimits>) {
  const result = reachFormulas(graph, dirty.map(ref), limits);
  if (result.status !== 'done') return result;
  return {
    order: names(result.order),
    circular: names(result.circular),
    blocked: names(result.blocked),
    steps: result.steps,
  };
}
const done = (r: ReturnType<typeof reach>) =>
  r as Exclude<ReturnType<typeof reach>, { status: 'limit' }>;

/** The entries of a graph as text: each single cell and each area with its readers. */
function entriesOf(graph: FormulaGraph): string[] {
  const out: string[] = [];
  const reader = (id: number) => names([graph.formulas[id]!.ref])[0];
  for (const [sheet, entries] of graph.entries) {
    for (const [key, readers] of entries.cells)
      out.push(
        `${sheet}!${formatCellRef({ row: Math.floor(key / 16384), col: key % 16384 })} <- ${readers.map(reader).join(' ')}`
      );
    for (const r of entries.ranges)
      out.push(
        `${sheet}!${formatCellRef({ row: r.top, col: r.left })}:${formatCellRef({ row: r.bottom, col: r.right })} <- ${reader(r.reader)}`
      );
  }
  return out.sort();
}

describe('the build (design D6)', () => {
  test('single cells in a map, other areas in an interval list, one entry for a whole column', () => {
    const graph = graphOf([
      {
        name: 'S',
        cells: {
          A1: 1,
          A2: 2,
          B1: f('A1+1'),
          C1: f('B1*2'),
          D1: f('SUM(A1:B1)'),
          E1: f('SUM(A:A)+S!1:1'),
        },
      },
    ]);
    expect(entriesOf(graph)).toEqual([
      'S!A1 <- S!B1',
      'S!A1:A1048576 <- S!E1',
      'S!A1:B1 <- S!D1',
      'S!A1:XFD1 <- S!E1',
      'S!B1 <- S!C1',
    ]);
    expect(graph.references).toBe(5);
  });

  test('the reference operators give their exact areas (18.17.2.2)', () => {
    const graph = graphOf([
      {
        name: 'S',
        cells: {
          A1: f('(A1):(C3)'),
          A2: f('SUM(A5:B7 B6:C6)'),
          A3: f('SUM((D1,F1))'),
          A4: f('SUM(D1:D2 F1:F2)'),
          A5: f('(D1,E1):(F2)'),
        },
      },
    ]);
    expect(entriesOf(graph)).toEqual([
      'S!A1:C3 <- S!A1',
      'S!B6 <- S!A2',
      'S!D1 <- S!A3',
      'S!D1:F2 <- S!A5',
      'S!F1 <- S!A3',
    ]);
    // An empty intersection is #NULL! (18.17.3) and reads no cell: no entry for A4.
    expect(graph.formulas[3]!.inputs).toEqual([]);
  });

  test('references in each argument, and a function result as an operand of a range', () => {
    const graph = graphOf([
      {
        name: 'S',
        cells: { A1: f('IF(X1>0,1,B1)'), A2: f('INDIRECT("C1")'), A3: f('D1:INDEX(E:E,1)') },
      },
    ]);
    expect(entriesOf(graph)).toEqual([
      'S!B1 <- S!A1',
      'S!D1 <- S!A3',
      'S!E1:E1048576 <- S!A3',
      'S!X1 <- S!A1',
    ]);
  });

  test('a reference that names no cell of the workbook is no entry', () => {
    const graph = graphOf(
      [
        {
          name: 'S',
          cells: {
            A1: f('[1]S!B1+1'),
            A2: f("'S:T'!B1"),
            A3: f('NoSheet!B1'),
            A4: f('Gone!B1'),
            A5: f('Sales[Amount]'),
            A6: f('Total+Dup+NoSuchName'),
            A7: f('S!#REF!'),
            A8: f('(B1):(T!B1)'),
            A9: f('(1):(B1)'),
            A10: f('SUM('),
          },
        },
        { name: 'T', cells: { B1: 1 } },
        { name: 'Gone', cells: { B1: 1 }, available: false },
      ],
      [
        { name: 'Total', text: 'SUM(S!$B:$B)' },
        { name: 'Dup', text: 'S!$B$1' },
        { name: 'DUP', text: 'S!$B$2' },
      ],
      ['Sales']
    );
    expect(entriesOf(graph)).toEqual([]);
    expect(graph.references).toBe(0);
    expect(graph.formulas.map((x) => x.tree === null)).toEqual([
      false,
      false,
      false,
      false,
      false,
      false,
      false,
      false,
      false,
      true,
    ]);
  });

  test('a cross-sheet reference: the sheet by its key, and the prefix as written for subjects', () => {
    const graph = graphOf([
      { name: 'Data Sheet', cells: { A1: 1 } },
      { name: 'S', cells: { B5: f("SUM('data SHEET'!A:A)+'Data Sheet'!A1") } },
    ]);
    expect(entriesOf(graph)).toEqual(['Data Sheet!A1 <- S!B5', 'Data Sheet!A1:A1048576 <- S!B5']);
    expect(graph.formulas[0]!.inputs.map((i) => [i.start, i.areas[0]!.prefix])).toEqual([
      [4, "'data SHEET'!"],
      [22, "'Data Sheet'!"],
    ]);
  });

  test('a simple name gives its target, with the scope of the formula sheet first (D4)', () => {
    const graph = graphOf(
      [
        { name: 'S1', cells: { A1: 3, B1: f('Rate*2'), C1: f('S2!Only') } },
        { name: 'S2', cells: { A1: 5, B1: f('Rate*2'), C1: f('s1!rate'), D1: f('SUM(Amounts)') } },
      ],
      [
        { name: 'Rate', text: 'S1!$A$1', scope: 'S1' },
        { name: 'Rate', text: 'S2!$A$1' },
        { name: 'Only', text: 'S2!$A$2', scope: 'S2' },
        { name: 'Amounts', text: 'S2!$A:$A' },
      ]
    );
    expect(entriesOf(graph)).toEqual([
      'S1!A1 <- S1!B1 S2!C1',
      'S2!A1 <- S2!B1',
      'S2!A1:A1048576 <- S2!D1',
      'S2!A2 <- S1!C1',
    ]);
    // The target keeps its own prefix for subjects, at the position of the name.
    expect(graph.formulas[0]!.inputs).toEqual([
      { sheet: 'S1', areas: [{ top: 0, left: 0, bottom: 0, right: 0, prefix: 'S1!' }], start: 0 },
    ]);
  });

  test('the inputs of a formula keep the order of its text', () => {
    const graph = graphOf(
      [{ name: 'S', cells: { Z9: f('C1+(A1:B2 B1:B3)*SUM(D1,(E1,A1))+Rate') } }],
      [{ name: 'Rate', text: 'S!$F$1' }]
    );
    expect(graph.formulas[0]!.inputs.map((i) => [i.start, i.areas.length])).toEqual([
      [0, 1],
      [4, 1],
      [21, 1],
      [25, 2],
      [33, 1],
    ]);
  });
});

describe('the reach and the order (design D6)', () => {
  const chain = graphOf([
    {
      name: 'S',
      cells: { A1: 1, B1: f('A1+1'), C1: f('B1*2'), D1: f('SUM(A1:B1)'), E1: 9, F1: f('E1') },
    },
  ]);

  test('each formula that depends on a changed cell, and nothing else', () => {
    expect(reach(chain, ['S!A1'])).toEqual({
      order: ['S!B1', 'S!C1', 'S!D1'],
      circular: [],
      blocked: [],
      // The reach: A1 (1 dirty cell, 1 entry, 1 index node: the one range entry), B1 (2), D1
      // (1), C1 (1). Then the order: 3 cells and 2 edges. F1, outside the reach, costs nothing.
      steps: 3 + 2 + 1 + 1 + 5,
    });
    expect(done(reach(chain, ['S!E1'])).order).toEqual(['S!F1']);
    expect(done(reach(chain, ['S!Z99'])).order).toEqual([]);
    // A formula cell in dirty is reached with its readers.
    expect(done(reach(chain, ['S!B1'])).order).toEqual(['S!B1', 'S!C1', 'S!D1']);
    expect(done(reach(chain, ['T!A1'])).order).toEqual([]);
  });

  test('the order is the same for each order of dirty cells and each run', () => {
    const one = reach(chain, ['S!A1', 'S!E1', 'S!A1']);
    expect(reach(chain, ['S!E1', 'S!A1'])).toMatchObject({ order: done(one).order });
    expect(reach(chain, ['S!A1', 'S!E1', 'S!A1'])).toEqual(one);
    expect(done(one).order).toEqual(['S!B1', 'S!C1', 'S!D1', 'S!F1']);
  });

  test('a full run orders each formula after its inputs, and ties by the order of formulas()', () => {
    const graph = graphOf([
      {
        name: 'S',
        cells: { A1: f('B2+1'), A2: f('C3'), B2: f('A2*2'), B3: f('7'), C3: f('B3'), D4: f('1') },
      },
    ]);
    const all = graph.formulas.map((x) => names([x.ref])[0]!);
    const full = done(reach(graph, all));
    expect(full.order).toEqual(['S!B3', 'S!C3', 'S!A2', 'S!B2', 'S!A1', 'S!D4']);
    valid(graph, full.order);
  });

  test('a cross-sheet whole column reaches its reader from any row, with one entry checked', () => {
    const graph = graphOf([
      { name: 'Data', cells: { A1: 1 } },
      { name: 'S', cells: { B5: f('SUM(Data!A:A)') } },
    ]);
    expect(reach(graph, ['Data!A1048576'])).toEqual({
      order: ['S!B5'],
      circular: [],
      blocked: [],
      // 1 dirty cell, 1 index node (the one entry), and 1 cell ordered. S has no entries.
      steps: 1 + 1 + 1,
    });
    expect(done(reach(graph, ['Data!B1'])).order).toEqual([]);
    expect(done(reach(graph, ['S!A1'])).order).toEqual([]);
  });

  test('a change to the target of a simple name reaches its reader', () => {
    const graph = graphOf(
      [{ name: 'S', cells: { A1: 3, B1: f('Rate*2'), C1: f('B1+1') } }],
      [{ name: 'Rate', text: 'S!$A$1' }]
    );
    expect(done(reach(graph, ['S!A1'])).order).toEqual(['S!B1', 'S!C1']);
  });

  test('an unavailable formula cell is a cell of the graph with no inputs', () => {
    const graph = graphOf([
      { name: 'M', cells: { A1: f('B1') }, available: false },
      { name: 'S', cells: { A1: f('M!A1') } },
    ]);
    expect(graph.formulas[0]).toMatchObject({ available: false, tree: null, inputs: [] });
    expect(done(reach(graph, ['M!A1'])).order).toEqual(['M!A1']);
    expect(done(reach(graph, ['M!B1'])).order).toEqual([]);
  });
});

/** Each formula of `order` comes after each formula of `order` that it reads. */
function valid(graph: FormulaGraph, order: readonly string[]) {
  const place = new Map(order.map((x, i) => [x, i]));
  for (const formula of graph.formulas) {
    const me = place.get(names([formula.ref])[0]!);
    if (me === undefined) continue;
    for (const input of formula.inputs)
      for (const area of input.areas)
        for (const [other, i] of place) {
          const r = ref(other);
          if (
            r.sheet === input.sheet &&
            r.row >= area.top &&
            r.row <= area.bottom &&
            r.col >= area.left &&
            r.col <= area.right
          )
            expect([other, i < me]).toEqual([other, true]);
        }
  }
}

describe('the order of a full run (design D6)', () => {
  /** Each reach of a small graph orders its cells as a full run does. */
  const restricted = (graph: FormulaGraph, dirty: readonly string[]) => {
    const all = graph.formulas.map((x) => names([x.ref])[0]!);
    const full = done(reach(graph, all)).order;
    const part = done(reach(graph, dirty)).order;
    expect([dirty.join(' '), part]).toEqual([
      dirty.join(' '),
      full.filter((x) => part.includes(x)),
    ]);
    return part;
  };

  test('an isolated run orders its cells as a full run does', () => {
    // A1 reads C1 (a formula before it in the full order) and D1; B1 reads D1.
    const graph = graphOf([
      { name: 'S', cells: { A1: f('C1+D1'), B1: f('D1'), C1: f('3'), D1: 5 } },
    ]);
    expect(
      done(
        reach(
          graph,
          graph.formulas.map((x) => names([x.ref])[0]!)
        )
      ).order
    ).toEqual(['S!B1', 'S!C1', 'S!A1']);
    expect(restricted(graph, ['S!D1'])).toEqual(['S!B1', 'S!A1']);
    expect(restricted(graph, ['S!C1'])).toEqual(['S!C1', 'S!A1']);
  });

  test('every dirty set of a small graph keeps the full order', () => {
    const graph = graphOf([
      {
        name: 'S',
        cells: {
          A1: f('D2+B2'),
          B1: f('C2'),
          C1: f('A2*2'),
          D1: f('B1+C1'),
          A2: f('E1'),
          B2: f('E2+A2'),
          C2: f('E1+E2'),
          D2: f('C1'),
          E1: 1,
          E2: 2,
        },
      },
    ]);
    const cells = ['S!A1', 'S!B1', 'S!C1', 'S!D1', 'S!A2', 'S!B2', 'S!C2', 'S!D2', 'S!E1', 'S!E2'];
    for (let mask = 1; mask < 1 << cells.length; mask += 37)
      restricted(
        graph,
        cells.filter((_, i) => mask & (1 << i))
      );
  });

  test('an isolated run reads no formula outside the reach: its work does not grow with them', () => {
    const work = (unrelated: number) => {
      const cells: Record<string, MemoryCell> = { A1: 1, B1: f('A1+1'), C1: f('SUM(A1:B1)') };
      for (let i = 1; i <= unrelated; i += 1) cells[`Z${i}`] = f(`Y${i}+1`);
      const graph = graphOf([{ name: 'S', cells }]);
      const reads = new Set<number>();
      const formulas = new Proxy(graph.formulas, {
        get(list, key, receiver) {
          if (typeof key === 'string' && /^\d+$/.test(key)) reads.add(Number(key));
          return Reflect.get(list, key, receiver);
        },
      });
      const result = done(reach({ ...graph, formulas }, ['S!A1']));
      const ids = [...reads].map((id) => names([graph.formulas[id]!.ref])[0]);
      return { order: result.order, steps: result.steps, reads: ids.sort() };
    };
    const one = work(1);
    expect(one).toEqual({ order: ['S!B1', 'S!C1'], steps: one.steps, reads: ['S!B1', 'S!C1'] });
    expect(work(8)).toEqual(one);
    expect(work(64)).toEqual(one);
  });

  test('a reached cell that refers to a cycle outside the run comes after the cells of the full order', () => {
    const graph = graphOf([
      { name: 'S', cells: { A1: f('B1'), B1: f('A1'), C1: f('A1+X1'), D1: f('X1+1'), X1: 5 } },
    ]);
    // In a full run, C1 is blocked; here it is evaluated after D1, which a full run orders.
    expect(reach(graph, ['S!X1'])).toMatchObject({
      order: ['S!D1', 'S!C1'],
      circular: [],
      blocked: [],
    });
  });
});

describe('a range with a function result as an operand (design D4)', () => {
  test('is marked, so a run refuses it, and its other inputs are entries', () => {
    const graph = graphOf([
      {
        name: 'S',
        cells: {
          A1: f('SUM(B1:IF(TRUE,C1,B1))'),
          A2: f('SUM(B1:INDEX(C:C,1))'),
          A3: f('SUM((B1,INDEX(C:C,1)))'),
          A4: f('SUM(B1:C1)'),
        },
      },
    ]);
    expect(graph.formulas.map((x) => x.dynamicRanges !== undefined)).toEqual([
      true,
      true,
      false,
      false,
    ]);
    expect(entriesOf(graph)).toEqual([
      'S!B1 <- S!A1 S!A1 S!A2 S!A3',
      'S!B1:C1 <- S!A4',
      'S!C1 <- S!A1',
      'S!C1:C1048576 <- S!A2',
      'S!C1:C1048576 <- S!A3',
    ]);
  });
});

describe('the skip index of the interval list (design D6)', () => {
  test('each node of the index counts one step before the lookup reads it', () => {
    const cells: Record<string, MemoryCell> = { A1: 1 };
    for (let i = 1; i <= 8; i += 1) cells[`Z${i}`] = f(`SUM(A3:A${3 + i})`);
    const graph = graphOf([{ name: 'S', cells }]);
    // A1: 1 dirty cell, and the root, whose entries start at row 3. No reader.
    expect(reach(graph, ['S!A1'])).toEqual({ order: [], circular: [], blocked: [], steps: 1 + 1 });
    // A5: the root, the inner nodes of entries 0-3 and 0-1, entries 0 and 1 (A3:A4 ends above),
    // the inner node and entries 2-3, and the inner nodes and entries of 4-7, 4-5, and 6-7: every
    // reader but Z1. Then 1 index node (the root) for each of the 7 readers, and 7 cells ordered.
    expect(reach(graph, ['S!A5'])).toMatchObject({
      order: ['S!Z2', 'S!Z3', 'S!Z4', 'S!Z5', 'S!Z6', 'S!Z7', 'S!Z8'],
      steps: 1 + 15 + 7 + 7,
    });
    for (let cap = 1; cap < 2; cap += 1)
      expect(reach(graph, ['S!A1'], { maxRunSteps: cap })).toEqual({
        status: 'limit',
        cap: 'run-steps',
      });
  });
});

describe('cycles (design D6)', () => {
  test('a cycle is circular, and each reader of a cycle is blocked', () => {
    const graph = graphOf([
      {
        name: 'S',
        cells: { A1: f('B1'), B1: f('A1+1'), C1: f('A1+1'), D1: f('C1'), E1: 5, F1: f('E1') },
      },
    ]);
    expect(reach(graph, ['S!A1', 'S!E1'])).toMatchObject({
      order: ['S!F1'],
      circular: ['S!A1', 'S!B1'],
      blocked: ['S!C1', 'S!D1'],
    });
  });

  test('a cell that refers to itself directly, through a range, or through a simple name', () => {
    const graph = graphOf(
      [
        {
          name: 'S',
          cells: { A1: 1, A2: 2, A3: f('SUM(A1:A3)'), B1: f('B1'), C1: f('Me+1'), D1: f('A3') },
        },
      ],
      [{ name: 'Me', text: 'S!$C$1' }]
    );
    expect(reach(graph, ['S!A1', 'S!B1', 'S!C1'])).toMatchObject({
      order: [],
      // The cells in the order of formulas(): row by row.
      circular: ['S!B1', 'S!C1', 'S!A3'],
      blocked: ['S!D1'],
    });
  });

  test('a deep cycle and a deep chain need no recursion', () => {
    const cells: Record<string, MemoryCell> = {};
    for (let i = 1; i <= 3000; i += 1) cells[`A${i}`] = f(i === 3000 ? 'A1' : `A${i + 1}`);
    for (let i = 1; i <= 3000; i += 1) cells[`B${i}`] = f(i === 1 ? 'C1' : `B${i - 1}+1`);
    cells.C1 = 1;
    const graph = graphOf([{ name: 'S', cells }]);
    const run = done(reach(graph, ['S!A1', 'S!C1']));
    expect([run.circular.length, run.blocked.length, run.order.length]).toEqual([3000, 0, 3000]);
    expect(run.order[0]).toBe('S!B1');
    expect(run.order[2999]).toBe('S!B3000');
  });

  test('two cycles joined by a chain: the second cycle is circular, the chain blocked', () => {
    const graph = graphOf([
      { name: 'S', cells: { A1: f('A2'), A2: f('A1'), B1: f('A1'), C1: f('B1+C2'), C2: f('C1') } },
    ]);
    expect(reach(graph, ['S!A1'])).toMatchObject({
      order: [],
      circular: ['S!A1', 'S!C1', 'S!A2', 'S!C2'],
      blocked: ['S!B1'],
    });
  });
});

describe('caps (design D6): the exact cap passes, one less gives limit, before the work', () => {
  const sheets: MemorySheet[] = [
    { name: 'S', cells: { A1: 1, B1: f('A1+A2'), C1: f('B1*2'), D1: f('SUM(A1:C1)') } },
  ];

  test('the formula cap counts each formula cell before the source reads it', () => {
    const source = memorySource(sheets);
    expect(buildFormulaGraph(source, { maxFormulaCells: 3 }).status).toBe('done');
    const less = memorySource(sheets);
    expect(buildFormulaGraph(less, { maxFormulaCells: 2 })).toEqual({
      status: 'limit',
      cap: 'formula-cells',
    });
    expect(less.calls.cell).toBe(2);
  });

  test('the build cap counts each code unit of formula text before the parse', () => {
    const units = 'A1+A2'.length + 'B1*2'.length + 'SUM(A1:C1)'.length;
    expect(buildFormulaGraph(memorySource(sheets), { maxBuildCodeUnits: units }).status).toBe(
      'done'
    );
    expect(buildFormulaGraph(memorySource(sheets), { maxBuildCodeUnits: units - 1 })).toEqual({
      status: 'limit',
      cap: 'build-code-units',
    });
    // A name, a sheet name, and the text of a name count too.
    const named: MemorySheet[] = [{ name: 'S', cells: { B1: f('S!Rate') } }];
    const defined = [{ name: 'Rate', text: 'S!$A$1', scope: 'S' }];
    const all = 'S!Rate'.length + 'S'.length + 'Rate'.length + 'S!$A$1'.length + 'S'.length;
    expect(buildFormulaGraph(memorySource(named, defined), { maxBuildCodeUnits: all }).status).toBe(
      'done'
    );
    expect(
      buildFormulaGraph(memorySource(named, defined), { maxBuildCodeUnits: all - 1 }).status
    ).toBe('limit');
  });

  test('the reference cap counts each entry before it is stored, and the work of the full order', () => {
    // 4 entries, and no inner node for the one range entry. The full order: 3 formulas read; B1
    // checks 1 entry and 1 index node, C1 and D1 1 index node each; 1 cell queued first; 3 cells
    // and 3 edges.
    const total = 4 + 3 + 2 + 1 + 1 + 1 + 3 + 3;
    const limit = { status: 'limit', cap: 'graph-references' } as const;
    expect(buildFormulaGraph(memorySource(sheets), { maxGraphReferences: total }).status).toBe(
      'done'
    );
    for (const cap of [total - 1, 4, 3])
      expect(buildFormulaGraph(memorySource(sheets), { maxGraphReferences: cap })).toEqual(limit);
  });

  test('the reference cap counts the areas of the reference operators before their work', () => {
    const build = (text: string, maxGraphReferences: number) =>
      buildFormulaGraph(memorySource([{ name: 'S', cells: { Z1: f(text) } }]), {
        maxGraphReferences,
      }).status;
    // The full order of the one formula: 1 formula read, 1 cell queued, 1 cell ordered, and,
    // with a range entry on the sheet, 1 index node.
    const order = 3;
    // The unions read 2, 3 and 4 areas, then 4 entries.
    expect(build('SUM((A1,A1,A1,A1))', 2 + 3 + 4 + 4 + order)).toBe('done');
    expect(build('SUM((A1,A1,A1,A1))', 2 + 3 + 4 + 3)).toBe('limit');
    // The union reads 2 areas, the range reads 2 and 1, then 1 entry.
    expect(build('(A1,B1):(C2)', 2 + 3 + 1 + order + 1)).toBe('done');
    expect(build('(A1,B1):(C2)', 2 + 3 + 1 + order)).toBe('limit');
    expect(build('(A1,B1):(C2)', 2 + 3)).toBe('limit');
    // Two unions of 2 areas, an intersection of 2 by 2 pairs, then 2 common areas.
    expect(build('(A1,B1) (A1,B1)', 2 + 2 + 4 + 2 + order)).toBe('done');
    expect(build('(A1,B1) (A1,B1)', 2 + 2 + 4 + 1)).toBe('limit');
  });

  test('the steps of a reach count against the step cap', () => {
    const graph = graphOf(sheets);
    const steps = done(reach(graph, ['S!A1'])).steps;
    // A1: 3; B1: 2; D1 and C1: 1 each, the one index node; 3 cells and 3 edges.
    expect(steps).toBe(1 + 2 + 2 + 1 + 1 + 3 + 3);
    expect(reach(graph, ['S!A1'], { maxRunSteps: steps })).toMatchObject({ steps });
    expect(reach(graph, ['S!A1'], { maxRunSteps: steps - 1 })).toEqual({
      status: 'limit',
      cap: 'run-steps',
    });
    for (let cap = 1; cap < steps; cap += 1)
      expect(reach(graph, ['S!A1'], { maxRunSteps: cap })).toEqual({
        status: 'limit',
        cap: 'run-steps',
      });
  });

  test('the steps of the cycle split count each cell and each edge', () => {
    const graph = graphOf([{ name: 'S', cells: { A1: f('B1'), B1: f('A1') } }]);
    const run = done(reach(graph, ['S!A1']));
    // Reach: 1 dirty, A1 and B1 one entry each. Kahn: none. Split: 2 cells and 2 edges.
    expect(run).toMatchObject({ circular: ['S!A1', 'S!B1'], steps: 1 + 1 + 1 + 2 + 2 });
    expect(reach(graph, ['S!A1'], { maxRunSteps: run.steps - 1 })).toEqual({
      status: 'limit',
      cap: 'run-steps',
    });
  });
});
