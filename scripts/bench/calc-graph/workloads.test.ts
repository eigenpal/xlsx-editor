// The oracle controls of the formula engine bench workloads (design D6 of the change
// `workbook-formulas`, task 7.1), at development sizes only: each workload passes `DEV_BOUNDS`
// before it runs. The tests set no time and no CPU or memory limit.
import { describe, expect, test } from 'bun:test';
import { MAX_COLS, MAX_ROWS } from '@xlsx-editor.dev/core/store';
import {
  ENGINE_CAPS,
  MAX_FORMULA_CELLS,
} from '../../../packages/server/src/formula-engine/engine-limits.ts';
import type { EngineLimits } from '../../../packages/server/src/formula-engine/engine-limits.ts';
import type { CellSource } from '../../../packages/server/src/formula-engine/source.ts';
import { searchCalls, smallestPassingLimit } from './limit-search.ts';
import { columnName, SHEET, syntheticSource } from './source.ts';
import {
  assertDevBounds,
  boundaryControl,
  calcAnswers,
  calcCounts,
  calcMutations,
  oracleAccepts,
  passCalcWorkload,
  CALC_WORKLOAD_KINDS,
  calcExtent,
  calcWorkload,
  runCalcWorkload,
  sizeAtCap,
  unitsPerSize,
  type CalcWorkload,
  type CalcWorkloadKind,
} from './workloads.ts';

/** The smallest development size of each kind; the tests also use twice and four times it. */
const SIZES: Readonly<Record<CalcWorkloadKind, number>> = {
  'formula-cells': 100,
  'build-code-units': 1,
  'graph-references': 10,
  'step-nodes': 10,
  'step-range-cells': 50,
  'step-graph-entries': 100,
  'step-text-units': 1,
  'text-code-units': 1,
};

/** A workload at a development size, checked against `DEV_BOUNDS` before any use. */
function dev(kind: CalcWorkloadKind, size: number): CalcWorkload {
  const w = calcWorkload(kind, size);
  assertDevBounds(w);
  return w;
}

/**
 * The smallest limit of the own cap that passes, by a search that does not use `expected`: the
 * pass at the `MAX_*` constant first, then a bisection of [1, MAX_*] (`limit-search.ts`).
 */
function smallestPassing(w: CalcWorkload): number {
  const pass = (n: number) => runCalcWorkload(w, n).status === 'done';
  return smallestPassingLimit(pass, ENGINE_CAPS.get(w.field)!.max);
}

describe('each workload against the engine (design D6, "Caps")', () => {
  test.each(CALC_WORKLOAD_KINDS)(
    '%s: the last unit passes and is checked; one past stops',
    (kind) => {
      const s = SIZES[kind];
      for (const size of [s, 2 * s, 4 * s]) {
        const w = dev(kind, size);
        expect({ size, ...boundaryControl(w) }).toEqual({
          size,
          last: { status: 'done', checked: true },
          past: { status: 'limit', cap: w.cap },
        });
      }
    }
  );

  test.each(CALC_WORKLOAD_KINDS)(
    '%s: `expected` grows by its stated units for each size',
    (kind) => {
      const s = SIZES[kind];
      const [a, b, c] = [s, 2 * s, 4 * s].map((size) => dev(kind, size).expected) as [
        number,
        number,
        number,
      ];
      expect([b - a, c - b]).toEqual([unitsPerSize(kind) * s, 2 * unitsPerSize(kind) * s]);
    }
  );

  test.each(CALC_WORKLOAD_KINDS)(
    '%s: a search of the smallest passing limit gives `expected`',
    (kind) => {
      const w = dev(kind, SIZES[kind]);
      expect(smallestPassing(w)).toBe(w.expected);
    }
  );

  test.each(CALC_WORKLOAD_KINDS)('%s: with every cap at its constant, the pass is done', (kind) => {
    const w = dev(kind, SIZES[kind]);
    expect(runCalcWorkload(w)).toEqual({ status: 'done', checked: true });
    expect(runCalcWorkload(w, ENGINE_CAPS.get(w.field)!.max)).toEqual({
      status: 'done',
      checked: true,
    });
  });

  test('each workload loads its own cap, and each kind of run step has one', () => {
    const caps = CALC_WORKLOAD_KINDS.map((kind) => {
      const w = dev(kind, SIZES[kind]);
      return [kind, w.phase, w.cap];
    });
    expect(caps).toEqual([
      ['formula-cells', 'build', 'formula-cells'],
      ['build-code-units', 'build', 'build-code-units'],
      ['graph-references', 'build', 'graph-references'],
      ['step-nodes', 'run', 'run-steps'],
      ['step-range-cells', 'run', 'run-steps'],
      ['step-graph-entries', 'run', 'run-steps'],
      ['step-text-units', 'run', 'run-steps'],
      ['text-code-units', 'run', 'text-code-units'],
    ]);
    // Every cap of `engine-limits.ts` has a workload.
    expect(new Set(caps.map(([, , cap]) => cap))).toEqual(
      new Set([...ENGINE_CAPS.values()].map(({ cap }) => cap))
    );
  });
});

/** A source that gives one more formula cell, `text`, at Z1000, after the others. */
function withExtraFormula(source: CellSource, text = '1'): CellSource {
  const extra = { sheet: SHEET, row: 999, col: 25, available: true };
  return {
    ...source,
    cell: (sheet, row, col) =>
      sheet === SHEET && row === 999 && col === 25
        ? { kind: 'formula', text, type: 'normal', stored: null }
        : source.cell(sheet, row, col),
    *formulas() {
      yield* source.formulas();
      yield extra;
    },
  };
}

/** A source whose cell A1 holds one code unit more of text. */
function withLongerText(source: CellSource): CellSource {
  const grow = <T>(input: T): T =>
    (input as { kind: string }).kind === 'string'
      ? ({ ...input, text: `${(input as { text: string }).text}a` } as T)
      : input;
  return {
    ...source,
    cell: (sheet, row, col) =>
      row === 0 && col === 0 ? grow(source.cell(sheet, row, col)) : source.cell(sheet, row, col),
    *cells(sheet, area) {
      for (const c of source.cells(sheet, area))
        yield c.row === 0 && c.col === 0 ? { ...c, input: grow(c.input) } : c;
    },
  };
}

describe('fault controls: a changed workload moves the threshold or fails the check', () => {
  test('one more formula cell: the last unit of `formula-cells` is past the cap', () => {
    const w = dev('formula-cells', 4);
    const fault = { ...w, source: withExtraFormula(w.source) };
    expect(runCalcWorkload(fault, w.expected)).toEqual({ status: 'limit', cap: 'formula-cells' });
    // The check sees the extra formula too: the graph holds 5 formulas, not 4.
    expect(() => runCalcWorkload(fault, w.expected + 1)).toThrow('5 formulas');
  });

  test('one more formula with a right value: the run counts its steps; the check counts results', () => {
    const w = dev('step-nodes', 4);
    const ones = Array.from({ length: 64 }, () => '1').join('+');
    const source = withExtraFormula(w.source, ones);
    // A full run: the dirty cells are the formula cells of the changed source.
    const fault = { ...w, source, dirty: () => source.formulas() };
    // 129 more steps: 1 dirty cell, 1 ordered cell, and 127 nodes.
    expect(runCalcWorkload(fault, w.expected + 128)).toEqual({ status: 'limit', cap: 'run-steps' });
    expect(() => runCalcWorkload(fault, w.expected + 129)).toThrow(
      'Z1000: no such cell in the oracle'
    );
  });

  test('one more code unit of text: a text comparison counts two more steps', () => {
    const w = dev('step-text-units', 2);
    const fault = { ...w, source: withLongerText(w.source) };
    expect(runCalcWorkload(fault, w.expected)).toEqual({ status: 'limit', cap: 'run-steps' });
    expect(runCalcWorkload(fault, w.expected + 3)).toEqual({ status: 'limit', cap: 'run-steps' });
    expect(runCalcWorkload(fault, w.expected + 4)).toEqual({ status: 'done', checked: true });
  });

  test('one more code unit of a text result: the text cap counts it; the check sees the text', () => {
    const w = dev('text-code-units', 2);
    const fault = { ...w, source: withLongerText(w.source) };
    expect(runCalcWorkload(fault, w.expected + 1)).toEqual({
      status: 'limit',
      cap: 'text-code-units',
    });
    expect(() => runCalcWorkload(fault, w.expected + 2)).toThrow(
      'B1: {"kind":"string","text":"aaaa'
    );
  });

  test('a wrong value: the run is done, and the check of the oracle fails', () => {
    const w = dev('step-range-cells', 4);
    const two = syntheticSource([
      { top: 0, left: 0, rows: 4, cols: 16, value: { kind: 'number', value: 2 } },
      { top: 0, left: 17, rows: 1, cols: 1, formula: () => 'SUM(A1:P4)' },
    ]);
    expect(() => runCalcWorkload({ ...w, source: two }, w.expected)).toThrow(
      '{"kind":"number","value":128}, not {"kind":"number","value":64}'
    );
  });
});

describe('sizes for the gated runs at the caps (no run)', () => {
  test.each(CALC_WORKLOAD_KINDS)('%s: the size at its cap fits the cap and the sheet', (kind) => {
    const field = calcWorkload(kind, 1).field;
    const max = ENGINE_CAPS.get(field)!.max;
    const size = sizeAtCap(kind, max);
    const base = calcWorkload(kind, 1).expected - unitsPerSize(kind);
    const at = (n: number) => unitsPerSize(kind) * n + base;
    expect(size).toBeGreaterThan(0);
    expect([at(size) <= max, at(size + 1) > max]).toEqual([true, true]);
    const extent = calcExtent(kind, size);
    expect(extent.formulas).toBeLessThanOrEqual(MAX_FORMULA_CELLS);
    expect(extent.lastRow).toBeLessThan(MAX_ROWS);
    expect(extent.lastCol).toBeLessThan(MAX_COLS);
  });

  test('sizeAtCap is the inverse of `expected` at development sizes', () => {
    for (const kind of CALC_WORKLOAD_KINDS) {
      const w = dev(kind, SIZES[kind]);
      expect([kind, sizeAtCap(kind, w.expected), sizeAtCap(kind, w.expected - 1)]).toEqual([
        kind,
        w.size,
        w.size - 1,
      ]);
    }
  });

  test('the development bounds refuse a larger workload', () => {
    expect(() => assertDevBounds(calcWorkload('formula-cells', 1001))).toThrow('1001 formulas');
    expect(() => assertDevBounds(calcWorkload('build-code-units', 8))).toThrow('8008 code units');
  });
});

describe('the bounded limit search (`limit-search.ts`)', () => {
  test('a pass that another cap stops fails at the cap after one call, never searching up', () => {
    let calls = 0;
    expect(() =>
      smallestPassingLimit(() => {
        calls += 1;
        return false;
      }, 10_000_000)
    ).toThrow('no pass at the cap 10000000');
    expect(calls).toBe(1);
  });

  test('a passing threshold: the exact smallest limit within the stated number of passes', () => {
    for (const [max, threshold] of [
      [1, 1],
      [2, 2],
      [7, 1],
      [7, 7],
      [10_000_000, 9_999_990],
      [50_000_000, 1],
      [50_000_000, 50_000_000],
    ] as const) {
      let calls = 0;
      const pass = (n: number) => {
        calls += 1;
        return n >= threshold;
      };
      expect([max, smallestPassingLimit(pass, max)]).toEqual([max, threshold]);
      expect(calls).toBeLessThanOrEqual(searchCalls(max));
    }
    expect(() => smallestPassingLimit(() => true, 0)).toThrow('max 0');
  });
});

describe('the synthetic source (`CellSource`, design D1)', () => {
  const source = syntheticSource([
    { top: 0, left: 0, rows: 3, cols: 2, value: { kind: 'number', value: 1 } },
    { top: 1, left: 3, rows: 2, cols: 1, formula: (row) => `A${row + 1}` },
  ]);

  test('cells: the existing cells of an area, in sheet order, and no others', () => {
    const at = (area: { top: number; left: number; bottom: number; right: number }) =>
      [...source.cells(SHEET, area)].map(({ row, col }) => [row, col]);
    expect(at({ top: 0, left: 0, bottom: MAX_ROWS - 1, right: MAX_COLS - 1 })).toEqual([
      [0, 0],
      [0, 1],
      [1, 0],
      [1, 1],
      [1, 3],
      [2, 0],
      [2, 1],
      [2, 3],
    ]);
    expect(at({ top: 0, left: 1, bottom: MAX_ROWS - 1, right: 1 })).toEqual([
      [0, 1],
      [1, 1],
      [2, 1],
    ]);
    expect(at({ top: 5, left: 0, bottom: 9, right: 9 })).toEqual([]);
    expect([...source.cells('T', { top: 0, left: 0, bottom: 9, right: 9 })]).toEqual([]);
  });

  test('formulas in sheet order; a cell reads its block; others are empty', () => {
    expect([...source.formulas()].map(({ row, col }) => [row, col])).toEqual([
      [1, 3],
      [2, 3],
    ]);
    expect(source.cell(SHEET, 2, 3)).toEqual({
      kind: 'formula',
      text: 'A3',
      type: 'normal',
      stored: null,
    });
    expect(source.cell(SHEET, 0, 1)).toEqual({ kind: 'number', value: 1 });
    expect(source.cell(SHEET, 0, 3)).toEqual({ kind: 'empty' });
    expect(source.sheet('S')).toEqual({ id: SHEET });
    expect(source.sheet('T')).toBeUndefined();
    expect(source.name('X', null)).toBeUndefined();
  });

  test('a cell value is read only when the caller reads `input`', () => {
    let reads = 0;
    const counted = syntheticSource([
      { top: 0, left: 0, rows: 2, cols: 1, formula: () => (reads++, '1') },
    ]);
    const cells = [...counted.cells(SHEET, { top: 0, left: 0, bottom: 1, right: 0 })];
    expect([cells.length, reads]).toEqual([2, 0]);
    expect(cells[1]!.input).toMatchObject({ kind: 'formula' });
    expect(reads).toBe(1);
  });

  test('blocks must not overlap, and each has a formula or a value', () => {
    const one = { kind: 'number', value: 1 } as const;
    expect(() =>
      syntheticSource([
        { top: 0, left: 0, rows: 2, cols: 2, value: one },
        { top: 1, left: 1, rows: 1, cols: 1, value: one },
      ])
    ).toThrow('blocks overlap');
    expect(() => syntheticSource([{ top: 0, left: 0, rows: 1, cols: 1 }])).toThrow('a formula');
  });
});

describe('the counts of every cap (design D6, "Caps")', () => {
  /** The smallest passing limit of one cap, by a bounded bisection of [1, MAX_*]. */
  const smallest = (w: CalcWorkload, field: keyof EngineLimits) =>
    smallestPassingLimit(
      (n) => passCalcWorkload(w, { [field]: n }).status === 'done',
      ENGINE_CAPS.get(field)!.max
    );

  test.each(CALC_WORKLOAD_KINDS)('%s: each count is the exact units of its cap', (kind) => {
    const w = dev(kind, SIZES[kind]);
    const counts = calcCounts(w);
    expect(counts[w.cap]).toBe(w.expected);
    for (const [field, { cap }] of ENGINE_CAPS) {
      const count = counts[cap];
      // A value below 1 does not lower a cap, so a count of 0 or 1 passes at 1.
      expect([cap, smallest(w, field)]).toEqual([cap, Math.max(count, 1)]);
      if (count < 2) continue;
      expect([cap, passCalcWorkload(w, { [field]: count - 1 })]).toEqual([
        cap,
        { status: 'limit', cap },
      ]);
    }
  });

  test('the counts of the other caps stay apart from the cap of each workload', () => {
    // At development sizes: no other cap of a run is charged more than its own.
    const rows = CALC_WORKLOAD_KINDS.map((kind) => {
      const c = calcCounts(dev(kind, SIZES[kind]));
      return [
        kind,
        c['formula-cells'],
        c['build-code-units'],
        c['graph-references'],
        c['run-steps'],
        c['text-code-units'],
      ];
    });
    expect(rows).toEqual([
      ['formula-cells', 100, 100, 300, 0, 0],
      ['build-code-units', 1, 1001, 3, 0, 0],
      // Rows 1 to 9 hold 134 and 8 x 137 code units, and row 10 holds 177.
      ['graph-references', 10, 1407, 448, 0, 0],
      ['step-nodes', 10, 1270, 30, 1290, 0],
      ['step-range-cells', 1, 11, 5, 806, 0],
      ['step-graph-entries', 64, 896, 383, 13120, 0],
      ['step-text-units', 1, 9, 5, 2007, 0],
      ['text-code-units', 1, 4, 4, 4, 1000],
    ]);
  });
});

describe('dirty cells and answers', () => {
  test.each(CALC_WORKLOAD_KINDS)('%s: totals.dirty is the count of the dirty cells', (kind) => {
    const w = dev(kind, SIZES[kind]);
    expect(w.totals.dirty).toBe([...w.dirty()].length);
    expect(w.totals.dirty).toBe(
      w.phase === 'build' ? 0 : kind === 'step-graph-entries' ? SIZES[kind] : w.totals.formulas
    );
  });

  test('the dirty cells of step-graph-entries are value cells that no formula reads', () => {
    const w = dev('step-graph-entries', 3);
    for (const { row, col } of w.dirty())
      expect(w.source.cell(SHEET, row, col)).toEqual({ kind: 'number', value: 1 });
  });

  test.each(CALC_WORKLOAD_KINDS)('%s: the answers name every formula cell of a run', (kind) => {
    const w = dev(kind, SIZES[kind]);
    const answers = calcAnswers(w);
    if (w.phase === 'build') {
      expect(answers.size).toBe(0);
      return;
    }
    expect(answers.size).toBe(w.totals.formulas);
  });

  test('answers by cell', () => {
    expect([...calcAnswers(dev('step-range-cells', 2))]).toEqual([
      ['R1', { kind: 'number', value: 32 }],
    ]);
    expect([...calcAnswers(dev('step-text-units', 2)).keys()]).toEqual(['B1', 'B2']);
  });
});

describe('mutation controls: the oracle rejects each changed workload', () => {
  test.each(CALC_WORKLOAD_KINDS)('%s: accepted, and each mutation rejected', (kind) => {
    const w = dev(kind, SIZES[kind]);
    expect(oracleAccepts(w)).toBe(true);
    const mutants = calcMutations(w);
    expect(mutants.length).toBeGreaterThanOrEqual(2);
    for (const { mutation, workload } of mutants) {
      assertDevBounds(workload);
      expect([mutation, workload.expected, oracleAccepts(workload)]).toEqual([
        mutation,
        w.expected,
        false,
      ]);
    }
  });

  test('each kind lists the mutations that change what it loads', () => {
    const lists = CALC_WORKLOAD_KINDS.map((kind): [string, string[]] => [
      kind,
      calcMutations(dev(kind, SIZES[kind])).map((m) => m.mutation),
    ]);
    const run = ['extra-formula', 'shifted-formulas', 'substituted-text', 'missing-dirty'];
    expect(lists).toEqual([
      ['formula-cells', ['extra-formula', 'shifted-formulas']],
      ['build-code-units', ['extra-formula', 'shifted-formulas', 'substituted-text']],
      ['graph-references', ['extra-formula', 'shifted-formulas', 'substituted-text']],
      ['step-nodes', run],
      ['step-range-cells', [...run, 'changed-value']],
      ['step-graph-entries', run],
      ['step-text-units', [...run, 'changed-value']],
      ['text-code-units', [...run, 'changed-value']],
    ]);
  });

  test('other input areas at the same places, with the same node counts', () => {
    // Each formula reads C:AP of its row in place of B:AO: only the input areas differ.
    const w = dev('graph-references', 3);
    const moved = syntheticSource([
      {
        top: 0,
        left: 0,
        rows: 3,
        cols: 1,
        formula: (row) =>
          [
            ...(row > 0 ? [`A${row}`] : []),
            ...Array.from({ length: 40 }, (_, i) => `${columnName(i + 2)}${row + 1}`),
          ].join('+'),
      },
    ]);
    expect(oracleAccepts({ ...w, source: moved })).toBe(false);
    expect(() => runCalcWorkload({ ...w, source: moved })).toThrow(
      'formula 0 has other input areas'
    );
  });

  test('moved formula cells and one long literal', () => {
    const w = dev('step-nodes', 3);
    const moved = syntheticSource([
      {
        top: 5,
        left: 7,
        rows: 3,
        cols: 1,
        formula: () => Array.from({ length: 64 }, () => '1').join('+'),
      },
    ]);
    expect(oracleAccepts({ ...w, source: moved, dirty: () => moved.formulas() })).toBe(false);
    expect(() => runCalcWorkload({ ...w, source: moved, dirty: () => moved.formulas() })).toThrow(
      'H6: no such cell in the oracle'
    );
    const b = dev('build-code-units', 1);
    const literal = syntheticSource([
      { top: 0, left: 0, rows: 1, cols: 1, formula: () => `"${'a'.repeat(999)}"` },
    ]);
    expect(oracleAccepts({ ...b, source: literal })).toBe(false);
    expect(() => runCalcWorkload({ ...b, source: literal })).toThrow(
      'formula 0 has 1 nodes, not 1001'
    );
  });
});
