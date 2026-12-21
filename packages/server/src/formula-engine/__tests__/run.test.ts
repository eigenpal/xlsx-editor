/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The run of designs D1 and D6 (workbook-formulas task 5.2): the reached cells, the inputs of a
// run, `circular-reference`, the `input-not-calculated` readers and their subjects,
// `unreached-sheet`, the caps, and the `limit` result.
import { describe, expect, test } from 'bun:test';
import { parseCellRef } from '@xlsx-editor.dev/core/store';
import type { FormulaResult } from '../../formula/formula-values';
import type { EngineLimits } from '../engine-limits';
import { buildFormulaGraph, reachFormulas } from '../graph';
import { runFormulas } from '../run';
import type { CellRef } from '../source';
import { memorySource, type MemoryCell, type MemoryName, type MemorySheet } from './memory-source';

const f = (text: string, stored?: number | null): MemoryCell =>
  stored === undefined
    ? { f: text }
    : { f: text, stored: stored === null ? null : { kind: 'number', value: stored } };

function ref(text: string): CellRef {
  const bang = text.lastIndexOf('!');
  const at = parseCellRef(text.slice(bang + 1))!;
  return { sheet: text.slice(0, bang), row: at.row, col: at.col };
}

/** A result as text: a value, or the reason and its subject. */
function show(result: FormulaResult): string {
  switch (result.kind) {
    case 'number':
      return String(result.value);
    case 'string':
      return JSON.stringify(result.text);
    case 'boolean':
      return result.value ? 'TRUE' : 'FALSE';
    case 'error':
      return result.code;
    case 'unsupported':
      return result.subject ? `${result.reason} ${result.subject}` : result.reason;
  }
}

/** Run from `dirty` (every formula cell when absent), and give each result as `S!B1: text`. */
function run(
  sheets: readonly MemorySheet[],
  dirty?: readonly string[],
  defined: readonly MemoryName[] = [],
  limits?: Partial<EngineLimits>
): Record<string, string> | { status: 'limit'; cap: string } {
  const source = memorySource(sheets, defined);
  const result = runFormulas(source, dirty ? dirty.map(ref) : source.formulas(), { limits });
  if (result.status !== 'done') return result;
  const out: Record<string, string> = {};
  for (const [sheet, cells] of result.results)
    for (const [cell, value] of cells) out[`${sheet}!${cell}`] = show(value);
  return out;
}

describe('the reached cells (design D6)', () => {
  test('a sheet id cannot be mistaken for an absent sheet', () => {
    // x:sheet (CT_Sheet, 18.2.19) can name "missing". A sheet-local x:definedName
    // (CT_DefinedName, 18.2.5) on that sheet still takes precedence.
    const sheets: MemorySheet[] = [
      { name: 'missing', cells: { A1: 7, B1: f('A1*2', 4), C1: f('B1+A1', 6) } },
      { name: 'S', cells: { A1: f('missing!A1+1', 3), B1: f('missing!Rate+2', 4) } },
    ];
    const names = [
      { name: 'Rate', scope: 'missing', text: 'missing!$A$1' },
      { name: 'Rate', text: 'S!$A$2' },
    ];
    const values = { 'missing!B1': '14', 'missing!C1': '21', 'S!A1': '8', 'S!B1': '9' };
    expect(run(sheets, undefined, names)).toEqual(values);
    expect(run(sheets, ['missing!A1'], names)).toEqual(values);
    expect(run(sheets, ['S!A2'], names)).toEqual({});
  });

  test('a run from one changed cell gives the cells that it reaches only', () => {
    // Spec scenario "A run from one changed cell".
    expect(run([{ name: 'S', cells: { A1: 1, B1: f('A1+1'), C1: f('5*2') } }], ['S!A1'])).toEqual({
      'S!B1': '2',
    });
  });

  test('a full run gives each formula cell, each after its inputs', () => {
    expect(
      run([{ name: 'S', cells: { A1: f('B1*2'), B1: f('C1+1'), C1: f('1'), D1: f('A1+B1') } }])
    ).toEqual({ 'S!A1': '4', 'S!B1': '2', 'S!C1': '1', 'S!D1': '6' });
  });

  test('a deep chain runs with no recursion', () => {
    const cells: Record<string, MemoryCell> = { A1: 1 };
    for (let i = 2; i <= 3000; i += 1) cells[`A${i}`] = f(`A${i - 1}+1`);
    const out = run([{ name: 'S', cells }], ['S!A1']) as Record<string, string>;
    expect([Object.keys(out).length, out['S!A3000']]).toEqual([2999, '3000']);
  });

  test('a change to the target of a simple name reaches its reader (design D4)', () => {
    const sheets: MemorySheet[] = [
      { name: 'S', cells: { A1: 3, B1: f('Rate*2', 6), C1: f('B1+1', 7) } },
    ];
    expect(run(sheets, ['S!A1'], [{ name: 'Rate', text: 'S!$A$1' }])).toEqual({
      'S!B1': '6',
      'S!C1': '7',
    });
  });
});

describe('inputs (design D6)', () => {
  test('a cell outside the run reads its stored value, or unknown-input', () => {
    // Spec scenario "Inputs that the run does not reach", with a function that is not
    // calculated before task 6.1.
    const sheets: MemorySheet[] = [
      {
        name: 'S',
        cells: {
          B1: f('SUMIF(A1:A3,">0")', 7),
          B2: f('SUMIF(A1:A3,">0")', null),
          C1: f('B1+1'),
          C2: f('B2+1'),
        },
      },
    ];
    expect(run(sheets, ['S!C1', 'S!C2'])).toEqual({ 'S!C1': '8', 'S!C2': 'unknown-input B2' });
    // In a full run, the reader of an unsupported reached cell is input-not-calculated.
    expect(run(sheets)).toEqual({
      'S!B1': 'function-not-calculated SUMIF',
      'S!B2': 'function-not-calculated SUMIF',
      'S!C1': 'input-not-calculated B1',
      'S!C2': 'input-not-calculated B2',
    });
  });

  test('a dynamic range and its reader', () => {
    // Spec scenario "A dynamic range and its reader": INDIRECT is function-not-calculated until
    // task 6.1, and its reader is input-not-calculated with the subject B1.
    expect(run([{ name: 'S', cells: { B1: f('INDIRECT("A1")'), C1: f('B1+1') } }])).toEqual({
      'S!B1': 'function-not-calculated INDIRECT',
      'S!C1': 'input-not-calculated B1',
    });
  });

  test('the first reached input that is unsupported is the subject, as the read happens', () => {
    const cells = {
      B2: f('SUM(1)'),
      C2: f('X()'),
      D1: 4,
      Z1: f('[1]S!A1+(-B2)'),
      Z2: f('C2+B2'),
      Z3: f('B2+C2'),
    };
    const full = run([{ name: 'S', cells }]) as Record<string, string>;
    // The external reference comes first in the text, but the read of B2 still counts.
    expect(full['S!Z1']).toBe('input-not-calculated B2');
    expect([full['S!Z2'], full['S!Z3']]).toEqual([
      'input-not-calculated C2',
      'input-not-calculated B2',
    ]);
    // Control: from Z1 alone, B2 is outside the run with no stored value, so the first
    // unsupported operand decides.
    expect(run([{ name: 'S', cells }], ['S!Z1'])).toEqual({
      'S!Z1': 'outside-subset external-reference',
    });
  });

  test('a reached input on another sheet has the subject with its prefix as written', () => {
    expect(
      run(
        [
          { name: 'Other Sheet', cells: { B2: f('X()') } },
          { name: 'S', cells: { A1: f("'other SHEET'!B2+1"), A2: f('Far+1') } },
        ],
        undefined,
        [{ name: 'Far', text: "'Other Sheet'!$B$2" }]
      )
    ).toEqual({
      'Other Sheet!B2': 'function-not-calculated X',
      'S!A1': "input-not-calculated 'other SHEET'!B2",
      'S!A2': "input-not-calculated 'Other Sheet'!B2",
    });
  });

  test('a missing cell inside an array formula range is unknown-input, never 0', () => {
    // Spec scenario "A missing cell inside an array formula range", with an operator in place
    // of SUM until task 6.1.
    const sheets: MemorySheet[] = [
      {
        name: 'S',
        cells: {
          A1: { f: 'B9:B11*2', type: 'array', stored: { kind: 'number', value: 1 } },
          A2: 'unknown',
          B1: f('A2+1'),
          B2: f('A1+1'),
        },
      },
    ];
    expect(run(sheets)).toEqual({
      'S!A1': 'outside-subset array-formula',
      'S!B1': 'unknown-input A2',
      'S!B2': 'input-not-calculated A1',
    });
    expect(run(sheets, ['S!B2'])).toEqual({ 'S!B2': '2' });
  });

  test('a formula on an unavailable sheet is unreached-sheet, and a reference to it unavailable-sheet', () => {
    // Spec scenarios "A formula on an unavailable sheet" and "A reference to an unavailable sheet".
    expect(
      run([
        { name: 'Sheet1', cells: { C1: f('Sheet2!A1+1') } },
        { name: 'Sheet2', cells: { A1: f('1+1') }, available: false },
      ])
    ).toEqual({
      'Sheet1!C1': 'outside-subset unavailable-sheet',
      'Sheet2!A1': 'outside-subset unreached-sheet',
    });
  });

  test('text that does not parse is unreadable-formula, and a data table is data-table', () => {
    expect(
      run([{ name: 'S', cells: { A1: f('1+'), A2: { f: '', type: 'dataTable' }, A3: f('A1+A2') } }])
    ).toEqual({
      'S!A1': 'unreadable-formula',
      'S!A2': 'outside-subset data-table',
      'S!A3': 'input-not-calculated A1',
    });
  });
});

describe('a range with a function result as an operand (design D4)', () => {
  test('is refused as dynamic-range, and a change inside its span still reaches it', () => {
    const sheets: MemorySheet[] = [
      {
        name: 'S',
        cells: {
          A1: 1,
          B1: 2,
          C1: 3,
          D1: f('SUM(A1:IF(TRUE,C1,A1))'),
          D2: f('SUM(A1:INDEX(C:C,1))'),
          D3: f('SUM((A1,INDEX(C:C,1)))'),
          E1: f('D1+1'),
        },
      },
    ];
    expect(run(sheets)).toEqual({
      'S!D1': 'outside-subset dynamic-range',
      'S!D2': 'outside-subset dynamic-range',
      'S!D3': 'function-not-calculated SUM',
      'S!E1': 'input-not-calculated D1',
    });
    // A1 is an input of each, so a change to A1 reaches each of them, in the order of formulas().
    expect(Object.keys(run(sheets, ['S!A1']))).toEqual(['S!D1', 'S!E1', 'S!D2', 'S!D3']);
  });

  test('a change inside its span and in no entry reaches it, so no reader takes its stored value', () => {
    // B1 changes from 2 to 7. D1 stored 6 with B1 = 2, so E1 = D1+B1 must not give 6 + 7.
    for (const text of ['SUM(A1:INDEX(C:C,1))', 'SUM(A1:IF(TRUE,C1,A1))']) {
      const sheets: MemorySheet[] = [
        {
          name: 'S',
          cells: {
            A1: 1,
            B1: 7,
            C1: 3,
            D1: f(text, 6),
            E1: f('D1+B1', 8),
            D5: f('SUM(A5:IF(TRUE,C5,A5))', 9),
            E5: f('D5+1', 10),
          },
        },
        { name: 'T', cells: { D1: f('SUM(A1:IF(TRUE,C1,A1))', 4), E1: f('D1+1', 5) } },
      ];
      const want = { 'S!D1': 'outside-subset dynamic-range', 'S!E1': 'input-not-calculated D1' };
      expect(run(sheets, ['S!B1'])).toEqual(want);
      expect(run(sheets)).toMatchObject(want);
      // A change outside the span of D1 does not reach it. The span of `INDEX(C:C,1)` holds
      // column B, so B5 reaches D1 there, and the span of the `IF` does not.
      const row5 = run(sheets, ['S!B5']);
      expect(row5).toMatchObject({
        'S!D5': 'outside-subset dynamic-range',
        'S!E5': 'input-not-calculated D5',
      });
      expect('S!D1' in row5).toBe(text.includes('INDEX'));
      expect(run(sheets, ['S!E9'])).toEqual({});
      expect(run(sheets, ['T!B9'])).toEqual({});
    }
  });
});

describe('cycles (design D6)', () => {
  test('a circular reference, and its reader', () => {
    // Spec scenario "A circular reference".
    expect(run([{ name: 'S', cells: { A1: f('B1+1'), B1: f('A1+1'), C1: f('A1') } }])).toEqual({
      'S!A1': 'circular-reference',
      'S!B1': 'circular-reference',
      'S!C1': 'input-not-calculated A1',
    });
  });

  test('a self-reference', () => {
    // Spec scenario "A self-reference".
    expect(run([{ name: 'S', cells: { A1: 1, A2: 2, A3: f('SUM(A1:A3)') } }])).toEqual({
      'S!A3': 'circular-reference',
    });
  });

  test('a cycle outside the run is read by its stored values', () => {
    // Spec scenario "A cycle outside the run", with operators in place of IF until task 6.2.
    const cells = {
      A1: f('B1+1', 3),
      B1: f('A1+1', 4),
      C1: f('X1+0', 5),
      D1: f('C1+1', 6),
      E1: f('A1+X1', 8),
      X1: 5,
    };
    expect(run([{ name: 'S', cells }], ['S!X1'])).toEqual({
      'S!C1': '5',
      'S!D1': '6',
      'S!E1': '8',
    });
    // In a full run, E1 refers to the cycle.
    expect(run([{ name: 'S', cells }])).toMatchObject({ 'S!E1': 'input-not-calculated A1' });
  });

  test('the subject of a blocked cell: the first input cell in the text, row by row in a range', () => {
    const cells = {
      // A cycle of A1, B1, and A2.
      A1: f('B1'),
      B1: f('A2'),
      A2: f('A1'),
      Z1: 5,
      // Text order: Z1 is no cycle cell, A2 is the first that is.
      C1: f('Z1+A2+A1'),
      // A range: row by row, so B1 comes before A2.
      C2: f('Z1+(A1:B2)'),
      C3: f('(B2:A2)+0'),
      // A blocked cell counts too.
      C4: f('Z1+C1'),
      // A simple name counts as its target at the place of the name.
      C5: f('Z1+Me+A1'),
    };
    expect(run([{ name: 'S', cells }], undefined, [{ name: 'Me', text: 'S!$B$1' }])).toEqual({
      'S!A1': 'circular-reference',
      'S!B1': 'circular-reference',
      'S!A2': 'circular-reference',
      'S!C1': 'input-not-calculated A2',
      'S!C2': 'input-not-calculated A1',
      'S!C3': 'input-not-calculated A2',
      'S!C4': 'input-not-calculated C1',
      'S!C5': 'input-not-calculated B1',
    });
  });

  test('the subject of a blocked cell on another sheet keeps the prefix as written, and ties go by row', () => {
    expect(
      run(
        [
          { name: 'T x', cells: { B1: f('A2'), A2: f('B1') } },
          {
            name: 'S',
            cells: { A1: f("SUM('t X'!A1:B2)"), A2: f('Ring*2'), A3: f("'T x'!A2+'T x'!B1") },
          },
        ],
        undefined,
        [{ name: 'Ring', text: "'T x'!$A$2" }]
      )
    ).toEqual({
      'S!A1': "input-not-calculated 't X'!B1",
      'S!A2': "input-not-calculated 'T x'!A2",
      'S!A3': "input-not-calculated 'T x'!A2",
      'T x!B1': 'circular-reference',
      'T x!A2': 'circular-reference',
    });
  });
});

describe('caps (design D6): a cap gives limit and no results', () => {
  const sheets: MemorySheet[] = [{ name: 'S', cells: { A1: 1, B1: f('A1+1'), C1: f('B1&"x"') } }];
  const limit = (cap: string) => ({ status: 'limit', cap });

  test('the build caps and the reach steps', () => {
    expect(run(sheets, ['S!A1'], [], { maxGraphReferences: 1 })).toEqual(limit('graph-references'));
    expect(run(sheets, ['S!A1'], [], { maxFormulaCells: 1 })).toEqual(limit('formula-cells'));
    expect(run(sheets, ['S!A1'], [], { maxBuildCodeUnits: 4 })).toEqual(limit('build-code-units'));
    expect(run(sheets, ['S!A1'], [], { maxRunSteps: 1 })).toEqual(limit('run-steps'));
  });

  test('the run counts its steps after the steps of the reach: the exact cap passes, one less gives limit', () => {
    const one: MemorySheet[] = [{ name: 'S', cells: { A1: 1, B1: f('A1+1') } }];
    const built = buildFormulaGraph(memorySource(one));
    if (built.status !== 'done') throw new Error('build');
    const reach = reachFormulas(built.graph, [ref('S!A1')]);
    if (reach.status !== 'done') throw new Error('reach');
    // A1+1: three nodes and one cell read.
    const total = reach.steps + 4;
    expect(run(one, ['S!A1'], [], { maxRunSteps: total })).toEqual({ 'S!B1': '2' });
    for (let cap = 1; cap < total; cap += 1)
      expect(run(one, ['S!A1'], [], { maxRunSteps: cap })).toEqual(limit('run-steps'));
  });

  test('the steps of the blocked subjects count too', () => {
    const cycle: MemorySheet[] = [
      { name: 'S', cells: { A1: f('B1'), B1: f('A1'), C1: f('(A1:B1)+0') } },
    ];
    let total = 1;
    while ('status' in run(cycle, undefined, [], { maxRunSteps: total })) total += 1;
    expect(run(cycle, undefined, [], { maxRunSteps: total })).toMatchObject({
      'S!C1': 'input-not-calculated A1',
    });
    const built = buildFormulaGraph(memorySource(cycle));
    if (built.status !== 'done') throw new Error('build');
    const all = built.graph.formulas.map((x) => x.ref);
    const reach = reachFormulas(built.graph, all);
    // The range A1:B1 checks the first stopped cell, A1: one step after the reach.
    expect(total).toBe((reach as { steps: number }).steps + 1);
  });

  test('each input of a blocked cell counts one step before its check, on any sheet', () => {
    for (const n of [0, 1, 16, 128])
      for (const lead of ['T!A1+', 'C1+']) {
        // B1 refers to the cycle of A1 after n inputs that are not in it.
        const sheets: MemorySheet[] = [
          { name: 'S', cells: { A1: f('A1'), B1: f(`${lead.repeat(n)}A1`), C1: 1 } },
          { name: 'T', cells: { A1: 1 } },
        ];
        const built = buildFormulaGraph(memorySource(sheets));
        if (built.status !== 'done') throw new Error('build');
        const reach = reachFormulas(built.graph, [ref('S!A1')]);
        if (reach.status !== 'done') throw new Error('reach');
        const at = (extra: number) =>
          run(sheets, ['S!A1'], [], { maxRunSteps: reach.steps + extra });
        expect([n, lead, at(n + 1)]).toEqual([
          n,
          lead,
          { 'S!A1': 'circular-reference', 'S!B1': 'input-not-calculated A1' },
        ]);
        expect([n, lead, at(n)]).toEqual([n, lead, limit('run-steps')]);
      }
  });

  test('a run that reaches its cap in a later cell gives no result for any cell', () => {
    const many: MemorySheet[] = [
      { name: 'S', cells: { A1: f('1'), A2: f('2'), A3: f('3+3+3+3') } },
    ];
    let total = 1;
    while ('status' in run(many, undefined, [], { maxRunSteps: total })) total += 1;
    expect(run(many, undefined, [], { maxRunSteps: total - 1 })).toEqual(limit('run-steps'));
    expect(run(many, undefined, [], { maxRunSteps: total })).toEqual({
      'S!A1': '1',
      'S!A2': '2',
      'S!A3': '12',
    });
  });
});
