/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// SUBTOTAL (18.17.7.305). Expected values are literals: hand totals with row 4 hidden, the
// subclause statements, and the examples of the subclauses of the functions that it
// calls. The cell facts come from a test reader with fixed answers.
import { describe, expect, test } from 'bun:test';
import type { SubtotalCell, SubtotalCells } from '../subtotal';
import { GRID, run, value } from './reduce-eval';

/** Fixed cell facts: the given hidden and filtered rows (1-based) and SUBTOTAL cells (A1 refs). */
function facts(
  hidden: readonly number[] = [],
  filtered: readonly number[] = [],
  subtotals: readonly string[] = []
): SubtotalCells {
  return (_sheet, row, col) => {
    const ref = `${String.fromCharCode(65 + col)}${row + 1}`;
    const state: SubtotalCell['row'] = filtered.includes(row + 1)
      ? 'filtered'
      : hidden.includes(row + 1)
        ? 'hidden'
        : 'visible';
    return { row: state, subtotal: subtotals.includes(ref) };
  };
}

const ROW4 = { subtotalCells: facts([4]) };

describe('SUBTOTAL', () => {
  test('gives the totals with row 4 hidden', () => {
    expect(value('SUBTOTAL(9,A1:A5)', GRID, ROW4)).toBe('25');
    expect(value('SUBTOTAL(109,A1:A5)', GRID, ROW4)).toBe('18');
    expect(value('SUBTOTAL(1,A1:A5)', GRID, ROW4)).toBe('5');
    expect(value('SUBTOTAL(2,B1:B5)', GRID, ROW4)).toBe('0');
    expect(value('SUBTOTAL(3,B1:B5)', GRID, ROW4)).toBe('5');
    expect(value('SUBTOTAL(4,A1:A5)', GRID, ROW4)).toBe('9');
    expect(value('SUBTOTAL(5,A1:A5)', GRID, ROW4)).toBe('1');
    expect(value('SUBTOTAL(6,A1:A5)', GRID, ROW4)).toBe('945');
    expect(value('SUBTOTAL(9,A1:A5,A8:E8)', GRID, ROW4)).toBe('50');
  });

  test('reads the function number as one value', () => {
    // TRUE is 1 (AVERAGE), the text "2" is 2 (COUNT), and Y1:Y3 gives Y2 = 2 at row 2.
    expect(value('SUBTOTAL(Z2,A1:A5)', GRID, ROW4)).toBe('5');
    expect(value('SUBTOTAL(Z3,A1:A5)', GRID, ROW4)).toBe('5');
    expect(value('SUBTOTAL(Y1:Y3,A1:A5)', GRID, ROW4)).toBe('5');
    expect(value('SUBTOTAL(Z4,A1:A5)', GRID, ROW4)).toBe('#VALUE!');
    expect(value('SUBTOTAL(Z5,A1:A5)', GRID, ROW4)).toBe('#N/A');
  });

  test('is #NUM! for a function number outside the table, as the subclause states', () => {
    for (const n of ['0', '12', '100', '112', '-9', 'Z1'])
      expect(value(`SUBTOTAL(${n},A1:A5)`, GRID, ROW4)).toBe('#NUM!');
    for (const n of ['1', '11', '101', '111'])
      expect(value(`SUBTOTAL(${n},A1:A5)`, GRID, ROW4)).not.toBe('#NUM!');
    // No evidence decides whether a fraction is truncated or is outside the table.
    for (const n of ['0.5', '9.9', '11.5', '101.9'])
      expect(value(`SUBTOTAL(${n},A1:A5)`, GRID, ROW4)).toBe('function-not-calculated SUBTOTAL');
  });

  test('leaves out the rows that a filter left out, for every function number', () => {
    const filter = { subtotalCells: facts([4], [2]) };
    expect(value('SUBTOTAL(9,A1:A5)', GRID, filter)).toBe('22');
    expect(value('SUBTOTAL(109,A1:A5)', GRID, filter)).toBe('15');
    expect(value('SUBTOTAL(3,B1:B5)', GRID, filter)).toBe('4');
    expect(value('SUBTOTAL(103,B1:B5)', GRID, filter)).toBe('3');
  });

  test('counts a row of a horizontal range by the row only', () => {
    // Row 8 is visible; a hidden column changes nothing, so every cell counts.
    expect(value('SUBTOTAL(109,A8:E8)', GRID, ROW4)).toBe('25');
    expect(value('SUBTOTAL(109,A8:E8)', GRID, { subtotalCells: facts([8]) })).toBe('0');
  });

  test('ignores a cell that holds a SUBTOTAL call, as the subclause states', () => {
    const cells = {
      ...GRID,
      H1: { f: 'SUBTOTAL(9,A1:A5)', stored: { kind: 'number', value: 25 } },
    } as const;
    const nested = { subtotalCells: facts([4], [], ['H1']) };
    // H1 holds a SUBTOTAL call, so it does not count.
    expect(value('SUBTOTAL(9,H1)', cells, nested)).toBe('0');
    expect(value('SUBTOTAL(9,H1,A1)', cells, nested)).toBe('1');
    // The same cell without the fact counts.
    expect(value('SUBTOTAL(9,H1,A1)', cells, ROW4)).toBe('26');
  });

  test('uses the rule of each function for errors', () => {
    const cells = { A1: 2, A2: { error: '#N/A' }, A3: 4 } as const;
    const all = { subtotalCells: facts() };
    expect(value('SUBTOTAL(9,A1:A3)', cells, all)).toBe('#N/A');
    expect(value('SUBTOTAL(2,A1:A3)', cells, all)).toBe('2');
    expect(value('SUBTOTAL(3,A1:A3)', cells, all)).toBe('3');
    // STDEV, STDEVP, VAR and VARP ignore errors: sample {2, 4}.
    expect(Number(value('SUBTOTAL(10,A1:A3)', cells, all))).toBe(2);
    expect(Number(value('SUBTOTAL(11,A1:A3)', cells, all))).toBe(1);
    expect(Number(value('SUBTOTAL(7,A1:A3)', cells, all))).toBeCloseTo(Math.SQRT2, 14);
    expect(Number(value('SUBTOTAL(8,A1:A3)', cells, all))).toBe(1);
    for (const n of [1, 4, 5, 6, 9]) expect(value(`SUBTOTAL(${n},A1:A3)`, cells, all)).toBe('#N/A');
    // A hidden error is never read by a 101 to 111 function.
    expect(value('SUBTOTAL(109,A1:A3)', cells, { subtotalCells: facts([2]) })).toBe('6');
  });

  test('gives the examples of the spread functions through a reference', () => {
    const s = { A1: 123, A2: 134, A3: 143, A4: 173, A5: 112, A6: 109 };
    const all = { subtotalCells: facts() };
    expect(Number(value('SUBTOTAL(7,A1:A6)', s, all))).toBeCloseTo(23.72902583, 8);
    expect(Number(value('SUBTOTAL(8,A1:A6)', s, all))).toBeCloseTo(21.66153785, 8);
    const v = { A1: 1202, A2: 1220, A3: 1323, A4: 1254, A5: 1302 };
    expect(Number(value('SUBTOTAL(10,A1:A5)', v, all))).toBeCloseTo(2683.2, 9);
    expect(Number(value('SUBTOTAL(11,A1:A5)', v, all))).toBeCloseTo(2146.56, 9);
  });

  test('gives #DIV/0! and 0 for too few values, by each subclause', () => {
    const one = { A1: 5 };
    const all = { subtotalCells: facts() };
    expect(value('SUBTOTAL(7,A1)', one, all)).toBe('#DIV/0!');
    expect(value('SUBTOTAL(10,A1)', one, all)).toBe('#DIV/0!');
    expect(value('SUBTOTAL(8,A1)', one, all)).toBe('0');
    expect(value('SUBTOTAL(11,A1)', one, all)).toBe('0');
    for (const n of [1, 7, 8, 10, 11])
      expect(value(`SUBTOTAL(${n},B1:B2)`, GRID, all)).toBe('#DIV/0!');
    for (const n of [2, 3, 4, 5, 9]) expect(value(`SUBTOTAL(${n},B9:B10)`, GRID, all)).toBe('0');
    // No evidence gives the product of no number, as for PRODUCT.
    expect(value('SUBTOTAL(6,B9:B10)', GRID, all)).toBe('function-not-calculated SUBTOTAL');
  });

  test('is not calculated without valid facts for each cell', () => {
    const refused = 'function-not-calculated SUBTOTAL';
    expect(value('SUBTOTAL(9,A1:A5)', GRID)).toBe(refused);
    const missing: SubtotalCells = (_s, row) =>
      row === 2 ? undefined : { row: 'visible', subtotal: false };
    expect(value('SUBTOTAL(9,A1:A5)', GRID, { subtotalCells: missing })).toBe(refused);
    const throwing: SubtotalCells = () => {
      throw new Error('no view');
    };
    expect(value('SUBTOTAL(9,A1:A5)', GRID, { subtotalCells: throwing })).toBe(refused);
    const odd = (() => ({ row: 'folded', subtotal: false })) as unknown as SubtotalCells;
    expect(value('SUBTOTAL(9,A1:A5)', GRID, { subtotalCells: odd })).toBe(refused);
    const loose = (() => ({ row: 'visible', subtotal: 'no' })) as unknown as SubtotalCells;
    expect(value('SUBTOTAL(9,A1:A5)', GRID, { subtotalCells: loose })).toBe(refused);
    // Without a reader every reference is refused; with one, a range with no cell asks nothing.
    expect(value('SUBTOTAL(9,B9:B10)', GRID)).toBe(refused);
    expect(value('SUBTOTAL(9,B9:B10)', GRID, { subtotalCells: throwing })).toBe('0');
  });

  test('is not calculated for a list item that is no reference', () => {
    const all = { subtotalCells: facts() };
    expect(value('SUBTOTAL(9,{1,2})', GRID, all)).toBe('function-not-calculated SUBTOTAL');
    expect(value('SUBTOTAL(9,5)', GRID, all)).toBe('function-not-calculated SUBTOTAL');
    expect(value('SUBTOTAL(9,#REF!)', GRID, all)).toBe('#REF!');
  });

  test('asks once for the facts of each existing cell of each read', () => {
    const asked: string[] = [];
    const reader: SubtotalCells = (sheet, row, col) => {
      asked.push(`${sheet}:${row}:${col}`);
      return { row: 'visible', subtotal: false };
    };
    expect(value('SUBTOTAL(9,A1:A9)', GRID, { subtotalCells: reader })).toBe('26');
    expect(asked).toEqual(['S:0:0', 'S:1:0', 'S:2:0', 'S:3:0', 'S:4:0', 'S:7:0']);
    asked.length = 0;
    // Accumulating squares in the same pass must not repeat any visibility lookup.
    value('SUBTOTAL(10,A1:A2)', GRID, { subtotalCells: reader });
    expect(asked).toEqual(['S:0:0', 'S:1:0']);
  });

  test('charges each squared value and stops at the step cap', () => {
    const all = { subtotalCells: facts() };
    const sum = run('SUBTOTAL(9,A1:A5)', GRID, all).steps;
    const variance = run('SUBTOTAL(10,A1:A5)', GRID, all).steps;
    expect(variance - sum).toBeGreaterThanOrEqual(5);
    const cells: Record<string, number> = {};
    for (let i = 1; i <= 40; i += 1) cells[`A${i}`] = i;
    expect(value('SUBTOTAL(9,A1:A40)', cells, { ...all, limits: { maxRunSteps: 30 } })).toBe(
      'limit'
    );
    expect(value('SUBTOTAL(9,A:A)', { A1: 1, A1048576: 2 }, all)).toBe('3');
  });
});
