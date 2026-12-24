/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.267 and 18.17.7.268. Test a fixed host seed.
// Check x:f (CT_CellFormula, 18.3.1.40), x:v (ST_Xstring, 18.3.1.96)
// and x:calcPr (CT_CalcPr, 18.2.2) before asking for another calculation.
import { expect, test } from 'bun:test';
import { GraphBudget } from '../budget';
import { c, expected, f, manual, row, session, workbook, type Expected } from './writer-functions';

function seeded(formula: string, value: Expected) {
  const book = session(workbook(formula, []));
  expect(book.ledger.published()).toBeNull();
  expect(book.stored()).toMatchObject({ text: formula, stored: expected(987654) });
  expect(book.run(undefined, undefined, undefined, 947).diagnostic).toBeNull();
  expect(book.read()).toEqual(expected(value));
  const saved = book.save();
  expect(saved.incomplete).toBe(false);
  expect(saved.written).toBe(1);
  const copy = session(saved.bytes);
  expect(copy.ledger.published()).toBeNull();
  expect(copy.live().calc).toEqual({ fullCalcOnLoad: false, calcCompleted: true });
  expect(copy.stored()).toMatchObject({ text: formula, stored: expected(value) });
  expect(copy.run({ kind: 'rebuild' }, undefined, undefined, 947).diagnostic).toBeNull();
  expect(copy.read()).toEqual(expected(value));
  copy.dispose();
  book.dispose();
}

test('The RAND function returns a real value below one', () => {
  seeded('RAND()', 0.7605696169738423);
});

test('The RAND function gives separate draws to two sites in a cell', () => {
  seeded('RAND()-RAND()', 0.38717307525572353);
});

test('The RANDBETWEEN function includes a negative lower bound', () => {
  seeded('RANDBETWEEN(-10,10)', -10);
});

test('The RANDBETWEEN function returns the only available integer', () => {
  seeded('RANDBETWEEN(13,13)', 13);
});

test('The RANDBETWEEN function reports a reversed interval', () => {
  seeded('RANDBETWEEN(5,2)', { kind: 'error', code: '#NUM!' });
});

test('The RANDARRAY function uses one row and one column by default', () => {
  seeded('RANDARRAY()', 0.7605696169738423);
});

test('The RANDARRAY function keeps a single integer in the requested interval', () => {
  seeded('_xlfn.RANDARRAY(1,1,2,8,TRUE)', 5);
});

test('The RANDARRAY function passes twelve integer draws to a sum', () => {
  seeded('SUM(RANDARRAY(4,3,1,5,TRUE))', 42);
});

test('The RANDARRAY function uses one row when only the column count is given', () => {
  seeded('SUM(RANDARRAY(,4))', 1.736380458315025);
});

test('The RANDARRAY function keeps both endpoints of a binary interval', () => {
  seeded('SUM(RANDARRAY(2,3,0,1,TRUE))', 3);
});

test('The RANDARRAY function passes distinct rows to an indexed reader', () => {
  seeded('INDEX(RANDARRAY(2,3),2,1)', 0.16676392321257572);
});

test('The RANDARRAY function gives the consumer every requested position', () => {
  seeded('COUNT(RANDARRAY(8,32))', 256);
});

test('The RANDARRAY function reports reversed bounds in an array consumer', () => {
  seeded('SUM(RANDARRAY(2,2,5,1))', { kind: 'error', code: '#VALUE!' });
});

test('the writer refreshes volatile values and their readers only', () => {
  const book = session(
    manual([
      {
        name: 'Result',
        rows: row(1, [
          f('A1', 'RAND()'),
          f('B1', 'RAND()'),
          f('C1', 'B1-A1'),
          f('D1', 'SUM(_xlfn.RANDARRAY(4,2))'),
          f('E1', '2+2'),
        ]),
      },
    ])
  );
  const run = (seed: number) => {
    const result = book.run(undefined, undefined, undefined, seed);
    expect(result.result.complete).toBe(true);
    const cells = ['A1', 'B1', 'C1', 'D1'].map((ref) => {
      const cell = book.read(ref);
      if (cell.kind !== 'number') throw Error(ref);
      return cell.value;
    });
    expect(cells[0]).not.toEqual(cells[1]);
    expect(cells[2]).toBe(cells[1]! - cells[0]!);
    return { cells, counts: result.counts };
  };
  const first = run(0);
  expect(first.counts.evaluations).toBe(5);
  const second = run(0xffffffff);
  expect(second.counts).toMatchObject({ evaluations: 4, reused: 1 });
  expect(second.cells[0]).not.toEqual(first.cells[0]);
  expect(second.cells[3]).not.toEqual(first.cells[3]);
  expect(run(0).cells).toEqual(first.cells);
  book.dispose();
});

test('a retry after a changed dynamic reference repeats each draw', () => {
  const bytes = manual([
    {
      name: 'Result',
      rows: row(1, [
        f('A1', 'RAND()+INDIRECT(B1)'),
        c('B1', 'D1'),
        f('C1', 'RAND()'),
        f('D1', 'C1*2'),
      ]),
    },
  ]);
  const book = session(bytes);
  const first = book.run(undefined, undefined, undefined, 55);
  expect(first.counts.passes).toBeGreaterThan(1);
  const answer = book.read();
  expect(answer.kind).toBe('number');
  expect(book.run(undefined, undefined, undefined, 55).result.complete).toBe(true);
  expect(book.read()).toEqual(answer);
  const original = session(workbook('RAND()+0', []));
  original.run(undefined, undefined, undefined, 55);
  const draw = original.read();
  const twice = book.read('D1');
  if (draw.kind !== 'number' || twice.kind !== 'number') throw Error('missing draw');
  expect(answer).toEqual(expected(draw.value + twice.value));
  original.dispose();
  book.dispose();
});

test('missing or invalid host seeds leave imported samples stale', () => {
  for (const formula of ['RAND()', 'RANDBETWEEN(1,9)', 'SUM(RANDARRAY(2))']) {
    const book = session(workbook(formula, []));
    for (const seed of [undefined, -1, 4294967296, 0.5, NaN, Infinity]) {
      expect(book.run(undefined, undefined, undefined, seed).result.complete).toBe(false);
      expect(book.read()).toMatchObject({ kind: 'unsupported' });
    }
    const saved = book.save();
    expect(saved.incomplete).toBe(true);
    const copy = session(saved.bytes);
    expect(copy.stored()).toMatchObject({ text: formula, stored: expected(987654) });
    expect(copy.live().calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
    book.dispose();
    copy.dispose();
  }
});

test('a multi-cell result cannot replace a single stored value', () => {
  const book = session(workbook('RANDARRAY(2,2)', []));
  expect(book.run(undefined, undefined, undefined, 8).result.complete).toBe(false);
  expect(book.read()).toMatchObject({ kind: 'unsupported' });
  expect(book.save().incomplete).toBe(true);
  book.dispose();
});

test('the writer checks the whole output size before the first draw', () => {
  const book = session(workbook('SUM(RANDARRAY(1048576,16384))', []));
  expect(() => book.run(undefined, new GraphBudget(), undefined, 23)).toThrow('work-limit');
  expect(book.ledger.published()).toBeNull();
  book.dispose();
});
