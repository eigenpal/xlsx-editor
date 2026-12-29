/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A request for some cells at a later time. TODAY (ECMA-376 Part 1, 18.17.7.326) has a new value
// after midnight, and NOW (18.17.7.234) at each instant. An x:f (CT_CellFormula, 18.3.1.40) that
// the request does not calculate must not keep the value of the earlier time as current. The same
// applies to its readers and to the x:v of a saved copy (18.3.1.96), where x:calcPr (CT_CalcPr,
// 18.2.2) must report an incomplete calculation. OFFSET (18.17.7.245) reads no clock.
import { expect, test } from 'bun:test';
import { MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { decideSave } from '../../workbook-results/save-policy';
import { GraphBudget } from '../budget';
import type { CalculationScope } from '../request/types';
import { rows } from './expensive-inputs';
import { c, expected, f, manual, row, session, type Expected } from './writer-functions';

const DAY = 86_400_000;
// 45658 is the serial date of 1 January 2025 in the 1900 date system (18.17.4.1).
const LATE = Date.UTC(2025, 0, 1, 23, 59, 59);
const EARLY = Date.UTC(2025, 0, 2, 0, 0, 1);
const D1 = 45_658;
const D2 = D1 + 1;

type Book = ReturnType<typeof session>;
const cell = (row: number, col = 0, sheet = 1): CalculationScope =>
  ({ kind: 'cell', sheet, row: row - 1, col }) as CalculationScope;
const at = (book: Book, now: number, scope?: CalculationScope, budget?: GraphBudget) =>
  book.run(scope, budget, now);
/** The state of a cell: its current value, the reason of a refusal, or `stale`. */
function state(book: Book, ref: string, sheet = 'Result') {
  try {
    const result = book.read(ref, sheet);
    if (result.kind === 'unsupported') return result.reason;
    return result.kind === 'number' ? result.value : result;
  } catch (error) {
    return String(error).split(' is ')[1];
  }
}
const states = (book: Book, refs: readonly string[], sheet?: string) =>
  refs.map((ref) => state(book, ref, sheet));
const column = (count: number, name = 'A') =>
  Array.from({ length: count }, (_, i) => name + (i + 1));

function check(
  book: Book,
  values: readonly (readonly [string, string, Expected])[],
  done: boolean
) {
  const saved = book.save();
  expect(saved.incomplete).toBe(!done);
  const copy = session(saved.bytes);
  try {
    expect(copy.live().calc).toEqual({ fullCalcOnLoad: !done, calcCompleted: done });
    for (const [sheet, ref, value] of values)
      expect(copy.stored(ref, sheet)).toMatchObject({ stored: expected(value) });
  } finally {
    copy.dispose();
  }
}

test('one of twelve totals up to today does not confirm the others after midnight', () => {
  const sum = (i: number) => 3 * (2 * i + 1);
  const book = session(
    manual([
      { name: 'Inputs', rows: rows(14, (i) => [c('A' + i, 2 * i - 1)]) },
      {
        name: 'Result',
        rows: rows(12, (i) => [f('A' + i, `SUM(Inputs!A${i}:A${i + 2})+TODAY()`)]),
      },
    ])
  );
  const refs = column(12);
  const values = (day: (i: number) => number) => refs.map((_, i) => sum(i + 1) + day(i));
  const saved = (day: (i: number) => number) =>
    values(day).map((value, i) => ['Result', refs[i]!, value] as const);
  try {
    at(book, LATE);
    expect(states(book, refs)).toEqual(values(() => D1));
    check(
      book,
      saved(() => D1),
      true
    );

    const one = at(book, EARLY, cell(1));
    expect(one.diagnostic).toBe('excluded-by-mode');
    expect(one.counts).toMatchObject({ current: 1, missing: 11, held: 11, evaluations: 1 });
    expect(states(book, refs)).toEqual([sum(1) + D2, ...Array(11).fill('stale')]);
    // The copy keeps the old values, but it does not claim that they are complete.
    check(
      book,
      saved((i) => (i ? D1 : D2)),
      false
    );

    // A save that calculates first now has work to do.
    const save = { kind: 'calculate-and-save', unattended: false } as const;
    expect(decideSave(book.ledger.saveFacts(), save).action).toBe('calculate');

    // The next request keeps the first result, because the date is the same.
    expect(at(book, EARLY + 1000, cell(2)).counts).toMatchObject({ current: 2, held: 10 });
    const all = at(book, EARLY + 2000);
    expect(all.diagnostic).toBeNull();
    expect(all.counts).toMatchObject({ current: 12, missing: 0, held: 0 });
    expect(states(book, refs)).toEqual(values(() => D2));
    check(
      book,
      saved(() => D2),
      true
    );
  } finally {
    book.dispose();
  }
});

// Two sheets, a chain of readers in both directions, and results that no clock can change.
function report() {
  return session(
    manual([
      {
        name: 'Inputs',
        rows:
          row(1, [c('A1', 5), f('B1', 'TODAY()'), f('C1', 'Result!A2+1')]) +
          row(2, [c('A2', 7), f('B2', 'SUM(A1:A2)'), c('C2', 0)]),
      },
      {
        name: 'Result',
        rows:
          row(1, [f('A1', 'Inputs!B1+Inputs!A1')]) +
          row(2, [f('A2', 'A1*2')]) +
          row(3, [f('A3', 'SUM(OFFSET(Inputs!A1,0,0,2,1))')]) +
          row(4, [f('A4', 'A3+Inputs!B2')]) +
          row(5, [f('A5', 'IF(Inputs!C2>0,Inputs!B1,3)')]) +
          row(6, [f('A6', 'TODAY()-Inputs!B1')]),
      },
    ])
  );
}
const results = (book: Book) => ({
  inputs: states(book, ['B1', 'C1', 'B2'], 'Inputs'),
  result: states(book, column(6)),
});
const current = (day: number) => ({
  inputs: [day, 2 * (day + 5) + 1, 12],
  result: [day + 5, 2 * (day + 5), 12, 24, 3, 0],
});
const s = 'stale';
const stable = [12, 24, 3];

test('each request at another date withdraws the readers on each sheet and keeps stable cells', () => {
  const requests: [string, CalculationScope, ReturnType<typeof results>][] = [
    ['the clock', cell(1, 1, 0), { inputs: [D2, s, 12], result: [s, s, ...stable, s] }],
    // The request also calculates the input of the cell, on the other sheet.
    ['a reader', cell(1), { inputs: [D2, s, 12], result: [D2 + 5, s, ...stable, s] }],
    ['a stable cell', cell(4), { inputs: [s, s, 12], result: [s, s, ...stable, s] }],
    ['a cell with no formula', cell(1, 0, 0), { inputs: [s, s, 12], result: [s, s, ...stable, s] }],
    [
      'an area',
      { kind: 'area', sheet: 1, areas: [{ r0: 4, c0: 0, r1: 5, c1: 0 }] } as CalculationScope,
      { inputs: [D2, s, 12], result: [s, s, ...stable, 0] },
    ],
    [
      'a worksheet',
      { kind: 'sheet', sheet: 0, allFormulas: false } as CalculationScope,
      // C1 needs A1 and A2 of the other sheet, but not A6.
      { inputs: current(D2).inputs, result: [D2 + 5, 2 * (D2 + 5), ...stable, s] },
    ],
  ];
  for (const [name, scope, expectation] of requests) {
    const book = report();
    try {
      at(book, LATE);
      expect(results(book)).toEqual(current(D1));
      // The same date, so only the readers of a calculated TODAY can wait.
      at(book, LATE + 500, cell(4));
      expect(results(book)).toEqual(current(D1));
      expect(book.save().incomplete).toBe(false);

      at(book, EARLY, scope);
      expect([name, results(book)]).toEqual([name, expectation]);
      expect(book.save().incomplete).toBe(true);
      // The withdrawn values never return without a calculation, also at the earlier date.
      at(book, LATE, cell(4));
      expect(results(book).result[5]).toBe(s);

      at(book, EARLY);
      expect(results(book)).toEqual(current(D2));
      expect(book.save().incomplete).toBe(false);
    } finally {
      book.dispose();
    }
  }
});

test('a result of NOW belongs to one instant, and a result of TODAY to one date', () => {
  const book = session(
    manual([
      { name: 'Inputs', rows: row(1, [c('A1', 5)]) },
      {
        name: 'Result',
        rows: rows(5, (i) => [
          f('A' + i, ['NOW()', 'NOW()', 'A2+1', 'TODAY()', 'Inputs!A1*2'][i - 1]!),
        ]),
      },
    ])
  );
  const noon = Date.UTC(2025, 0, 1, 12);
  try {
    at(book, noon);
    expect(states(book, column(5))).toEqual([D1 + 0.5, D1 + 0.5, D1 + 1.5, D1, 10]);
    // The same instant keeps the others.
    at(book, noon, cell(1));
    expect(states(book, column(5))).toEqual([D1 + 0.5, D1 + 0.5, D1 + 1.5, D1, 10]);
    at(book, noon + DAY / 4, cell(1));
    expect(states(book, column(5))).toEqual([D1 + 0.75, s, s, D1, 10]);
    // No serial date-time exists for this time (ECMA-376 Part 4, 15.3.4).
    at(book, Date.UTC(10_000, 0, 1), cell(5));
    expect(states(book, column(5))).toEqual([s, s, s, s, 10]);
    at(book, noon);
    expect(states(book, column(5))).toEqual([D1 + 0.5, D1 + 0.5, D1 + 1.5, D1, 10]);
  } finally {
    book.dispose();
  }
});

test('an edit, an undo or a new formula cannot restore a withdrawn result', () => {
  const book = report();
  try {
    at(book, LATE);
    expect(at(book, EARLY, cell(4)).counts).toMatchObject({ held: 5, missing: 5 });
    // A constant replaces a withdrawn formula. No count keeps it.
    book.edit('A6', { type: 'number', value: 8 }, 'Result');
    expect(at(book, EARLY, cell(4)).counts).toMatchObject({ held: 4, missing: 4 });
    book.undo();
    book.edit('A1', { type: 'number', value: 6 });
    at(book, EARLY, cell(3));
    expect(results(book)).toEqual({ inputs: [s, s, s], result: [s, s, 13, s, 3, s] });
    book.undo();
    at(book, EARLY, cell(4));
    expect(results(book)).toEqual({ inputs: [s, s, 12], result: [s, s, ...stable, s] });
    book.edit('B1', { type: 'number', value: 1 });
    at(book, EARLY);
    expect(results(book).result).toEqual([6, 12, ...stable, D2 - 1]);
    expect(state(book, 'C1', 'Inputs')).toBe(13);
    expect(book.save().incomplete).toBe(false);
  } finally {
    book.dispose();
  }
});

test('a stopped request keeps the publication, and the graph limit covers the readers', () => {
  const COUNT = 3000;
  const open = () => {
    const book = session(
      manual([
        { name: 'Inputs', rows: row(1, [f('A1', 'TODAY()'), c('B1', 5)]) },
        {
          name: 'Result',
          rows: rows(COUNT, (i) => [f('A' + i, i > 1 ? 'Inputs!A1' : 'Inputs!B1')]),
        },
      ])
    );
    at(book, LATE);
    return book;
  };
  const ends = (book: Book) => states(book, ['A1', 'A2', 'A' + COUNT]);
  const twin = open();
  const book = open();
  try {
    const same = at(twin, LATE, cell(1)).counts;
    expect(same).toMatchObject({ current: COUNT + 1, evaluations: 1, held: 0 });
    const { counts } = at(twin, EARLY, cell(1));
    expect(counts).toMatchObject({ current: 1, evaluations: 1, held: COUNT, steps: same.steps });
    expect(ends(twin)).toEqual([5, s, s]);
    // The walk visits each reader a few times. It never scans the grid.
    expect(counts.visits - same.visits).toBeLessThan(4 * COUNT);

    // Each limit stops the request at another place. None publishes a part of the results.
    const last = book.ledger.published();
    for (const visits of [COUNT, Math.floor(counts.visits / 2), counts.visits - 1]) {
      expect(() => at(book, EARLY, cell(1), new GraphBudget({ visits }))).toThrow('work-limit');
      expect(book.ledger.published()).toBe(last);
    }
    at(book, EARLY, cell(1));
    expect(ends(book)).toEqual([5, s, s]);
    at(book, EARLY);
    expect(ends(book)).toEqual([5, D2, D2]);
  } finally {
    twin.dispose();
    book.dispose();
  }
});

// A search in a different long text on each row takes about 120 steps for each row.
const ROWS = 1000;
const note = (i: number) => `Order ${i} ${'was sent and '.repeat(3)}${i % 2 ? 'paid' : 'open'}`;
test('requests for one cell at other dates do not take the turn of a refused count', () => {
  const total = `SUMIFS(Inputs!B1:B${ROWS},Inputs!A1:A${ROWS},"*paid*",Inputs!B1:B${ROWS},"<="&TODAY())`;
  const count = `COUNTIFS(Inputs!C1:C${ROWS},"*open*",Inputs!D1:D${ROWS},">=0")`;
  const book = session(
    manual([
      {
        name: 'Inputs',
        rows: rows(ROWS, (i) => [
          ...[c('A' + i, note(i)), c('B' + i, 2), c('C' + i, 'No. ' + note(i)), c('D' + i, 1)],
        ]),
      },
      { name: 'Result', rows: rows(3, (i) => [f('A' + i, [total, count, '1+2'][i - 1]!)]) },
    ])
  );
  try {
    // The two formulas do not fit in one request (SUMIFS, 18.17.7.308 and COUNTIFS, 18.17.7.56).
    at(book, LATE);
    expect(states(book, column(3))).toEqual([ROWS, 'work-limit', 3]);
    const day = (i: number) => LATE + i * DAY;
    at(book, day(1), cell(3));
    // A refused formula claims no value, so it keeps its reason.
    expect(states(book, column(3))).toEqual([s, 'work-limit', 3]);
    for (let i = 2; i < 4; i++) {
      expect(at(book, day(i)).counts.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
      if (i < 3) at(book, day(i) + DAY / 2, cell(3));
    }
    expect(states(book, column(3))).toEqual([ROWS, ROWS / 2, 3]);
    expect(book.save().incomplete).toBe(false);
  } finally {
    book.dispose();
  }
});
