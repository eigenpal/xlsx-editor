/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Formulas that read an expensive result, and ordinary calls over large ranges: ECMA-376
// Part 1, 18.17.7.134 (GCD), 18.17.7.143 (HLOOKUP), 18.17.7.190 (LCM), 18.17.7.202 (LOOKUP),
// 18.17.7.204 (MATCH), 18.17.7.306 (SUM) and 18.17.7.343 (VLOOKUP). A formula that needs more
// than the rest of a pass is refused alone. Each number that remains must be exact.
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { expect, test } from 'bun:test';
import { MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { inputs } from './expensive-inputs';
import { c, expected, f, manual, row, session } from './writer-functions';

const REGIONS = ['North', 'South', 'East', 'West', 'Centre'];
const region = (i: number) => REGIONS[i % REGIONS.length]!;
const amount = (i: number) => (i * 37) % 1000;
const sales = (count: number) =>
  inputs(count, (i) => [c('A' + i, region(i)), c('B' + i, amount(i)), c('C' + i, i)]);
function total(count: number, test: (i: number) => boolean = () => true) {
  let sum = 0;
  for (let i = 1; i <= count; i++) if (test(i)) sum += amount(i);
  return sum;
}
const list = <T>(count: number, of: (i: number) => T) =>
  Array.from({ length: count }, (_, i) => of(i));

function open(data: string, formulas: readonly string[]) {
  return session(
    manual([
      {
        name: 'Result',
        rows: formulas.map((text, i) => row(i + 1, [f('A' + (i + 1), text)])).join(''),
      },
      { name: 'Inputs', rows: data },
      { name: 'Totals', rows: row(1, [f('A1', '1+1'), f('B1', 'SUM(Inputs!D1:D3)')]) },
    ])
  );
}
type Book = ReturnType<typeof open>;

/** Check the unrelated totals and each number. Return the indexes of the refused formulas. */
function check(book: Book, count: number, value: (i: number) => number, unrelated = 15): number[] {
  expect(book.read('A1', 'Totals')).toEqual(expected(2));
  expect(book.read('B1', 'Totals')).toEqual(expected(unrelated));
  const refused: number[] = [];
  for (let i = 0; i < count; i++) {
    const result = book.read('A' + (i + 1));
    if (result.kind === 'number') expect(result.value).toBe(value(i));
    else {
      expect(result.kind).toBe('unsupported');
      refused.push(i);
    }
  }
  return refused;
}

test('a share of a conditional total over 48,000 rows keeps the unrelated totals', () => {
  const count = 48_000;
  const north = total(count, (i) => region(i) === 'North');
  const value = (i: number) => (i ? north / total(count) : north);
  const book = open(sales(count), [
    `SUMIF(Inputs!A1:A${count},"North",Inputs!B1:B${count})`,
    `A1/SUM(Inputs!B1:B${count})`,
  ]);
  try {
    const run = book.run();
    expect(run.counts.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
    const refused = check(book, 2, value);
    expect(run.result.complete).toBe(refused.length === 0);
    // A save keeps the stored value of a refused formula, and a new session finds the same one.
    const saved = book.save();
    expect(saved.incomplete).toBe(refused.length > 0);
    const copy = session(saved.bytes);
    try {
      for (const i of refused)
        expect(copy.stored('A' + (i + 1))).toMatchObject({ stored: expected(987654) });
      copy.run({ kind: 'rebuild' });
      expect(check(copy, 2, value)).toEqual(refused);
    } finally {
      copy.dispose();
    }
    // A smaller reader fits. Neither the earlier refusal nor its steps stay with the formula.
    book.edit('A2', { type: 'formula', text: 'SUM(Inputs!B1:B100)' }, 'Result');
    book.run();
    expect(book.read('A2')).toEqual(expected(total(100)));
  } finally {
    book.dispose();
  }
}, 60_000);

test('a kept total never replaces an error or an input with no result', () => {
  const book = open(
    inputs(100, (i) => [i === 50 ? f('B50', 'CALL("a","b")') : c('B' + i, i), c('C' + i, i)]),
    [
      'SUM(Inputs!B1:B100)+1',
      'SUM(Inputs!B1:B100)+2',
      'SUM(Inputs!B1:B49)+0',
      'SUM(Inputs!C1:C100)*SUM(Inputs!C1:C100)',
      '1/SUM(Inputs!E1:E100)',
    ]
  );
  try {
    book.run();
    const input = { kind: 'unsupported', reason: 'input-not-calculated', subject: 'Inputs!B50' };
    expect(book.read('A1')).toEqual(input as never);
    expect(book.read('A2')).toEqual(input as never);
    expect(book.read('A3')).toEqual(expected(1225));
    expect(book.read('A4')).toEqual(expected(5050 * 5050));
    expect(book.read('A5')).toMatchObject({ kind: 'error', code: '#DIV/0!' });
    book.edit('B50', { type: 'number', value: 50 });
    book.run();
    expect(book.read('A1')).toEqual(expected(5051));
    expect(book.read('A2')).toEqual(expected(5052));
  } finally {
    book.dispose();
  }
}, 60_000);

const gcd = (a: number, b: number): number => (b ? gcd(b, a % b) : a);
const cases: readonly {
  name: string;
  count: number;
  data?: () => string;
  rows: number;
  text: (i: number) => string;
  value: (i: number) => number;
}[] = [
  {
    name: 'LOOKUP',
    count: 400,
    rows: 500,
    text: (i) => `LOOKUP(${i + 1},Inputs!C1:C500,Inputs!B1:B500)`,
    value: (i) => amount(i + 1),
  },
  {
    name: 'HLOOKUP',
    count: 400,
    rows: 500,
    data: () => {
      const cells = (at: number, of: (key: number) => number) =>
        list(500, (i) => c(formatCellRef({ row: at, col: i + 4 }), of(i + 1)));
      return (
        row(1, [c('D1', 4), ...cells(0, (key) => key)]) +
        row(2, [c('D2', 5), ...cells(1, amount)]) +
        row(3, [c('D3', 6)])
      );
    },
    text: (i) => `HLOOKUP(${500 - (i % 100)},Inputs!E1:SJ2,2,FALSE)`,
    value: (i) => amount(500 - (i % 100)),
  },
  {
    name: 'VLOOKUP',
    count: 200,
    rows: 2000,
    text: (i) => `VLOOKUP(${1800 + i},Inputs!C1:C2000,1,FALSE)`,
    value: (i) => 1800 + i,
  },
  {
    name: 'MATCH',
    count: 200,
    rows: 2000,
    text: (i) => `MATCH(${1800 + i},Inputs!C1:C2000,0)`,
    value: (i) => 1800 + i,
  },
  {
    name: 'GCD',
    count: 50,
    rows: 5000,
    text: (i) => `GCD(Inputs!C1:C${4951 + i})`,
    value: () => 1,
  },
  {
    name: 'LCM',
    count: 60,
    rows: 5000,
    data: () => inputs(5000, (i) => [c('B' + i, 1 + (i % 4))]),
    text: (i) => `LCM(Inputs!B1:B${4941 + i})`,
    value: () => [1, 2, 3, 4].reduce((a, b) => (a * b) / gcd(a, b)),
  },
  {
    name: 'SUM',
    count: 50,
    rows: 5000,
    text: (i) => `SUM(Inputs!B1:B${4951 + i})`,
    value: (i) => total(4951 + i),
  },
];
for (const { name, count, rows, data, text, value } of cases)
  test(`${count} ${name} calls over ${rows.toLocaleString('en-US')} cells keep the unrelated totals`, () => {
    const book = open(data ? data() : sales(rows), list(count, text));
    try {
      const run = book.run();
      expect(run.counts.steps).toBeLessThanOrEqual(run.counts.passes * MAX_RUN_STEPS);
      const refused = check(book, count, value);
      expect(run.result.complete).toBe(refused.length === 0);
      expect(count - refused.length).toBeGreaterThan(5);
      for (const i of refused)
        expect(book.read('A' + (i + 1))).toMatchObject({ kind: 'unsupported', subject: name });
      // An unrelated edit keeps each result, and each request gives more of the others.
      book.edit('D2', { type: 'number', value: 50 });
      let left = refused;
      for (let i = 0; i < 10 && left.length; i++) {
        const next = book.run();
        expect(next.counts.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
        const now = check(book, count, value, 60);
        expect(now.length).toBeLessThan(left.length);
        expect(now.every((at) => left.includes(at))).toBe(true);
        left = now;
      }
      expect(left).toEqual([]);
      book.run();
      expect(check(book, count, value, 60)).toEqual([]);
      expect(book.save().incomplete).toBe(false);
      expect(book.run().counts.evaluations).toBe(0);
    } finally {
      book.dispose();
    }
  }, 60_000);

test('small searches in a large column run in place and use almost the whole pass', () => {
  // Each search ends at one of the first 20 rows. The sheet has 4,000 rows.
  const count = 6000;
  const book = open(
    sales(4000),
    list(count, (i) => `VLOOKUP(${1 + (i % 20)},Inputs!C1:C4000,1,FALSE)`)
  );
  try {
    const run = book.run();
    expect(run.counts.steps).toBeGreaterThan(80_000);
    expect(check(book, count, (i) => 1 + (i % 20))).toEqual([]);
    expect(run.result.complete).toBe(true);
  } finally {
    book.dispose();
  }
}, 60_000);
