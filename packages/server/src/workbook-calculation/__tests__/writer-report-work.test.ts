/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Reports near the limit of one pass, with conditional totals that share their ranges: ECMA-376
// Part 1, 18.17.7.306 (SUM), 18.17.7.307 (SUMIF) and 18.17.7.308 (SUMIFS). A formula that
// reads such a total, or a formula with no result, must not stop the other formulas.
import { expect, test } from 'bun:test';
import { MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { inputs } from './expensive-inputs';
import { c, expected, f, manual, row, session } from './writer-functions';

const REGIONS = ['North', 'South', 'East', 'West', 'Centre'];
const region = (i: number) => REGIONS[i % REGIONS.length]!;
const amount = (i: number) => (i * 37) % 1000;
const day = (i: number) => 40_000 + ((i * 7) % 360);
const ROWS = 5000;
const data = inputs(ROWS, (i) => [
  c('A' + i, region(i)),
  c('B' + i, amount(i)),
  c('C' + i, day(i)),
]);
const sales = (count: number) =>
  inputs(count, (i) => [c('A' + i, region(i)), c('B' + i, amount(i)), c('C' + i, i)]);
function total(count: number, test: (i: number) => boolean = () => true) {
  let sum = 0;
  for (let i = 1; i <= count; i++) if (test(i)) sum += amount(i);
  return sum;
}
const list = <T>(count: number, of: (i: number) => T) =>
  Array.from({ length: count }, (_, i) => of(i));

function open(formulas: readonly string[], rows = data) {
  return session(
    manual([
      {
        name: 'Result',
        rows: formulas.map((text, i) => row(i + 1, [f('A' + (i + 1), text)])).join(''),
      },
      { name: 'Inputs', rows },
      { name: 'Totals', rows: row(1, [f('A1', 'SUM(Inputs!D1:D3)')]) },
    ])
  );
}

test('twelve shares added to a report of 60 conditional totals stay complete after each step', () => {
  const of = (i: number) => ({ name: region(i), from: 40_000 + 30 * Math.floor(i / 5) });
  const formula = (i: number) => {
    const { name, from } = of(i);
    return `SUMIFS(Inputs!B1:B5000,Inputs!A1:A5000,"${name}",Inputs!C1:C5000,">=${from}",Inputs!C1:C5000,"<${from + 30}")`;
  };
  // B2 can change. Its row is an East row of day 14.
  let second = amount(2);
  const value = (i: number) => (i === 2 ? second : amount(i));
  const part = (at: number) => {
    const { name, from } = of(at);
    let sum = 0;
    for (let i = 1; i <= ROWS; i++)
      if (region(i) === name && day(i) >= from && day(i) < from + 30) sum += value(i);
    return sum;
  };
  const book = open(Array.from({ length: 60 }, (_, i) => formula(i)));
  let shares = 0;
  const verify = (b: typeof book, kind: 'workbook' | 'rebuild' = 'workbook') => {
    const run = b.run({ kind });
    expect(run.result.complete).toBe(true);
    expect(run.counts.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
    let all = 0;
    for (let i = 1; i <= ROWS; i++) all += value(i);
    for (let i = 0; i < 60; i++) expect(b.read('A' + (i + 1))).toEqual(expected(part(i)));
    for (let i = 0; i < shares; i++)
      expect(b.read('A' + (61 + i))).toEqual(expected(part(i) / all));
    expect(b.read('A1', 'Totals')).toEqual(expected(15));
    expect(b.save().incomplete).toBe(false);
  };
  try {
    verify(book);
    for (; shares < 12; shares++)
      book.edit(
        'A' + (61 + shares),
        { type: 'formula', text: `A${shares + 1}/SUM(Inputs!B1:B5000)` },
        'Result'
      );
    verify(book);
    const copy = session(book.save().bytes);
    try {
      verify(copy, 'rebuild');
    } finally {
      copy.dispose();
    }
    second = 75;
    book.edit('B2', { type: 'number', value: second });
    verify(book);
    book.undo();
    second = amount(2);
    verify(book);
  } finally {
    book.dispose();
  }
}, 60_000);

test('a condition with no meaning does not stop 400 conditional totals near the limit', () => {
  // Each range starts on another row, so the calls share few reads and some are refused.
  const first = (i: number) => 400 - i;
  const formula = (i: number) =>
    `SUMIF(Inputs!A${first(i)}:A5000,"North",Inputs!B${first(i)}:B5000)`;
  const total = (from: number) => {
    let sum = 0;
    for (let i = from; i <= ROWS; i++) if (region(i) === 'North') sum += amount(i);
    return sum;
  };
  for (const other of ['SUMIF(Inputs!A1:A9,"=",Inputs!B1:B9)', 'CALL("a","b")']) {
    const book = open([...Array.from({ length: 400 }, (_, i) => formula(i)), other]);
    try {
      const run = book.run();
      expect(run.counts.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
      let current = 0;
      for (let i = 0; i < 400; i++) {
        const result = book.read('A' + (i + 1));
        if (result.kind === 'number') {
          expect(result.value).toBe(total(first(i)));
          current++;
        } else expect(result).toMatchObject({ kind: 'unsupported', subject: 'SUMIF' });
      }
      expect(current).toBeGreaterThan(5);
      expect(current).toBeLessThan(400);
      expect(book.read('A401')).toMatchObject({
        kind: 'unsupported',
        reason: 'function-not-calculated',
      });
      expect(book.read('A1', 'Totals')).toEqual(expected(15));
      expect(book.save().incomplete).toBe(true);
    } finally {
      book.dispose();
    }
  }
}, 60_000);

/** Check the unrelated total and each result. */
function complete(book: ReturnType<typeof open>, count: number, value: (i: number) => number) {
  expect(book.read('A1', 'Totals')).toEqual(expected(15));
  for (let i = 0; i < count; i++) expect(book.read('A' + (i + 1))).toEqual(expected(value(i)));
}

test('twelve shares of one total read its range once and keep each edge', () => {
  const count = 10_000;
  const north = () => total(count, (i) => region(i) === 'North');
  const share = 'Inputs!B1:B' + count;
  const readers = [
    ...list(9, (i) => `A1/SUM(${share})+${i}`),
    `IF(Inputs!C1=1,SUM(${share}),0)`,
    `AVERAGE(${share})+MAX(${share})-MIN(${share})`,
    `COUNT(${share})+COUNTA(${share})+AVERAGE(${share})`,
  ];
  const book = open([`SUMIF(Inputs!A1:A${count},"North",${share})`, ...readers], sales(count));
  let change = 0;
  const value = (i: number) => {
    const sum = total(count) + change;
    if (!i) return north();
    if (i <= 9) return north() / sum + (i - 1);
    // This reader has no other edge to the range.
    if (i === 10) return sum;
    return i === 11 ? sum / count + 999 + change : 2 * count + sum / count;
  };
  try {
    book.run();
    complete(book, 13, value);
    // Row 9,999 is a Centre row and holds 963 at first. Each reader has an edge to it.
    expect([region(9999), amount(9999)]).toEqual(['Centre', 963]);
    change = 9037;
    book.edit('B9999', { type: 'number', value: 10_000 });
    book.run();
    const after = (i: number) => (i === 11 ? (total(count) + change) / count + 10_000 : value(i));
    complete(book, 13, after);
    book.undo();
    change = 0;
    book.run();
    complete(book, 13, value);
    expect(book.save().incomplete).toBe(false);
  } finally {
    book.dispose();
  }
}, 60_000);

test('the order of a total and a conditional total does not change the result', () => {
  const count = 30_000;
  const south = total(count, (i) => region(i) === 'South');
  const sum = `SUM(Inputs!B1:B${count})`;
  const part = `SUMIF(Inputs!A1:A${count},"South",Inputs!B1:B${count})`;
  for (const text of [`${sum}-${part}`, `0-${part}+${sum}`]) {
    const book = open([text], sales(count));
    try {
      book.run();
      complete(book, 1, () => total(count) - south);
    } finally {
      book.dispose();
    }
  }
}, 60_000);
