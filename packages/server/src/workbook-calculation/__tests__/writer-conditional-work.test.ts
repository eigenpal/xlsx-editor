/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Conditional totals at normal sizes: ECMA-376 Part 1, 18.17.7.20 (AVERAGEIF), 18.17.7.55
// (COUNTIF), 18.17.7.56 (COUNTIFS), 18.17.7.307 (SUMIF) and 18.17.7.308 (SUMIFS).
import { expect, test } from 'bun:test';
import { inputs, isolate, open, verify } from './expensive-inputs';
import { c } from './writer-functions';

const REGIONS = ['North', 'South', 'East', 'West', 'Centre'];
const region = (i: number) => REGIONS[i % REGIONS.length]!;
const amount = (i: number) => i % 13;
const sales = (count: number) =>
  inputs(count, (i) => [c('A' + i, region(i)), c('B' + i, amount(i))]);
function total(count: number, test: (i: number) => boolean, of = amount) {
  let sum = 0;
  for (let i = 1; i <= count; i++) if (test(i)) sum += of(i);
  return sum;
}
const list = <T>(count: number, of: (i: number) => T) =>
  Array.from({ length: count }, (_, i) => of(i));

test('one SUMIF over 20,000 rows keeps the unrelated totals', () => {
  isolate({
    data: sales(20_000),
    formulas: ['SUMIF(Inputs!A1:A20000,"East",Inputs!B1:B20000)'],
    value: () => total(20_000, (i) => region(i) === 'East'),
  });
}, 60_000);

test('six SUMIF calls over 5,000 rows keep the unrelated totals', () => {
  isolate(
    {
      data: sales(5000),
      formulas: list(6, (i) => `SUMIF(Inputs!A1:A5000,"${region(i)}",Inputs!B1:B5000)`),
      value: (at) => total(5000, (i) => region(i) === region(at)),
    },
    2
  );
}, 60_000);

test('twelve SUMIFS calls with two conditions over 5,000 rows keep the unrelated totals', () => {
  isolate(
    {
      data: sales(5000),
      formulas: list(
        12,
        (i) => `SUMIFS(Inputs!B1:B5000,Inputs!A1:A5000,"${region(i)}",Inputs!B1:B5000,">${i % 6}")`
      ),
      value: (at) => total(5000, (i) => region(i) === region(at) && amount(i) > at % 6),
    },
    1
  );
}, 60_000);

test('twelve COUNTIFS calls with two conditions over 2,000 rows keep the unrelated totals', () => {
  isolate(
    {
      data: sales(2000),
      formulas: list(12, (i) => `COUNTIFS(Inputs!A1:A2000,"${region(i)}",Inputs!B1:B2000,">${i}")`),
      value: (at) =>
        total(
          2000,
          (i) => region(i) === region(at) && amount(i) > at,
          () => 1
        ),
    },
    4
  );
}, 60_000);

test('a COUNTIF on each of 400 rows keeps the unrelated totals', () => {
  isolate(
    {
      data: sales(400),
      formulas: list(400, (i) => `COUNTIF(Inputs!$A$1:$A$400,Inputs!A${i + 1})`),
      value: () => 80,
    },
    20
  );
}, 60_000);

test('averages and counts by one condition keep the unrelated totals', () => {
  isolate({
    data: sales(20_000),
    formulas: list(8, (i) =>
      i % 2
        ? 'COUNTIF(Inputs!B1:B20000,">6")'
        : 'AVERAGEIF(Inputs!B1:B20000,">=0",Inputs!B1:B20000)'
    ),
    value: (at) =>
      at % 2
        ? total(
            20_000,
            (i) => amount(i) > 6,
            () => 1
          )
        : total(20_000, () => true) / 20_000,
  });
}, 60_000);

test('adding conditional totals and then editing their data keeps a usable workbook', () => {
  const formula = (i: number) => `SUMIF(Inputs!A1:A5000,"${region(i)}",Inputs!B1:B5000)`;
  const formulas = list(3, formula);
  let change = 0;
  const input = {
    data: sales(5000),
    formulas,
    // B2 is the amount of one East row.
    value: (at: number) =>
      total(5000, (i) => region(i) === region(at)) + (region(at) === region(2) ? change : 0),
  };
  const book = open(input);
  try {
    book.run();
    verify(book, input);
    for (let i = 3; i < 6; i++) {
      formulas.push(formula(i));
      book.edit('A' + (i + 1), { type: 'formula', text: formula(i) }, 'Result');
      book.run();
      verify(book, input);
    }
    const before = formulas.map((_, i) => book.read('A' + (i + 1)));
    // Every conditional total reads B2. The unrelated SUM reads D2 only.
    book.edit('B2', { type: 'number', value: amount(2) + 100 });
    change = 100;
    book.run();
    verify(book, input);
    book.undo();
    change = 0;
    book.run();
    verify(book, input);
    book.redo();
    change = 100;
    book.run();
    verify(book, input);
    // An unrelated edit updates its own readers and keeps every other result.
    const held = formulas.map((_, i) => book.read('A' + (i + 1)));
    book.edit('D2', { type: 'number', value: 50 });
    const run = book.run();
    expect(run.counts.evaluations).toBe(2);
    verify(book, input, 60);
    expect(formulas.map((_, i) => book.read('A' + (i + 1)))).toEqual(held);
    expect(before).toHaveLength(6);
    // Less data gives every formula a result again.
    const rest = { ...input, formulas: formulas.slice(0, 1) };
    for (let i = 1; i < 6; i++) book.edit('A' + (i + 1), { type: 'number', value: 0 }, 'Result');
    book.run({ kind: 'full' });
    expect(verify(book, rest, 60)).toBe(1);
    expect(book.save().incomplete).toBe(false);
  } finally {
    book.dispose();
  }
}, 60_000);
