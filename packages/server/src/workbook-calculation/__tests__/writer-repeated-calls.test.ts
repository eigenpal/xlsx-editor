/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A lookup before a large total in one x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40): MATCH
// (18.17.7.204), VLOOKUP (18.17.7.343) and SUM (18.17.7.306). The formula must wait at the total.
// It must not use the steps of the lookup again when it starts again. TODAY (18.17.7.326) starts
// each formula in each request, so such steps could keep one result away in every request.
import { expect, test } from 'bun:test';
import { MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { rows } from './expensive-inputs';
import { c, expected, f, manual, row, session } from './writer-functions';

const KEYS = 4000;
const HEIGHT = 975;
const COLUMNS = 'BCDEFGHIJK';
const COUNT = 12;
// Date.UTC(2025, 0, 1) of the session, as a serial date in the 1900 date system.
const TODAY = 45_658;
const amount = (r: number, k: number) => ((r * 7 + k * 3) % 11) + 1;
const inputs = () =>
  rows(KEYS + 200, (r) => [
    c('A' + r, r),
    ...[...COLUMNS].map((name, k) => c(name + r, amount(r, k))),
    c('L' + r, r % 50),
  ]);
const list = <T>(count: number, of: (i: number) => T) =>
  Array.from({ length: count }, (_, i) => of(i));

/** The month `i`: a lookup in the keys, and the range of its total. */
const key = (i: number) => KEYS - i;
const match = (i: number) => `MATCH(${key(i)},Inputs!A1:A${KEYS},1)`;
const range = (i: number, height = HEIGHT) => `Inputs!B${1 + i * 13}:K${i * 13 + height}`;
function total(i: number, height = HEIGHT) {
  let sum = 0;
  for (let r = 1 + i * 13; r <= i * 13 + height; r++)
    for (let k = 0; k < COLUMNS.length; k++) sum += amount(r, k);
  return sum;
}
function open(formulas: readonly string[]) {
  const book = session(
    manual([
      { name: 'Inputs', rows: inputs() },
      { name: 'Result', rows: rows(formulas.length, (i) => [f('A' + i, formulas[i - 1]!)]) },
    ])
  );
  return { ...book, results: () => formulas.map((_, i) => book.read('A' + (i + 1)) as unknown) };
}

test('twelve payments up to today that fit together all have a result in each request', () => {
  const book = open(list(COUNT, (i) => `${match(i)}*SUM(${range(i)})+TODAY()`));
  const check = (first = total(0)) => {
    for (let i = 0; i < 3; i++) {
      const { steps } = book.run().counts;
      expect(book.results()).toEqual(
        list(COUNT, (j) => expected(key(j) * (j ? total(j) : first) + TODAY))
      );
      // One lookup and one total for each payment, with a few steps for each formula.
      expect(steps).toBeLessThan(COUNT * (KEYS + 10 * HEIGHT + 60));
    }
    expect(book.save().incomplete).toBe(false);
  };
  try {
    check();
    // Only the first total reads this row. No old payment stays current.
    book.edit('B2', { type: 'number', value: amount(2, 0) + 100 });
    expect(() => book.read('A1')).toThrow('is stale');
    expect(() => book.save()).toThrow('calculation-required');
    check(total(0) + 100);
    book.undo();
    check();
    book.redo();
    check(total(0) + 100);
  } finally {
    book.dispose();
  }
}, 60_000);

// The total can be in a branch (IF, 18.17.7.147), have a dynamic range (OFFSET, 18.17.7.245) or
// wait for its conditions (SUMIF, 18.17.7.307). A total of two ranges is also a finished call.
const shapes: Record<string, [text: (i: number) => string, value: (i: number) => number]> = {
  'a selected total': [
    (i) => `IF(Inputs!B1>0,${match(i)}*SUM(${range(i)}),0)`,
    (i) => key(i) * total(i),
  ],
  'a lookup in the test': [
    (i) => `IF(${match(i)}>0,SUM(${range(i)}),0)`, //
    (i) => total(i),
  ],
  'a moved range': [(i) => `${match(i)}*SUM(OFFSET(${range(i)},0,0))`, (i) => key(i) * total(i)],
  'a conditional total': [
    (i) => `${match(i)}*SUMIF(${range(i, 900)},">0")`,
    (i) => key(i) * total(i, 900),
  ],
  'a total of two ranges': [
    (i) => `SUM(Inputs!A1:A2000,Inputs!A2001:A${KEYS})*0+SUM(${range(i)})`,
    (i) => total(i),
  ],
};
for (const [name, [text, value]] of Object.entries(shapes))
  test(`a finished call before ${name} does not run again`, () => {
    const book = open(list(COUNT, (i) => `${text(i)}+TODAY()`));
    try {
      for (let i = 0; i < 2; i++) {
        expect(book.run().counts.steps).toBeLessThan(175_000);
        expect(book.results()).toEqual(list(COUNT, (j) => expected(value(j) + TODAY)));
      }
    } finally {
      book.dispose();
    }
  });

test('a reused call skips its nested lookup before the next lookup', () => {
  // MAX (ECMA-376 Part 1, 18.17.7.205) contains the first MATCH. The large SUM makes the
  // formula wait. On the next turn the second MATCH must still use the key 3500.
  const lookup = (n: number) => `MATCH(${n},Inputs!A1:A${KEYS},1)`;
  const book = open([
    `MAX(0,${lookup(1500)})-${lookup(3500)}+SUM(${range(0, 1300)})`,
    'SUM(Inputs!B2:C40)',
  ]);
  try {
    expect(book.run().counts.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
    expect(book.results()[0]).toEqual(expected(1500 - 3500 + total(0, 1300)));
  } finally {
    book.dispose();
  }
}, 30_000);

test('small formulas that name a large range come before the large totals', () => {
  // The totals need more than one request. The others read a few cells of their large ranges.
  const large = list(9, (i) => `SUM(Inputs!B${1 + i}:H${4100 + i})`);
  const small = list(200, (i) =>
    i % 2
      ? `VLOOKUP(${1 + (i % 20)},Inputs!A:B,1,FALSE)`
      : `IF(Inputs!A1>0,${i},${match(0)}*SUM(Inputs!A1:K${KEYS}))`
  );
  const book = open([...large, ...small]);
  try {
    expect(book.run().counts.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
    const results = book.results();
    expect(results.slice(0, 9)).toContainEqual(expect.objectContaining({ reason: 'work-limit' }));
    expect(results.slice(9)).toEqual(list(200, (i) => expected(i % 2 ? 1 + (i % 20) : i)));
  } finally {
    book.dispose();
  }
});

test('a finished lookup still depends on each key that it read', () => {
  // The total reads no key, so only the kept reads of the lookup connect the edit.
  const book = open([`MATCH(2000,Inputs!A1:A${KEYS},0)*SUM(${range(0)})`]);
  try {
    book.run();
    expect(book.read()).toEqual(expected(2000 * total(0)));
    book.edit('A5', { type: 'number', value: 2000 });
    expect(() => book.read()).toThrow('is stale');
    book.run();
    expect(book.read()).toEqual(expected(5 * total(0)));
  } finally {
    book.dispose();
  }
});

test('a finished lookup is not used for another one when an input gets its value', () => {
  // INDIRECT (18.17.7.167) reads B1 before its value is known. The first start skips the lookup
  // of the branch, so the second start has one more lookup in front of the other one.
  const text = `IF(INDIRECT("B1")>0,MATCH(1500,Inputs!A1:A${KEYS},1),5)-MATCH(3500,Inputs!A1:A${KEYS},1)`;
  const book = session(
    manual([
      { name: 'Inputs', rows: inputs() },
      { name: 'Result', rows: row(1, [f('A1', `${text}+SUM(${range(0)})`), f('B1', '1+1')]) },
    ])
  );
  try {
    book.run();
    expect(book.read()).toEqual(expected(1500 - 3500 + total(0)));
    expect(book.read('B1')).toEqual(expected(2));
  } finally {
    book.dispose();
  }
});
