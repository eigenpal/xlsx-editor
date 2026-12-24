/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Reports whose totals find their ranges in the first pass and add them in the second one:
// OFFSET (ECMA-376 Part 1, 18.17.7.245) in SUM (18.17.7.306). An expensive SUMIF (18.17.7.307),
// LOOKUP (18.17.7.202) or VLOOKUP (18.17.7.343) must not take the steps of these totals. An
// explicit request tries each refused formula again, with the same limit. A save keeps the
// stored x:v (ST_Xstring, 18.3.1.96) of a formula that still has no result.
import { expect, test } from 'bun:test';
import { MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { rows } from './expensive-inputs';
import { c, expected, f, manual, row, session } from './writer-functions';

const REGIONS = ['North', 'South', 'East', 'West', 'Centre'];
const region = (i: number) => REGIONS[i % REGIONS.length]!;

interface Report {
  /** Running totals over the first `orders` amounts. Their sheet comes before the amounts. */
  readonly totals: number;
  readonly orders: number;
  readonly report: readonly string[];
  readonly ledger: number;
}

/** The first row that each running total does not add. */
const size = ({ totals, orders }: Report, i: number) => orders - totals + i;
function open(book: Report) {
  const { totals, orders, report, ledger } = book;
  return session(
    manual([
      {
        name: 'Totals',
        rows: rows(totals, (i) => [
          f('A' + i, `SUM(OFFSET(Orders!C1,0,0,${size(book, i)},1))`),
          ...(i === 1 ? [f('B1', `A${totals}*2`)] : []),
        ]),
      },
      {
        name: 'Orders',
        rows: rows(orders, (i) => [
          c('A' + i, (i % 9) + 1),
          c('B' + i, (i % 7) + 1),
          f('C' + i, `A${i}*B${i}`),
        ]),
      },
      { name: 'Result', rows: rows(report.length, (i) => [f('A' + i, report[i - 1]!)]) },
      {
        name: 'Ledger',
        rows: rows(ledger, (i) => [c('A' + i, region(i)), c('B' + i, i % 100), c('C' + i, i)]),
      },
      {
        name: 'Other',
        rows: row(1, [f('A1', 'SUM(Ledger!B1:B9)'), f('B1', 'Result!A1+1')]),
      },
    ])
  );
}
type Book = ReturnType<typeof open>;

/** Check each running total, its reader and the unrelated sum. `second` is `Orders!A2`. */
function checkTotals(at: Book, book: Report, second = 3) {
  let sum = 0;
  const upTo = [0];
  for (let i = 1; i <= book.orders; i++)
    upTo.push((sum += (i === 2 ? second : (i % 9) + 1) * ((i % 7) + 1)));
  for (let i = 1; i <= book.totals; i++)
    expect(at.read('A' + i, 'Totals')).toEqual(expected(upTo[size(book, i)]!));
  expect(at.read('B1', 'Totals')).toEqual(expected(2 * upTo[size(book, book.totals)]!));
  expect(at.read('A1', 'Other')).toEqual(expected(45));
}

/** Check each number of the report and return how many there are. */
function current(at: Book, count: number, value: (i: number) => number) {
  let known = 0;
  for (let i = 1; i <= count; i++) {
    const result = at.read('A' + i);
    if (result.kind === 'number') {
      expect(result.value).toBe(value(i));
      known++;
    } else expect(result).toMatchObject({ kind: 'unsupported', reason: 'work-limit' });
  }
  return known;
}

/** One request. No request can use more steps than one run has. */
function request(at: Book) {
  const run = at.run();
  expect(run.counts.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
  return run;
}

const north = (first: number, last: number) => {
  let sum = 0;
  for (let i = first; i <= last; i++) if (region(i) === 'North') sum += i % 100;
  return sum;
};

test('a SUMIF over 65,000 rows keeps the running totals after a save, an edit and a reopen', () => {
  const large = 'SUMIF(Ledger!A1:A65000,"North",Ledger!B1:B65000)';
  const book: Report = { totals: 12, orders: 365, report: ['1+1'], ledger: 65_000 };
  const at = open(book);
  const reader = { kind: 'unsupported', reason: 'input-not-calculated', subject: 'Result!A1' };
  const check = (b: Book, second?: number) => {
    const run = request(b);
    expect([run.result.complete, run.diagnostic]).toEqual([false, 'work-limit']);
    checkTotals(b, book, second);
    expect(b.read('A1')).toEqual({ kind: 'unsupported', reason: 'work-limit', subject: 'SUMIF' });
    expect(b.read('B1', 'Other')).toEqual(reader as never);
  };
  try {
    expect(request(at).result.complete).toBe(true);
    checkTotals(at, book);
    at.edit('A1', { type: 'formula', text: large }, 'Result');
    check(at);
    at.edit('A2', { type: 'number', value: 5 }, 'Orders');
    check(at, 5);
    const saved = at.save();
    expect(saved.incomplete).toBe(true);
    const copy = session(saved.bytes);
    try {
      check(copy, 5);
      check(copy, 5);
      copy.edit('A2', { type: 'number', value: 7 }, 'Orders');
      check(copy, 7);
      copy.undo();
      check(copy, 5);
      const text = large.replaceAll('65000', '50000');
      copy.edit('A1', { type: 'formula', text }, 'Result');
      expect(request(copy).result.complete).toBe(true);
      checkTotals(copy, book, 5);
      expect(copy.read('B1', 'Other')).toEqual(expected(north(1, 50_000) + 1));
      expect(copy.save().incomplete).toBe(false);
    } finally {
      copy.dispose();
    }
  } finally {
    at.dispose();
  }
}, 120_000);

test('400 SUMIF ranges with different first rows keep 60 running totals and recover', () => {
  // A range that starts above an earlier one is read again, so few of them fit in one run.
  const first = (i: number) => 401 - i;
  const report = Array.from(
    { length: 400 },
    (_, i) => `SUMIF(Ledger!A${first(i + 1)}:A5000,"North",Ledger!B${first(i + 1)}:B5000)`
  );
  const book: Report = { totals: 60, orders: 500, report, ledger: 5000 };
  const at = open(book);
  const value = (i: number) => north(first(i), 5000);
  try {
    let known = 0;
    for (let i = 0; i < 4; i++) {
      request(at);
      checkTotals(at, book);
      const now = current(at, 400, value);
      expect(now).toBeGreaterThan(known);
      known = now;
    }
    expect(known).toBeLessThan(400);
  } finally {
    at.dispose();
  }
}, 120_000);

test('400 LOOKUP formulas read their 500 keys once and are complete with the totals', () => {
  const report = Array.from(
    { length: 400 },
    (_, i) => `LOOKUP(${i + 1},Ledger!C1:C500,Ledger!B1:B500)`
  );
  for (const [totals, orders] of [
    [12, 200],
    [60, 500],
  ] as const) {
    const book: Report = { totals, orders, report, ledger: 500 };
    const at = open(book);
    try {
      const run = request(at);
      expect(run.result.complete).toBe(true);
      checkTotals(at, book);
      expect(current(at, 400, (i) => i % 100)).toBe(400);
      // Each formula still depends on all the keys.
      at.edit('C500', { type: 'number', value: 400 }, 'Ledger');
      at.run();
      expect(at.read('A1')).toEqual({ kind: 'unsupported', reason: 'unsorted-lookup' });
      at.edit('C500', { type: 'number', value: 900 }, 'Ledger');
      expect(at.run().result.complete).toBe(true);
    } finally {
      at.dispose();
    }
  }
}, 120_000);

test('400 vertical lookups with the same 500 keys finish with the first totals', () => {
  const report = Array.from({ length: 400 }, (_, i) => `VLOOKUP(${i + 1},Ledger!C1:C500,1,TRUE)`);
  const book: Report = { totals: 60, orders: 500, report, ledger: 500 };
  const at = open(book);
  try {
    const run = request(at);
    checkTotals(at, book);
    expect(run.diagnostic).toBeNull();
    expect(run.result.complete).toBe(true);
    expect(current(at, 400, (i) => i)).toBe(400);
  } finally {
    at.dispose();
  }
}, 120_000);

test('lookups with distinct key ranges keep the totals of the first request', () => {
  // Keep the 500 keys. Vary the empty tail so each range needs its own scan.
  const report = Array.from(
    { length: 400 },
    (_, i) => `VLOOKUP(${i + 1},Ledger!C1:C${500 + i},1,TRUE)`
  );
  const book: Report = { totals: 60, orders: 500, report, ledger: 500 };
  const at = open(book);
  try {
    const run = request(at);
    checkTotals(at, book);
    expect(run.diagnostic).toBe('work-limit');
    expect(current(at, 400, (i) => i)).toBeGreaterThan(250);
    expect(request(at).result.complete).toBe(true);
    checkTotals(at, book);
    expect(current(at, 400, (i) => i)).toBe(400);
  } finally {
    at.dispose();
  }
}, 120_000);

// Each order reads 500 keys and a different empty tail. One run has steps for about 385 scans.
const COUNT = 400;
function prices() {
  const at = session(
    manual([
      {
        name: 'Orders',
        rows: rows(COUNT, (i) => [
          c('A' + i, i),
          f('B' + i, `VLOOKUP(A${i},Rates!A1:B${499 + i},2,TRUE)`),
          ...(i === 1 ? [c('D1', 12), f('E1', 'D1*7'), f('F1', `SUM(B1:B${COUNT})`)] : []),
          ...(i === 2 ? [f('F2', `B${COUNT}*D1`)] : []),
        ]),
      },
      { name: 'Rates', rows: rows(500, (i) => [c('A' + i, i), c('B' + i, i * 3)]) },
    ])
  );
  const first = at.run();
  expect([first.result.complete, first.diagnostic]).toEqual([false, 'work-limit']);
  const read = (i: number) => at.read('B' + i, 'Orders');
  const refused = () => {
    const list: number[] = [];
    for (let i = 1; i <= COUNT; i++)
      if (at.ledger.cell('Orders', i - 1, 1).state === 'unsupported') list.push(i);
    return list;
  };
  const left = refused();
  expect(left.length).toBeGreaterThan(5);
  expect(left.length).toBeLessThan(50);
  expect(read(left[0]!)).toMatchObject({ reason: 'work-limit', subject: 'VLOOKUP' });
  // Neither reader can use the stored value of a refused price.
  for (const ref of ['F1', 'F2'])
    expect(at.read(ref, 'Orders')).toMatchObject({ kind: 'unsupported' });
  expect(at.save().incomplete).toBe(true);
  return {
    at,
    left,
    /** Calculate once more. Each price and each reader must be current. */
    recover(value = (i: number) => i * 3, quantity = 12) {
      const run = at.run();
      expect([run.result.complete, run.diagnostic]).toEqual([true, null]);
      expect(run.counts.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
      let sum = 0;
      for (let i = 1; i <= COUNT; i++) {
        expect(read(i)).toEqual(expected(value(i)));
        sum += value(i);
      }
      expect(at.read('F1', 'Orders')).toEqual(expected(sum));
      expect(at.read('F2', 'Orders')).toEqual(expected(value(COUNT) * quantity));
      expect(at.save().incomplete).toBe(false);
      // A complete workbook has nothing to try again.
      expect(at.run().counts.steps).toBe(0);
      return run;
    },
  };
}

test('the next request gives the refused prices and their total, and repeats no other one', () => {
  const { at, left, recover } = prices();
  try {
    // The refused prices, their sum and the reader of the last one.
    expect(recover().counts.evaluations).toBe(left.length + 2);
  } finally {
    at.dispose();
  }
}, 120_000);

test('an edit of an unrelated quantity or of a rate also recovers the refused prices', () => {
  const { at, recover } = prices();
  try {
    at.edit('D1', { type: 'number', value: 13 }, 'Orders');
    recover(undefined, 13);
    expect(at.read('E1', 'Orders')).toEqual(expected(91));
    at.edit('B400', { type: 'number', value: 5 }, 'Rates');
    recover((i) => (i === 400 ? 5 : i * 3), 13);
    at.undo();
    recover(undefined, 13);
  } finally {
    at.dispose();
  }
}, 120_000);

test('formulas that are emptied or use a smaller range leave steps for the refused prices', () => {
  for (const smaller of [false, true]) {
    const { at, recover } = prices();
    try {
      for (let i = 1; i <= 100; i++)
        at.edit(
          'B' + i,
          smaller
            ? { type: 'formula', text: `VLOOKUP(A${i},Rates!A1:B100,2,TRUE)` }
            : { type: 'empty' },
          'Orders'
        );
      if (smaller) recover();
      else {
        const run = at.run();
        expect(run.result.complete).toBe(true);
        for (let i = 101; i <= COUNT; i++)
          expect(at.read('B' + i, 'Orders')).toEqual(expected(i * 3));
      }
    } finally {
      at.dispose();
    }
  }
}, 120_000);

test('a saved copy with refused prices recovers in its second request', () => {
  const { at, left } = prices();
  const copy = session(at.save().bytes);
  at.dispose();
  try {
    expect(copy.stored('B' + left[0], 'Orders')).toMatchObject({ stored: expected(987654) });
    expect(copy.run().result.complete).toBe(false);
    expect(copy.run().result.complete).toBe(true);
    for (const i of left) expect(copy.read('B' + i, 'Orders')).toEqual(expected(i * 3));
    expect(copy.save().incomplete).toBe(false);
  } finally {
    copy.dispose();
  }
}, 120_000);

/** A report over one ledger, with no other formula. */
const reportOf = (count: number, report: readonly string[]) =>
  session(
    manual([
      { name: 'Result', rows: rows(report.length, (i) => [f('A' + i, report[i - 1]!)]) },
      {
        name: 'Ledger',
        rows: rows(count, (i) => [c('A' + i, region(i)), c('B' + i, i % 100), c('C' + i, i)]),
      },
    ])
  );

test('a ratio of two totals that never fits does not stop a SUMIF that fits', () => {
  // The ratio needs about 240,000 steps, and the SUMIF about 144,000.
  const at = reportOf(120_000, [
    'SUM(Ledger!B1:B120000)/SUM(Ledger!C1:C120000)',
    'SUMIF(Ledger!A1:A45000,"North",Ledger!B1:B45000)',
  ]);
  const over = { kind: 'unsupported', reason: 'work-limit', subject: 'SUM' };
  try {
    request(at);
    for (let i = 0; i < 2; i++) {
      expect(request(at).diagnostic).toBe('work-limit');
      expect(at.read('A2')).toEqual(expected(north(1, 45_000)));
      expect(at.read('A1')).toEqual(over as never);
    }
    // The server knows that the ratio never fits. Another request does almost no work.
    expect(request(at).counts.steps).toBeLessThan(100);
    // An edit of both formulas keeps this order.
    at.edit('B5', { type: 'number', value: 77 }, 'Ledger');
    request(at);
    expect(at.read('A2')).toEqual(expected(north(1, 45_000) - 5 + 77));
    expect(at.read('A1')).toEqual(over as never);
  } finally {
    at.dispose();
  }
}, 120_000);

test('four SUMIF over 48,000 rows get their results one after the other', () => {
  const first = (i: number) => 5 - i;
  const at = reportOf(
    48_000,
    [1, 2, 3, 4].map((i) => `SUMIF(Ledger!A${first(i)}:A48000,"North",Ledger!B${first(i)}:B48000)`)
  );
  try {
    request(at);
    let known = current(at, 4, (i) => north(first(i), 48_000));
    for (let i = 0; known < 4; i++) {
      expect(i).toBeLessThan(4);
      request(at);
      const now = current(at, 4, (j) => north(first(j), 48_000));
      expect(now).toBeGreaterThan(known);
      known = now;
    }
    expect(at.run().counts.steps).toBe(0);
  } finally {
    at.dispose();
  }
}, 120_000);
