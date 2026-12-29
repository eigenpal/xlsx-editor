/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Conditional formulas at ordinary report sizes: ECMA-376 Part 1, 18.17.7.20, 18.17.7.21,
// 18.17.7.55, 18.17.7.56, 18.17.7.307 and 18.17.7.308. Every formula has a result here, inside the
// step limit of one pass. A run after an edit gives the results of a full run and of a rebuild.
import { expect, test } from 'bun:test';
import { MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { c, expected, f, manual, row, session } from './writer-functions';

const REGIONS = ['North', 'South', 'East', 'West', 'Centre'];
const region = (r: number) => REGIONS[r % 5]!;
const amount = (r: number) => (r * 37) % 1000;
const day = (r: number) => 40_000 + ((r * 7) % 360);

type Extra = (r: number) => string[];
/** A region in A, an amount in B, and a day in C, with more cells for each row. */
function book(count: number, formulas: readonly string[], extra: Extra = () => []) {
  const rows = Array.from({ length: count }, (_, i) => {
    const r = i + 1;
    return row(r, [c('A' + r, region(r)), c('B' + r, amount(r)), c('C' + r, day(r)), ...extra(r)]);
  });
  return session(
    manual([
      { name: 'Inputs', rows: rows.join('') },
      {
        name: 'Result',
        rows: formulas.map((text, i) => row(i + 1, [f('A' + (i + 1), text)])).join(''),
      },
      { name: 'Other', rows: row(1, [f('A1', 'SUM(Inputs!B1:B9)')]) },
    ])
  );
}
type Book = ReturnType<typeof book>;

/** Every published result, by sheet and cell. */
function results(b: Book, kind: 'workbook' | 'full' | 'rebuild' = 'workbook') {
  const run = b.run({ kind });
  expect(run.counts.steps).toBeLessThan(MAX_RUN_STEPS * run.counts.passes);
  const all = new Map<string, unknown>();
  for (const { sheet, row, col, outcome } of run.result.outcomes())
    all.set(`${sheet} ${row} ${col}`, outcome);
  return { all, run };
}
function sum(count: number, take: (r: number) => boolean, of = amount) {
  let total = 0;
  for (let r = 1; r <= count; r += 1) if (take(r)) total += of(r);
  return total;
}

test('a report of regions and months over 5,000 rows is complete', () => {
  const cells = Array.from({ length: 60 }, (_, i) => ({
    region: REGIONS[i % 5]!,
    from: 40_000 + 30 * Math.floor(i / 5),
  }));
  const b = book(
    5000,
    cells.map(
      (x) =>
        `SUMIFS(Inputs!B1:B5000,Inputs!A1:A5000,"${x.region}",` +
        `Inputs!C1:C5000,">=${x.from}",Inputs!C1:C5000,"<${x.from + 30}")`
    )
  );
  try {
    const { run } = results(b);
    expect(run.result.complete).toBe(true);
    expect(b.read('A1', 'Other')).toEqual(expected(sum(9, () => true)));
    cells.forEach((x, i) => {
      const inside = (r: number) => day(r) >= x.from && day(r) < x.from + 30;
      const total = sum(5000, (r) => region(r) === x.region && inside(r));
      expect(b.read('A' + (i + 1))).toEqual(expected(total));
    });
  } finally {
    b.dispose();
  }
}, 60_000);

test('a count and a running total on each row are complete', () => {
  const count = 1500;
  const b = book(count, [], (r) => [
    f('E' + r, `COUNTIF($A$1:$A$${count},A${r})`),
    f('F' + r, `SUMIFS($B$1:B${r},$A$1:A${r},A${r})`),
  ]);
  try {
    expect(results(b).run.result.complete).toBe(true);
    const running = new Map<string, number>();
    for (let r = 1; r <= count; r += 1) {
      const total = (running.get(region(r)) ?? 0) + amount(r);
      running.set(region(r), total);
      expect(b.read('E' + r, 'Inputs')).toEqual(expected(count / 5));
      expect(b.read('F' + r, 'Inputs')).toEqual(expected(total));
    }
  } finally {
    b.dispose();
  }
}, 60_000);

test('one edit gives the results of a full run and of a rebuild', () => {
  const formulas = [
    ...REGIONS.map((r) => `SUMIF(Inputs!A:A,"${r}",Inputs!B:B)`),
    ...REGIONS.map((r) => `COUNTIFS(Inputs!A:A,"${r}",Inputs!B:B,">500")`),
    ...REGIONS.map((r) => `AVERAGEIF(Inputs!A:A,"${r}",Inputs!B:B)`),
    // The condition range holds calculated cells.
    'SUMIF(Inputs!E1:E2000,TRUE,Inputs!B1:B2000)',
    'COUNTIF(Inputs!E1:E2000,FALSE)',
  ];
  const b = book(2000, formulas, (r) => [f('E' + r, `B${r}>500`)]);
  function same(evaluations?: number) {
    const dirty = results(b);
    expect(dirty.run.result.complete).toBe(true);
    if (evaluations !== undefined) expect(dirty.run.counts.evaluations).toBe(evaluations);
    expect(results(b, 'full').all).toEqual(dirty.all);
    expect(results(b, 'rebuild').all).toEqual(dirty.all);
    return dirty.all;
  }
  const north = (add = 0) => expected(sum(2000, (r) => region(r) === 'North') + add);
  try {
    const before = same();
    expect(b.read('A1')).toEqual(north());
    // B5 is a North row. Only its readers run again: E5, the 17 totals, and SUM(B1:B9).
    b.edit('B5', { type: 'number', value: 900 });
    const after = same(19);
    expect(b.read('A1')).toEqual(north(900 - amount(5)));
    expect(after).not.toEqual(before);
    b.undo();
    expect(same(19)).toEqual(before);
    b.redo();
    expect(same(19)).toEqual(after);
    // An empty cell below the data is an input of each whole column.
    b.edit('A3000', { type: 'string', value: 'north' });
    b.edit('B3000', { type: 'number', value: 50 });
    same();
    expect(b.read('A1')).toEqual(north(900 - amount(5) + 50));
  } finally {
    b.dispose();
  }
}, 60_000);

test('a condition over results of the same run reads the new results', () => {
  // E waits for D, and the totals wait for E.
  const b = book(
    300,
    ['SUMIF(Inputs!E1:E300,">=10",Inputs!B1:B300)', 'COUNTIF(Inputs!E1:E300,">=10")'],
    (r) => [f('D' + r, `C${r}-40000`), f('E' + r, `COUNTIF($D$1:$D$300,"<"&D${r})`)]
  );
  let first = day(1);
  const check = () => {
    expect(results(b).run.result.complete).toBe(true);
    const days = Array.from({ length: 300 }, (_, i) => (i === 0 ? first : day(i + 1)));
    const lower = days.map((d) => days.filter((other) => other < d).length);
    expect(b.read('A2')).toEqual(expected(lower.filter((n) => n >= 10).length));
    expect(b.read('A1')).toEqual(expected(sum(300, (r) => lower[r - 1]! >= 10)));
  };
  try {
    check();
    first = 40_359;
    b.edit('C1', { type: 'number', value: first });
    check();
    first = day(1);
    b.undo();
    check();
  } finally {
    b.dispose();
  }
}, 60_000);
