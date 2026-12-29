/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Conditional calls over overlapping rows in a calculated workbook: the published result, the
// saved x:v (ST_Xstring, ECMA-376 Part 1, 18.3.1.96), and each calculation after an edit. The
// functions are COUNTIFS (18.17.7.56), SUMIFS (18.17.7.308), AVERAGEIFS (18.17.7.21) and MATCH
// (18.17.7.204). `offset-model.ts` gives each expected value, with no code of the engine.
import { expect, test } from 'bun:test';
import { GraphBudget } from '../../../workbook-calculation/budget';
import {
  c,
  error,
  expected,
  f,
  manual,
  row,
  session,
} from '../../../workbook-calculation/__tests__/writer-functions';
import { OVERHANG, answer, numbers, randomCall, randomColumns, textOf } from './offset-model';
import type { Call, Columns } from './offset-model';

type Book = ReturnType<typeof session>;

const result = (value: number | undefined) =>
  value === undefined ? error('#DIV/0!') : expected(value);

const lastTop = ({ pairs }: Call) => Math.max(...pairs.map((p) => p.top));

/** A workbook with the numbers on `Inputs` and one formula in each row of `Result`. */
function workbook(columns: Partial<Columns>, formulas: readonly string[]): Book {
  const lists = Object.entries(columns);
  const rows = Array.from({ length: lists[0]![1].length }, (_, i) =>
    row(
      i + 1,
      lists.map(([col, list]) => c(col + (i + 1), list[i]!))
    )
  );
  return session(
    manual([
      { name: 'Inputs', rows: rows.join('') },
      { name: 'Result', rows: formulas.map((x, i) => row(i + 1, [f('A' + (i + 1), x)])).join('') },
    ])
  );
}

/** Check the published results, then the saved copy, then a rebuild of that copy. */
function check(book: Book, values: readonly (number | undefined)[]) {
  const results = values.map(result);
  expect(book.run().result.complete).toBe(true);
  const read = (b: Book) => values.map((_, i) => b.read('A' + (i + 1)));
  expect(read(book)).toEqual(results);
  const saved = book.save();
  expect(saved).toMatchObject({ incomplete: false, caches: 'current' });
  const copy = session(saved.bytes);
  try {
    values.forEach((_, i) =>
      expect(copy.stored('A' + (i + 1))).toMatchObject({ stored: results[i]! })
    );
    expect(copy.run({ kind: 'rebuild' }).result.complete).toBe(true);
    expect(read(copy)).toEqual(results);
  } finally {
    copy.dispose();
  }
  // A full run in the same session starts from no earlier result.
  expect(book.run({ kind: 'full' }).result.complete).toBe(true);
  expect(read(book)).toEqual(results);
}

test('weeks compared with the weeks after them keep the correct count in each saved copy', () => {
  const weeks = [
    298, 330, 690, 992, 1102, 976, 970, 242, 1332, 342, 1774, 904, 1788, 1022, 8, 432, 720, 1584,
    1226, 1006, 562, 154, 1904, 550, 446, 964,
  ];
  const bands = [100, 300, 500, 700, 900, 1100];
  const range = 'Inputs!A2:A26';
  const book = workbook({ A: weeks }, [
    ...bands.map((n) => `COUNTIF(Inputs!A1:A25,">${n}")`),
    `COUNTIFS(Inputs!A1:A25,">=815",${range},">0",${range},"<5000",${range},">=1",${range},"<=4999")`,
  ]);
  const verify = () => {
    const first = weeks.slice(0, 25);
    const all = (test: (n: number) => boolean) => first.filter(test).length;
    check(book, [...bands.map((n) => all((x) => x > n)), all((x) => x >= 815)]);
  };
  try {
    verify();
    expect(book.read('A7')).toEqual(expected(13));
    // Only the last formula reads A26. Each edit, undo and redo moves the number in the order.
    for (const value of [12, 3000, 965]) {
      weeks[25] = value;
      book.edit('A26', { type: 'number', value });
      verify();
      expect(book.read('A7')).toEqual(expected(13));
    }
    book.undo();
    weeks[25] = 3000;
    verify();
    book.redo();
    weeks[25] = 965;
    verify();
    // An edit of a shared row reaches every formula.
    weeks[3] = 5;
    book.edit('A4', { type: 'number', value: 5 });
    verify();
    expect(book.read('A7')).toEqual(expected(12));
  } finally {
    book.dispose();
  }
}, 60_000);

test('random calls keep the model results through edits, undo, redo and saved copies', () => {
  for (let seed = 1; seed <= 60; seed += 1) {
    const s = numbers(seed);
    const height = 20 + s.below(12);
    const top = 600;
    const columns = randomColumns(s, height + OVERHANG, top, seed % 3 === 0);
    const bands = [1, 2, 3, 4, 5, 6, 7, 8].map((n): Call => ({
      name: 'COUNTIFS',
      height,
      target: 1,
      // Both directions of the comparison, on the rows that the other calls overlap.
      pairs: [{ col: 'A', top: 1, op: n % 2 ? '>' : '<=', bound: Math.floor((n * top) / 9) }],
    }));
    const calls = [
      ...bands,
      // A call that reads more rows than the calls before it adds numbers to their scan.
      ...Array.from({ length: 12 }, () => randomCall(s, 5 + s.below(4), height, top)).sort(
        (a, b) => lastTop(a) - lastTop(b)
      ),
    ];
    const book = workbook(
      columns,
      calls.map((call) => textOf(call, 'Inputs!'))
    );
    const verify = () =>
      check(
        book,
        calls.map((call) => answer(call, columns))
      );
    const set = (col: 'A' | 'D', at: number, value: number) => {
      columns[col][at] = value;
    };
    try {
      verify();
      // The first workbooks also take edits. Each step has a saved copy, a rebuild and a full run.
      for (let edit = 0; seed <= 10 && edit < 3; edit += 1) {
        // A row that only the shifted ranges read, then any row.
        const at = edit === 0 ? height + s.below(OVERHANG) : s.below(height);
        const col = edit === 2 ? 'D' : 'A';
        const [before, after] = [columns[col][at]!, s.below(top)];
        set(col, at, after);
        book.edit(col + (at + 1), { type: 'number', value: after });
        verify();
        book.undo();
        set(col, at, before);
        verify();
        book.redo();
        set(col, at, after);
        verify();
      }
    } finally {
      book.dispose();
    }
  }
}, 120_000);

test('a search over the same rows, and over conditional results, reads the correct numbers', () => {
  // A rises and B falls, so MATCH can use both sorted directions of 18.17.7.204.
  const A = Array.from({ length: 30 }, (_, i) => 10 * (i + 1));
  const B = Array.from({ length: 30 }, (_, i) => 600 - 7 * i);
  const pairs =
    'Inputs!B2:B26,">0",Inputs!A3:A27,">0",Inputs!A2:A26,"<900",Inputs!B4:B28,"<900",Inputs!A5:A29,"<=900"';
  const formulas = [
    ...[40, 80, 120, 160, 200, 240].map((n) => `COUNTIF(Inputs!A1:A25,">${n}")`),
    ...[590, 570, 550, 530, 510, 490].map((n) => `COUNTIF(Inputs!B1:B25,"<${n}")`),
    // 16 rows from 100 up, and 15 rows of B from 500 up.
    `COUNTIFS(Inputs!A1:A25,">=100",${pairs})`,
    `COUNTIFS(Inputs!B1:B25,">=500",${pairs})`,
    'MATCH(155,Inputs!A1:A25,1)',
    'MATCH(155,Inputs!A2:A26,1)',
    'MATCH(555,Inputs!B1:B25,-1)',
    'MATCH(120,Inputs!A3:A27,0)',
    // The conditional counts are 21, 17, 13, 9, 5 and 1, and then 16.
    'MATCH(9,A1:A6,0)',
    'MATCH(10,A1:A6,-1)',
    'MATCH(A13,A1:A13,0)',
  ];
  const book = workbook({ A, B }, formulas);
  const count = (list: readonly number[], test: (n: number) => boolean) =>
    list.slice(0, 25).filter(test).length;
  const verify = () =>
    check(book, [
      ...[40, 80, 120, 160, 200, 240].map((n) => count(A, (x) => x > n)),
      ...[590, 570, 550, 530, 510, 490].map((n) => count(B, (x) => x < n)),
      count(A, (x) => x >= 100),
      count(B, (x) => x >= 500),
      15,
      14,
      7,
      10,
      4,
      3,
      13,
    ]);
  try {
    verify();
    expect([book.read('A13'), book.read('A14')]).toEqual([expected(16), expected(15)]);
    // A number out of order in a row that only the shifted ranges read.
    A[28] = 125;
    book.edit('A29', { type: 'number', value: 125 });
    verify();
    book.undo();
    A[28] = 290;
    verify();
  } finally {
    book.dispose();
  }
}, 60_000);

/** A signal that stops the calculation at its check number `at`. */
function stopAt(at: number) {
  let checks = 0;
  const signal = {
    get aborted() {
      checks += 1;
      return checks >= at;
    },
  } as AbortSignal;
  return new GraphBudget({}, signal);
}

test('a stopped calculation and a cycle leave the next results correct', () => {
  const s = numbers(5);
  const height = 24;
  const columns = randomColumns(s, height + OVERHANG, 600, false);
  const calls = [
    ...[1, 2, 3, 4, 5, 6, 7, 8].map((n): Call => ({
      name: 'COUNTIFS',
      height,
      target: 1,
      pairs: [{ col: 'A', top: 1, op: n % 2 ? '>=' : '<', bound: n * 60 }],
    })),
    ...Array.from({ length: 6 }, () => randomCall(s, 5 + s.below(4), height, 600)),
  ];
  const book = workbook(
    columns,
    calls.map((call) => textOf(call, 'Inputs!'))
  );
  const verify = () =>
    check(
      book,
      calls.map((call) => answer(call, columns))
    );
  try {
    let stopped = 0;
    for (let at = 1; at <= 40; at += 3)
      try {
        book.run({ kind: 'workbook' }, stopAt(at));
        break;
      } catch {
        stopped += 1;
        expect(book.ledger.published()).toBeNull();
      }
    expect(stopped).toBeGreaterThan(1);
    verify();
    // A2 becomes a cycle. A call whose ranges of column A start below it keeps its result.
    const before = columns.A[1]!;
    book.edit('A2', { type: 'formula', text: 'A2+1' });
    expect(book.run().result.complete).toBe(false);
    calls.forEach((call, i) => {
      const reads = call.pairs.some((p) => p.col === 'A' && p.top <= 2);
      const read = book.read('A' + (i + 1));
      if (reads) expect(read).toMatchObject({ kind: 'unsupported' });
      else expect(read).toEqual(result(answer(call, columns)));
    });
    book.undo();
    columns.A[1] = before;
    verify();
  } finally {
    book.dispose();
  }
}, 60_000);
