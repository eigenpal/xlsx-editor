/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Two large totals that fit one at a time. TODAY and INDIRECT (ECMA-376 Part 1, 18.17.7.326 and
// 18.17.7.167) start their x:f elements (CT_CellFormula, 18.3.1.40) again in each request. The
// SUMIFS or SUMIF (18.17.7.308 and 18.17.7.307) must leave a turn for an unrelated COUNTIFS
// (18.17.7.56), also when it is part of a cycle. Formulas that never fit must in turn leave the
// SUMIFS its result in every second request, and must not make another formula repeat its work.
import { expect, test } from 'bun:test';
import { MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { GraphBudget } from '../budget';
import { rows } from './expensive-inputs';
import { c, f, manual, row, session } from './writer-functions';

// A search in a different long text on each row takes about 120 steps for each row.
const ROWS = 1000;
const HALF = ROWS / 2;
const note = (i: number) => `Order ${i} ${'was sent and '.repeat(3)}${i % 2 ? 'paid' : 'open'}`;
const SUM_IF = `SUMIF(Inputs!A1:A${ROWS},"*paid*",Inputs!B1:B${ROWS})`;
const sumToday = (text: string) =>
  `SUMIFS(Inputs!B1:B${ROWS},Inputs!A1:A${ROWS},"${text}",Inputs!B1:B${ROWS},"<="&TODAY())`;
const count = (text: string) => `COUNTIFS(Inputs!C1:C${ROWS},"${text}",Inputs!D1:D${ROWS},">=0")`;
const number = (value: number) => ({ kind: 'number' as const, value });
const refused = (subject: string) => ({ kind: 'unsupported', reason: 'work-limit', subject });
const circular = { kind: 'unsupported', reason: 'circular-reference' };

// The amounts in B are 2 and the quantities in D are 1. E holds 7 in the last row.
function report(results: readonly string[], share?: string) {
  const book = session(
    manual([
      {
        name: 'Inputs',
        rows: rows(ROWS, (i) => [
          ...[c('A' + i, note(i)), c('B' + i, 2), c('C' + i, 'No. ' + note(i)), c('D' + i, 1)],
          ...(i === ROWS ? [c('E' + i, 7)] : []),
          ...(i === 1 && share ? [f('F1', share)] : []),
        ]),
      },
      {
        name: 'Result',
        rows: results.map((text, i) => row(i + 1, [f('A' + (i + 1), text)])).join(''),
      },
    ])
  );
  return {
    ...book,
    results: () => results.map((_, i) => book.read('A' + (i + 1)) as unknown),
    calculate(times: number) {
      for (let i = 0; i < times; i++) {
        const { steps } = book.run().counts;
        // Each total takes more than half of a request, so two never fit together.
        expect(steps).toBeGreaterThan(MAX_RUN_STEPS / 2);
        expect(steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
      }
    },
  };
}

test('a total up to today does not block a count after it', () => {
  const book = report([sumToday('*paid*'), count('*open*')]);
  try {
    book.calculate(1);
    expect(book.results()).toEqual([number(ROWS), refused('COUNTIFS')]);
    book.calculate(2);
    expect(book.results()).toEqual([number(ROWS), number(HALF)]);
    expect(book.save().incomplete).toBe(false);
    // An edit starts the count again. No old value stays current.
    book.edit('D2', { type: 'number', value: -1 });
    expect(() => book.read('A2')).toThrow('is stale');
    book.calculate(3);
    expect(book.results()).toEqual([number(ROWS), number(HALF - 1)]);
    book.undo();
    book.calculate(3);
    expect(book.results()).toEqual([number(ROWS), number(HALF)]);
  } finally {
    book.dispose();
  }
});

test('two totals up to today that do not fit together leave a turn for two counts', () => {
  const book = report(['*paid*', '*open*'].flatMap((text) => [sumToday(text), count(text)]));
  try {
    book.calculate(5);
    for (let i = 0; i < 2; i++) {
      expect(book.results()).toEqual([
        ...[number(ROWS), number(HALF)],
        ...[refused('SUMIFS'), number(HALF)],
      ]);
      book.calculate(1);
    }
  } finally {
    book.dispose();
  }
});

test('a lookup does not wait for a volatile column that it does not read', () => {
  // VLOOKUP (ECMA-376 Part 1, 18.17.7.343) reads the keys in C and one cell in E, never D.
  const book = report([`VLOOKUP("*${ROWS} was*",Inputs!C1:E${ROWS},3,FALSE)`]);
  try {
    book.calculate(1);
    expect(book.results()).toEqual([number(7)]);
    const match = `MATCH("*${ROWS} was*",Inputs!A1:A${ROWS},0)*(NOW()>0)`;
    book.edit('D2', { type: 'formula', text: match });
    book.calculate(1);
    // The edited key starts the lookup again. Its first try ends before it knows its reads.
    book.edit('C2', { type: 'string', value: 'No. 2' });
    book.calculate(1);
    expect(book.results()).toEqual([refused('VLOOKUP')]);
    book.calculate(2);
    expect(book.results()).toEqual([number(7)]);
    expect(book.read('D2', 'Inputs')).toEqual(number(ROWS));
  } finally {
    book.dispose();
  }
});

test('a cycle that INDIRECT starts again does not block a count after it', () => {
  const book = report(['INDIRECT("Inputs!F"&1)*1', `${SUM_IF}+A1`, count('*open*')], '3+Result!A2');
  try {
    book.calculate(3);
    for (let i = 0; i < 2; i++) {
      expect(book.results()).toEqual([circular, circular, number(HALF)]);
      expect(book.read('F1', 'Inputs') as unknown).toEqual(circular);
      book.calculate(1);
    }
    expect(book.save().incomplete).toBe(true);
    // A value in place of one member ends the cycle.
    book.edit('F1', { type: 'number', value: 3 });
    book.calculate(1);
    expect(book.results()).toEqual([3, ROWS + 3, HALF].map(number));
    expect(book.save().incomplete).toBe(false);
  } finally {
    book.dispose();
  }
});

// About 109,000 steps for each call, so two of them never fit in one request.
const large = (text: string, keys = 'A', amounts = 'B') =>
  `SUMIF(Inputs!${keys}1:${keys}${ROWS},"*${text}*",Inputs!${amounts}1:${amounts}${ROWS})`;
const never = (text: string) => `${large(text)}+${large(text, 'C', 'D')}`;

test('a formula with an input that never fits does not block a count', () => {
  // A1 reads A2, which never fits, and then the selected total (IF, ECMA-376 Part 1, 18.17.7.147).
  const pick = `IF(Inputs!D3>0,${large('paid')},${large('open')})`;
  const book = report([`SUMIF(A2:A3,">0")+${pick}`, never('sent'), '0', count('*open*')]);
  const check = (open: number) => {
    for (let i = 0; i < 6; i++) expect(book.run().counts.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
    expect(book.results()).toEqual([
      { kind: 'unsupported', reason: 'input-not-calculated', subject: 'A2' },
      { kind: 'unsupported', reason: 'work-limit', subject: expect.any(String) },
      ...[number(0), number(open)],
    ]);
    // Nothing repeats now.
    expect(book.run().counts.steps).toBeLessThan(100);
  };
  try {
    check(HALF);
    book.edit('D2', { type: 'number', value: -1 });
    expect(() => book.read('A4')).toThrow('is stale');
    expect(() => book.save()).toThrow('calculation-required');
    check(HALF - 1);
    const saved = book.save();
    expect(saved.incomplete).toBe(true);
    const reopened = session(saved.bytes);
    expect(reopened.stored('A4')).toMatchObject({ stored: number(HALF - 1) });
    expect(reopened.stored('A2')).toMatchObject({ stored: number(987654) });
    expect(reopened.live().calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
    reopened.dispose();
    book.undo();
    check(HALF);
    book.redo();
    check(HALF - 1);
  } finally {
    book.dispose();
  }
});

test('formulas that never fit do not hold back a small total up to today', () => {
  // The total needs about 24,000 steps. It reads only the first 200 rows.
  const today = `SUMIFS(Inputs!B1:B200,Inputs!A1:A200,"*paid*",Inputs!B1:B200,"<="&TODAY())`;
  const book = report([today, 'A1+1', ...['sent', 'paid', 'open'].map(never)]);
  const known = (times: number) =>
    Array.from({ length: times }, () => {
      expect(book.run().counts.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
      const [total, reader] = book.results();
      const has = book.read('A1').kind === 'number';
      expect(total).toEqual(has ? number(200) : refused('SUMIFS'));
      expect(reader).toEqual(
        has ? number(201) : { kind: 'unsupported', reason: 'input-not-calculated', subject: 'A1' }
      );
      return has;
    });
  const check = (requests: readonly boolean[]) => {
    expect(requests.filter((has) => !has).length).toBeLessThanOrEqual(3);
    requests.forEach((has, i) => expect(has || requests[i + 1] !== false).toBe(true));
    expect(requests.slice(-3)).toEqual([true, true, true]);
  };
  try {
    check(known(9));
    // A saved copy between two requests changes no turn, and records what is missing.
    book.edit('D300', { type: 'number', value: 3 });
    const requests: boolean[] = [];
    for (let i = 0; i < 9; i++) {
      requests.push(...known(1));
      const saved = book.save();
      expect(saved.incomplete).toBe(true);
      const reopened = session(saved.bytes);
      expect(reopened.stored('A1')).toMatchObject({ stored: number(200) });
      expect(reopened.live().calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
      reopened.dispose();
      // A cancelled request publishes nothing and takes no turn.
      const cancelled = new GraphBudget({}, AbortSignal.abort());
      expect(() => book.run(undefined, cancelled)).toThrow('cancelled');
    }
    check(requests);
    book.undo();
    check(known(9));
  } finally {
    book.dispose();
  }
});
