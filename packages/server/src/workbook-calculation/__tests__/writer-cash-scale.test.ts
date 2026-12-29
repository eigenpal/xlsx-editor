/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Rates and balances in workbooks of a usual size: loans of up to 360 payments, savings plans of up
// to 480 payments, portfolios of bonds, and long lists of dated amounts. Each run also holds
// formulas that no rate feeds. They must stay current. Manual calculation, save and reopen of
// x:c, x:f and x:v: ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and
// 18.3.1.96 (ST_Xstring).
import { describe, expect, test } from 'bun:test';
import { MAX_LIST_STEPS } from '../../formula-engine/families/cashflows/root';
import { MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { c, expected, f, manual, row, session } from './writer-functions';

type Book = ReturnType<typeof session>;

/** The formulas of column A of the sheet Result, from A1. */
const results = (formulas: readonly string[]) => ({
  name: 'Result',
  rows: formulas.map((text, i) => row(i + 1, [f(`A${i + 1}`, text)])).join(''),
});
const inputs = (rows: readonly (readonly number[])[]) => ({
  name: 'Inputs',
  rows: rows
    .map((values, i) =>
      row(
        i + 1,
        values.map((v, k) => c(String.fromCharCode(65 + k) + (i + 1), v))
      )
    )
    .join(''),
});

function numberAt(book: Book, ref: string): number {
  const value = book.read(ref);
  if (value.kind !== 'number') throw Error(`${ref} is ${JSON.stringify(value)}`);
  return value.value;
}

/** Save, reopen, and check the stored values, the flag, and a full calculation of the copy. */
function reopen(book: Book, refs: readonly string[]) {
  const saved = book.save();
  expect(saved).toMatchObject({ incomplete: false, caches: 'current' });
  const copy = session(saved.bytes);
  try {
    expect(copy.live().calc).toEqual({ fullCalcOnLoad: false, calcCompleted: true });
    const values = refs.map((ref) => copy.stored(ref));
    copy.run({ kind: 'rebuild' });
    refs.forEach((ref, i) => {
      expect(values[i]).toMatchObject({ kind: 'formula', stored: book.read(ref) });
      expect(copy.read(ref)).toEqual(book.read(ref));
    });
  } finally {
    copy.dispose();
  }
}

/** The balance after each payment at a rate, which this file counts period by period. */
function lastBalance(principal: number, paid: number, rate: number, periods: number) {
  let balance = principal;
  for (let i = 0; i < periods; i += 1) balance = balance * (1 + rate) - paid;
  return balance;
}

// ECMA-376 Part 1, 18.17.7.173.
function loan(periods: number) {
  const paid = 200000 / ((1 - 1.005 ** -periods) / 0.005);
  const end = periods + 1;
  const book = session(
    manual([
      inputs([[200000], ...Array.from({ length: periods }, () => [-paid])]),
      results([`IRR(Inputs!A1:A${end})`, 'A1*12', '1+1']),
    ])
  );
  try {
    expect(book.run().diagnostic).toBeNull();
    expect(numberAt(book, 'A1')).toBeCloseTo(0.005, 13);
    expect(numberAt(book, 'A2')).toBeCloseTo(0.06, 12);
    reopen(book, ['A1', 'A2', 'A3']);
    // A larger loan with the same payments has a lower rate.
    book.edit('A1', { type: 'number', value: 201000 });
    expect(book.run().diagnostic).toBeNull();
    const lower = numberAt(book, 'A1');
    expect(lower).toBeLessThan(0.005);
    expect(lastBalance(201000, paid, lower - 1e-9, periods)).toBeLessThan(0);
    expect(lastBalance(201000, paid, lower + 1e-9, periods)).toBeGreaterThan(0);
    reopen(book, ['A1', 'A2', 'A3']);
    book.undo();
    expect(book.run().diagnostic).toBeNull();
    expect(numberAt(book, 'A1')).toBeCloseTo(0.005, 13);
  } finally {
    book.dispose();
  }
}
test('The IRR function finds the rate of a loan of 120 payments', () => loan(120));
test('The IRR function finds the rate of a loan of 240 payments', () => loan(240));
test('The IRR function finds the rate of a loan of 360 payments', () => loan(360));

// ECMA-376 Part 1, 18.17.7.270 and 18.17.7.263.
function savings(periods: number) {
  const book = session(
    manual([
      inputs([[-200, 0, 0]]),
      results([
        // The balance of a plan at half a percent for each period.
        `FV(0.005,${periods},Inputs!A1)`,
        `RATE(${periods},Inputs!A1,Inputs!B1,A1,Inputs!C1)`,
        'A2*12',
        '1+1',
      ]),
    ])
  );
  /** The balance after the last payment, counted period by period. */
  const balance = (rate: number, first: number, early: boolean) => {
    let sum = first;
    for (let i = 0; i < periods; i += 1)
      sum = early ? (sum + 200) * (1 + rate) : sum * (1 + rate) + 200;
    return sum;
  };
  const brackets = (first: number, early: boolean) => {
    const goal = numberAt(book, 'A1');
    const found = numberAt(book, 'A2');
    expect(balance(found - 1e-9, first, early)).toBeLessThan(goal);
    expect(balance(found + 1e-9, first, early)).toBeGreaterThan(goal);
    return found;
  };
  const refs = ['A1', 'A2', 'A3', 'A4'];
  try {
    expect(book.run().diagnostic).toBeNull();
    expect(brackets(0, false)).toBeCloseTo(0.005, 13);
    expect(numberAt(book, 'A3')).toBeCloseTo(0.06, 12);
    reopen(book, refs);
    // A first deposit needs a lower rate for the same balance.
    book.edit('B1', { type: 'number', value: -1000 });
    expect(book.run().diagnostic).toBeNull();
    expect(brackets(1000, false)).toBeLessThan(0.005);
    reopen(book, refs);
    // Payments at the start of each period need a still lower one.
    book.edit('C1', { type: 'number', value: 1 });
    expect(book.run().diagnostic).toBeNull();
    brackets(1000, true);
    reopen(book, refs);
    book.undo();
    book.undo();
    expect(book.run().diagnostic).toBeNull();
    expect(numberAt(book, 'A2')).toBeCloseTo(0.005, 13);
  } finally {
    book.dispose();
  }
}
test('The RATE function finds the rate of a savings plan of 120 payments', () => savings(120));
test('The RATE function finds the rate of a savings plan of 240 payments', () => savings(240));
test('The RATE function finds the rate of a savings plan of 480 payments', () => savings(480));

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function gives a negative yield to a price above all payments', () => {
  const book = session(
    manual([inputs([[103]]), results(['YIELD(46000,46400,0.01,Inputs!A1,100,2,0)', 'A1+1', '1+1'])])
  );
  try {
    expect(book.run().diagnostic).toBeNull();
    // Three payments of 0.5, 0.5 and 100.5, due 34 / 180 of a period away and then each period.
    const price = (yld: number) =>
      [0.5, 0.5, 100.5].reduce((s, p, k) => s + p / (1 + yld / 2) ** (k + 34 / 180), 0) -
      (0.5 * 146) / 180;
    const found = numberAt(book, 'A1');
    expect(found).toBeLessThan(-0.017);
    expect(price(found - 1e-12)).toBeGreaterThan(103);
    expect(price(found + 1e-12)).toBeLessThan(103);
    expect(book.read('A2')).toEqual(expected(found + 1));
    reopen(book, ['A1', 'A2', 'A3']);
    book.edit('A1', { type: 'number', value: 99 });
    expect(book.run().diagnostic).toBeNull();
    expect(numberAt(book, 'A1')).toBeGreaterThan(0);
    expect(price(numberAt(book, 'A1'))).toBeCloseTo(99, 11);
    reopen(book, ['A1', 'A2', 'A3']);
  } finally {
    book.dispose();
  }
});

// ECMA-376 Part 1, 18.17.7.242.
test('The ODDFYIELD function gives a negative yield to a price above all payments', () => {
  const book = session(
    manual([
      inputs([[150]]),
      results(['ODDFYIELD(38749,40179,38718,38899,0.08,Inputs!A1,100,2,1)', 'A1+1', '1+1']),
    ])
  );
  try {
    expect(book.run().diagnostic).toBeNull();
    const price = (yld: number) => {
      let sum = 0;
      for (let k = 8; k >= 1; k -= 1)
        sum += (k === 8 ? 104 : 4) / (1 + yld / 2) ** (k - 1 + 150 / 181);
      return sum - (4 * 31) / 181;
    };
    const found = numberAt(book, 'A1');
    expect(found).toBeLessThan(0);
    expect(price(found - 1e-12)).toBeGreaterThan(150);
    expect(price(found + 1e-12)).toBeLessThan(150);
    expect(book.read('A2')).toEqual(expected(found + 1));
    reopen(book, ['A1', 'A2', 'A3']);
    book.edit('A1', { type: 'number', value: 97 });
    expect(book.run().diagnostic).toBeNull();
    expect(price(numberAt(book, 'A1'))).toBeCloseTo(97, 11);
    reopen(book, ['A1', 'A2', 'A3']);
  } finally {
    book.dispose();
  }
});

/** Dated amounts: one payment, then a receipt on each later day. */
const dated = (n: number) =>
  Array.from({ length: n }, (_, i) => [i === 0 ? -80 * n : 100 + (i % 7), 40000 + i]);

describe('the steps of a workbook', () => {
  // ECMA-376 Part 1, 18.17.7.353.
  test('The YIELD function fills a table of 1000 bonds of 30 years', () => {
    const book = session(
      manual([
        inputs([[0.05]]),
        results([
          'SUM(Inputs!A1:A1)+1',
          ...Array.from(
            { length: 1000 },
            (_, i) => `YIELD(46000,56957,Inputs!A1,${80 + (i % 60)},100,2,0)`
          ),
        ]),
      ])
    );
    try {
      const run = book.run();
      expect(run.diagnostic).toBeNull();
      expect(run.counts.steps).toBeLessThan(1001 * 25);
      expect(book.read('A1')).toEqual(expected(1.05));
      // Prices rise from 80 to 139 and start again.
      expect(numberAt(book, 'A2')).toBeGreaterThan(numberAt(book, 'A61'));
      expect(numberAt(book, 'A62')).toBe(numberAt(book, 'A2'));
      book.edit('A1', { type: 'number', value: 0.06 });
      expect(book.run().diagnostic).toBeNull();
      reopen(book, ['A1', 'A2', 'A61', 'A1001']);
    } finally {
      book.dispose();
    }
  });

  // ECMA-376 Part 1, 18.17.7.349.
  test('The XIRR function calculates 50 times over 200 dated amounts', () => {
    const book = session(
      manual([
        inputs(dated(200)),
        results([
          'SUM(Inputs!A2:A9)',
          ...Array.from({ length: 50 }, () => 'XIRR(Inputs!A1:A200,Inputs!B1:B200)'),
        ]),
      ])
    );
    try {
      const run = book.run();
      expect(run.diagnostic).toBeNull();
      expect(run.counts.steps).toBeLessThan(MAX_RUN_STEPS / 2);
      expect(numberAt(book, 'A51')).toBe(numberAt(book, 'A2'));
      reopen(book, ['A1', 'A2', 'A51']);
    } finally {
      book.dispose();
    }
  });

  // ECMA-376 Part 1, 18.17.7.349.
  test('The XIRR function reads 10000 dated amounts beside other formulas', () => {
    const amounts = dated(10000);
    const book = session(
      manual([
        inputs(amounts),
        results(['XIRR(Inputs!A1:A10000,Inputs!B1:B10000)', 'SUM(Inputs!A1:A10000)', '1+1']),
      ])
    );
    try {
      expect(book.run().diagnostic).toBeNull();
      const found = numberAt(book, 'A1');
      const sum = (rate: number) =>
        amounts.reduce((s, [v, day]) => s + v! / (1 + rate) ** ((day! - 40000) / 365), 0);
      expect(sum(found - 1e-10)).toBeGreaterThan(0);
      expect(sum(found + 1e-10)).toBeLessThan(0);
      expect(book.read('A3')).toEqual(expected(2));
      reopen(book, ['A1', 'A2', 'A3']);
    } finally {
      book.dispose();
    }
    // The fixture holds 20000 cells, and it is written and read twice.
  }, 30_000);

  // ECMA-376 Part 1, 18.17.7.349 and 18.17.7.173.
  test('lists past their shared steps refuse, and the other formulas stay current', () => {
    // Forty different lists, of 961 to 1000 amounts.
    const lists = Array.from(
      { length: 40 },
      (_, i) => `XIRR(Inputs!A1:A${961 + i},Inputs!B1:B${961 + i})`
    );
    const book = session(
      manual([inputs(dated(1000)), results(['SUM(Inputs!A1:A1000)', ...lists, '1+1'])])
    );
    try {
      const run = book.run();
      expect(run.result.complete).toBe(false);
      expect(run.counts.steps).toBeLessThan(MAX_RUN_STEPS);
      expect(book.read('A42')).toEqual(expected(2));
      expect(numberAt(book, 'A1')).toBe(22897);
      expect(Number.isFinite(numberAt(book, 'A2'))).toBe(true);
      expect(book.read('A41')).toMatchObject({
        kind: 'unsupported',
        reason: 'function-not-calculated',
        subject: 'XIRR',
      });
      // A refused call keeps its stored value, and the file asks for a calculation.
      const saved = book.save();
      expect(saved.incomplete).toBe(true);
      const copy = session(saved.bytes);
      try {
        expect(copy.live().calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
        expect(copy.stored('A41')).toMatchObject({ kind: 'formula', stored: expected(987654) });
        expect(copy.stored('A42')).toMatchObject({ kind: 'formula', stored: expected(2) });
      } finally {
        copy.dispose();
      }
    } finally {
      book.dispose();
    }
  });

  // ECMA-376 Part 1, 18.17.7.349. A dashboard can name one list in many cells.
  test('The XIRR function gives one rate to 40 calls over the same 1000 dated amounts', () => {
    const list = 'XIRR(Inputs!A1:A1000,Inputs!B1:B1000)';
    const book = session(
      manual([
        inputs(dated(1000)),
        results([...Array.from({ length: 40 }, () => list), `IF(${list}>0,${list},0)`]),
      ])
    );
    try {
      const run = book.run();
      expect(run.diagnostic).toBeNull();
      expect(run.counts.steps).toBeLessThan(MAX_RUN_STEPS);
      const first = numberAt(book, 'A1');
      expect(numberAt(book, 'A40')).toBe(first);
      expect(numberAt(book, 'A41')).toBe(first);
      // A changed amount in the middle of the list gives every call a new rate.
      book.edit('A500', { type: 'number', value: 5000 });
      expect(book.run().diagnostic).toBeNull();
      expect(numberAt(book, 'A1')).toBeGreaterThan(first);
      expect(numberAt(book, 'A41')).toBe(numberAt(book, 'A1'));
      reopen(book, ['A1', 'A40', 'A41']);
    } finally {
      book.dispose();
    }
  });

  // ECMA-376 Part 1, 18.17.7.129, 18.17.7.172, 18.17.7.253 and 18.17.7.256.
  test('The FV function closes each row of five loan schedules of 360 payments', () => {
    const loans = [0, 1, 2, 3, 4];
    const terms = loans.map((i) => [0.004 + i / 1000, 200000 + 10000 * i]);
    const rows = Array.from({ length: 360 }, (_, k) =>
      row(
        k + 1,
        loans.flatMap((i) => {
          const [rate, pv] = [`Inputs!A${i + 1}`, `Inputs!B${i + 1}`];
          const paid = `PMT(${rate},360,${pv})`;
          const at = (n: number) => String.fromCharCode(65 + 4 * i + n) + (k + 1);
          return [
            f(at(0), paid),
            f(at(1), `IPMT(${rate},${k + 1},360,${pv})`),
            f(at(2), `PPMT(${rate},${k + 1},360,${pv})`),
            f(at(3), `FV(${rate},${k + 1},${at(0)},${pv})`),
          ];
        })
      )
    ).join('');
    const book = session(manual([inputs(terms), { name: 'Result', rows }]));
    try {
      const run = book.run();
      expect(run.diagnostic).toBeNull();
      expect(run.counts.steps).toBeLessThan(MAX_RUN_STEPS);
      for (const [rate, column] of [
        [0.004, 'ABCD'],
        [0.008, 'QRST'],
      ] as const) {
        const [paid, interest, principal, balance] = column;
        const pv = rate === 0.004 ? 200000 : 240000;
        const p = numberAt(book, `${paid}100`);
        const left = lastBalance(pv, -p, rate, 100);
        expect(numberAt(book, `${balance}100`)).toBeCloseTo(-left, 6);
        expect(numberAt(book, `${interest}100`) + numberAt(book, `${principal}100`)).toBeCloseTo(
          p,
          9
        );
        expect(numberAt(book, `${balance}360`)).toBeCloseTo(0, 6);
      }
    } finally {
      book.dispose();
    }
    // The workbook holds 7200 formulas.
  }, 30_000);

  test('the lists cannot take the whole of a run', () => {
    expect(MAX_LIST_STEPS).toBeLessThan(MAX_RUN_STEPS / 2);
  });
});

// ECMA-376 Part 1, 18.17.7.95 and 18.17.7.96. The two readings of "the number of digits" differ.
test('DOLLARFR refuses a fraction of ten and keeps the stored value', () => {
  const book = session(manual([results(['DOLLARFR(1.5,10)', 'DOLLARDE(1.05,100)', '1+1'])]));
  try {
    expect(book.run().result.complete).toBe(false);
    expect(book.read('A1')).toMatchObject({ kind: 'unsupported', subject: 'DOLLARFR' });
    expect(book.read('A2')).toMatchObject({ kind: 'unsupported', subject: 'DOLLARDE' });
    expect(book.read('A3')).toEqual(expected(2));
    expect(book.save().incomplete).toBe(true);
  } finally {
    book.dispose();
  }
});
