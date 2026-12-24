/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Tables of many records. A named column must cost what the same cells cost (x:table, CT_Table,
// ECMA-376 Part 1, 18.5.1.2, and the same-row rule of CT_TableFormula, 18.5.1.1), and it must
// never stop a formula that does not read it. SUM is 18.17.7.306 and SUBTOTAL is 18.17.7.305.
import { expect, test } from 'bun:test';
import { GraphBudget } from '../budget';
import { book, COLUMNS, tableXml } from './table-inputs';
import { c, expected, f, row, session } from './writer-functions';

const LIMIT = 120_000;
const NAMED = 'Orders[[#This Row],[Qty]]*Orders[[#This Row],[Price]]';

/** Records from row 3. The quantity is the row modulo 7, and the price is 2. */
function records(
  count: number,
  formula: (r: number) => string,
  attributes?: (r: number) => string | undefined
) {
  const out = [
    row(
      2,
      COLUMNS.map((text, i) => c('ABCD'[i] + '2', text))
    ),
  ];
  for (let r = 3; r < count + 3; r++)
    out.push(
      row(
        r,
        [c('A' + r, r % 2 ? 'North' : 'South'), c('B' + r, r % 7), c('C' + r, 2)].concat(
          f('D' + r, formula(r))
        ),
        attributes?.(r)
      )
    );
  return out.join('');
}

const quantity = (count: number, keep: (r: number) => boolean = () => true) => {
  let sum = 0;
  for (let r = 3; r < count + 3; r++) if (keep(r)) sum += r % 7;
  return sum;
};

/** `A1` and `B1` read no calculated column, and `C1` reads all of it. */
const workbook = (count: number, formula: (r: number) => string) =>
  session(
    book(
      { A1: '1+1', B1: `SUM(Inputs!B3:B${count + 2})`, C1: `SUM(Inputs!D3:D${count + 2})` },
      {
        rows: records(count, formula),
        tables: [tableXml({ ref: `A2:D${count + 2}`, attributes: '' })],
      }
    )
  );

test(
  'a calculated column of 10,000 records costs what its cells cost',
  () => {
    const count = 10_000;
    const total = quantity(count);
    const runs = [() => NAMED, (r: number) => `B${r}*C${r}`].map((formula) => {
      const b = workbook(count, formula);
      const meter = new GraphBudget();
      const first = b.run(undefined, meter);
      expect(first.result.complete).toBe(true);
      expect([b.read(), b.read('B1'), b.read('C1')]).toEqual([2, total, 2 * total].map(expected));
      // One record changes: its own formula and the two sums, never the other records.
      b.edit('B9000', { type: 'number', value: 1000 });
      const next = b.run().counts;
      const delta = 1000 - (9000 % 7);
      expect(b.read('D9000', 'Inputs')).toEqual(expected(2000));
      expect([b.read('B1'), b.read('C1')]).toEqual(
        [total + delta, 2 * (total + delta)].map(expected)
      );
      b.undo();
      b.run();
      expect([b.read('B1'), b.read('C1')]).toEqual([total, 2 * total].map(expected));
      b.dispose();
      return {
        steps: first.counts.steps,
        references: meter.references,
        visits: meter.visits,
        invalidated: next.invalidated,
        evaluations: next.evaluations,
        edited: next.steps,
      };
    });
    const [named, cells] = runs;
    // The build lists the one table of the workbook, for one visit.
    expect(named).toEqual({ ...cells!, visits: cells!.visits + 1 });
    expect(named!.invalidated).toBe(3);
  },
  LIMIT
);

test(
  'a calculated column of 32,000 records leaves the other formulas of the workbook current',
  () => {
    const count = 32_000;
    const b = workbook(count, () => NAMED);
    const meter = new GraphBudget();
    expect(b.run(undefined, meter).result.complete).toBe(true);
    const total = quantity(count);
    expect([b.read(), b.read('B1'), b.read('C1')]).toEqual([2, total, 2 * total].map(expected));
    // Each formula pays for its text one time, and the two distinct names pay one time more.
    expect(meter.codeUnits).toBeLessThan(count * NAMED.length + 1000);
    b.dispose();
  },
  LIMIT
);

test(
  'one total of a column in each of 5,000 records reads the column once for each run',
  () => {
    const count = 5000;
    const total = quantity(count);
    const steps = ['SUM(Orders[Qty])', `SUM($B$3:$B$${count + 2})`].map((formula) => {
      const b = workbook(count, () => formula);
      const first = b.run();
      expect(first.result.complete).toBe(true);
      const both = () => [b.read('D3', 'Inputs'), b.read('D' + (count + 2), 'Inputs')];
      expect(both()).toEqual([total, total].map(expected));
      // A later run must not take a total of an earlier one.
      b.edit('B4', { type: 'number', value: 104 });
      expect(b.run().result.complete).toBe(true);
      expect(both()).toEqual([total + 100, total + 100].map(expected));
      b.undo();
      b.run();
      expect(both()).toEqual([total, total].map(expected));
      b.dispose();
      return first.counts.steps;
    });
    expect(steps[0]).toBe(steps[1]!);
    expect(steps[0]).toBeLessThan(5 * count);
  },
  LIMIT
);

test(
  'a shared total and a subtotal of one filtered column stay apart',
  () => {
    const count = 2000;
    const south = (r: number) => r % 2 === 0;
    const filter =
      `<autoFilter ref="A2:D${count + 2}"><filterColumn colId="0"><filters>` +
      '<filter val="North"/></filters></filterColumn></autoFilter>';
    const formulas = {
      A1: 'SUM(Orders[Qty])',
      B1: 'SUBTOTAL(109,Orders[Qty])',
      C1: 'SUM(Orders[Qty])',
      D1: 'SUBTOTAL(9,Orders[Qty])',
      E1: 'SUM(Orders[Amount])',
    };
    const b = session(
      book(formulas, {
        rows: records(
          count,
          () => NAMED,
          (r) => (south(r) ? 'hidden="1"' : undefined)
        ),
        tables: [tableXml({ ref: `A2:D${count + 2}`, attributes: '', filter })],
      })
    );
    const read = () => ['A1', 'B1', 'C1', 'D1', 'E1'].map((ref) => b.read(ref));
    const all = quantity(count);
    const shown = quantity(count, (r) => !south(r));
    expect(b.run().result.complete).toBe(true);
    expect(read()).toEqual([all, shown, all, shown, 2 * all].map(expected));
    // A hidden record changes each sum only. A visible one changes each result.
    b.edit('B4', { type: 'number', value: 104 });
    b.run();
    expect(read()).toEqual([all + 100, shown, all + 100, shown, 2 * all + 200].map(expected));
    b.edit('B5', { type: 'number', value: 1005 });
    b.run();
    const after = [all + 1100, shown + 1000, all + 1100, shown + 1000, 2 * all + 2200];
    expect(read()).toEqual(after.map(expected));
    const saved = b.save();
    expect(saved.incomplete).toBe(false);
    b.dispose();
    const copy = session(saved.bytes);
    expect(copy.stored('D3', 'Inputs')).toMatchObject({ text: NAMED, stored: expected(6) });
    expect(copy.run({ kind: 'rebuild' }).result.complete).toBe(true);
    expect(['A1', 'B1', 'C1', 'D1', 'E1'].map((ref) => copy.read(ref))).toEqual(
      after.map(expected)
    );
    copy.dispose();
  },
  LIMIT
);
