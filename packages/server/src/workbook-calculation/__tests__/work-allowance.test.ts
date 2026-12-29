/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Work allowances on x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40). These calls declare
// their own cost, so each limit is exact and does not depend on a real function.
import { describe, expect, test } from 'bun:test';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  CapReached,
  MAX_FORMULA_CELLS,
  MAX_RUN_STEPS,
  RunCounter,
  resolveEngineLimits,
} from '../../formula-engine/engine-limits';
import { GraphBudget, GraphStopped } from '../budget';
import { withAllowances, WorkMeter } from '../work-allowance';
import {
  blocked,
  book,
  calls,
  circular,
  entries,
  f,
  functions,
  HUGE,
  line,
  n,
  refused,
  value,
} from './costly-book';

describe('the allowance of an expensive call', () => {
  test('a refused call keeps the results of unrelated formulas before and after it', () => {
    for (const name of ['COSTLY', 'ATONCE']) {
      const s = book(
        line(1, [
          c('A1', HUGE),
          f('B1', '1+1'),
          f('C1', `${name}(A1)`),
          f('D1', 'PLAIN(2,40000)'),
          f('E1', 'C1+1'),
          f('F1', 'E1*2'),
          f('G1', 'IFERROR(C1,7)'),
        ])
      );
      const run = s.run();
      expect(s.read('B1')).toEqual(n(2));
      expect(s.read('D1')).toEqual(n(40002));
      expect(s.read('C1')).toEqual(refused(name));
      expect(s.read('E1')).toEqual(blocked('C1'));
      expect(s.read('F1')).toEqual(blocked('E1'));
      expect(s.read('G1')).toEqual(blocked('C1'));
      expect(run.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
      // A charge that does not fit costs nothing. Partial work before a refusal stays counted.
      if (name === 'ATONCE') expect(run.steps).toBeLessThan(40_100);
      else expect(run.steps).toBeGreaterThan(140_000);
    }
  });

  test('unrelated formulas run first and can use almost the full pass', () => {
    const s = book(
      line(1, [c('A1', HUGE), f('B1', 'COSTLY(A1)'), f('C1', 'PLAIN(199000)'), f('D1', 'B1')])
    );
    const run = s.run();
    expect(calls[0]).toBe('PLAIN');
    expect(s.read('C1')).toEqual(n(199000));
    expect(s.read('B1')).toEqual(refused());
    expect(s.read('D1')).toEqual(blocked('B1'));
    expect(run.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
  });

  test('a refused call leaves work for the readers that wait for it', () => {
    const s = book(
      line(1, [c('A1', HUGE), f('B1', 'COSTLY(A1)'), f('C1', 'B1+PLAIN(10000)'), f('D1', '1+1')])
    );
    s.run();
    expect(s.read('C1')).toEqual(blocked('B1'));
    expect(s.read('D1')).toEqual(n(2));
  });

  test('one call can use almost the full pass when nothing else waits', () => {
    const s = book(line(1, [c('A1', 196_000), f('B1', 'COSTLY(A1)'), f('C1', '1+1')]));
    s.run();
    expect(s.read('B1')).toEqual(n(196_000));
    expect(s.read('C1')).toEqual(n(2));
  });

  test('a retry can use the steps of the readers that have no result without the call', () => {
    const s = book(line(1, [c('A1', 195_000), f('B1', 'COSTLY(A1)'), f('C1', 'B1+1')]));
    for (const scope of [{}, { retry: true }]) s.run(scope);
    expect(s.read('C1')).toEqual(n(195_001));
    // A call that needs more than one run has uses all the steps once, and then almost none.
    s.set(value('A1', HUGE));
    const steps = [1, 2, 3, 4].map(() => s.run({ retry: true }).steps);
    expect(steps[3]).toBeLessThan(100);
  });

  test('a very large call leaves work for the other expensive calls', () => {
    const s = book(
      line(1, [
        c('A1', HUGE),
        c('B1', 700),
        ...Array.from({ length: 20 }, (_, i) =>
          f(formatCellRef({ row: 0, col: i + 2 }), i ? 'COSTLY(B1)' : 'COSTLY(A1)')
        ),
      ])
    );
    s.run();
    expect(s.read('C1')).toEqual(refused());
    for (let i = 1; i < 20; i++)
      expect(s.read(formatCellRef({ row: 0, col: i + 2 }))).toEqual(n(700));
  });

  test('equal calls that fit in one pass all have a value, with a total over them', () => {
    const s = book(
      line(1, [
        c('A1', 45_000),
        ...['B1', 'C1', 'D1', 'E1'].map((ref) => f(ref, 'COSTLY(A1)')),
        f('F1', 'SUM(B1:E1)'),
      ])
    );
    s.run();
    expect(s.read('F1')).toEqual(n(180_000));
  });

  test('a nested call has its own allowance and its refusal reaches the outer call', () => {
    const s = book(
      line(1, [
        c('A1', 500),
        c('E1', HUGE),
        f('B1', 'COSTLY(COSTLY(A1))'),
        f('C1', 'COSTLY(COSTLY(E1))'),
        f('D1', 'COSTLY(A1)+COSTLY(A1)'),
      ])
    );
    s.run();
    expect(s.read('B1')).toEqual(n(500));
    expect(s.read('C1')).toEqual(refused());
    expect(s.read('D1')).toEqual(n(1000));
  });

  test('large ordinary work before a call does not run twice', () => {
    const s = book(line(1, [c('A1', 9000), f('B1', 'PLAIN(150000)+COSTLY(A1)'), f('C1', '1+1')]));
    const run = s.run();
    expect(calls.filter((name) => name === 'PLAIN')).toHaveLength(1);
    expect(s.read('B1')).toEqual(n(159_000));
    expect(s.read('C1')).toEqual(n(2));
    expect(run.steps).toBeLessThan(160_000);
  });
});

describe('formulas that read an expensive result', () => {
  test('a reader past the rest of the pass is refused alone', () => {
    const s = book(
      line(1, [
        c('A1', 5),
        f('B1', 'COSTLY(A1)'),
        f('C1', `B1+PLAIN(${HUGE})`),
        f('D1', 'B1+PLAIN(10)'),
        f('E1', 'C1+1'),
        f('F1', '1+1'),
      ])
    );
    const run = s.run();
    expect(s.read('B1')).toEqual(n(5));
    expect(s.read('C1')).toEqual(refused('PLAIN'));
    expect(s.read('D1')).toEqual(n(15));
    expect(s.read('E1')).toEqual(blocked('C1'));
    expect(s.read('F1')).toEqual(n(2));
    expect(run.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
  });

  test('readers that need more than one pass together keep each result that fits', () => {
    const cells = [c('A1', 5), f('B1', 'COSTLY(A1)')];
    for (let i = 2; i < 10; i++)
      cells.push(f(formatCellRef({ row: 0, col: i }), `B1+PLAIN(${30_000 + i})`));
    cells.push(f('K1', '1+1'), f('L1', 'B1*2'));
    const s = book(line(1, cells));
    s.run();
    let current = 0;
    for (let i = 2; i < 10; i++) {
      const result = s.read(formatCellRef({ row: 0, col: i }));
      if (result?.kind === 'number') {
        expect(result).toEqual(n(30_005 + i));
        current++;
      } else expect(result).toEqual(refused('PLAIN'));
    }
    expect(current).toBe(6);
    expect(s.read('K1')).toEqual(n(2));
    // A small reader after the large ones still has its result.
    expect(s.read('L1')).toEqual(n(10));
  });

  test('an edit of any input calculates a refused reader again', () => {
    const s = book(
      line(1, [
        c('A1', 5),
        c('B1', HUGE),
        c('C1', 1),
        f('D1', 'IF(COSTLY(A1)=5,PLAIN(C1,B1),A1)'),
        f('E1', '1+1'),
      ])
    );
    s.run();
    expect(s.read('D1')).toEqual(refused('PLAIN'));
    s.set(value('B1', 30));
    s.run();
    expect(s.read('D1')).toEqual(n(31));
    s.set(value('A1', 6));
    s.run();
    expect(s.read('D1')).toEqual(n(6));
  });

  test('a new read of a reader does not lose the results of a full pass', () => {
    // The first pass finds that C1 does not read E1. The second one keeps the result of B1.
    const s = book(
      line(1, [
        c('A1', 120_000),
        f('B1', 'COSTLY(A1)'),
        f('C1', 'IF(B1>1,F1,E1)'),
        f('D1', 'C1+1'),
        f('E1', '1+1'),
        f('F1', '3+4'),
      ])
    );
    const run = s.run();
    expect(s.read('B1')).toEqual(n(120_000));
    expect(s.read('D1')).toEqual(n(8));
    expect(run.passes).toBe(2);
    expect(run.steps).toBeLessThan(121_000);
    // The new reads stay with the formula, so an edit of the selector still works.
    s.set(value('A1', 1));
    s.run();
    expect(s.read('D1')).toEqual(n(3));
  });

  test('a late target has its value although a full pass could not run twice', () => {
    // A1 reads F1 before its result. The second pass does not repeat the work of G1.
    const s = book(
      line(1, [
        f('A1', 'INDIRECT("F1")'),
        f('E1', 'A1+1'),
        f('F1', '3+4'),
        f('G1', 'PLAIN(120000)'),
        f('H1', '1+1'),
      ])
    );
    const run = s.run();
    expect(run.passes).toBe(2);
    expect(calls.filter((name) => name === 'PLAIN')).toHaveLength(1);
    expect(s.read('A1')).toEqual(n(7));
    expect(s.read('E1')).toEqual(n(8));
    expect(s.read('G1')).toEqual(n(120_000));
    expect(s.read('H1')).toEqual(n(2));
  });

  test('a later pass refuses ordinary work past the limit alone', () => {
    // A1 needs more than the rest of the run, but only the second pass can show it.
    const s = book(
      line(1, [
        f('A1', 'PLAIN(INDIRECT("F1"),150000)'),
        f('B1', 'A1+1'),
        f('F1', 'PLAIN(K1)'),
        f('G1', 'INDIRECT("H1")+1'),
        f('H1', '1+1'),
        c('K1', 100_000),
      ])
    );
    const run = s.run();
    expect(run.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
    expect(s.read('A1')).toMatchObject({ kind: 'unsupported', reason: 'work-limit' });
    expect(s.read('B1')).toEqual(blocked('A1'));
    expect(s.read('F1')).toEqual(n(100_000));
    expect(s.read('G1')).toEqual(n(3));
    // A formula that was refused never stops a later run, also after an edit or in a full one.
    for (const scope of [{ retry: true }, {}, { full: true }]) {
      s.set(value('J1', 5));
      s.run(scope);
      expect(s.read('A1')).toMatchObject({ kind: 'unsupported', reason: 'work-limit' });
      expect(s.read('F1')).toEqual(n(100_000));
      expect(s.read('G1')).toEqual(n(3));
    }
    s.set(value('H1', 8), value('K1', 20_000));
    s.run();
    expect(s.read('A1')).toEqual(n(170_000));
    expect(s.read('B1')).toEqual(n(170_001));
    expect(s.read('G1')).toEqual(n(9));
  });

  test('a later pass drops a result that used an old volatile input', () => {
    // The request names F1 only. Its first pass finds the new target B1 and takes the value
    // that B1 had in the earlier run.
    const s = book(
      line(1, [
        c('A1', 3),
        f('B1', 'NOW()'),
        c('C1', 7),
        f('D1', 'A1+0'),
        f('E1', 'INDIRECT(IF(D1=2,"B1","C1"))'),
        f('F1', 'E1+PLAIN(1)'),
      ])
    );
    s.run({ now: 10 });
    expect(s.read('F1')).toEqual(n(8));
    s.set(value('A1', 2));
    s.run({ ...s.targets('F1'), now: 20 });
    expect(s.read('E1')).toEqual(n(20));
    expect(s.read('F1')).toEqual(n(21));
  });

  test('a possible cycle has its result in the same request', () => {
    // C1 does not read D1, so the second pass finds that the two are no cycle.
    const s = book(
      line(1, [
        c('A1', 9),
        f('C1', 'IF(A1>5,1,D1)'),
        f('D1', 'C1+PLAIN(1)'),
        f('E1', 'D1+1'),
        f('F1', 'G1+1'),
        f('G1', 'F1+1'),
        f('H1', 'PLAIN(120000)'),
        f('I1', '1+1'),
      ])
    );
    const run = s.run();
    expect(run.passes).toBe(2);
    expect(s.read('C1')).toEqual(n(1));
    expect(s.read('D1')).toEqual(n(2));
    expect(s.read('E1')).toEqual(n(3));
    expect(s.read('F1')).toEqual({ kind: 'unsupported', reason: 'circular-reference' });
    expect(s.read('H1')).toEqual(n(120_000));
    expect(s.read('I1')).toEqual(n(2));
  });

  test('a formula in a cycle never keeps a result when its steps end', () => {
    const s = book(
      line(1, [
        c('A1', 5),
        f('B1', 'COSTLY(A1)'),
        f('C1', `IF(B1>9,1,D1+PLAIN(${HUGE}))`),
        f('D1', 'C1+1'),
        f('E1', '1+1'),
      ])
    );
    s.run();
    expect(s.read('C1')).toEqual(circular);
    expect(s.read('D1')).toEqual(circular);
    expect(s.read('E1')).toEqual(n(2));
  });
});

describe('ordinary calls over large ranges', () => {
  const column = (count: number, first: readonly string[]) =>
    line(1, [c('A1', 1), ...first]) +
    Array.from({ length: count - 1 }, (_, i) => row(i + 2, [c('A' + (i + 2), 1)])).join('');

  test('a large total waits, and the small ones after it still have a result', () => {
    const s = book(
      column(5000, [
        ...Array.from({ length: 45 }, (_, i) =>
          f(formatCellRef({ row: 0, col: i + 2 }), `SUM(A1:A${4900 + i})`)
        ),
        f('AZ1', 'SUM(A1:A9)'),
        f('BA1', 'AZ1*2'),
      ])
    );
    const run = s.run();
    let current = 0;
    for (let i = 0; i < 45; i++) {
      const result = s.read(formatCellRef({ row: 0, col: i + 2 }));
      if (result?.kind === 'number') {
        expect(result).toEqual(n(4900 + i));
        current++;
      } else expect(result).toEqual(refused('SUM'));
    }
    expect(current).toBeGreaterThan(35);
    expect(s.read('BA1')).toEqual(n(18));
    expect(run.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
  });

  test('large totals come before an expensive call that could use their steps', () => {
    const count = 10;
    const s = book(
      column(12_000, [
        c('B1', HUGE),
        f('C1', 'COSTLY(B1)'),
        ...Array.from({ length: count }, (_, i) =>
          f(formatCellRef({ row: 0, col: i + 3 }), `SUM(A1:A${11_900 + i})`)
        ),
      ])
    );
    s.run();
    expect(s.read('C1')).toEqual(refused());
    for (let i = 0; i < count; i++)
      expect(s.read(formatCellRef({ row: 0, col: i + 3 }))).toEqual(n(11_900 + i));
  });

  test('a formula with a large total and an expensive call waits for both', () => {
    // C1 comes first in the sheet and reads D1 through a name that has no edge at first.
    const s = book(
      column(7000, [
        c('B1', 9000),
        f('C1', 'INDIRECT("D1")+1'),
        f('D1', 'SUM(A1:A6999)+COSTLY(B1)'),
        f('E1', 'D1+1'),
        f('F1', 'SUM(A1:A6999)+E1'),
      ])
    );
    s.run();
    expect(s.read('D1')).toEqual(n(15_999));
    expect(s.read('E1')).toEqual(n(16_000));
    expect(s.read('F1')).toEqual(n(22_999));
    expect(s.read('C1')).toEqual(n(16_000));
  });

  test('totals that fit in one pass all have a value', () => {
    // 39 ranges of 5,000 cells use 195,000 steps and leave little for anything else.
    const s = book(
      column(5000, [
        ...Array.from({ length: 39 }, (_, i) =>
          f(formatCellRef({ row: 0, col: i + 2 }), `SUM(A1:A${4950 + i})+1`)
        ),
        f('AZ1', 'SUM(C1:AO1)'),
      ])
    );
    s.run();
    let sum = 0;
    for (let i = 0; i < 39; i++) sum += 4951 + i;
    expect(s.read('AZ1')).toEqual(n(sum));
  });

  test('a total over the same range costs one step for each further reader', () => {
    const count = 60;
    const s = book(
      column(5000, [
        ...Array.from({ length: count }, (_, i) =>
          f(formatCellRef({ row: 0, col: i + 2 }), `${i}+SUM(A1:A5000)`)
        ),
      ])
    );
    const run = s.run();
    for (let i = 0; i < count; i++)
      expect(s.read(formatCellRef({ row: 0, col: i + 2 }))).toEqual(n(5000 + i));
    expect(run.steps).toBeLessThan(6000);
    // An explicit limit counts each read again, as it did before.
    const cap = new CapReached('run-steps');
    let error: unknown;
    try {
      s.setup({ full: true, limits: { maxRunSteps: 100_000 } });
    } catch (thrown) {
      error = thrown;
    }
    expect(error).toEqual(cap);
  });
});

describe('the limits that stay in force', () => {
  const failure = (job: () => unknown) => {
    try {
      job();
    } catch (error) {
      return error;
    }
    throw Error('expected a stop');
  };

  test('ordinary work past the pass limit still stops the whole run', () => {
    const s = book(line(1, [c('A1', 5), f('B1', '1+1'), f('C1', `PLAIN(${HUGE})`)]));
    expect(failure(() => s.setup())).toEqual(new CapReached('run-steps'));
    expect(s.read('B1')).toBeUndefined();
  });

  test('an explicit step limit applies to every call and has no allowance', () => {
    const s = book(line(1, [c('A1', 5000), f('B1', 'COSTLY(A1)'), f('C1', '1+1')]));
    const cap = new CapReached('run-steps');
    expect(failure(() => s.setup({ limits: { maxRunSteps: 4000 } }))).toEqual(cap);
    const exact = s.setup({ limits: { maxRunSteps: MAX_RUN_STEPS } });
    expect(s.setup({ limits: { maxRunSteps: exact.steps } }).steps).toBe(exact.steps);
    expect(failure(() => s.setup({ limits: { maxRunSteps: exact.steps - 1 } }))).toEqual(cap);
    const large = book(line(1, [c('A1', HUGE), f('B1', 'COSTLY(A1)')]));
    expect(failure(() => large.setup({ limits: { maxRunSteps: MAX_RUN_STEPS } }))).toEqual(cap);
  });

  test('a cancelled or exhausted graph budget publishes no part of the run', () => {
    const cells = [c('A1', 500), f('B1', 'COSTLY(A1)')];
    for (let i = 2; i < 600; i++)
      cells.push(
        f(formatCellRef({ row: 0, col: i }), formatCellRef({ row: 0, col: i - 1 }) + '+1')
      );
    const s = book(row(1, cells));
    const visits = s.setup().steps && 3000;
    expect(failure(() => s.setup({}, new GraphBudget({ visits })))).toBeInstanceOf(GraphStopped);
    const abort = new GraphBudget({}, AbortSignal.abort());
    expect(failure(() => s.setup({}, abort))).toBeInstanceOf(GraphStopped);
    expect(s.read('B1')).toBeUndefined();
    s.run();
    expect(s.read('B1')).toEqual(n(500));
  });

  test('a meter counts refused work and rejects an invalid charge', () => {
    const meter = new WorkMeter(resolveEngineLimits({ maxRunSteps: 1000 }));
    const call = { left: 100 };
    meter.within(call, () => meter.step(60));
    meter.within(call, () => meter.step(60));
    expect(meter.steps).toBe(60);
    expect(call.left).toBe(40);
    for (const units of [Number.NaN, -1, 0.5])
      expect(failure(() => meter.within(call, () => meter.step(units)))).toEqual(
        new CapReached('run-steps')
      );
    meter.step(940);
    expect(failure(() => meter.step())).toEqual(new CapReached('run-steps'));
    expect(meter.steps).toBe(1000);
  });

  test('an entry keeps its behavior on the meter of an isolated run', () => {
    const entry = functions.get('COSTLY')!;
    const counter = new RunCounter(resolveEngineLimits({ maxRunSteps: 50 }));
    const values = () => undefined;
    const call = entry.start(1, { counter, values, kind: 'one' });
    expect(call.next()).toBe(0);
    call.take(0, n(1));
    expect(call.value()).toEqual(n(0));
    expect(() => withAllowances(entries, ['MISSING'])).toThrow(TypeError);
  });

  test('each pass of a large workbook keeps its own limit', () => {
    const rows: string[] = [];
    const last = MAX_FORMULA_CELLS + 8;
    for (let i = 1; i <= last; i++)
      rows.push(
        line(i, [c('B' + i, i % 5), f('A' + i, i % 2500 ? 'B' + i + '*2' : 'COSTLY(C1:C2)')])
      );
    rows[0] = line(1, [c('B1', 1), c('C1', HUGE), f('A1', 'B1*2')]);
    const s = book(rows.join(''));
    const run = s.run();
    let current = 0;
    for (let i = 1; i <= last; i++) {
      const outcome = s.read('A' + i);
      if (i % 2500) current += Number(outcome?.kind === 'number');
      else expect(outcome).toEqual(refused());
    }
    expect(current).toBe(last - 5);
    expect(run.steps).toBeLessThanOrEqual(8 * MAX_RUN_STEPS);
  }, 30000);
});

describe('selected reads around an expensive call', () => {
  test('an edit can select, refuse, shrink and leave an expensive call', () => {
    for (const name of ['COSTLY', 'READING']) {
      const s = book(
        line(1, [
          c('A1', 2),
          c('B1', HUGE),
          c('C1', 5),
          f('D1', `IF(A1>5,${name}(B1:B2,C1),1)`),
          f('E1', 'A1*2'),
          f('F1', 'D1+1'),
        ])
      );
      s.run();
      expect(s.read('F1')).toEqual(n(2));
      s.set(value('A1', 9));
      s.run();
      expect(s.read('D1')).toEqual(refused(name));
      expect(s.read('F1')).toEqual(blocked('D1'));
      expect(s.read('E1')).toEqual(n(18));
      // The refused call never finished B1, but an edit there must calculate it again.
      s.set(value('B1', 30));
      s.run();
      expect(s.read('D1')).toEqual(n(35));
      expect(s.read('F1')).toEqual(n(36));
      s.set(value('B1', HUGE));
      s.run();
      expect(s.read('D1')).toEqual(refused(name));
      s.set(value('A1', 1));
      s.run();
      expect(s.read('D1')).toEqual(n(1));
      expect(s.read('F1')).toEqual(n(2));
    }
  });

  test('only a request that asks for it tries a refused formula again', () => {
    // Together the two calls need more than one run. Each one fits alone.
    const cells = [
      c('A1', 150_000),
      c('B1', 120_000),
      f('C1', 'COSTLY(A1)'),
      f('D1', 'COSTLY(B1)'),
    ];
    const s = book(line(1, [...cells, f('E1', 'C1+D1'), f('F1', '1+1')]));
    s.run();
    expect(s.read('D1')).toEqual(refused());
    expect(s.run().evaluations).toBe(0);
    for (let i = 0; i < 2; i++) s.run({ retry: true });
    expect(s.read('C1')).toEqual(n(150_000));
    expect(s.read('D1')).toEqual(n(120_000));
    expect(s.read('E1')).toEqual(n(270_000));
    expect(s.run({ retry: true }).evaluations).toBe(0);
  });

  test('a formula that can never fit does not use the steps of the others again', () => {
    const cells = [c('A1', HUGE), c('B1', 60_000), f('C1', 'COSTLY(A1)')];
    for (let i = 3; i < 13; i++) cells.push(f(formatCellRef({ row: 0, col: i }), 'COSTLY(B1)'));
    const s = book(line(1, cells));
    const count = () => {
      let current = 0;
      for (let i = 3; i < 13; i++)
        current += Number(s.read(formatCellRef({ row: 0, col: i }))?.kind === 'number');
      return current;
    };
    s.run();
    let requests = 1;
    for (let last = count(); count() < 10; last = count(), requests++) {
      const run = s.run({ retry: true });
      expect(run.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
      expect(count()).toBeGreaterThan(last);
    }
    expect(requests).toBeLessThan(8);
    // It has one turn with all the steps. After that, a request does almost no work.
    s.run({ retry: true });
    expect(s.run({ retry: true }).steps).toBeLessThan(10);
    expect(s.read('C1')).toEqual(refused());
    // An edit of its input starts again.
    s.set(value('A1', 40));
    s.run({ retry: true });
    expect(s.read('C1')).toEqual(n(40));
  });

  test('equal formulas that use most of a run get their results one after the other', () => {
    // Three quarters of the free steps are too few for each of them. A run can hold only one.
    const cells = [c('A1', 145_000), c('B1', HUGE)];
    for (const [giant, columns] of [
      [false, ['C1', 'D1', 'E1', 'F1', 'G1', 'H1']],
      [true, ['D1', 'E1', 'F1', 'G1', 'H1']],
    ] as const) {
      const s = book(
        line(1, [
          ...cells,
          ...(giant ? [f('C1', 'COSTLY(B1)')] : []),
          ...columns.map((ref) => f(ref, 'COSTLY(A1)')),
        ])
      );
      s.run();
      for (let i = 0; i <= columns.length; i++) {
        expect(columns.filter((ref) => s.read(ref)?.kind === 'number')).toHaveLength(i);
        if (i < columns.length)
          expect(s.run({ retry: true }).steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
      }
      for (const ref of columns) expect(s.read(ref)).toEqual(n(145_000));
      for (let i = 0; i < 2; i++) s.run({ retry: true });
      expect(s.run({ retry: true }).steps).toBeLessThan(10);
    }
  });

  test('formulas that can never fit use at most a few requests of the others', () => {
    const cells = [c('A1', 160_000), c('B1', HUGE)];
    const refs = Array.from({ length: 8 }, (_, i) => formatCellRef({ row: 0, col: i + 2 }));
    const s = book(
      line(1, [...cells, ...refs.map((r, i) => f(r, `COSTLY(${i % 2 ? 'A' : 'B'}1)`))])
    );
    s.run();
    let requests = 0;
    const missing = () => refs.filter((ref, i) => i % 2 && s.read(ref)?.kind !== 'number').length;
    for (; missing(); requests++) {
      expect(requests).toBeLessThan(8);
      s.run({ retry: true });
    }
    expect(refs.filter((ref) => s.read(ref)?.kind === 'number')).toHaveLength(4);
  });

  test('a refused volatile or edited formula runs after the others in each request', () => {
    for (const volatile of [true, false]) {
      const s = book(
        line(1, [
          c('A1', HUGE),
          c('B1', 145_000),
          f('C1', volatile ? 'COSTLY(A1,NOW())' : 'COSTLY(A1)'),
          ...['D1', 'E1', 'F1'].map((ref) => f(ref, 'COSTLY(B1)')),
        ])
      );
      s.run({ now: 1 });
      for (let i = 1; i <= 3; i++) {
        if (!volatile) s.set(value('A1', HUGE + i));
        s.run({ retry: true, now: 1 });
        const known = ['D1', 'E1', 'F1'].filter((ref) => s.read(ref)?.kind === 'number');
        expect([volatile, known.length]).toEqual([volatile, i]);
        expect(s.read('C1')).toEqual(refused());
      }
      // Its place in the order never takes a result from it when it fits.
      s.set(value('A1', 190_000));
      s.run({ retry: true, now: 1 });
      expect(s.read('C1')).toEqual(n(190_000 + Number(volatile)));
    }
  });

  test('a volatile formula that never fits leaves all the free steps to a large one', () => {
    // Both had most of a run before. Without its own stage, the first one takes each later run.
    const work = [268_758, 295_428, 70_732, 171_075, 215_403, 1214, 64_298];
    const at = (r: number, i: number) => formatCellRef({ row: r, col: i });
    const s = book(
      line(
        1,
        work.map((v, i) => c(at(0, i), v))
      ) +
        line(
          2,
          work.map((_, i) => f(at(1, i), `COSTLY(${at(0, i)}${i ? '' : ',NOW()'})`))
        )
    );
    s.run({ now: 1 });
    for (let i = 0; i < 8; i++) s.run({ retry: true, now: 1 });
    work.forEach((v, i) => expect(s.read(at(1, i))).toEqual(v < MAX_RUN_STEPS ? n(v) : refused()));
  });

  test('a volatile input can give a result with the steps that were too few before', () => {
    for (const text of ['COSTLY(NOW())', 'COSTLY(C1)'])
      for (const scope of [{ retry: true }, { full: true }, {}]) {
        const s = book(line(1, [f('A1', text), f('B1', '1+1'), f('C1', 'NOW()'), f('D1', 'A1')]));
        // The second request has the same steps for A1 as each later one.
        for (let i = 0; i < 3; i++) s.run({ ...scope, now: HUGE });
        expect(s.read('A1')).toEqual(refused());
        s.run({ ...scope, now: 180_000 });
        expect([text, s.read('D1')]).toEqual([text, n(180_000)]);
      }
  });

  test('a cell request that recovers a formula leaves its readers out of date', () => {
    const cells = [
      c('A1', 150_000),
      c('B1', 120_000),
      f('C1', 'COSTLY(A1)'),
      f('D1', 'COSTLY(B1)'),
    ];
    const s = book(line(1, [...cells, f('E1', 'D1+1'), f('F1', 'E1+1'), f('G1', 'A1+1')]));
    s.run();
    expect(s.read('F1')).toEqual(blocked('E1'));
    s.run(s.targets('D1'));
    expect(s.read('D1')).toEqual(n(120_000));
    expect(s.read('E1')).toBeUndefined();
    expect(s.read('F1')).toBeUndefined();
    expect(s.read('G1')).toEqual(n(150_001));
    s.run();
    expect(s.read('F1')).toEqual(n(120_002));
  });

  test('an unrelated edit does not repeat a refused call', () => {
    const s = book(
      line(1, [c('A1', HUGE), c('B1', 1), f('C1', 'COSTLY(A1)'), f('D1', 'B1+1'), f('E1', 'C1')])
    );
    s.run();
    s.set(value('B1', 4));
    const run = s.run();
    expect(calls).toEqual([]);
    expect(run.evaluations).toBe(1);
    expect(s.read('D1')).toEqual(n(5));
    expect(s.read('C1')).toEqual(refused());
    s.set(value('A1', 40));
    s.run();
    expect(s.read('E1')).toEqual(n(40));
  });

  test('a full request retries a call after another call releases its work', () => {
    const s = book(
      line(1, [c('A1', 150_000), c('B1', 100_000), f('C1', 'COSTLY(A1)'), f('D1', 'COSTLY(B1)')])
    );
    s.run();
    expect(s.read('C1')).toEqual(refused());
    expect(s.read('D1')).toEqual(refused());
    s.set(value('A1', 10));
    s.run();
    expect(s.read('C1')).toEqual(n(10));
    expect(s.read('D1')).toEqual(refused());
    s.run({ full: true });
    expect(s.read('D1')).toEqual(n(100_000));
  });

  test('a repeated pass does not give a refused call a second allowance', () => {
    // The first pass discovers that A1 needs F1, which comes later. The second one repeats
    // every formula.
    const s = book(
      line(1, [
        c('B1', HUGE),
        f('A1', 'INDIRECT("F1")'),
        f('C1', 'COSTLY(B1)'),
        f('D1', 'IF(A1=7,COSTLY(B1,A1),0)'),
        f('E1', '1+1'),
        f('F1', '3+4'),
        f('G1', 'PLAIN(80000)'),
      ])
    );
    const run = s.run();
    expect(run.passes).toBeGreaterThan(1);
    expect(run.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
    expect(s.read('A1')).toEqual(n(7));
    expect(s.read('G1')).toEqual(n(80_000));
    expect(s.read('C1')).toEqual(refused());
    expect(s.read('D1')).toEqual(refused());
  });

  test('a repeated pass can calculate small calls after a large refused call', () => {
    const s = book(
      line(1, [
        c('B1', HUGE),
        c('C1', 2000),
        f('A1', 'INDIRECT("F1")'),
        f('D1', 'COSTLY(B1)'),
        f('E1', '1+1'),
        f('F1', '3+4'),
        f('G1', 'COSTLY(C1)'),
      ])
    );
    const run = s.run();
    expect(run.passes).toBe(2);
    expect(s.read('A1')).toEqual(n(7));
    expect(s.read('D1')).toEqual(refused());
    expect(s.read('G1')).toEqual(n(2000));
    // The second attempt can only use the steps of a small call.
    expect(run.steps).toBeLessThan(150_000);
  });

  test('a changed read with a value needs no second pass after a large refused call', () => {
    // E1 is not a read of A1, but A1 already has its value from F1.
    const s = book(
      line(1, [
        c('B1', HUGE),
        c('C1', 2000),
        f('A1', 'IF(TRUE,F1,E1)'),
        f('D1', 'COSTLY(B1)'),
        f('E1', '1+1'),
        f('F1', '3+4'),
        f('G1', 'COSTLY(C1)'),
        f('H1', 'IF(A1=7,COSTLY(B1,A1),0)'),
        f('I1', 'PLAIN(80000)'),
      ])
    );
    const run = s.run();
    expect(run.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
    expect(s.read('A1')).toEqual(n(7));
    expect(s.read('D1')).toEqual(refused());
    expect(s.read('G1')).toEqual(n(2000));
    expect(s.read('H1')).toEqual(refused());
    expect(s.read('I1')).toEqual(n(80_000));
  });

  test('a dynamic reader before the call uses its result in every scope', () => {
    const rows = line(1, [
      c('B1', 300),
      f('A1', 'INDIRECT("D1")+1'),
      f('C1', 'SUM(INDIRECT("A1"),D1)'),
      f('D1', 'COSTLY(B1)'),
    ]);
    for (const scoped of [false, true]) {
      const s = book(rows);
      s.run(scoped ? s.targets('C1') : {});
      expect(s.read('A1')).toEqual(n(301));
      expect(s.read('C1')).toEqual(n(601));
      s.set(value('B1', 20));
      s.run(scoped ? s.targets('C1') : {});
      expect(s.read('C1')).toEqual(n(41));
    }
  });

  test('a refused call in one branch does not become a cycle through the other branch', () => {
    const s = book(
      line(1, [c('A1', 9), c('B1', HUGE), f('C1', 'IF(A1>5,COSTLY(B1),D1)'), f('D1', 'C1+1')])
    );
    s.run();
    expect(s.read('C1')).toEqual(refused());
    expect(s.read('D1')).toEqual(blocked('C1'));
    s.set(value('B1', 60));
    s.run();
    expect(s.read('D1')).toEqual(n(61));
    s.set(value('A1', 1));
    s.run();
    expect(s.read('C1')).toEqual({ kind: 'unsupported', reason: 'circular-reference' });
  });
});
