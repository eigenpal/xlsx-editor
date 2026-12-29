/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.306 and 18.17.2.3. A reference includes
// the gaps between cells, even when the current sum needs no value there.
import { expect, test } from 'bun:test';
import { open } from '../../workbook-source/__tests__/fixtures';
import { CapReached } from '../../formula-engine/engine-limits';
import { eager } from '../../formula-engine/functions/table';
import { GraphBudget } from '../budget';
import { ConnectedCalculation } from '../connected';
import { c, f, manual, row, session, expected } from './writer-functions';

function finish<T>(job: Generator<void, T>) {
  let next = job.next();
  while (!next.done) next = job.next();
  return next.value;
}

test('overlapping whole columns share scans and still track a new cell in a gap', () => {
  const data = Array.from({ length: 250 }, (_, i) => {
    const r = 1 + i * 4000;
    return row(r, [c('A' + r, 1), c('B' + r, 2), c('C' + r, 4), c('D' + r, 8)]);
  });
  const expressions = [
    'SUM(Inputs!A:A)',
    'SUM(Inputs!$A:$B)',
    'SUM(Inputs!B:D)',
    'SUM(Inputs!D:D)',
  ];
  const outputs = Array.from({ length: 1000 }, (_, i) =>
    row(i + 1, [f('A' + (i + 1), expressions[i % 4]!)])
  );
  const s = session(
    manual([
      { name: 'Inputs', rows: data.join('') },
      { name: 'Result', rows: outputs.join('') },
    ])
  );
  function verify(add: number, evaluations: number, rebuild = false) {
    const { counts, result } = s.run(rebuild ? { kind: 'rebuild' } : { kind: 'workbook' });
    expect(result.complete).toBe(true);
    expect(counts.evaluations).toBe(evaluations);
    expect(counts.steps).toBeLessThan(32000);
    const totals = [250, 750 + add, 3500 + add, 2000];
    let seen = 0;
    for (const x of result.outcomes()) {
      expect(x.outcome).toEqual({ kind: 'current', value: expected(totals[x.row % 4]!) });
      seen++;
    }
    expect(seen).toBe(1000);
  }
  try {
    verify(0, 1000);
    s.edit('B22', { type: 'number', value: 17 });
    verify(17, 500);
    s.undo();
    verify(0, 500);
    s.redo();
    verify(17, 500);
    verify(17, 1000, true);
  } finally {
    s.dispose();
  }
});

test('a sum uses its resolved worksheet and all four edges of its rectangle', () => {
  const s = session(
    manual([
      { name: 'Inputs', rows: row(1, [c('A1', 1), c('B1', 2)]) + row(2, [c('A2', 4), c('B2', 8)]) },
      { name: 'Other', rows: row(1, [c('A1', 9), c('B1', 14)]) },
      {
        name: 'Result',
        rows: row(1, [
          f('A1', 'SUM(Inputs!A1:B2)'),
          f('B1', 'SUM(Other!A1:B2)'),
          f('C1', 'SUM(Inputs!A1:B1)'),
          f('D1', 'SUM(Inputs!A2:B2)'),
          f('E1', 'SUM(Inputs!A1:A2)'),
          f('F1', 'SUM(Inputs!B1:B2)'),
          f('G1', 'SUM(Inputs!A1:B2,Inputs!A1)'),
          f('H1', 'SUM(Inputs!A1:B2)+1'),
          f('I1', 'SUM(Inputs!A1:B2)'),
          f('J1', 'SUM(Inputs!A1:B2,Inputs!A1:B2)'),
        ]),
      },
    ])
  );
  try {
    expect(s.run().result.complete).toBe(true);
    for (const [i, x] of [15, 23, 3, 12, 5, 10, 16, 16, 15, 30].entries()) {
      expect(s.read('ABCDEFGHIJ'[i] + '1')).toEqual(expected(x));
    }
  } finally {
    s.dispose();
  }
});

test('a new pass reads newly calculated prerequisites and keeps cycles separate', () => {
  const s = session(
    manual([
      { name: 'Inputs', rows: row(1, [c('A1', 3), f('B1', 'A1*2')]) },
      {
        name: 'Result',
        rows: row(1, [
          f('A1', 'SUM(Inputs!B:B)'),
          f('B1', 'SUM(Inputs!B:B)'),
          f('C1', 'SUM(C:C)'),
          f('D1', 'SUM(C:C)'),
        ]),
      },
    ])
  );
  try {
    expect(s.run().result.complete).toBe(false);
    expect(s.read('A1')).toEqual(expected(6));
    expect(s.read('B1')).toEqual(expected(6));
    s.edit('A1', { type: 'number', value: 5 });
    expect(s.run().result.complete).toBe(false);
    expect(s.read('A1')).toEqual(expected(10));
    expect(s.read('B1')).toEqual(expected(10));
    expect(s.read('C1')).toMatchObject({ kind: 'unsupported' });
    expect(s.read('D1')).toMatchObject({ kind: 'unsupported' });
  } finally {
    s.dispose();
  }
});

test('a replacement handler sees every formula position, even with matching input ranges', () => {
  const { store, snapshot } = open(
    manual([
      {
        name: 'Inputs',
        rows: row(1, [c('A1', 1), f('B1', 'SUM(A:A)')]) + row(2, [f('B2', 'SUM(A:A)')]),
      },
    ])
  );
  const position = eager(
    1,
    1,
    () => 'many',
    (_, ctx) => ({ kind: 'number', value: ctx.position!.row + 5 })
  );
  const engine = new ConnectedCalculation(new Map([['SUM', position]]));
  const frame = finish(
    engine.synchronize(
      { revision: store.revision + 1, storeRevision: store.revision, snapshot },
      [],
      new GraphBudget()
    )
  );
  const proposal = finish(engine.prepare(frame, {}, new GraphBudget()));
  expect(
    [...proposal.entries()].map(([id, result]) => [frame.index.formula(id).ref.row, result])
  ).toEqual([
    [0, expected(5)],
    [1, expected(6)],
  ]);
  engine.cancel(proposal);
});

test('an input error and its recovery reach every reader of a repeated range', () => {
  const s = session(
    manual([
      { name: 'Inputs', rows: row(1, [c('A1', 0), f('B1', '1/A1')]) + row(3, [c('B3', 9)]) },
      { name: 'Result', rows: row(1, [f('A1', 'SUM(Inputs!B:B)'), f('B1', 'SUM(Inputs!B:B)')]) },
    ])
  );
  try {
    function check(answer: ReturnType<typeof expected>) {
      expect(s.run().result.complete).toBe(true);
      expect(s.read('A1')).toEqual(answer);
      expect(s.read('B1')).toEqual(answer);
    }
    check({ kind: 'error', code: '#DIV/0!' });
    s.edit('A1', { type: 'number', value: 2 });
    check(expected(9.5));
    s.undo();
    check({ kind: 'error', code: '#DIV/0!' });
  } finally {
    s.dispose();
  }
});

test('each reused sum costs a step and an interrupted pass supplies no partial answers', () => {
  const { store, snapshot } = open(
    manual([
      { name: 'Inputs', rows: row(1, [c('A1', 6), f('B1', 'SUM(A:A)'), f('C1', 'SUM(A:A)')]) },
    ])
  );
  const engine = new ConnectedCalculation();
  const frame = finish(
    engine.synchronize(
      { revision: store.revision + 1, storeRevision: store.revision, snapshot },
      [],
      new GraphBudget()
    )
  );
  const attempt = (maxRunSteps: number) =>
    finish(engine.prepare(frame, { limits: { maxRunSteps } }, new GraphBudget()));
  const initial = attempt(1000);
  engine.cancel(initial);
  let failure: unknown;
  try {
    attempt(initial.steps - 1);
  } catch (error) {
    failure = error;
  }
  expect(failure).toEqual(new CapReached('run-steps'));
  expect(engine.outcome({ sheet: 'Inputs', row: 0, col: 1 })).toBeUndefined();
  const exact = attempt(initial.steps);
  expect(exact.steps).toBe(initial.steps);
  expect([...exact.entries()].map(([, result]) => result)).toEqual([expected(6), expected(6)]);
  engine.cancel(exact);
});
